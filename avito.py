from __future__ import annotations

import csv
import json
import math
import os
import queue
import re
import ssl
import threading
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import quote, quote_plus, urlencode
from urllib.request import Request, urlopen

try:
    import tkinter as tk
    from tkinter import filedialog, ttk
except ImportError:
    tk = None
    ttk = None
    filedialog = None

try:
    import certifi
except ImportError:
    certifi = None

DEFAULT_BASE_URL = "https://api.avito.ru"
DEFAULT_PAGE_SIZE = 25
CSV_FIELDS = ("id", "title", "price", "url")
Listing = dict[str, int | float | str | None]


class AvitoAPIError(RuntimeError):
    pass


def _number(value: Any) -> int | float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            return None
        return value
    if isinstance(value, dict):
        for key in ("value", "amount", "current", "price"):
            if key in value:
                number = _number(value[key])
                if number is not None:
                    return number
        return None
    if isinstance(value, str):
        normalized = value.strip().replace("\xa0", "").replace(" ", "").replace(",", ".")
        if not normalized:
            return None
        try:
            number = float(normalized)
        except ValueError:
            return None
        if not math.isfinite(number):
            return None
        return int(number) if number.is_integer() else number
    return None


def _item_id(item: dict[str, Any]) -> int | None:
    for key in ("id", "item_id", "itemId", "itemID"):
        value = item.get(key)
        if isinstance(value, bool):
            continue
        if isinstance(value, int):
            return value
        if isinstance(value, str) and value.strip().isdigit():
            return int(value.strip())
    return None


def _listing_source(item: Any) -> dict[str, Any] | None:
    if not isinstance(item, dict):
        return None
    for key in ("item", "resource", "listing", "ad"):
        nested = item.get(key)
        if isinstance(nested, dict):
            return nested
    return item


def _text(value: Any) -> str | None:
    return value if isinstance(value, str) and value else None


def _parse_listing(item: Any) -> Listing | None:
    source = _listing_source(item)
    if source is None:
        return None
    item_id = _item_id(source)
    if item_id is None:
        return None
    title = source.get("title") or source.get("name")
    url = source.get("url") or source.get("link") or source.get("uri")
    return {
        "id": item_id,
        "title": _text(title),
        "price": _number(source.get("price")),
        "url": _text(url),
    }


def write_csv(listings: list[Listing], path: str) -> None:
    with open(path, "w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=CSV_FIELDS,
            delimiter=";",
            extrasaction="ignore",
        )
        writer.writeheader()
        writer.writerows(listings)


def _response_containers(payload: dict[str, Any]) -> list[dict[str, Any]]:
    containers = [payload]
    for key in ("data", "result"):
        nested = payload.get(key)
        if isinstance(nested, dict):
            containers.append(nested)
    for container in tuple(containers):
        meta = container.get("meta")
        if isinstance(meta, dict):
            containers.append(meta)
    return containers


def _items(payload: dict[str, Any]) -> list[Any]:
    for container in _response_containers(payload):
        for key in ("items", "result", "resources"):
            value = container.get(key)
            if isinstance(value, list):
                return value
    raise AvitoAPIError("Avito API response does not contain a listings list")


def _total(payload: dict[str, Any]) -> int | None:
    for container in _response_containers(payload):
        for key in ("total", "count"):
            value = container.get(key)
            if isinstance(value, bool):
                continue
            if isinstance(value, int):
                return value
            if isinstance(value, str) and value.isdigit():
                return int(value)
    return None


class AvitoClient:
    def __init__(
        self,
        *,
        base_url: str = DEFAULT_BASE_URL,
        access_token: str | None = None,
        client_id: str | None = None,
        client_secret: str | None = None,
        scope: str | None = None,
        ca_bundle: str | None = None,
        timeout: float = 30,
        opener: Any = None,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.client_id = client_id
        self.client_secret = client_secret
        self.scope = scope
        self.timeout = timeout
        self._access_token = access_token
        ca_bundle = ca_bundle or os.getenv("AVITO_CA_BUNDLE") or os.getenv("SSL_CERT_FILE")
        if not ca_bundle and certifi is not None:
            ca_bundle = certifi.where()
        try:
            self._ssl_context = ssl.create_default_context()
            if ca_bundle:
                self._ssl_context.load_verify_locations(cafile=ca_bundle)
        except (OSError, ssl.SSLError) as exc:
            raise AvitoAPIError(f"Cannot load CA bundle: {exc}") from exc
        self._opener = opener or self._open

    def _open(self, request: Request, timeout: float) -> Any:
        return urlopen(request, timeout=timeout, context=self._ssl_context)

    @property
    def sensitive_values(self) -> tuple[str, ...]:
        return tuple(
            value
            for value in (self.client_id, self.client_secret, self._access_token)
            if value
        )

    def _request_json(self, request: Request) -> dict[str, Any]:
        try:
            with self._opener(request, timeout=self.timeout) as response:
                body = response.read()
        except HTTPError as exc:
            raise AvitoAPIError(
                f"Avito API returned HTTP {exc.code}: {exc.reason}"
            ) from exc
        except URLError as exc:
            raise AvitoAPIError(
                f"Could not connect to Avito API: {exc.reason}"
            ) from exc
        except OSError as exc:
            raise AvitoAPIError(f"Could not connect to Avito API: {exc}") from exc
        try:
            payload = json.loads(body)
        except (TypeError, ValueError) as exc:
            raise AvitoAPIError("Avito API returned invalid JSON") from exc
        if not isinstance(payload, dict):
            raise AvitoAPIError("Avito API returned an unexpected response")
        return payload

    def _get_access_token(self) -> str:
        if self._access_token:
            return self._access_token
        if not self.client_id or not self.client_secret:
            raise AvitoAPIError(
                "Set AVITO_ACCESS_TOKEN or AVITO_CLIENT_ID and AVITO_CLIENT_SECRET"
            )
        payload = {
            "grant_type": "client_credentials",
            "client_id": self.client_id,
            "client_secret": self.client_secret,
        }
        if self.scope:
            payload["scope"] = self.scope
        request = Request(
            f"{self.base_url}/token",
            data=urlencode(payload).encode(),
            headers={
                "Accept": "application/json",
                "Content-Type": "application/x-www-form-urlencoded",
            },
            method="POST",
        )
        response = self._request_json(request)
        token = response.get("access_token")
        if not isinstance(token, str) or not token:
            error = response.get("error")
            if isinstance(error, str) and error:
                raise AvitoAPIError(f"Avito API authorization error: {error}")
            raise AvitoAPIError("Avito API token response does not contain access_token")
        self._access_token = token
        return token

    def get(self, path: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        url = f"{self.base_url}{path}"
        if params:
            url += "?" + urlencode(params)
        request = Request(
            url,
            headers={
                "Accept": "application/json",
                "Authorization": f"Bearer {self._get_access_token()}",
            },
        )
        return self._request_json(request)

    def get_current_user_id(self) -> int:
        payload = self.get("/core/v1/accounts/self")
        for key in ("id", "user_id", "userId"):
            value = payload.get(key)
            if isinstance(value, bool):
                continue
            if isinstance(value, int):
                return value
            if isinstance(value, str) and value.isdigit():
                return int(value)
        raise AvitoAPIError("Could not determine Avito user_id; specify user_id in the window")

    def list_active_listings(
        self,
        user_id: int,
        *,
        page_size: int = DEFAULT_PAGE_SIZE,
        limit: int | None = None,
    ) -> list[Listing]:
        if not 1 <= page_size < 100:
            raise ValueError("page_size must be between 1 and 99")
        if limit is not None and limit < 1:
            raise ValueError("limit must be greater than zero")
        listings: list[Listing] = []
        page = 1
        while True:
            remaining = None if limit is None else limit - len(listings)
            if remaining is not None and remaining <= 0:
                break
            current_page_size = page_size if remaining is None else min(page_size, remaining)
            payload = self.get(
                "/core/v1/items",
                {
                    "user_id": user_id,
                    "status": "active",
                    "per_page": current_page_size,
                    "page": page,
                },
            )
            items = _items(payload)
            for item in items:
                listing = _parse_listing(item)
                if listing is not None:
                    listings.append(listing)
                if limit is not None and len(listings) >= limit:
                    return listings
            total = _total(payload)
            if not items or len(items) < current_page_size:
                break
            if total is not None and page * current_page_size >= total:
                break
            page += 1
        return listings


def mask_sensitive_data(text: str, secrets: tuple[str, ...]) -> str:
    variants = {
        value
        for secret in secrets
        if secret
        for value in (secret, quote(secret, safe=""), quote_plus(secret))
        if value
    }
    if not variants:
        return text
    pattern = re.compile("|".join(re.escape(value) for value in sorted(variants, key=len, reverse=True)))
    return pattern.sub("[hidden]", text)


def parse_user_id(value: str) -> int | None:
    value = value.strip()
    if not value:
        return None
    try:
        user_id = int(value)
    except ValueError as exc:
        raise ValueError("user_id must be an integer") from exc
    if user_id <= 0:
        raise ValueError("user_id must be greater than zero")
    return user_id


class AvitoGUI:
    def __init__(self, root: Any) -> None:
        if tk is None or ttk is None:
            raise RuntimeError("Tkinter is not available")
        self.root = root
        self.root.title("Avito listings")
        self.client_id_var = tk.StringVar(master=root)
        self.client_secret_var = tk.StringVar(master=root)
        self.user_id_var = tk.StringVar(master=root)
        self.results: queue.Queue[tuple[bool, Any]] = queue.Queue()
        self.last_listings: list[Listing] = []
        self._running = False
        self._build_widgets()

    def _build_widgets(self) -> None:
        container = ttk.Frame(self.root, padding=10)
        container.pack(fill="both", expand=True)

        ttk.Label(container, text="Client ID").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(container, textvariable=self.client_id_var, width=50).grid(
            row=0, column=1, sticky="ew", pady=4
        )
        ttk.Label(container, text="Client Secret").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(container, textvariable=self.client_secret_var, show="*", width=50).grid(
            row=1, column=1, sticky="ew", pady=4
        )
        ttk.Label(container, text="user_id (optional)").grid(
            row=2, column=0, sticky="w", pady=4
        )
        ttk.Entry(container, textvariable=self.user_id_var, width=50).grid(
            row=2, column=1, sticky="ew", pady=4
        )

        buttons = ttk.Frame(container)
        buttons.grid(row=3, column=0, columnspan=2, sticky="w", pady=8)
        self.run_button = ttk.Button(buttons, text="Get listings", command=self.start)
        self.run_button.pack(side="left")
        self.export_button = ttk.Button(
            buttons,
            text="Export CSV",
            command=self.export_csv,
            state="disabled",
        )
        self.export_button.pack(side="left", padx=(8, 0))
        self.copy_button = ttk.Button(buttons, text="Copy log", command=self.copy_log)
        self.copy_button.pack(side="left", padx=(8, 0))

        self.log_text = tk.Text(container, height=18, width=70, wrap="word")
        self.log_text.grid(row=4, column=0, columnspan=2, sticky="nsew")
        self.log_text.configure(state="disabled")
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=4, column=2, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)

        container.columnconfigure(1, weight=1)
        container.rowconfigure(4, weight=1)

    def start(self) -> None:
        if self._running:
            return
        client_id = self.client_id_var.get().strip()
        client_secret = self.client_secret_var.get().strip()
        if not client_id or not client_secret:
            self.append_log("Error: Client ID and Client Secret are required")
            return
        try:
            user_id = parse_user_id(self.user_id_var.get())
        except ValueError as exc:
            self.append_log(f"Error: {exc}")
            return

        self._running = True
        self.last_listings = []
        self.run_button.state(["disabled"])
        self.export_button.state(["disabled"])
        self.append_log("Loading active listings...")
        threading.Thread(
            target=self._worker,
            args=(client_id, client_secret, user_id),
            daemon=True,
        ).start()
        self.root.after(100, self._poll_results)

    def _worker(self, client_id: str, client_secret: str, user_id: int | None) -> None:
        client: AvitoClient | None = None
        try:
            client = AvitoClient(client_id=client_id, client_secret=client_secret)
            if user_id is None:
                user_id = client.get_current_user_id()
            listings = client.list_active_listings(user_id)
        except Exception as exc:
            message = str(exc) or exc.__class__.__name__
            secrets = [client_id, client_secret]
            if client is not None:
                secrets.extend(client.sensitive_values)
            message = mask_sensitive_data(message, tuple(secrets))
            self.results.put((False, message))
        else:
            self.results.put((True, listings))

    def _poll_results(self) -> None:
        try:
            ok, payload = self.results.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_results)
            return
        self._running = False
        self.run_button.state(["!disabled"])
        if ok:
            self.last_listings = payload
            self.append_log(json.dumps(payload, ensure_ascii=False, indent=2))
            if self.last_listings:
                self.export_button.state(["!disabled"])
        else:
            self.append_log(f"Error: {payload}")

    def export_csv(self) -> None:
        if not self.last_listings:
            self.append_log("Error: No listings to export")
            return
        if filedialog is None:
            self.append_log("Error: File dialog is unavailable")
            return
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export listings to CSV",
            defaultextension=".csv",
            filetypes=(("CSV files", "*.csv"),),
        )
        if not path:
            return
        try:
            write_csv(self.last_listings, path)
        except (OSError, csv.Error) as exc:
            self.append_log(f"Error: Could not export CSV: {exc}")
        else:
            self.append_log(f"Exported {len(self.last_listings)} listings to {path}")

    def append_log(self, text: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, text + "\n")
        self.log_text.configure(state="disabled")
        self.log_text.see(tk.END)

    def copy_log(self) -> None:
        text = self.log_text.get("1.0", tk.END).strip()
        if text:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)


def main() -> None:
    if tk is None or ttk is None:
        raise SystemExit("Tkinter is not available. Install Python with Tk support.")
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        raise SystemExit(f"Cannot open GUI: {exc}") from exc
    AvitoGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
