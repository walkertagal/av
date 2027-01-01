from __future__ import annotations

import csv
import io
import json
import math
import os
import queue
import re
import ssl
import threading
import uuid
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import quote, quote_plus, urlencode
from urllib.request import Request, urlopen

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except ImportError:
    tk = None
    ttk = None
    filedialog = None
    messagebox = None

try:
    import certifi
except ImportError:
    certifi = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

DEFAULT_BASE_URL = "https://api.avito.ru"
DEFAULT_PAGE_SIZE = 25
CSV_FIELDS = ("id", "title", "price")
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


def write_xlsx(listings: list[Listing], path: str) -> None:
    if openpyxl is None:
        raise AvitoAPIError("Install openpyxl: python -m pip install openpyxl")
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Объявления"
    sheet.append(["id", "title", "price"])
    for item in listings:
        sheet.append([item.get("id"), item.get("title"), item.get("price")])
    sheet.column_dimensions["A"].width = 15
    sheet.column_dimensions["B"].width = 50
    sheet.column_dimensions["C"].width = 15
    workbook.save(path)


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

    def update_price(
        self,
        item_id: int,
        price: int | float,
        *,
        idempotency_key: str | None = None,
    ) -> dict[str, Any]:
        if isinstance(item_id, bool) or not isinstance(item_id, int) or item_id <= 0:
            raise ValueError("item_id must be a positive integer")
        number = _number(price)
        if number is None or number < 0:
            raise ValueError("price must be a non-negative number")
        headers = {
            "Accept": "application/json",
            "Authorization": f"Bearer {self._get_access_token()}",
            "Content-Type": "application/json",
        }
        if idempotency_key:
            headers["Idempotency-Key"] = idempotency_key
        request = Request(
            f"{self.base_url}/core/v1/items/{item_id}/update_price",
            data=json.dumps({"price": number}).encode(),
            headers=headers,
            method="POST",
        )
        response = self._request_json(request)
        if response.get("ok") is False:
            error = response.get("error") or response.get("message") or response
            raise AvitoAPIError(f"Avito API could not update price: {error}")
        return response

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


def _csv_text_score(text: str) -> int:
    score = 0
    for char in text:
        if char.isalnum() or char.isspace() or char in ",;.:!?\"'()[]{}":
            score += 1
        elif char in "-_/\\@#$%&*+=<>|":
            score += 1
        else:
            score -= 2
    return score


def _decode_csv(data: bytes) -> str:
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        pass
    candidates: list[tuple[int, str]] = []
    for encoding in ("cp1251", "mac_cyrillic", "cp866"):
        try:
            text = data.decode(encoding)
        except UnicodeDecodeError:
            continue
        candidates.append((_csv_text_score(text), text))
    if not candidates:
        raise AvitoAPIError("Could not decode CSV; save it as CSV UTF-8 or Windows-1251")
    return max(candidates, key=lambda candidate: candidate[0])[1]


def _csv_delimiter(text: str) -> str:
    lines = text.splitlines()
    header = lines[0] if lines else ""
    return ";" if header.count(";") >= header.count(",") else ","


def _normalize_header(value: Any) -> str:
    header = str(value).strip().lower() if value is not None else ""
    return {"название": "title", "цена": "price"}.get(header, header)


def _read_csv_rows(path: str) -> list[dict[str, Any]]:
    with open(path, "rb") as file:
        text = _decode_csv(file.read())
    reader = csv.DictReader(io.StringIO(text), delimiter=_csv_delimiter(text))
    fieldnames = [_normalize_header(value) for value in reader.fieldnames or []]
    if not {"id", "price"}.issubset(fieldnames):
        raise AvitoAPIError("File must contain id and price columns")
    rows = []
    for row in reader:
        rows.append(
            {
                _normalize_header(key): value
                for key, value in row.items()
                if key is not None
            }
        )
    return rows


def _read_xlsx_rows(path: str) -> list[dict[str, Any]]:
    if openpyxl is None:
        raise AvitoAPIError("Install openpyxl: python -m pip install openpyxl")
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        try:
            header = next(rows)
        except StopIteration as exc:
            raise AvitoAPIError("Excel file is empty") from exc
        fieldnames = [_normalize_header(value) for value in header]
        if not {"id", "price"}.issubset(fieldnames):
            raise AvitoAPIError("File must contain id and price columns")
        result = []
        for values in rows:
            if all(value is None or value == "" for value in values):
                continue
            result.append(
                {
                    field: value
                    for field, value in zip(fieldnames, values)
                    if field
                }
            )
        return result
    finally:
        workbook.close()


def _price_changes_from_rows(
    rows: list[dict[str, Any]],
    current_listings: list[Listing],
) -> tuple[list[dict[str, Any]], list[str]]:
    current_by_id: dict[int, Listing] = {}
    for item in current_listings:
        item_id = _item_id(item)
        if item_id is not None:
            current_by_id[item_id] = item

    changes: list[dict[str, Any]] = []
    errors: list[str] = []
    seen_ids: set[int] = set()
    for row_number, row in enumerate(rows, start=2):
        try:
            raw_id = row.get("id")
            if isinstance(raw_id, float) and raw_id.is_integer():
                raw_id = int(raw_id)
            item_id = parse_user_id(str(raw_id).strip() if raw_id is not None else "")
            if item_id is None:
                raise ValueError("id is required")
            if item_id in seen_ids:
                raise ValueError(f"duplicate id {item_id}")
            seen_ids.add(item_id)
            price = _number(row.get("price"))
            if price is None or price < 0:
                raise ValueError("price must be a non-negative number")
            current = current_by_id.get(item_id)
            if current is None:
                errors.append(f"Row {row_number}: unknown id {item_id}")
                continue
            if current.get("price") == price:
                continue
            changes.append(
                {
                    "id": item_id,
                    "title": current.get("title") or f"ID {item_id}",
                    "old_price": current.get("price"),
                    "price": price,
                }
            )
        except ValueError as exc:
            errors.append(f"Row {row_number}: {exc}")
    return changes, errors


def read_price_changes(
    path: str,
    current_listings: list[Listing],
) -> tuple[list[dict[str, Any]], list[str]]:
    if path.lower().endswith(".xlsx"):
        rows = _read_xlsx_rows(path)
    else:
        rows = _read_csv_rows(path)
    return _price_changes_from_rows(rows, current_listings)


class AvitoGUI:
    def __init__(self, root: Any) -> None:
        if tk is None or ttk is None:
            raise RuntimeError("Tkinter is not available")
        self.root = root
        self.root.title("Avito listings")
        self.client_id_var = tk.StringVar(master=root)
        self.client_secret_var = tk.StringVar(master=root)
        self.user_id_var = tk.StringVar(master=root)
        self.results: queue.Queue[tuple[str, bool, Any]] = queue.Queue()
        self.last_listings: list[Listing] = []
        self.selected_item_id: int | None = None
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
        self.run_button = ttk.Button(buttons, text="Создать лист", command=self.start)
        self.run_button.pack(side="left")
        self.import_button = ttk.Button(
            buttons,
            text="Импорт лист",
            command=self.import_prices,
        )
        self.import_button.pack(side="left", padx=(8, 0))
        self.export_button = ttk.Button(
            buttons,
            text="Экспорт лист",
            command=self.export_excel,
            state="disabled",
        )
        self.export_button.pack(side="left", padx=(8, 0))
        self.copy_button = ttk.Button(buttons, text="Скопировать логи", command=self.copy_log)
        self.copy_button.pack(side="left", padx=(8, 0))

        self.listings_tree = ttk.Treeview(
            container,
            columns=("id", "title", "price"),
            show="headings",
            height=8,
            selectmode="browse",
        )
        self.listings_tree.heading("id", text="ID")
        self.listings_tree.heading("title", text="Название")
        self.listings_tree.heading("price", text="Цена")
        self.listings_tree.column("id", width=100, anchor="e")
        self.listings_tree.column("title", width=350)
        self.listings_tree.column("price", width=100, anchor="e")
        self.listings_tree.grid(row=4, column=0, columnspan=2, sticky="nsew")
        self.listings_tree.bind("<<TreeviewSelect>>", self._on_listing_select)
        tree_scrollbar = ttk.Scrollbar(
            container,
            orient="vertical",
            command=self.listings_tree.yview,
        )
        tree_scrollbar.grid(row=4, column=2, sticky="ns")
        self.listings_tree.configure(yscrollcommand=tree_scrollbar.set)

        editor = ttk.Frame(container)
        editor.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(4, 0))
        ttk.Label(editor, text="Новая цена:").pack(side="left")
        self.price_var = tk.StringVar(master=self.root)
        ttk.Entry(editor, textvariable=self.price_var, width=15).pack(
            side="left",
            padx=(4, 8),
        )
        self.save_price_button = ttk.Button(
            editor,
            text="Сохранить на Авито",
            command=self.save_price,
            state="disabled",
        )
        self.save_price_button.pack(side="left")

        self.log_text = tk.Text(container, height=12, width=70, wrap="word")
        self.log_text.grid(row=6, column=0, columnspan=2, sticky="nsew")
        self.log_text.configure(state="disabled")
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=6, column=2, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)

        container.columnconfigure(1, weight=1)
        container.rowconfigure(4, weight=1)
        container.rowconfigure(6, weight=1)

    def _refresh_listings_tree(self) -> None:
        self.listings_tree.delete(*self.listings_tree.get_children())
        for item in self.last_listings:
            price = item.get("price")
            self.listings_tree.insert(
                "",
                "end",
                values=(
                    item.get("id"),
                    item.get("title") or "",
                    "" if price is None else price,
                ),
            )
        self.selected_item_id = None
        self.price_var.set("")
        self.save_price_button.state(["disabled"])

    def _on_listing_select(self, event: Any = None) -> None:
        selection = self.listings_tree.selection()
        if not selection:
            self.selected_item_id = None
            self.price_var.set("")
            self.save_price_button.state(["disabled"])
            return
        values = self.listings_tree.item(selection[0], "values")
        item_id = _item_id({"id": values[0]})
        if item_id is None:
            return
        item = next(
            (item for item in self.last_listings if item.get("id") == item_id),
            None,
        )
        if item is None:
            return
        self.selected_item_id = item_id
        price = item.get("price")
        self.price_var.set("" if price is None else str(price))
        self.save_price_button.state(["disabled" if self._running else "!disabled"])

    def save_price(self) -> None:
        if self._running:
            return
        if self.selected_item_id is None:
            self.append_log("Error: Select a listing")
            return
        price = _number(self.price_var.get())
        if price is None or price < 0:
            self.append_log("Error: Price must be a non-negative number")
            return
        client_id = self.client_id_var.get().strip()
        client_secret = self.client_secret_var.get().strip()
        if not client_id or not client_secret:
            self.append_log("Error: Client ID and Client Secret are required")
            return
        change = {
            "id": self.selected_item_id,
            "price": price,
            "idempotency_key": uuid.uuid4().hex,
        }
        self._set_running(True)
        self.append_log(f"Updating price for ID {self.selected_item_id} to {price}...")
        threading.Thread(
            target=self._import_worker,
            args=(client_id, client_secret, [change]),
            daemon=True,
        ).start()
        self.root.after(100, self._poll_results)

    def _set_running(self, running: bool) -> None:
        self._running = running
        self.run_button.state(["disabled" if running else "!disabled"])
        self.import_button.state(["disabled" if running else "!disabled"])
        self.export_button.state(
            ["disabled" if running or not self.last_listings else "!disabled"]
        )
        self.save_price_button.state(
            ["disabled" if running or self.selected_item_id is None else "!disabled"]
        )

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

        self.last_listings = []
        self._refresh_listings_tree()
        self._set_running(True)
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
            self.results.put(("get", False, message))
        else:
            self.results.put(("get", True, listings))

    def _poll_results(self) -> None:
        try:
            operation, ok, payload = self.results.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_results)
            return
        if not ok:
            self.append_log(f"Error: {payload}")
        elif operation == "get":
            self.last_listings = payload
            self._refresh_listings_tree()
            self.append_log(json.dumps(payload, ensure_ascii=False, indent=2))
        else:
            for result in payload:
                if not result.get("ok"):
                    continue
                for item in self.last_listings:
                    if item.get("id") == result.get("id"):
                        item["price"] = result.get("price")
            self._refresh_listings_tree()
            self.append_log(json.dumps(payload, ensure_ascii=False, indent=2))
        self._set_running(False)

    def import_prices(self) -> None:
        if self._running:
            return
        if not self.last_listings:
            self.append_log("Error: Load listings before importing prices")
            return
        if filedialog is None or messagebox is None:
            self.append_log("Error: File dialog is unavailable")
            return
        client_id = self.client_id_var.get().strip()
        client_secret = self.client_secret_var.get().strip()
        if not client_id or not client_secret:
            self.append_log("Error: Client ID and Client Secret are required")
            return
        path = filedialog.askopenfilename(
            parent=self.root,
            title="Импорт листа из Excel",
            filetypes=(("Книги Excel", "*.xlsx"), ("CSV files", "*.csv")),
        )
        if not path:
            return
        try:
            changes, errors = read_price_changes(path, self.last_listings)
        except Exception as exc:
            self.append_log(f"Error: Could not read file: {exc}")
            return
        if errors:
            for error in errors:
                self.append_log(f"Error: {error}")
            return
        if not changes:
            self.append_log("No price changes")
            return
        for change in changes:
            change["idempotency_key"] = uuid.uuid4().hex
            self.append_log(
                f"{change['title']} (ID {change['id']}): "
                f"{change['old_price']} -> {change['price']}"
            )
        confirmed = messagebox.askyesno(
            "Confirm price import",
            "Ебло утиное, ты все правильно отредактировал?",
            parent=self.root,
        )
        if not confirmed:
            self.append_log("Price import cancelled")
            return
        self._set_running(True)
        threading.Thread(
            target=self._import_worker,
            args=(client_id, client_secret, changes),
            daemon=True,
        ).start()
        self.root.after(100, self._poll_results)

    def _import_worker(
        self,
        client_id: str,
        client_secret: str,
        changes: list[dict[str, Any]],
    ) -> None:
        client: AvitoClient | None = None
        secrets = [client_id, client_secret]
        results: list[dict[str, Any]] = []
        try:
            client = AvitoClient(client_id=client_id, client_secret=client_secret)
            secrets.extend(client.sensitive_values)
            for change in changes:
                try:
                    client.update_price(
                        change["id"],
                        change["price"],
                        idempotency_key=change["idempotency_key"],
                    )
                except Exception as exc:
                    message = mask_sensitive_data(
                        str(exc) or exc.__class__.__name__,
                        tuple(secrets),
                    )
                    results.append(
                        {"id": change["id"], "ok": False, "error": message}
                    )
                else:
                    results.append(
                        {"id": change["id"], "ok": True, "price": change["price"]}
                    )
        except Exception as exc:
            message = mask_sensitive_data(
                str(exc) or exc.__class__.__name__,
                tuple(secrets),
            )
            self.results.put(("import", False, message))
        else:
            self.results.put(("import", True, results))

    def export_excel(self) -> None:
        if not self.last_listings:
            self.append_log("Error: No listings to export")
            return
        if filedialog is None:
            self.append_log("Error: File dialog is unavailable")
            return
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Экспорт листа в Excel",
            defaultextension=".xlsx",
            filetypes=(("Книги Excel", "*.xlsx"),),
        )
        if not path:
            return
        try:
            write_xlsx(self.last_listings, path)
        except Exception as exc:
            self.append_log(f"Error: Could not export Excel file: {exc}")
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
