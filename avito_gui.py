from __future__ import annotations

import json
import queue
import threading
from typing import Any
from urllib.parse import quote, quote_plus

from avito_listings import AvitoClient

try:
    import tkinter as tk
    from tkinter import ttk
except ImportError:
    tk = None
    ttk = None


def mask_sensitive_data(text: str, secrets: tuple[str, ...]) -> str:
    for secret in secrets:
        if not secret:
            continue
        for value in {secret, quote(secret, safe=""), quote_plus(secret)}:
            if value:
                text = text.replace(value, "[hidden]")
    return text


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
        self.root = root
        self.root.title("Avito listings")
        self.client_id_var = tk.StringVar()
        self.client_secret_var = tk.StringVar()
        self.user_id_var = tk.StringVar()
        self.results: queue.Queue[tuple[bool, str]] = queue.Queue()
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
        self.copy_button = ttk.Button(buttons, text="Copy log", command=self.copy_log)
        self.copy_button.pack(side="left", padx=(8, 0))

        self.log_text = tk.Text(container, height=18, width=70, wrap="word")
        self.log_text.grid(row=4, column=0, columnspan=2, sticky="nseu")
        self.log_text.configure(state="disabled")
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=4, column=2, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)

        container.columnconfigure(1, weight=1)
        container.rowconfigure(4, weight=1)

    def start(self) -> None:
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

        self.run_button.state(["disabled"])
        self.append_log("Loading active listings...")
        threading.Thread(
            target=self._worker,
            args=(client_id, client_secret, user_id),
            daemon=True,
        ).start()
        self.root.after(100, self._poll_results)

    def _worker(self, client_id: str, client_secret: str, user_id: int | None) -> None:
        try:
            client = AvitoClient(client_id=client_id, client_secret=client_secret)
            if user_id is None:
                user_id = client.get_current_user_id()
            listings = client.list_active_listings(user_id)
            result = json.dumps(listings, ensure_ascii=False, indent=2)
        except Exception as exc:
            message = str(exc) or exc.__class__.__name__
            message = mask_sensitive_data(message, (client_id, client_secret))
            self.results.put((False, message))
        else:
            self.results.put((True, result))

    def _poll_results(self) -> None:
        try:
            ok, payload = self.results.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_results)
            return
        self.run_button.state(["!disabled"])
        if ok:
            self.append_log(payload)
        else:
            self.append_log(f"Error: {payload}")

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
    root = tk.Tk()
    AvitoGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
