from __future__ import annotations

import argparse
import getpass
import json
import math
import os
import sys
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

DEFAULT_BASE_URL = "https://api.avito.ru"
DEFAULT_PAGE_SIZE = 100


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


def _parse_listing(item: Any) -> dict[str, int | float | None] | None:
    source = _listing_source(item)
    if source is None:
        return None
    item_id = _item_id(source)
    if item_id is None:
        return None
    return {"id": item_id, "price": _number(source.get("price"))}


def _items(payload: dict[str, Any]) -> list[Any]:
    for key in ("items", "result", "resources"):
        value = payload.get(key)
        if isinstance(value, list):
            return value
    raise AvitoAPIError("Avito API response does not contain a listings list")


def _total(payload: dict[str, Any]) -> int | None:
    containers = [payload]
    if isinstance(payload.get("meta"), dict):
        containers.append(payload["meta"])
    for container in containers:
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
        timeout: float = 30,
        opener: Any = None,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.client_id = client_id
        self.client_secret = client_secret
        self.scope = scope
        self.timeout = timeout
        self._access_token = access_token
        self._opener = opener or urlopen

    @classmethod
    def from_env(cls) -> AvitoClient:
        return cls(
            base_url=os.getenv("AVITO_BASE_URL", DEFAULT_BASE_URL),
            access_token=os.getenv("AVITO_ACCESS_TOKEN"),
            client_id=os.getenv("AVITO_CLIENT_ID"),
            client_secret=os.getenv("AVITO_CLIENT_SECRET"),
            scope=os.getenv("AVITO_SCOPE"),
        )

    def prompt_for_missing_credentials(self) -> None:
        if self._access_token:
            return
        if not self.client_id:
            self.client_id = input("Avito Client ID: ").strip()
        if not self.client_secret:
            self.client_secret = getpass.getpass("Avito Client Secret: ").strip()
        if not self.client_id or not self.client_secret:
            raise AvitoAPIError("Client ID and Client Secret must not be empty")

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
        raise AvitoAPIError(
            "Could not determine Avito user_id; pass --user-id or set AVITO_USER_ID"
        )

    def list_active_listings(
        self,
        user_id: int,
        *,
        page_size: int = DEFAULT_PAGE_SIZE,
        limit: int | None = None,
    ) -> list[dict[str, int | float | None]]:
        if page_size < 1:
            raise ValueError("page_size must be greater than zero")
        if limit is not None and limit < 1:
            raise ValueError("limit must be greater than zero")
        listings: list[dict[str, int | float | None]] = []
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


def _positive_int(value: str) -> int:
    try:
        number = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("must be an integer") from exc
    if number < 1:
        raise argparse.ArgumentTypeError("must be greater than zero")
    return number


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Get active Avito listings with their IDs and prices."
    )
    parser.add_argument("--user-id", type=int, help="Avito numeric user ID")
    parser.add_argument("--limit", type=_positive_int, help="Maximum number of listings")
    parser.add_argument(
        "--page-size",
        type=_positive_int,
        default=DEFAULT_PAGE_SIZE,
        help="Listings per API page (default: 100)",
    )
    args = parser.parse_args(argv)
    try:
        user_id = args.user_id
        if user_id is None and os.getenv("AVITO_USER_ID"):
            user_id = int(os.environ["AVITO_USER_ID"])
        client = AvitoClient.from_env()
        client.prompt_for_missing_credentials()
        if user_id is None:
            user_id = client.get_current_user_id()
        listings = client.list_active_listings(
            user_id,
            page_size=args.page_size,
            limit=args.limit,
        )
    except (AvitoAPIError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    json.dump(listings, sys.stdout, ensure_ascii=False, indent=2)
    sys.stdout.write("\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
