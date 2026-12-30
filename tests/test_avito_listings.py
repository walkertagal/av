import json
import unittest
from unittest.mock import patch
from urllib.error import URLError
from urllib.parse import parse_qs, urlparse

from avito_listings import AvitoAPIError, AvitoClient


class FakeResponse:
    def __init__(self, payload):
        self.body = json.dumps(payload).encode()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        return False

    def read(self):
        return self.body


class FakeAvitoAPI:
    def __init__(self):
        self.requests = []

    def __call__(self, request, timeout):
        self.requests.append(request)
        parsed = urlparse(request.full_url)
        if request.get_method() == "POST" and parsed.path == "/token":
            return FakeResponse({"access_token": "test-access-token"})
        if parsed.path == "/core/v1/accounts/self":
            return FakeResponse({"id": 42})
        if parsed.path == "/core/v1/items":
            query = parse_qs(parsed.query)
            page = int(query["page"][0])
            if page == 1:
                return FakeResponse(
                    {
                        "items": [
                            {"id": 101, "price": 1000},
                            {
                                "item": {
                                    "itemId": "102",
                                    "price": {"value": "12 500,50"},
                                }
                            },
                        ],
                        "total": 3,
                    }
                )
            return FakeResponse({"items": [{"id": 103, "price": 3000}], "total": 3})
        raise AssertionError(f"Unexpected request: {request.full_url}")


class AvitoListingsTests(unittest.TestCase):
    def test_fetches_active_listings_with_pagination(self):
        api = FakeAvitoAPI()
        client = AvitoClient(access_token="token", opener=api)

        listings = client.list_active_listings(42, page_size=2)

        self.assertEqual(
            listings,
            [
                {"id": 101, "price": 1000},
                {"id": 102, "price": 12500.5},
                {"id": 103, "price": 3000},
            ],
        )
        item_requests = [
            request
            for request in api.requests
            if urlparse(request.full_url).path == "/core/v1/items"
        ]
        self.assertEqual(len(item_requests), 2)
        for request in item_requests:
            query = parse_qs(urlparse(request.full_url).query)
            self.assertEqual(query["user_id"], ["42"])
            self.assertEqual(query["status"], ["active"])
            self.assertEqual(query["per_page"], ["2"])
            self.assertEqual(request.get_header("Authorization"), "Bearer token")

    def test_client_credentials_and_automatic_user_id(self):
        api = FakeAvitoAPI()
        client = AvitoClient(
            client_id="client-id",
            client_secret="client-secret",
            opener=api,
        )

        user_id = client.get_current_user_id()
        listings = client.list_active_listings(user_id, limit=1)

        self.assertEqual(user_id, 42)
        self.assertEqual(listings, [{"id": 101, "price": 1000}])
        token_request = api.requests[0]
        self.assertEqual(token_request.get_method(), "POST")
        self.assertIn("grant_type=client_credentials", token_request.data.decode())
        self.assertIn("client_id=client-id", token_request.data.decode())
        self.assertIn("client_secret=client-secret", token_request.data.decode())
        item_request = api.requests[-1]
        self.assertEqual(
            item_request.get_header("Authorization"), "Bearer test-access-token"
        )

    def test_limit_stops_pagination(self):
        api = FakeAvitoAPI()
        client = AvitoClient(access_token="token", opener=api)

        listings = client.list_active_listings(42, page_size=2, limit=2)

        self.assertEqual(len(listings), 2)
        self.assertEqual(len(api.requests), 1)

    def test_missing_credentials_are_reported(self):
        client = AvitoClient(opener=FakeAvitoAPI())

        with self.assertRaises(AvitoAPIError):
            client.get_current_user_id()

    def test_prompts_for_missing_credentials(self):
        client = AvitoClient(opener=FakeAvitoAPI())

        with patch("builtins.input", return_value="client-id"), patch(
            "avito_listings.getpass.getpass", return_value="client-secret"
        ) as secret_prompt:
            client.prompt_for_missing_credentials()

        self.assertEqual(client.client_id, "client-id")
        self.assertEqual(client.client_secret, "client-secret")
        secret_prompt.assert_called_once()

    def test_access_token_skips_credential_prompt(self):
        client = AvitoClient(access_token="token", opener=FakeAvitoAPI())

        with patch("builtins.input") as input_mock, patch(
            "avito_listings.getpass.getpass"
        ) as secret_prompt:
            client.prompt_for_missing_credentials()

        input_mock.assert_not_called()
        secret_prompt.assert_not_called()

    def test_connection_error_includes_reason(self):
        def failing_opener(request, timeout):
            raise URLError("connection refused")

        client = AvitoClient(access_token="token", opener=failing_opener)

        with self.assertRaisesRegex(AvitoAPIError, "connection refused"):
            client.get("/core/v1/accounts/self")


if __name__ == "__main__":
    unittest.main()
