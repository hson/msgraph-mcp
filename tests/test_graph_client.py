"""Tests for the read-only enforcement in GraphClient._request."""
from unittest.mock import MagicMock

import pytest

from src.graph_client import GraphClient


@pytest.fixture
def client():
    c = GraphClient(client_id="id", tenant_id="tenant", client_secret="secret")
    c._get_access_token = MagicMock(return_value="fake-token")
    return c


@pytest.mark.parametrize("method", ["POST", "PUT", "PATCH", "DELETE"])
def test_write_methods_rejected_by_default(client, method):
    with pytest.raises(ValueError):
        client._request(method, "/users/someone")

    client._get_access_token.assert_not_called()


def test_get_is_allowed(client, monkeypatch):
    monkeypatch.setattr("src.graph_client.requests.request", MagicMock(return_value=MagicMock(status_code=200)))

    client._request("GET", "/users")

    client._get_access_token.assert_called_once()


def test_search_query_post_is_allowed(client, monkeypatch):
    monkeypatch.setattr("src.graph_client.requests.request", MagicMock(return_value=MagicMock(status_code=200)))

    client._request("POST", "/search/query", json={"requests": []})

    client._get_access_token.assert_called_once()


def test_post_to_other_endpoints_still_rejected(client):
    with pytest.raises(ValueError):
        client._request("POST", "/users/someone/sendMail")

    client._get_access_token.assert_not_called()
