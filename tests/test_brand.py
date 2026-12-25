import re
from base64 import b64decode
from types import SimpleNamespace
from xml.etree import ElementTree

import pytest
from fastapi.testclient import TestClient

from app.web.app import create_app
from app.web.grand_routes import _grand_preview_html
from app.web.rendering import render_error
from app.web.workspace import ROLE_ADMIN, _render_jobs, _render_login, _render_setup


NAME = "\u042d\u0412-\u0440\u0438\u043a\u0430!"


def check_brand(page):
    title = re.search(r"<title>(.*?)</title>", page).group(1)
    assert title.count(NAME) == 1
    assert "Estimate AI" not in page
    assert page.count('class="evrika-mark"') == 1
    assert NAME in page.split("<body>", 1)[1]
    assert page.count('class="evrika-caption"') == 1
    assert "\u042d\u0412 \u2014 \u0440\u0430\u0441\u0446\u0435\u043d\u043a\u0438 \u0438 \u043a\u043e\u043c\u043c\u0435\u0440\u0447\u0435\u0441\u043a\u0438\u0435 \u0430\u043d\u0430\u043b\u043e\u0433\u0438" in page
    icon = re.search(r'<link rel="icon"[^>]+base64,([^"]+)"', page)
    svg = ElementTree.fromstring(b64decode(icon.group(1), validate=True))
    assert svg.tag.endswith("}svg") and svg.get("viewBox")
    assert [p.get("id") for p in svg if p.get("id")] == ["letter-e", "letter-ve"]


@pytest.mark.parametrize("route", ["/", "/admin", "/login", "/admin/tkp"])
def test_brand_routes(tmp_path, monkeypatch, route):
    monkeypatch.setenv("ESTIMATE_AI_DB_PATH", str(tmp_path / "test.db"))
    app = create_app(base_dir=tmp_path / "workspace")
    assert app.title == NAME
    with TestClient(app) as client:
        page = client.get(route)
        assert page.status_code == 200
        check_brand(page.text)


def test_secondary_screens_and_server_rendered_errors(tmp_path, monkeypatch):
    monkeypatch.setenv("ESTIMATE_AI_DB_PATH", str(tmp_path / "test.db"))
    check_brand(_render_login("/", "test"))
    check_brand(_render_setup())
    check_brand(render_error("test", "example"))
    check_brand(_grand_preview_html("test", [], "test"))


def test_workspace_brand_links_home():
    page = _render_jobs([], SimpleNamespace(role=ROLE_ADMIN, full_name="Test"))
    check_brand(page)
    assert '<a class="brand" href="/"><span class="evrika-mark">' in page
