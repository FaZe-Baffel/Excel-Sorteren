import pytest

import web_app
from web_app import app


@pytest.fixture
def client():
    app.config.update(TESTING=True)
    return app.test_client()


@pytest.fixture
def spa_dist(tmp_path, monkeypatch):
    dist = tmp_path / "static_frontend"
    (dist / "assets").mkdir(parents=True)
    (dist / "index.html").write_text("<html><body>spa-root</body></html>", encoding="utf-8")
    (dist / "assets" / "app.js").write_text("console.log('spa');", encoding="utf-8")
    (dist / "favicon.png").write_bytes(b"png-bytes")
    monkeypatch.setattr(web_app, "FRONTEND_DIST_DIR", dist)
    return dist


def test_root_serves_built_spa_index_when_dist_exists(client, spa_dist):
    response = client.get("/")

    assert response.status_code == 200
    assert b"spa-root" in response.data
    assert response.headers["Content-Type"].startswith("text/html")


def test_static_assets_are_served_from_frontend_dist(client, spa_dist):
    response = client.get("/assets/app.js")

    assert response.status_code == 200
    assert response.data == b"console.log('spa');"

    favicon = client.get("/favicon.png")
    assert favicon.status_code == 200
    assert favicon.data == b"png-bytes"


def test_catch_all_returns_spa_index_for_non_api_routes(client, spa_dist):
    response = client.get("/instellingen/pad")

    assert response.status_code == 200
    assert b"spa-root" in response.data


def test_unknown_api_paths_return_json_404_even_with_spa(client, spa_dist):
    response = client.get("/api/does-not-exist")

    assert response.status_code == 404
    assert "error" in response.get_json()


def test_fallback_page_when_dist_missing(client, tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "FRONTEND_DIST_DIR", tmp_path / "static_frontend")

    response = client.get("/")

    assert response.status_code == 200
    assert b"Frontend build ontbreekt" in response.data
    assert "frame-ancestors 'self' https://www.figma.com" in response.headers[
        "Content-Security-Policy"
    ]


def test_csp_allows_vite_bundles_inline_and_fonts(client):
    response = client.get("/")

    csp = response.headers["Content-Security-Policy"]
    assert "default-src 'self'" in csp
    assert "script-src 'self' 'unsafe-inline'" in csp
    assert "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com" in csp
    assert "font-src 'self' https://fonts.gstatic.com data:" in csp
    assert "img-src 'self' data: blob:" in csp
    assert "connect-src 'self' https://api.openai.com https://api.mistral.ai" in csp
    assert "https://*.openai.azure.com" in csp
