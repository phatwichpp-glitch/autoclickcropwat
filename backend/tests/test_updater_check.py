"""
tests/test_updater_check.py
============================
v1.1.1 — ล็อกพฤติกรรมเช็คอัปเดต (ไม่ต่อเน็ตจริง: แทน urlopen ด้วยของปลอม)

อาการจริงจากผู้ใช้: บางเครื่องกดเช็คแล้วไม่ขึ้นเวอร์ชันใหม่ — GitHub API แบบไม่ล็อกอิน
จำกัด 60 ครั้ง/ชั่วโมงต่อ IP เครื่องในเน็ตเดียวกันใช้โควตาร่วมกันจนได้ 403
"""

import io
import json
import urllib.error

import updater


class _Resp(io.BytesIO):
    def __init__(self, body=b"", url=""):
        super().__init__(body)
        self._url = url

    def geturl(self):
        return self._url

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False


def _fake_urlopen(api=None, web_url=None):
    def urlopen(req, timeout=None):
        url = req.full_url
        if "api.github.com" in url:
            if isinstance(api, Exception):
                raise api
            return _Resp(json.dumps(api).encode())
        if url.endswith("/releases/latest"):
            assert req.get_method() == "HEAD"
            if isinstance(web_url, Exception):
                raise web_url
            return _Resp(url=web_url)
        raise AssertionError(f"unexpected url {url}")
    return urlopen


def _rate_limited():
    return urllib.error.HTTPError(updater.API_LATEST, 403, "rate limit exceeded", {}, None)


def test_api_ok(monkeypatch):
    monkeypatch.setattr(updater, "APP_VERSION", "1.0.0")
    api = {"tag_name": "v1.1.0", "body": "notes",
           "assets": [{"name": updater.ASSET_NAME, "browser_download_url": "https://x/CropWatAutoRunner.exe"}]}
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(api=api))
    r = updater.check_for_update()
    assert r["update_available"] and r["latest"] == "1.1.0" and r["notes"] == "notes" and r["error"] is None


def test_rate_limited_api_falls_back_to_releases_page(monkeypatch):
    monkeypatch.setattr(updater, "APP_VERSION", "1.0.0")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_rate_limited(),
        web_url="https://github.com/phatwichpp-glitch/autoclickcropwat/releases/tag/v1.1.0",
    ))
    r = updater.check_for_update()
    assert r["error"] is None
    assert r["update_available"] and r["latest"] == "1.1.0"
    assert r["asset_url"] == (
        "https://github.com/phatwichpp-glitch/autoclickcropwat/releases/download/v1.1.0/CropWatAutoRunner.exe"
    )


def test_fallback_same_version_is_not_update(monkeypatch):
    monkeypatch.setattr(updater, "APP_VERSION", "1.1.0")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_rate_limited(),
        web_url="https://github.com/phatwichpp-glitch/autoclickcropwat/releases/tag/v1.1.0",
    ))
    r = updater.check_for_update()
    assert r["error"] is None and not r["update_available"]


def test_both_fail_reports_error_not_latest(monkeypatch):
    monkeypatch.setattr(updater, "APP_VERSION", "1.0.0")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_rate_limited(), web_url=urllib.error.URLError("offline"),
    ))
    r = updater.check_for_update()
    assert r["error"] and not r["update_available"]


def test_releases_page_without_tag_is_error(monkeypatch):
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_rate_limited(), web_url="https://github.com/phatwichpp-glitch/autoclickcropwat/releases",
    ))
    r = updater.check_for_update()
    assert r["error"] and not r["update_available"]


# ---- v1.5.0 แบบติดตั้ง ----------------------------------------------------------
import app_paths  # noqa: E402


def _api_with(tag, *names):
    return {"tag_name": tag, "body": "", "assets": [
        {"name": n, "browser_download_url": f"https://x/{tag}/{n}"} for n in names]}


def _mode(monkeypatch, *, frozen, installed):
    monkeypatch.setattr(app_paths, "is_frozen", lambda: frozen)
    monkeypatch.setattr(app_paths, "is_installed", lambda: installed)


def test_installed_updates_through_setup(monkeypatch):
    _mode(monkeypatch, frozen=True, installed=True)
    monkeypatch.setattr(updater, "APP_VERSION", "1.5.0")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_api_with("v1.5.1", updater.ASSET_NAME, updater.SETUP_ASSET_NAME)))
    r = updater.check_for_update()
    assert r["update_available"] and not r["migrate"]
    assert r["asset_url"].endswith("/" + updater.SETUP_ASSET_NAME)


def test_installed_same_version_no_update(monkeypatch):
    _mode(monkeypatch, frozen=True, installed=True)
    monkeypatch.setattr(updater, "APP_VERSION", "1.5.0")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_api_with("v1.5.0", updater.ASSET_NAME, updater.SETUP_ASSET_NAME)))
    assert not updater.check_for_update()["update_available"]


def test_portable_same_version_offers_switch_to_installer(monkeypatch):
    _mode(monkeypatch, frozen=True, installed=False)
    monkeypatch.setattr(updater, "APP_VERSION", "1.5.0")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_api_with("v1.5.0", updater.ASSET_NAME, updater.SETUP_ASSET_NAME)))
    r = updater.check_for_update()
    assert r["update_available"] and r["migrate"]
    assert r["asset_url"].endswith("/" + updater.SETUP_ASSET_NAME)


def test_portable_without_setup_asset_keeps_exe_swap(monkeypatch):
    _mode(monkeypatch, frozen=True, installed=False)
    monkeypatch.setattr(updater, "APP_VERSION", "1.4.1")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_api_with("v1.4.2", updater.ASSET_NAME)))
    r = updater.check_for_update()
    assert r["update_available"] and not r["migrate"]
    assert r["asset_url"].endswith("/" + updater.ASSET_NAME)


def test_installed_fallback_builds_setup_url(monkeypatch):
    _mode(monkeypatch, frozen=True, installed=True)
    monkeypatch.setattr(updater, "APP_VERSION", "1.5.0")
    monkeypatch.setattr(updater.urllib.request, "urlopen", _fake_urlopen(
        api=_rate_limited(),
        web_url="https://github.com/phatwichpp-glitch/autoclickcropwat/releases/tag/v1.5.2",
    ))
    r = updater.check_for_update()
    assert r["update_available"]
    assert r["asset_url"] == (
        "https://github.com/phatwichpp-glitch/autoclickcropwat/releases/download/v1.5.2/CropWatAutoRunner-Setup.exe"
    )


def test_copy_settings_never_overwrites(tmp_path, monkeypatch):
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    src = tmp_path / "portable" / "data"
    src.mkdir(parents=True)
    (src / "config.json").write_text('{"a": 1}', encoding="utf-8")
    assert app_paths.copy_settings_to_installed(src)
    target = tmp_path / "local" / "CropWatAutoRunner" / "data" / "config.json"
    assert target.read_text(encoding="utf-8") == '{"a": 1}'
    (src / "config.json").write_text('{"a": 2}', encoding="utf-8")
    assert not app_paths.copy_settings_to_installed(src)
    assert target.read_text(encoding="utf-8") == '{"a": 1}'
