"""Testy volitelné kontroly nové verze pro CLI docx-cestina."""

from __future__ import annotations

import json
import os
import pathlib
import subprocess
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from unittest import mock

import docx
import pytest

from docx_cestina import cli, nastav_cestinu, verze


class _FalesnyGitHub:
    def __init__(self) -> None:
        self.pozadavky: list[dict[str, str]] = []
        self.odpoved: tuple[int, dict[str, str], bytes] = (404, {}, b'{"message":"Not Found"}')
        self.zpozdeni = 0.0
        self.etag_k_shode: str | None = None
        parent = self

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args):
                pass

            def do_GET(self):
                hlavicky = {k.lower(): v for k, v in self.headers.items()}
                parent.pozadavky.append({"path": self.path, **hlavicky})
                if parent.zpozdeni > 0:
                    time.sleep(parent.zpozdeni)
                if parent.etag_k_shode and hlavicky.get("if-none-match") == parent.etag_k_shode:
                    self.send_response(304)
                    self.send_header("ETag", parent.etag_k_shode)
                    self.end_headers()
                    return
                kod, hdr, telo = parent.odpoved
                self.send_response(kod)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(telo)))
                for k, v in hdr.items():
                    self.send_header(k, v)
                self.end_headers()
                self.wfile.write(telo)

        self.srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.srv.daemon_threads = True
        threading.Thread(target=self.srv.serve_forever, daemon=True).start()
        self.url = f"http://127.0.0.1:{self.srv.server_port}/repos/MikeJeGit/docx-cestina/releases/latest"

    def nastav_json(self, data: dict, *, kod: int = 200, etag: str | None = None, extra: dict | None = None) -> None:
        hdr = dict(extra or {})
        if etag:
            hdr["ETag"] = etag
        self.odpoved = (kod, hdr, json.dumps(data).encode("utf-8"))

    def zavri(self) -> None:
        self.srv.shutdown()
        self.srv.server_close()


@pytest.fixture()
def gh():
    server = _FalesnyGitHub()
    try:
        yield server
    finally:
        server.zavri()


def test_import_a_volani_knihovny_nikdy_nejdou_na_sit():
    koren_src = str(pathlib.Path(__file__).resolve().parent.parent / "src")
    kod = (
        "import socket, sys, docx\n"
        "def _zakaz(*a, **kw): raise AssertionError('sit zakazana')\n"
        "socket.create_connection = _zakaz\n"
        "import docx_cestina\n"
        "assert 'docx_cestina.verze' not in sys.modules\n"
        "d = docx.Document()\n"
        "d.add_paragraph('Zkouška')\n"
        "docx_cestina.nastav_cestinu(d)\n"
    )
    env = dict(os.environ, PYTHONPATH=koren_src, KONTROLA_VERZE="1")
    res = subprocess.run([sys.executable, "-c", kod], env=env, capture_output=True, text=True, check=False)
    assert res.returncode == 0, res.stdout + res.stderr

    with mock.patch("urllib.request.urlopen", side_effect=AssertionError("sit zakazana")):
        d = docx.Document()
        d.add_paragraph("Zkouška")
        nastav_cestinu(d)


def test_novejsi_verze_ciselne_porovnani_a_hlavicky(gh, tmp_path):
    cache = tmp_path / "cache.json"
    cfg = tmp_path / "config.json"
    gh.nastav_json(
        {
            "tag_name": "v0.2.0",
            "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0",
            "draft": False,
            "prerelease": False,
        },
        etag='"dc-020"',
    )
    v = verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg)
    assert v is not None
    assert "Vyšla nová verze 0.2.0 (máte 0.1.0)" in v.zprava()
    assert "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0" in v.zprava()
    assert gh.pozadavky[0]["user-agent"] == "docx-cestina/0.1.0"
    assert "authorization" not in gh.pozadavky[0]

    gh.nastav_json(
        {
            "tag_name": "v0.10.0",
            "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.10.0",
        }
    )
    v10 = verze.zkontroluj_verzi("0.9.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, vynutit=True)
    assert v10 is not None and v10.nova == "0.10.0"


def test_stejna_starsi_predbezna_404_limit_pomala_a_podvrzeny_odkaz(gh, tmp_path):
    cache = tmp_path / "cache.json"
    cfg = tmp_path / "config.json"

    gh.nastav_json(
        {
            "tag_name": "v0.1.0",
            "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.1.0",
        }
    )
    assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg) is None
    assert verze.zkontroluj_verzi("0.2.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, vynutit=True) is None

    for payload in (
        {"tag_name": "v0.2.0", "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0", "prerelease": True},
        {"tag_name": "v0.2.0", "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0", "draft": True},
        {"tag_name": "v0.2.0-rc1", "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0-rc1"},
    ):
        gh.nastav_json(payload)
        assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, vynutit=True) is None

    gh.nastav_json({"message": "Not Found"}, kod=404)
    assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, vynutit=True) is None

    gh.nastav_json({"message": "rate limit"}, kod=403, extra={"X-RateLimit-Remaining": "0"})
    assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, vynutit=True) is None

    gh.nastav_json(
        {
            "tag_name": "v0.2.0",
            "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0",
        }
    )
    gh.zpozdeni = 0.6
    t0 = time.monotonic()
    assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, timeout=0.15, cache_cesta=cache, config_cesta=cfg, vynutit=True) is None
    assert time.monotonic() - t0 < 0.5
    gh.zpozdeni = 0.0

    for spatny in (
        "https://evil.example/docx-cestina/releases/tag/v0.2.0",
        "https://github.com/cizi/docx-cestina/releases/tag/v0.2.0",
        "https://github.com/MikeJeGit/docx-cestina/releases/../../evil",
        "javascript:alert(1)",
    ):
        gh.nastav_json({"tag_name": "v0.2.0", "html_url": spatny})
        assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, vynutit=True) is None


def test_vypnuto_a_druhe_volani_do_24h_a_etag(gh, tmp_path, monkeypatch):
    cache = tmp_path / "cache.json"
    cfg = tmp_path / "config.json"
    gh.nastav_json(
        {
            "tag_name": "v0.2.0",
            "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0",
        },
        etag='"dc-1"',
    )

    monkeypatch.setenv("KONTROLA_VERZE", "0")
    assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg) is None
    assert len(gh.pozadavky) == 0

    monkeypatch.delenv("KONTROLA_VERZE", raising=False)
    cfg.write_text(json.dumps({"kontrola_verze": False}), encoding="utf-8")
    assert verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg) is None
    assert len(gh.pozadavky) == 0
    cfg.unlink()

    hodiny = [1_700_000_000.0]
    v1 = verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, casovac=lambda: hodiny[0])
    assert v1 is not None
    hodiny[0] += 3600
    v2 = verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, casovac=lambda: hodiny[0])
    assert v2 == v1
    assert len(gh.pozadavky) == 1

    hodiny[0] += 86401
    gh.etag_k_shode = '"dc-1"'
    v3 = verze.zkontroluj_verzi("0.1.0", api_url=gh.url, cache_cesta=cache, config_cesta=cfg, casovac=lambda: hodiny[0])
    assert v3 == v1
    assert len(gh.pozadavky) == 2
    assert gh.pozadavky[1].get("if-none-match") == '"dc-1"'


def test_cli_zkontroluj_verzi_a_volitelna_pripominka(gh, tmp_path, monkeypatch, capsys):
    gh.nastav_json(
        {
            "tag_name": "v0.2.0",
            "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v0.2.0",
        }
    )
    monkeypatch.setattr(verze, "API_URL", gh.url)
    monkeypatch.setenv("XDG_CACHE_HOME", str(tmp_path))
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path))
    monkeypatch.delenv("KONTROLA_VERZE", raising=False)

    vstup = tmp_path / "zkouska.docx"
    d = docx.Document()
    d.add_paragraph("Zkouška textu.")
    d.save(str(vstup))

    # Běžný CLI příkaz bez KONTROLA_VERZE=1 nejde na síť
    assert cli.main(["cestina", str(vstup), "-o", str(tmp_path / "out.docx")]) == 0
    cap = capsys.readouterr()
    assert cap.err == ""
    assert len(gh.pozadavky) == 0

    # Samostatný příkaz zkontroluj-verzi vypíše novou verzi
    assert cli.main(["zkontroluj-verzi"]) == 0
    cap = capsys.readouterr()
    assert "Vyšla nová verze 0.2.0 (máte 0.1.0)" in cap.out
    assert len(gh.pozadavky) == 1

    # Volitelná připomínka po zapnutí KONTROLA_VERZE=1 vypíše do stderr z cache
    monkeypatch.setenv("KONTROLA_VERZE", "1")
    assert cli.main(["cestina", str(vstup), "-o", str(tmp_path / "out2.docx")]) == 0
    cap = capsys.readouterr()
    assert "Vyšla nová verze 0.2.0 (máte 0.1.0)" in cap.err
    assert "Vyšla nová verze" not in cap.out
    assert len(gh.pozadavky) == 1


def test_cli_zkontroluj_verzi_neco_vypise_i_bez_novejsi_verze(gh, tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(verze, "API_URL", gh.url)
    monkeypatch.setenv("XDG_CACHE_HOME", str(tmp_path))
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path))
    monkeypatch.delenv("KONTROLA_VERZE", raising=False)

    # Žádné vydání (404) ani stejná verze nesmí skončit prázdným výstupem
    assert cli.main(["zkontroluj-verzi"]) == 0
    cap = capsys.readouterr()
    assert cap.out.strip() == "Novější verzi jsem na GitHubu nenašel, máte 0.1.0."
    assert cap.err == ""
    assert len(gh.pozadavky) == 1

    # Výstup pro stroje se nemění
    assert cli.main(["zkontroluj-verzi", "--json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data == {"aktualni": "0.1.0", "nova": None, "novejsi": False}

    # Vypnutá kontrola to řekne a na síť nejde
    monkeypatch.setenv("KONTROLA_VERZE", "0")
    assert cli.main(["zkontroluj-verzi"]) == 0
    assert "Kontrola verze je vypnutá" in capsys.readouterr().out
    assert len(gh.pozadavky) == 1
