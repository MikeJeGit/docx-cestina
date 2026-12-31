"""Volitelná kontrola nové verze na veřejném GitHub API pro CLI (nikdy při importu)."""

from __future__ import annotations

import json
import os
import re
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, TextIO

REPO = "docx-cestina"
API_URL = f"https://api.github.com/repos/MikeJeGit/{REPO}/releases/latest"
ENV_NAZEV = "KONTROLA_VERZE"
INTERVAL_SEKUND = 86400
TIMEOUT_SEKUND = 3.0
MAX_BAJTU = 65536
AKTUALIZACE = f"pip install --upgrade git+https://github.com/MikeJeGit/{REPO}.git"

_MISTNI = ("127.0.0.1", "localhost", "::1")
_VERZE_RE = re.compile(r"^v?(\d{1,5})\.(\d{1,5})\.(\d{1,5})$")
_ODKAZ_RE = re.compile(r"^https://github\.com/MikeJeGit/" + re.escape(REPO) + r"/releases/[A-Za-z0-9._~/%+-]+$")


@dataclass(frozen=True)
class NovaVerze:
    aktualni: str
    nova: str
    odkaz: str
    aktualizace: str = AKTUALIZACE

    def zprava(self) -> str:
        return (
            f"Vyšla nová verze {self.nova} (máte {self.aktualni})\n"
            f"Vydání: {self.odkaz}\n"
            f"Jak aktualizovat: {self.aktualizace}"
        )


def rozparsuj_verzi(text: object) -> tuple[int, int, int] | None:
    if not isinstance(text, str):
        return None
    m = _VERZE_RE.fullmatch(text.strip())
    if not m:
        return None
    return (int(m.group(1)), int(m.group(2)), int(m.group(3)))


def formatuj_verzi(verze: tuple[int, int, int]) -> str:
    return f"{verze[0]}.{verze[1]}.{verze[2]}"


def je_novejsi(kandidat: str, aktualni: str) -> bool:
    k = rozparsuj_verzi(kandidat)
    a = rozparsuj_verzi(aktualni)
    if k is None or a is None:
        return False
    return k > a


def over_odkaz(url: object) -> str | None:
    if not isinstance(url, str):
        return None
    cisty = url.strip()
    if not _ODKAZ_RE.fullmatch(cisty):
        return None
    parsed = urllib.parse.urlsplit(cisty)
    if parsed.scheme != "https" or parsed.netloc != "github.com":
        return None
    if parsed.username is not None or parsed.password is not None:
        return None
    if not parsed.path.startswith(f"/MikeJeGit/{REPO}/releases/"):
        return None
    if ".." in parsed.path.split("/"):
        return None
    return cisty


def vychozi_cache_cesta() -> Path:
    baze = os.environ.get("XDG_CACHE_HOME", "").strip()
    koren = Path(baze) if baze else (Path.home() / ".cache")
    return koren / REPO / "kontrola_verze.json"


def vychozi_config_cesta() -> Path:
    baze = os.environ.get("XDG_CONFIG_HOME", "").strip()
    koren = Path(baze) if baze else (Path.home() / ".config")
    return koren / REPO / "config.json"


def _nacti_config_priznak(config_cesta: Path | None = None) -> bool | None:
    cesta = config_cesta or vychozi_config_cesta()
    try:
        data = json.loads(cesta.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("kontrola_verze"), bool):
            return data["kontrola_verze"]
    except (OSError, json.JSONDecodeError, ValueError):
        pass
    return None


def _parsuj_env_bool(env: dict[str, str] | None = None) -> bool | None:
    zdroj = os.environ if env is None else env
    raw = zdroj.get(ENV_NAZEV)
    if raw is None or raw.strip() == "":
        return None
    hodnota = raw.strip().lower()
    if hodnota in ("0", "false", "ne", "off", "no"):
        return False
    if hodnota in ("1", "true", "ano", "on", "yes"):
        return True
    return None


def je_povolena(
    *,
    vychozi: bool,
    povoleno: bool | None = None,
    config_cesta: Path | None = None,
    env: dict[str, str] | None = None,
) -> bool:
    env_val = _parsuj_env_bool(env)
    if env_val is not None:
        return env_val
    if povoleno is not None:
        return bool(povoleno)
    cfg_val = _nacti_config_priznak(config_cesta)
    if cfg_val is not None:
        return cfg_val
    return vychozi


def _bezpecny_etag(raw: object) -> str | None:
    if not isinstance(raw, str):
        return None
    cisty = raw.strip()
    if not cisty or len(cisty) > 200 or "\r" in cisty or "\n" in cisty:
        return None
    return cisty


class _BezPresmerovani(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def _opener_pro(url: str) -> urllib.request.OpenerDirector:
    casti = urllib.parse.urlsplit(url)
    host = (casti.hostname or "").lower()
    if casti.scheme != "https" and not (casti.scheme == "http" and host in _MISTNI):
        raise ValueError("Adresa pro kontrolu verze musí začínat https://")
    handlers: list[urllib.request.BaseHandler] = [_BezPresmerovani()]
    if host in _MISTNI:
        handlers.append(urllib.request.ProxyHandler({}))
    return urllib.request.build_opener(*handlers)


def _zpracuj_vydani(data: object) -> tuple[str, str] | None:
    if not isinstance(data, dict):
        return None
    if data.get("draft") or data.get("prerelease"):
        return None
    verze_tuple = rozparsuj_verzi(data.get("tag_name"))
    if verze_tuple is None:
        return None
    odkaz = over_odkaz(data.get("html_url"))
    if odkaz is None:
        return None
    return (formatuj_verzi(verze_tuple), odkaz)


def _nacti_cache(cesta: Path | None) -> dict[str, object]:
    if cesta is None:
        return {}
    try:
        data = json.loads(cesta.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return data
    except (OSError, json.JSONDecodeError, ValueError):
        pass
    return {}


def _uloz_cache(cesta: Path | None, stav: dict[str, object]) -> None:
    if cesta is None:
        return
    try:
        cesta.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(dir=cesta.parent, prefix=f".{cesta.name}.")
    except OSError:
        return
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(stav, f, ensure_ascii=False)
        os.replace(tmp, cesta)
    except OSError:
        Path(tmp).unlink(missing_ok=True)


def zkontroluj_verzi(
    aktualni: str,
    *,
    api_url: str | None = None,
    timeout: float = TIMEOUT_SEKUND,
    interval: float = INTERVAL_SEKUND,
    povoleno: bool | None = None,
    vychozi_povoleno: bool = True,
    cache_cesta: Path | None = None,
    config_cesta: Path | None = None,
    casovac: Callable[[], float] | None = None,
    vynutit: bool = False,
    pri_vypadku: Callable[[], None] | None = None,
) -> NovaVerze | None:
    if not je_povolena(vychozi=vychozi_povoleno, povoleno=povoleno, config_cesta=config_cesta):
        return None
    cil_url = api_url or API_URL

    cesta = cache_cesta if cache_cesta is not None else vychozi_cache_cesta()
    ted = (casovac or time.time)()
    stav = _nacti_cache(cesta)
    posledni_cas = stav.get("checked_at")
    if (
        not vynutit
        and isinstance(posledni_cas, (int, float))
        and 0 <= ted - float(posledni_cas) < interval
    ):
        nova = stav.get("latest_version")
        odkaz = over_odkaz(stav.get("url"))
        if isinstance(nova, str) and odkaz and je_novejsi(nova, aktualni):
            return NovaVerze(aktualni=aktualni, nova=nova, odkaz=odkaz)
        return None

    etag = _bezpecny_etag(stav.get("etag"))
    hlavicky = {
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": f"{REPO}/{aktualni}",
    }
    if etag:
        hlavicky["If-None-Match"] = etag

    # Při 304 i při výpadku sítě platí, co se zjistilo minule. Přepíše to jen skutečná odpověď.
    novy_stav = {k: stav[k] for k in ("etag", "latest_version", "url") if k in stav}
    novy_stav["checked_at"] = ted
    vypadek = False

    opener = _opener_pro(cil_url)
    req = urllib.request.Request(cil_url, headers=hlavicky, method="GET")
    try:
        with opener.open(req, timeout=timeout) as resp:
            novy_etag = _bezpecny_etag(resp.headers.get("ETag"))
            telo = resp.read(MAX_BAJTU + 1)
            if len(telo) <= MAX_BAJTU:
                vydani = _zpracuj_vydani(json.loads(telo.decode("utf-8")))
                novy_stav = {"checked_at": ted}
                if novy_etag:
                    novy_stav["etag"] = novy_etag
                if vydani is not None:
                    novy_stav["latest_version"], novy_stav["url"] = vydani
    except urllib.error.HTTPError as e:
        try:
            if e.code == 404:  # žádné vydání není, ani to dřívější
                novy_stav = {"checked_at": ted}
            vypadek = e.code not in (304, 404)
        finally:
            e.close()
    except Exception:
        vypadek = True

    if vypadek and vychozi_povoleno:
        # Ruční dotaz se po výpadku smí hned zopakovat, připomínka na pozadí až za den
        novy_stav["checked_at"] = posledni_cas
    _uloz_cache(cesta, novy_stav)
    if vypadek and pri_vypadku is not None:
        pri_vypadku()
    nova = novy_stav.get("latest_version")
    odkaz = over_odkaz(novy_stav.get("url"))
    if isinstance(nova, str) and odkaz and je_novejsi(nova, aktualni):
        return NovaVerze(aktualni=aktualni, nova=nova, odkaz=odkaz)
    return None


def spust_pripominku_na_pozadi(
    aktualni: str,
    *,
    vystup: TextIO | None = None,
    api_url: str | None = None,
    timeout: float = TIMEOUT_SEKUND,
    cache_cesta: Path | None = None,
    config_cesta: Path | None = None,
) -> threading.Thread | None:
    """Volitelná připomínka v CLI. Ve výchozím stavu vypnutá; nikdy neběží při importu."""
    if not je_povolena(vychozi=False, config_cesta=config_cesta):
        return None
    cil = vystup or sys.stderr

    def _prace() -> None:
        vysledek = zkontroluj_verzi(
            aktualni,
            api_url=api_url,
            timeout=timeout,
            vychozi_povoleno=False,
            cache_cesta=cache_cesta,
            config_cesta=config_cesta,
        )
        if vysledek is not None:
            print(vysledek.zprava(), file=cil)

    vlakno = threading.Thread(target=_prace, name=f"{REPO}-kontrola-verze", daemon=True)
    vlakno.start()
    return vlakno
