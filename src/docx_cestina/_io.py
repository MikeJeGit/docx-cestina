"""Bezpečná práce se soubory: nikdy nepřepíše vstupní soubor bez výslovné volby."""

from __future__ import annotations

import copy
import os
import secrets
import stat
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

import docx
from docx.document import Document as DocumentType

# Word sám nepojme víc než 32 MB textu, takže část XML přes 100 MB není dokument, ale past.
MAX_BAJTU_XML = 100 * 1024 * 1024
# Stropy pro celý archiv: součet částí XML, součet všeho včetně obrázků a počet částí. XML zabere
# v paměti skoro padesátkrát víc než v souboru, proto je jeho součet přísnější.
MAX_BAJTU_XML_CELKEM = 50 * 1024 * 1024
MAX_BAJTU_CELKEM = 500 * 1024 * 1024
MAX_CASTI = 20_000
_BLOK = 64 * 1024


class Upozorneni(UserWarning):
    """Povedlo se to, ale výsledek je potřeba zkontrolovat."""


def _je_xml(jmeno: str) -> bool:
    return jmeno.lower().endswith((".xml", ".rels"))


def _over_strop(popis: str, bajtu: int, strop: int) -> None:
    if bajtu > strop:
        raise ValueError(
            f"{popis} má po rozbalení přes {strop // (1024 * 1024)} MB, takový dokument nezpracuji."
        )


def over_velikost_casti(zf: zipfile.ZipFile) -> None:
    """Odmítne archiv, který je po rozbalení podezřele velký (takzvaná zip bomba).

    Nejdřív sečte velikosti z hlavičky, potom archiv po malých kusech opravdu rozbalí, protože
    hlavička může lhát. Nic přitom nedrží v paměti.
    """
    casti = zf.infolist()
    if len(casti) > MAX_CASTI:
        raise ValueError(f"Dokument má přes {MAX_CASTI} částí, takový nezpracuji.")
    xml_celkem = celkem = 0
    for info in casti:
        if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            raise ValueError(f"Část {info.filename} je zabalená způsobem, který DOCX nepoužívá.")
        celkem += info.file_size
        if _je_xml(info.filename):
            _over_strop(f"Část {info.filename}", info.file_size, MAX_BAJTU_XML)
            xml_celkem += info.file_size
    _over_strop("Text dokumentu", xml_celkem, MAX_BAJTU_XML_CELKEM)
    _over_strop("Dokument", celkem, MAX_BAJTU_CELKEM)

    for info in casti:
        kopie = copy.copy(info)
        kopie.file_size = info.file_size + 1  # o bajt víc, ať se pozná, že data pokračují
        precteno = 0
        try:
            with zf.open(kopie) as cast:
                while blok := cast.read(_BLOK):
                    precteno += len(blok)
        except zipfile.BadZipFile:
            precteno = -1
        if precteno != info.file_size:
            raise ValueError(
                f"Část {info.filename} je poškozená nebo má jinou velikost, než uvádí, takový dokument nezpracuji."
            )


def otevri_docx(cesta: str | Path) -> DocumentType:
    """Otevře DOCX, ale až po kontrole velikosti. Čte stejný otevřený soubor, který zkontrolovala."""
    with open(cesta, "rb") as soubor:
        if not zipfile.is_zipfile(soubor):
            raise ValueError(f"Soubor není dokument DOCX: {cesta}")
        with zipfile.ZipFile(soubor) as zf:
            over_velikost_casti(zf)
        soubor.seek(0)
        return docx.Document(soubor)


def je_stejny_soubor(a: Path, b: Path) -> bool:
    """Pozná týž soubor i přes odkaz nebo jinou velikost písmen v názvu (macOS, Windows)."""
    try:
        return os.path.samefile(a, b)
    except OSError:
        return a.resolve() == b.resolve()


def volna_cesta(cesta: Path) -> Path:
    """Když už soubor existuje, vrátí cestu s číslem (`-2`, `-3`), aby se nic nepřepsalo."""
    kandidat, n = cesta, 2
    while os.path.lexists(kandidat):
        kandidat = cesta.with_name(f"{cesta.stem}-{n}{cesta.suffix}")
        n += 1
    return kandidat


def vyres_vystupni_cestu(
    vstup: str | Path,
    vystup: str | Path | None = None,
    *,
    prepsat: bool = False,
    pripona: str = "-upraveno",
) -> Path:
    """Určí cílovou cestu a zabrání nechtěnému přepsání vstupního souboru."""
    src = Path(vstup)
    if prepsat:
        if vystup is not None and not je_stejny_soubor(Path(vystup), src):
            raise ValueError("Nelze kombinovat výstupní cestu (-o) s volbou --in-place (prepsat=True).")
        return src

    if vystup is None:
        return volna_cesta(src.with_name(f"{src.stem}{pripona}{src.suffix}"))
    dst = Path(vystup)
    if je_stejny_soubor(dst, src):
        raise ValueError(
            "Výstupní soubor je shodný se vstupním. "
            "Pro přepsání původního souboru použijte volbu --in-place (prepsat=True)."
        )
    return dst


def _vytvor_docasny_soubor(slozka: Path, prava: int, pripona: str) -> tuple[Path, int]:
    """Založí ve složce nový prázdný dočasný soubor, který do dokončení přečte jen vlastník.

    Vrátí i práva, která má dostat hotový soubor (`prava` omezená nastavením umask).
    """
    for _ in range(100):
        cesta = slozka / f".docx-cestina-{secrets.token_hex(8)}{pripona}"
        try:
            fd = os.open(cesta, os.O_CREAT | os.O_EXCL | os.O_WRONLY, prava)
        except FileExistsError:
            continue
        try:
            vysledna = stat.S_IMODE(os.fstat(fd).st_mode)
        finally:
            os.close(fd)
        os.chmod(cesta, 0o600)
        return cesta, vysledna
    raise FileExistsError(f"Ve složce {slozka} se nepodařilo založit dočasný soubor.")


def zapis_bezpecne(
    zapis: Callable[[str], Any], cil: str | Path, *, prava_podle: str | Path | None = None
) -> Path:
    """Zavolá `zapis(cesta)` na dočasný soubor ve stejné složce a hotový ho atomicky přesune na cíl.

    Do poslední chvíle zůstává na cíli původní soubor. Existující cíl si nechá svoje přístupová
    práva. Nový soubor je dostane podle souboru `prava_podle` (obvykle vstupní dokument), jinak
    výchozí, vždy omezená nastavením umask a nikdy spustitelná. Když je cíl symbolický odkaz,
    zapíše se soubor, na který ukazuje, a odkaz zůstane.
    """
    dst = Path(cil)
    skutecny = Path(os.path.realpath(dst))
    if skutecny.is_dir():
        raise IsADirectoryError(f"Výstupní cesta je složka, ne soubor: {dst}")
    if skutecny.exists() and not os.access(skutecny, os.W_OK):
        raise PermissionError(f"Cílový soubor je jen pro čtení, nepřepisuji ho: {dst}")
    skutecny.parent.mkdir(parents=True, exist_ok=True)
    prava = 0o666
    if prava_podle is not None:
        try:
            prava = stat.S_IMODE(os.stat(prava_podle).st_mode) & 0o666
        except OSError:
            pass
    tmp_path, vysledna = _vytvor_docasny_soubor(skutecny.parent, prava | 0o600, dst.suffix or ".docx")
    try:
        zapis(str(tmp_path))
        with open(tmp_path, "r+b") as f:
            os.fsync(f.fileno())  # data musí být na disku dřív, než nahradí původní soubor
        try:
            vysledna = stat.S_IMODE(os.stat(skutecny).st_mode) & 0o777
        except FileNotFoundError:
            pass
        os.chmod(tmp_path, vysledna)
        os.replace(tmp_path, skutecny)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise
    return dst


def uloz_bezpecne(doc: Any, cil: str | Path, *, prava_podle: str | Path | None = None) -> Path:
    """Uloží DOCX přes dočasný soubor a atomicky ho přesune na cíl (viz `zapis_bezpecne`)."""
    return zapis_bezpecne(doc.save, cil, prava_podle=prava_podle)
