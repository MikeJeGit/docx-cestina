"""Testy bezpečného ukládání: přístupová práva výstupu a atomický zápis."""

from __future__ import annotations

import os
import stat

import docx
import pytest

from docx_cestina import _io, zkontroluj_dokument
from docx_cestina._io import uloz_bezpecne
from docx_cestina.cli import main

jen_posix = pytest.mark.skipif(os.name == "nt", reason="Přístupová práva POSIX se na Windows nenastavují.")


def _prava(cesta) -> int:
    return stat.S_IMODE(os.stat(cesta).st_mode)


def _umask() -> int:
    aktualni = os.umask(0)
    os.umask(aktualni)
    return aktualni


def _vytvor(cesta, prava: int | None = None):
    d = docx.Document()
    d.add_paragraph("1. První bod")
    d.add_paragraph("2. Druhý bod")
    d.save(str(cesta))
    if prava is not None:
        os.chmod(cesta, prava)
    return cesta


@jen_posix
def test_novy_vystup_ma_bezna_prava_podle_umask_a_vstupu(tmp_path):
    bezny = _vytvor(tmp_path / "bezny.docx", 0o644)
    ocekavana = 0o644 & ~_umask()

    assert main(["uprav", str(bezny)]) == 0
    assert main(["cestina", str(bezny)]) == 0
    assert main(["cislovani", str(bezny)]) == 0
    for jmeno in ("bezny-upraveno.docx", "bezny-cs.docx", "bezny-cislovano.docx"):
        assert _prava(tmp_path / jmeno) == ocekavana, jmeno

    # Důvěrný vstup (jen pro vlastníka) nedostane volnější práva ani ve výstupu
    duverny = _vytvor(tmp_path / "duverny.docx", 0o600)
    assert main(["uprav", str(duverny)]) == 0
    assert _prava(tmp_path / "duverny-upraveno.docx") == 0o600

    # Bez vzoru rozhoduje jen umask
    bez_vzoru = uloz_bezpecne(docx.Document(), tmp_path / "bez-vzoru.docx")
    assert _prava(bez_vzoru) == 0o666 & ~_umask()


@jen_posix
def test_prepsani_zachova_prava_existujiciho_souboru(tmp_path):
    na_miste = _vytvor(tmp_path / "na-miste.docx", 0o640)
    assert main(["uprav", str(na_miste), "--in-place"]) == 0
    assert _prava(na_miste) == 0o640

    vstup = _vytvor(tmp_path / "vstup.docx", 0o644)
    cil = _vytvor(tmp_path / "cil.docx", 0o660)
    assert main(["cestina", str(vstup), "-o", str(cil)]) == 0
    assert _prava(cil) == 0o660


def test_selhani_pri_ukladani_necha_cil_beze_zmeny_a_uklidi_docasny_soubor(tmp_path):
    cil = _vytvor(tmp_path / "cil.docx")
    puvodni = cil.read_bytes()

    class RozbityDokument:
        def save(self, cesta: str) -> None:
            with open(cesta, "wb") as f:
                f.write(b"napul zapsany soubor")
            raise RuntimeError("disk je plný")

    with pytest.raises(RuntimeError):
        uloz_bezpecne(RozbityDokument(), cil)

    assert cil.read_bytes() == puvodni
    assert sorted(p.name for p in tmp_path.iterdir()) == ["cil.docx"]

    # Úspěšné uložení cíl nahradí celý najednou a dočasný soubor po sobě nenechá
    uloz_bezpecne(docx.Document(), cil)
    assert cil.read_bytes() != puvodni
    assert docx.Document(str(cil)) is not None
    assert sorted(p.name for p in tmp_path.iterdir()) == ["cil.docx"]


@jen_posix
@pytest.mark.skipif(hasattr(os, "geteuid") and os.geteuid() == 0, reason="Správce smí zapisovat všude.")
def test_soubor_jen_pro_cteni_se_neprepise(tmp_path, capsys):
    zamceny = _vytvor(tmp_path / "zamceny.docx", 0o444)
    puvodni = zamceny.read_bytes()

    assert main(["uprav", str(zamceny), "--in-place"]) == 1
    chyba = capsys.readouterr().err
    assert chyba.startswith("Chyba: ") and "jen pro čtení" in chyba
    assert zamceny.read_bytes() == puvodni
    assert _prava(zamceny) == 0o444

    vstup = _vytvor(tmp_path / "vstup.docx")
    assert main(["cestina", str(vstup), "-o", str(zamceny)]) == 1
    assert "jen pro čtení" in capsys.readouterr().err
    assert zamceny.read_bytes() == puvodni

    # Ze souboru jen pro čtení jde dál číst a výstup vedle něj je zapisovatelný
    assert main(["uprav", str(zamceny)]) == 0
    assert os.access(tmp_path / "zamceny-upraveno.docx", os.W_OK)
    assert not list(tmp_path.glob(".docx-cestina-*"))


def test_vystup_do_slozky_hlasi_srozumitelnou_chybu(tmp_path, capsys):
    vstup = _vytvor(tmp_path / "vstup.docx")
    slozka = tmp_path / "slozka"
    slozka.mkdir()

    assert main(["uprav", str(vstup), "-o", str(slozka)]) == 1
    chyba = capsys.readouterr().err
    assert chyba.startswith("Chyba: ") and "je složka" in chyba
    assert slozka.is_dir() and not list(slozka.iterdir())
    assert not list(tmp_path.glob(".docx-cestina-*"))


def test_podezrele_velka_cast_xml_se_odmitne_driv_nez_se_rozbali(tmp_path, capsys, monkeypatch):
    vstup = _vytvor(tmp_path / "vstup.docx")
    assert main(["uprav", str(vstup)]) == 0
    assert all(n.kod != "soubor" for n in zkontroluj_dokument(vstup))
    capsys.readouterr()

    # Skutečný limit je 100 MB; pro test ho snížíme, aby se nemusel vyrábět obří soubor
    assert _io.MAX_BAJTU_XML == 100 * 1024 * 1024
    monkeypatch.setattr(_io, "MAX_BAJTU_XML", 1000)

    for prikaz in ("cestina", "cislovani", "uprav", "pdf"):
        vystup = tmp_path / f"bomba-{prikaz}.out"
        assert main([prikaz, str(vstup), "-o", str(vystup)]) == 1
        chyba = capsys.readouterr().err
        assert chyba.startswith("Chyba: ") and "po rozbalení" in chyba, chyba
        assert not vystup.exists()

    nalezy = zkontroluj_dokument(vstup)
    assert [n.kod for n in nalezy] == ["soubor"]
    assert "po rozbalení" in nalezy[0].zprava
