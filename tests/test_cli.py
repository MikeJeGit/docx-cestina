"""Testy příkazové řádky docx-cestina."""

from __future__ import annotations

import json
import zipfile

import docx

from docx_cestina.cli import main


def test_cli_uprav_neprepise_puvodni_soubor(tmp_path, capsys):
    vstup = tmp_path / "smlouva.docx"
    d = docx.Document()
    d.add_paragraph("1. První bod")
    d.add_paragraph("2. Druhý bod")
    d.save(str(vstup))
    puvodni = vstup.read_bytes()

    rc = main(["uprav", str(vstup)])
    assert rc == 0
    vystup = tmp_path / "smlouva-upraveno.docx"
    assert vystup.is_file()
    assert vstup.read_bytes() == puvodni

    # Pokus přepsat vstup přes -o bez --in-place musí selhat
    rc_err = main(["uprav", str(vstup), "-o", str(vstup)])
    assert rc_err == 1
    assert vstup.read_bytes() == puvodni

    # S --in-place se přepíše cíleně
    rc_ip = main(["uprav", str(vstup), "--in-place"])
    assert rc_ip == 0
    with zipfile.ZipFile(vstup) as zf:
        assert 'w:val="cs-CZ"' in zf.read("word/styles.xml").decode("utf-8")


def test_cli_lint_exit_kody_a_json(tmp_path, capsys):
    spatny = tmp_path / "spatny.docx"
    d = docx.Document()
    d.add_paragraph("1. Jednání v 15:00 \u2013 bez češtiny.")
    d.save(str(spatny))

    rc = main(["lint", str(spatny), "--json"])
    assert rc == 1
    out = capsys.readouterr().out
    data = json.loads(out)
    kody = {item["kod"] for item in data[str(spatny)]}
    assert {"jazyk", "cislovani", "pomlcky", "cas_bez_hod"} <= kody

    # Opravíme jazyk i číslování -> zbydou jen POZOR (pomlcky, cas_bez_hod)
    opraveny = tmp_path / "opraveny.docx"
    assert main(["uprav", str(spatny), "-o", str(opraveny)]) == 0
    capsys.readouterr()

    assert main(["lint", str(opraveny)]) == 0
    assert main(["lint", str(opraveny), "--strict"]) == 1
    assert main(["lint", str(opraveny), "--strict", "--bez", "pomlcky", "--bez", "cas_bez_hod"]) == 0


def test_cli_cestina_cislovani_pdf(tmp_path):
    vstup = tmp_path / "dokument.docx"
    d = docx.Document()
    d.add_paragraph("1. Zkušební odstavec s češtinou.")
    d.save(str(vstup))

    cs = tmp_path / "cs.docx"
    cis = tmp_path / "cis.docx"
    pdf = tmp_path / "cis.pdf"

    assert main(["cestina", str(vstup), "-o", str(cs)]) == 0
    assert main(["cislovani", str(cs), "-o", str(cis)]) == 0
    assert main(["lint", str(cis)]) == 0
    assert main(["pdf", str(cis), "-o", str(pdf)]) == 0
    assert pdf.is_file() and pdf.read_bytes().startswith(b"%PDF-")


def test_cli_neexistujici_a_neplatny_soubor_hlasi_chybu_bez_vypisu_pythonu(tmp_path, capsys):
    neni = tmp_path / "preklep-v-nazvu.docx"
    text = tmp_path / "poznamky.docx"
    text.write_text("Tohle není dokument Wordu.", encoding="utf-8")
    slozka = tmp_path / "slozka.docx"
    slozka.mkdir()
    jiny_zip = tmp_path / "archiv.docx"
    with zipfile.ZipFile(jiny_zip, "w") as zf:
        zf.writestr("ahoj.txt", "ahoj")

    dobry = tmp_path / "dobry.docx"
    d = docx.Document()
    d.add_paragraph("1. První bod")
    d.save(str(dobry))
    rozbity = tmp_path / "rozbity.docx"
    with zipfile.ZipFile(dobry) as zi, zipfile.ZipFile(rozbity, "w") as zo:
        for polozka in zi.infolist():
            data = b"<w:document><neuzavreno" if polozka.filename == "word/document.xml" else zi.read(polozka)
            zo.writestr(polozka.filename, data)

    ocekavane = {
        neni: "Soubor neexistuje",
        text: "není dokument DOCX",
        slozka: "Není to soubor",
        jiny_zip: "není platný dokument DOCX",
        rozbity: "není platný dokument DOCX",
    }
    for prikaz in ("cestina", "cislovani", "uprav", "pdf"):
        for vstup, hlaska in ocekavane.items():
            vystup = tmp_path / f"vystup-{prikaz}{'.pdf' if prikaz == 'pdf' else '.docx'}"
            rc = main([prikaz, str(vstup), "-o", str(vystup)])
            zachyceno = capsys.readouterr()
            assert rc == 1, (prikaz, vstup.name)
            assert zachyceno.err.startswith("Chyba: "), (prikaz, vstup.name, zachyceno.err)
            assert hlaska in zachyceno.err, (prikaz, vstup.name, zachyceno.err)
            assert "Traceback" not in zachyceno.err
            assert zachyceno.out == ""
            assert not vystup.exists()

    # Po neúspěchu nezůstane ve složce žádný dočasný soubor
    assert not list(tmp_path.glob(".docx-cestina-*"))
