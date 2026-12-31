"""Testy pro automatické číslování odstavců v DOCX."""

from __future__ import annotations

import io
import re
import struct
import zipfile
import zlib

import docx
import pytest
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_cestina import (
    novy_seznam,
    ocisluj,
    preved_cislovani_souboru,
    preved_natvrdo,
)


def _docx_bez_numbering_part() -> io.BytesIO:
    """Vytvoří validní DOCX v paměti bez word/numbering.xml (jako některé exporty z Wordu/Docs)."""
    d = docx.Document()
    d.add_paragraph("1. První bod")
    d.add_paragraph("2. Druhý bod")
    buf = io.BytesIO()
    d.save(buf)

    bez = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(buf.getvalue()), "r") as zin, zipfile.ZipFile(bez, "w") as zout:
        for item in zin.infolist():
            if item.filename == "word/numbering.xml":
                continue
            data = zin.read(item.filename)
            if item.filename == "word/_rels/document.xml.rels":
                data = re.sub(rb"<Relationship[^>]*numbering\.xml[^>]*/>", b"", data)
            if item.filename == "[Content_Types].xml":
                data = re.sub(rb"<Override[^>]*numbering\.xml[^>]*/>", b"", data)
            zout.writestr(item, data)
    bez.seek(0)
    return bez


def test_preved_natvrdo_zakladni_a_vice_runu():
    doc = docx.Document()
    doc.add_paragraph("1. První bod")
    doc.add_paragraph("Běžný odstavec bez čísla")

    # Číslo rozdělené přes více runů se zachováním tučného stylu
    p_split = doc.add_paragraph()
    p_split.add_run("2")
    p_split.add_run(". ")
    r_bold = p_split.add_run("Druhý bod tučně")
    r_bold.bold = True

    # České datum na začátku odstavce se nesmí převést na seznam
    doc.add_paragraph("1. ledna 2026 vstoupil v platnost nový řád.")
    doc.add_paragraph("15. 3. 2026 proběhlo jednání.")

    pocet = preved_natvrdo(doc)
    assert pocet == 2
    assert doc.paragraphs[0].text == "První bod"
    assert doc.paragraphs[1].text == "Běžný odstavec bez čísla"
    assert doc.paragraphs[2].text == "Druhý bod tučně"
    assert doc.paragraphs[2].runs[-1].bold is True
    assert doc.paragraphs[3].text == "1. ledna 2026 vstoupil v platnost nový řád."
    assert doc.paragraphs[4].text == "15. 3. 2026 proběhlo jednání."

    # Oba převedené odstavce sdílejí stejné numId (souvislé číslování)
    nid0 = doc.paragraphs[0]._p.pPr.find(qn("w:numPr")).find(qn("w:numId")).get(qn("w:val"))
    nid2 = doc.paragraphs[2]._p.pPr.find(qn("w:numPr")).find(qn("w:numId")).get(qn("w:val"))
    assert nid0 == nid2
    assert doc.paragraphs[3]._p.find(qn("w:pPr")) is None or doc.paragraphs[3]._p.pPr.find(qn("w:numPr")) is None


def test_preved_natvrdo_vytvori_chybejici_numbering_part(tmp_path):
    doc = docx.Document(_docx_bez_numbering_part())
    with pytest.raises(NotImplementedError):
        _ = doc.part.numbering_part

    pocet = preved_natvrdo(doc)
    assert pocet == 2
    assert doc.paragraphs[0].text == "První bod"
    assert doc.paragraphs[1].text == "Druhý bod"

    cil = tmp_path / "znovu.docx"
    doc.save(str(cil))
    znovu = docx.Document(str(cil))
    assert znovu.part.numbering_part is not None
    assert znovu.paragraphs[0]._p.pPr.find(qn("w:numPr")) is not None


def test_preved_natvrdo_rimske_a_pismena():
    doc = docx.Document()
    doc.add_paragraph("I. Úvodní část")
    doc.add_paragraph("II. Hlavní část")
    doc.add_paragraph("a) První varianta")
    doc.add_paragraph("b) Druhá varianta")

    assert preved_natvrdo(doc, fmt="upperRoman") == 2
    assert preved_natvrdo(doc, fmt="lowerLetter") == 2
    assert [p.text for p in doc.paragraphs] == [
        "Úvodní část",
        "Hlavní část",
        "První varianta",
        "Druhá varianta",
    ]


def test_novy_seznam_a_ocisluj():
    doc = docx.Document()
    nid = novy_seznam(doc, fmt="decimal", text="%1.", start=5)
    p = doc.add_paragraph("Pátý bod")
    ocisluj(p, nid)
    numpr = p._p.pPr.find(qn("w:numPr"))
    assert numpr is not None
    assert numpr.find(qn("w:numId")).get(qn("w:val")) == str(nid)

    # Opakovaný běh preved_natvrdo už označený odstavec nezmění
    assert preved_natvrdo(doc) == 0


def test_preved_cislovani_souboru_bezpecne(tmp_path):
    vstup = tmp_path / "seznam.docx"
    d = docx.Document()
    d.add_paragraph("1. Položka jedna")
    d.add_paragraph("2. Položka dvě")
    d.save(str(vstup))
    puvodni = vstup.read_bytes()

    vystup, pocet = preved_cislovani_souboru(vstup)
    assert pocet == 2
    assert vystup == tmp_path / "seznam-cislovano.docx"
    assert vstup.read_bytes() == puvodni


def _png_1x1() -> io.BytesIO:
    """Nejmenší platný obrázek PNG (jeden bílý bod) vyrobený v paměti."""

    def blok(typ: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + typ + data + struct.pack(">I", zlib.crc32(typ + data))

    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    idat = zlib.compress(b"\x00\xff\xff\xff")
    return io.BytesIO(b"\x89PNG\r\n\x1a\n" + blok(b"IHDR", ihdr) + blok(b"IDAT", idat) + blok(b"IEND", b""))


def test_preved_natvrdo_nesmaze_obrazek_ani_zalomeni_stranky_v_behu_s_cislem():
    doc = docx.Document()

    p_obr = doc.add_paragraph()
    r_obr = p_obr.add_run("1. Bod s obrázkem v témže běhu ")
    r_obr.add_picture(_png_1x1())
    r_obr.add_text(" a textem za obrázkem.")

    p_zal = doc.add_paragraph()
    r_zal = p_zal.add_run()
    r_zal.add_break(WD_BREAK.PAGE)
    r_zal.add_text("2. Bod hned za zalomením stránky.")

    p_tab = doc.add_paragraph("3.\tBod s tabulátorem za číslem.")

    p_mez = doc.add_paragraph()
    p_mez.add_run("4.")
    p_mez.add_run("  ")
    r_tucne = p_mez.add_run("Bod se dvěma mezerami v samostatném běhu.")
    r_tucne.bold = True

    assert preved_natvrdo(doc) == 4

    assert len(p_obr._p.xpath(".//w:drawing")) == 1
    assert p_obr.text == "Bod s obrázkem v témže běhu  a textem za obrázkem."
    assert len(p_zal._p.xpath('.//w:br[@w:type="page"]')) == 1
    assert p_zal.text == "Bod hned za zalomením stránky."
    assert p_tab.text == "Bod s tabulátorem za číslem."
    assert not p_tab._p.xpath(".//w:tab")
    assert p_mez.text == "Bod se dvěma mezerami v samostatném běhu."
    assert r_tucne.bold is True
    for p in (p_obr, p_zal, p_tab, p_mez):
        assert p._p.pPr.numPr is not None

    # Dokument po úpravě jde uložit a znovu otevřít a obrázek v něm zůstal
    buf = io.BytesIO()
    doc.save(buf)
    znovu = docx.Document(io.BytesIO(buf.getvalue()))
    assert len(znovu.element.body.xpath(".//w:drawing")) == 1
    assert len(znovu.inline_shapes) == 1


def test_preved_natvrdo_necha_byt_cislo_uvnitr_hypertextoveho_odkazu():
    doc = docx.Document()
    p = doc.add_paragraph()
    odkaz = OxmlElement("w:hyperlink")
    odkaz.set(qn("w:anchor"), "zalozka")
    beh = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1. Odkaz na začátku"
    beh.append(t)
    odkaz.append(beh)
    p._p.append(odkaz)
    p.add_run(" a běžný text za odkazem.")

    assert preved_natvrdo(doc) == 0
    assert p.text == "1. Odkaz na začátku a běžný text za odkazem."
    assert p._p.pPr is None or p._p.pPr.numPr is None

    # Číslo před odkazem se převede a text odkazu zůstane celý
    q = doc.add_paragraph("2. ")
    odkaz2 = OxmlElement("w:hyperlink")
    odkaz2.set(qn("w:anchor"), "zalozka")
    beh2 = OxmlElement("w:r")
    t2 = OxmlElement("w:t")
    t2.text = "Odkaz za číslem"
    beh2.append(t2)
    odkaz2.append(beh2)
    q._p.append(odkaz2)

    assert preved_natvrdo(doc) == 1
    assert q.text == "Odkaz za číslem"
    assert q._p.pPr.numPr is not None
