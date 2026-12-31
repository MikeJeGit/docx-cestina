"""Regresní testy pro opravy z nezávislé kontroly."""

from __future__ import annotations

from xml.etree import ElementTree as ET
import zipfile

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_cestina import cislovani, nastav_cestinu, preved_do_pdf, zkontroluj_dokument
from docx_cestina.pdf import _numbering_lvl, _runs_html


class _FalesnyOdkaz:
    def __init__(self, address: str, text: str, fragment: str = "") -> None:
        self.address = address
        self.text = text
        self.fragment = fragment


class _FalesnyOdstavec:
    def __init__(self, polozky) -> None:
        self._polozky = polozky

    def iter_inner_content(self):
        return self._polozky


def test_runs_html_escapuje_uvozovky_v_href():
    p = _FalesnyOdstavec([_FalesnyOdkaz('https://example.com/" color="red', "Odkaz")])
    html = _runs_html(p)
    # Výsledný fragment musí být validní XML s jediným odkazem a původním URL v href
    korenovy = ET.fromstring(f"<root>{html}</root>")
    odkaz = korenovy.find("a")
    assert odkaz is not None
    assert odkaz.attrib["href"] == 'https://example.com/" color="red'
    assert odkaz.attrib["color"] == "blue"


def test_pdf_nespadne_pri_numpr_bez_numid(tmp_path):
    src = tmp_path / "bez_numid.docx"
    dst = tmp_path / "bez_numid.pdf"
    doc = docx.Document()
    p = doc.add_paragraph("Odstavec s w:numPr bez w:numId")
    ppr = p._p.get_or_add_pPr()
    numpr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    numpr.append(ilvl)
    ppr.append(numpr)
    doc.save(str(src))

    vysledek = preved_do_pdf(src, dst)
    assert vysledek == dst
    assert dst.read_bytes().startswith(b"%PDF-")


def test_numbering_lvl_odolne_proti_xpath_injekci():
    doc = docx.Document()
    cislovani.novy_seznam(doc, fmt="upperRoman")
    numbering = cislovani.zajisti_numbering(doc)

    num_injekce = OxmlElement("w:num")
    num_injekce.set(qn("w:numId"), "98")
    ref_injekce = OxmlElement("w:abstractNumId")
    ref_injekce.set(qn("w:val"), '999" or true() or "')
    num_injekce.append(ref_injekce)
    numbering.append(num_injekce)
    assert _numbering_lvl(doc, 98) is None

    num_uvozovka = OxmlElement("w:num")
    num_uvozovka.set(qn("w:numId"), "99")
    ref_uvozovka = OxmlElement("w:abstractNumId")
    ref_uvozovka.set(qn("w:val"), '999"')
    num_uvozovka.append(ref_uvozovka)
    numbering.append(num_uvozovka)
    assert _numbering_lvl(doc, 99) is None


def test_ooxml_poradi_numpr_za_pstyle_a_docdefaults_prvni():
    doc = docx.Document()
    h = doc.add_heading("Nadpis", level=1)
    nid = cislovani.novy_seznam(doc)
    cislovani.ocisluj(h, nid)
    tagy_ppr = [el.tag.split("}")[-1] for el in h._p.pPr]
    assert tagy_ppr.index("pStyle") < tagy_ppr.index("numPr")

    styles_el = doc.styles.element
    dd = styles_el.find(qn("w:docDefaults"))
    if dd is not None:
        styles_el.remove(dd)
    nastav_cestinu(doc)
    assert styles_el[0].tag == qn("w:docDefaults")


def test_lint_cislovani_zvladne_samozaviraci_a_viceradkovy_odstavec(tmp_path):
    puvodni = tmp_path / "zaklad.docx"
    upraveny = tmp_path / "samozaviraci.docx"
    doc = docx.Document()
    nastav_cestinu(doc)
    doc.add_paragraph("ZNACKA")
    doc.save(str(puvodni))

    # Samozavírací prázdný odstavec před odstavcem s w:numPr nesmí ovlivnit další ruční odstavce
    # a ruční odstavec se zalomeným tagem <w:p\n ...> se musí také zachytit.
    nahrada = (
        '<w:p w:rsidR="0001"/>'
        '<w:p><w:r><w:t>1. První ruční bod</w:t></w:r></w:p>'
        '<w:p\n w:rsidR="0002"><w:r><w:t>2. Druhý ruční bod</w:t></w:r></w:p>'
    )
    with zipfile.ZipFile(puvodni, "r") as zin, zipfile.ZipFile(upraveny, "w") as zout:
        for info in zin.infolist():
            obsah = zin.read(info.filename)
            if info.filename == "word/document.xml":
                obsah = obsah.decode("utf-8").replace(
                    "<w:p><w:r><w:t>ZNACKA</w:t></w:r></w:p>", nahrada
                ).encode("utf-8")
            zout.writestr(info, obsah)

    nalezy = [n for n in zkontroluj_dokument(upraveny) if n.kod == "cislovani"]
    assert len(nalezy) == 1
    assert "(2 odst.)" in nalezy[0].zprava
