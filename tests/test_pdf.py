"""Testy pro převod jednoduchého DOCX do PDF přes ReportLab."""

from __future__ import annotations

import docx
import pytest
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from docx_cestina import najdi_pismo, nastav_cestinu, novy_seznam, ocisluj, preved_do_pdf, preved_natvrdo

pytest.importorskip("reportlab")


def test_najdi_systemove_pismo():
    sada = najdi_pismo()
    assert sada.regular.is_file()
    assert sada.bold.is_file()
    assert sada.italic.is_file()
    assert sada.bold_italic.is_file()


def test_najdi_pismo_neexistujici_slozka(tmp_path):
    with pytest.raises(FileNotFoundError):
        najdi_pismo(font_dir=tmp_path / "neexistuje")


def test_preved_do_pdf_ceska_diakritika_a_seznamy(tmp_path):
    src = tmp_path / "ukazka.docx"
    dst = tmp_path / "ukazka.pdf"

    doc = docx.Document()
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rh = h.add_run("Příliš žluťoučký kůň úpěl ďábelské ódy")
    rh.bold = True

    doc.add_paragraph("1. První položka s českými znaky: ěščřžýáíéúůďťň.")
    doc.add_paragraph("2. Druhá položka s kurzívou.").runs[0].italic = True

    pismena = novy_seznam(doc, fmt="lowerLetter", text="%1)")
    pa = doc.add_paragraph("Podpoložka písmeno a")
    ocisluj(pa, pismena)

    rim = novy_seznam(doc, fmt="upperRoman", text="%1.")
    pr = doc.add_paragraph("Římský nadpis")
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ocisluj(pr, rim)

    odrazky = novy_seznam(doc, fmt="bullet", text="\u2022")
    pb = doc.add_paragraph("Odrážkový bod")
    ocisluj(pb, odrazky)

    tab_p = doc.add_paragraph("Poznámka:\tOdsazený text s tabulátorem.")
    tab_p.paragraph_format.left_indent = Pt(72)
    tab_p.paragraph_format.first_line_indent = Pt(-72)

    nastav_cestinu(doc)
    preved_natvrdo(doc)
    doc.save(str(src))

    vysledek = preved_do_pdf(src, dst)
    assert vysledek == dst
    assert dst.is_file()
    data = dst.read_bytes()
    assert data.startswith(b"%PDF-")
    assert len(data) > 2000


def test_preved_do_pdf_pres_vlastni_font_path(tmp_path):
    sada = najdi_pismo()
    src = tmp_path / "kratky.docx"
    doc = docx.Document()
    doc.add_paragraph("Český text s vlastním písmem.")
    nastav_cestinu(doc)
    doc.save(str(src))

    pdf = preved_do_pdf(src, font_path=sada.regular)
    assert pdf == tmp_path / "kratky.pdf"
    assert pdf.is_file()
    assert pdf.read_bytes().startswith(b"%PDF-")


def test_radkovani_roste_s_velikosti_pisma(tmp_path, monkeypatch):
    from reportlab.platypus import Paragraph, SimpleDocTemplate

    from docx_cestina.cli import main

    src = tmp_path / "velky.docx"
    doc = docx.Document()
    doc.add_paragraph(
        "Dlouhý český odstavec s větším písmem, který se zalomí na více řádků, "
        "aby se ověřilo, že řádkování roste s velikostí písma a řádky se nepřekrývají."
    )
    nastav_cestinu(doc)
    doc.save(str(src))

    zachycene_styly: list[tuple[float, float]] = []
    puvodni_build = SimpleDocTemplate.build

    def zachyt_build(self, flowables, *args, **kwargs):
        for prvek in flowables:
            if isinstance(prvek, Paragraph):
                zachycene_styly.append((prvek.style.fontSize, prvek.style.leading))
        return puvodni_build(self, flowables, *args, **kwargs)

    monkeypatch.setattr(SimpleDocTemplate, "build", zachyt_build)

    dst_12 = tmp_path / "velky-12.pdf"
    preved_do_pdf(src, dst_12)
    assert dst_12.is_file()

    dst_31 = tmp_path / "velky-31.pdf"
    rc = main(["pdf", str(src), "-o", str(dst_31), "--velikost", "31"])
    assert rc == 0
    assert dst_31.is_file()
    assert dst_31.read_bytes().startswith(b"%PDF-")

    dst_vlastni = tmp_path / "velky-vlastni.pdf"
    preved_do_pdf(src, dst_vlastni, velikost_pisma=20.0, radkovani=30.0)

    assert len(zachycene_styly) == 3
    assert zachycene_styly[0] == (12.0, 15.5)
    velikost_31, radkovani_31 = zachycene_styly[1]
    assert velikost_31 == 31.0
    assert radkovani_31 > velikost_31 * 1.2
    assert zachycene_styly[2] == (20.0, 30.0)


def test_bez_reportlabu_poradi_prikaz_ktery_jde_splnit(tmp_path, monkeypatch):
    import builtins

    puvodni_import = builtins.__import__

    def import_bez_reportlabu(jmeno, *args, **kwargs):
        if jmeno == "reportlab" or jmeno.startswith("reportlab."):
            raise ImportError("No module named 'reportlab'")
        return puvodni_import(jmeno, *args, **kwargs)

    vstup = tmp_path / "dokument.docx"
    docx.Document().save(str(vstup))
    monkeypatch.setattr(builtins, "__import__", import_bez_reportlabu)

    with pytest.raises(ImportError) as chyba:
        preved_do_pdf(vstup, tmp_path / "dokument.pdf")

    # Balíček není na PyPI, takže rada nesmí posílat na `pip install docx-cestina`
    assert "pip install reportlab" in str(chyba.value)
    assert "docx-cestina" not in str(chyba.value)
    assert not (tmp_path / "dokument.pdf").exists()
