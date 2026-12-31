"""Testy pro nastavení jazyka dokumentu DOCX (cs-CZ)."""

from __future__ import annotations

import zipfile

import docx
import pytest
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_cestina import cestina, nastav_cestinu, nastav_cestinu_souboru


def _pridej_en_lang(run) -> None:
    rpr = run._r.get_or_add_rPr()
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "en-US")
    rpr.append(lang)


def test_nastav_cestinu_docdefaults_styly_runy_tabulka_zahlavi(tmp_path):
    doc = docx.Document()
    p = doc.add_paragraph()
    r = p.add_run("Zkušební text s českou diakritikou: ěščřžýáíéúů.")
    _pridej_en_lang(r)

    tab = doc.add_table(rows=1, cols=1)
    r_tab = tab.cell(0, 0).paragraphs[0].add_run("Buňka tabulky")
    _pridej_en_lang(r_tab)

    hdr = doc.sections[0].header
    hdr.is_linked_to_previous = False
    r_hdr = hdr.paragraphs[0].add_run("Záhlaví dokumentu")
    _pridej_en_lang(r_hdr)

    nastav_cestinu(doc)

    cil = tmp_path / "cestina.docx"
    doc.save(str(cil))

    with zipfile.ZipFile(cil) as zf:
        styles_xml = zf.read("word/styles.xml").decode("utf-8")
        settings_xml = zf.read("word/settings.xml").decode("utf-8")
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        header_xml = zf.read("word/header1.xml").decode("utf-8")

    assert 'w:val="cs-CZ"' in styles_xml
    assert 'w:eastAsia="cs-CZ"' in styles_xml
    assert 'w:bidi="cs-CZ"' in styles_xml
    assert 'w:themeFontLang w:val="cs-CZ"' in settings_xml
    assert "en-US" not in doc_xml
    assert "en-US" not in header_xml
    assert 'w:val="cs-CZ"' in doc_xml
    assert 'w:val="cs-CZ"' in header_xml

    znovu = docx.Document(str(cil))
    assert znovu.core_properties.language == "cs-CZ"


def test_alias_cestina_a_jiny_jazyk(tmp_path):
    doc = docx.Document()
    doc.add_paragraph("Slovenčina")
    cestina(doc, jazyk="sk-SK")
    cil = tmp_path / "sk.docx"
    doc.save(str(cil))

    with zipfile.ZipFile(cil) as zf:
        styles_xml = zf.read("word/styles.xml").decode("utf-8")
    assert 'w:val="sk-SK"' in styles_xml


def test_nastav_cestinu_souboru_neprepise_vstup_bez_volby(tmp_path):
    vstup = tmp_path / "vstup.docx"
    d = docx.Document()
    d.add_paragraph("Ahoj")
    d.save(str(vstup))
    puvodni_bajty = vstup.read_bytes()

    vystup = nastav_cestinu_souboru(vstup)
    assert vystup == tmp_path / "vstup-cs.docx"
    assert vystup.is_file()
    assert vstup.read_bytes() == puvodni_bajty

    with pytest.raises(ValueError, match="--in-place"):
        nastav_cestinu_souboru(vstup, vstup)

    prepsany = nastav_cestinu_souboru(vstup, prepsat=True)
    assert prepsany == vstup
    with zipfile.ZipFile(vstup) as zf:
        assert 'w:val="cs-CZ"' in zf.read("word/styles.xml").decode("utf-8")
