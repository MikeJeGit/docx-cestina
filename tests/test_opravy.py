"""Testy k opravám před prvním zveřejněním: zlé soubory, cizí seznamy a ochrana dokumentů."""

from __future__ import annotations

import io
import json
import os
import re
import stat
import struct
import subprocess
import sys
import urllib.error
import warnings
import zipfile
from pathlib import Path

import docx
import pytest
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from lxml import etree

from docx_cestina import (
    _io,
    nastav_cestinu,
    nastav_cestinu_souboru,
    nevyplnena_mista,
    novy_seznam,
    ocisluj,
    preved_cislovani_souboru,
    preved_do_pdf,
    preved_natvrdo,
    verze,
    zkontroluj_dokument,
)
from docx_cestina.cli import main

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SRC = str(Path(__file__).resolve().parent.parent / "src")
jen_posix = pytest.mark.skipif(os.name == "nt", reason="Práva a odkazy POSIX.")


def _spust(kod: str, *argumenty, limit: float = 30) -> str:
    """Spustí kód zvlášť, aby zaseknutí shodilo jeden test, a ne celý běh."""
    env = dict(os.environ, PYTHONPATH=SRC)
    r = subprocess.run(
        [sys.executable, "-c", kod, *map(str, argumenty)],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=limit,
        check=False,
    )
    assert r.returncode == 0, r.stderr
    return r.stdout


def _dokument(*odstavce: str):
    doc = docx.Document()
    for text in odstavce:
        doc.add_paragraph(text)
    return doc


def _uloz(cesta: Path, *odstavce: str) -> Path:
    _dokument(*odstavce).save(str(cesta))
    return cesta


def _prepis_casti(vstup: Path, vystup: Path, zmeny: dict[str, bytes | None], navic: dict[str, bytes] | None = None):
    """Zkopíruje archiv a některé části nahradí, vynechá (None) nebo přidá."""
    with zipfile.ZipFile(vstup) as zi, zipfile.ZipFile(vystup, "w", zipfile.ZIP_DEFLATED) as zo:
        for info in zi.infolist():
            data = zmeny.get(info.filename, zi.read(info))
            if data is not None:
                zo.writestr(info.filename, data)
        for jmeno, data in (navic or {}).items():
            zo.writestr(jmeno, data)
    return vystup


def _vlozit_xml(doc, xml: str) -> None:
    doc.element.body.insert_element_before(parse_xml(xml), "w:sectPr")


def _xpath(prvek, vyraz: str):
    return etree.XPath(vyraz, namespaces={"w": W})(prvek)


def _zobrazene(doc) -> list[str]:
    """Text odstavců tak, jak ho ukáže Word: s číslem spočítaným přímo z definice seznamu."""
    numbering = doc.part.numbering_part.element
    dalsi: dict[str, int] = {}
    out = []
    for p in doc.paragraphs:
        nid = _xpath(p._p, "string(./w:pPr/w:numPr/w:numId/@w:val)")
        if not nid:
            out.append(p.text)
            continue
        aid = _xpath(numbering, f"string(./w:num[@w:numId='{nid}']/w:abstractNumId/@w:val)")
        lvl = _xpath(numbering, f"./w:abstractNum[@w:abstractNumId='{aid}']/w:lvl[@w:ilvl='0']")[0]
        n = dalsi.setdefault(nid, int(_xpath(lvl, "string(./w:start/@w:val)")))
        dalsi[nid] = n + 1
        fmt = _xpath(lvl, "string(./w:numFmt/@w:val)")
        cislo = {"lowerLetter": " abcdef", "upperRoman": [0, "I", "II", "III", "IV", "V"]}.get(fmt, range(99))[n]
        out.append(_xpath(lvl, "string(./w:lvlText/@w:val)").replace("%1", str(cislo)) + " " + p.text)
    return out


def _v_pdf(doc) -> list[str]:
    """Totéž, ale čísly, která spočítá převod do PDF."""
    from docx_cestina.cislovani import numpr_odstavce
    from docx_cestina.pdf import _Cislovani

    pocitadlo = _Cislovani(doc)
    return [f"{pocitadlo.znacka(*numpr_odstavce(p))[1]} {p.text}" for p in doc.paragraphs]


# --- zlé soubory ---------------------------------------------------------------------------------


@pytest.mark.parametrize("fmt", ["upperRoman", "lowerRoman", "lowerLetter", "decimal"])
def test_obri_zacatek_seznamu_nezasekne_pdf(tmp_path, fmt):
    doc = docx.Document()
    nid = novy_seznam(doc, fmt=fmt, start=999999999999)
    ocisluj(doc.add_paragraph("Položka"), nid)
    vstup, vystup = tmp_path / "zly.docx", tmp_path / "zly.pdf"
    doc.save(str(vstup))
    _spust(
        "import sys; from docx_cestina import preved_do_pdf; preved_do_pdf(sys.argv[1], sys.argv[2])",
        vstup,
        vystup,
    )
    assert vystup.read_bytes().startswith(b"%PDF-")
    assert _v_pdf(docx.Document(str(vstup)))[0] in ("I. Položka", "i. Položka", "a) Položka", "1. Položka")


def test_obri_odsazeni_nezasekne_pdf(tmp_path):
    doc = _dokument("Popis:\tText za tabulátorem.")
    ppr = doc.paragraphs[0]._p.get_or_add_pPr()
    ppr.append(parse_xml(f'<w:ind {nsdecls("w")} w:left="2000000000" w:hanging="1000"/>'))
    vstup, vystup = tmp_path / "zly.docx", tmp_path / "zly.pdf"
    doc.save(str(vstup))
    _spust(
        "import sys; from docx_cestina import preved_do_pdf; preved_do_pdf(sys.argv[1], sys.argv[2])", vstup, vystup
    )
    assert vystup.stat().st_size < 200_000


@pytest.mark.parametrize(
    "zacatek, vypln", [("V Praze dne", " "), ("V Praze dne", " ."), ("V", " "), ("Podpis:", " "), ("V a", " dne")]
)
def test_dlouhy_radek_nezasekne_kontrolu(zacatek, vypln):
    kod = (
        "import sys; from docx_cestina import nevyplnena_mista\n"
        "nevyplnena_mista(sys.argv[1] + sys.argv[2] * 20000 + '!')"
    )
    _spust(kod, zacatek, vypln, limit=15)


def test_datum_u_podpisu_se_pozna_stejne_jako_driv():
    podpisy = [
        "V Praze dne ________",
        "V Praze dne",
        "V Praze dne . . 2026",
        "V Brně   dne ____ 2026",
        "V Ústí nad Labem dne ____ března 2026",
        "V Praze dne … … ……",
    ]
    for radek in podpisy:
        assert nevyplnena_mista(radek) == ([], [f"datum podpisu k ručnímu doplnění: „{radek}“"]), radek
    for radek in ("V Praze dne 5. 3. 2026", "V Praze dne 5. března 2026", "V dne ____ zaplatil", "Vraťte to dne 2026"):
        assert nevyplnena_mista(radek)[1] == [], radek
    assert nevyplnena_mista("za spolek: ______  ____") == ([], [])


def _knihovni_funkce(tmp_path):
    return {
        "cestina": lambda v: nastav_cestinu_souboru(v, tmp_path / "o1.docx"),
        "cislovani": lambda v: preved_cislovani_souboru(v, tmp_path / "o2.docx"),
        "pdf": lambda v: preved_do_pdf(v, tmp_path / "o3.pdf"),
    }


def test_zip_bombu_odmitnou_i_funkce_knihovny(tmp_path, monkeypatch):
    vstup = _uloz(tmp_path / "v.docx", "1. Bod")
    monkeypatch.setattr(_io, "MAX_BAJTU_XML", 1000)
    for jmeno, funkce in _knihovni_funkce(tmp_path).items():
        with pytest.raises(ValueError, match="po rozbalení"):
            funkce(vstup)
            pytest.fail(jmeno)


@pytest.mark.parametrize("cast, pocet", [("word/media/x.bin", 1), ("customXml/bomba{}.xml", 5)])
def test_zip_bomba_v_obrazcich_a_v_souctu(tmp_path, monkeypatch, cast, pocet):
    zaklad = _uloz(tmp_path / "z.docx", "1. Bod")
    vstup = _prepis_casti(
        zaklad, tmp_path / "bomba.docx", {}, {cast.format(i): b"<a/>" + b" " * 3_000_000 for i in range(pocet)}
    )
    monkeypatch.setattr(_io, "MAX_BAJTU_XML_CELKEM", 10_000_000, raising=False)
    monkeypatch.setattr(_io, "MAX_BAJTU_CELKEM", 2_000_000 if pocet == 1 else 10**9, raising=False)
    for funkce in _knihovni_funkce(tmp_path).values():
        with pytest.raises(ValueError, match="po rozbalení"):
            funkce(vstup)
    assert [n.kod for n in zkontroluj_dokument(vstup)] == ["soubor"]


def test_archiv_ktery_o_velikosti_lze_se_odmitne(tmp_path):
    zaklad = _uloz(tmp_path / "z.docx", "1. Bod")
    skutecna = b"<a/>" + b" " * 5_000_000
    bomba = _prepis_casti(zaklad, tmp_path / "lhar.docx", {}, {"customXml/bomba.xml": skutecna})
    data = bomba.read_bytes()
    prava, lez = struct.pack("<I", len(skutecna)), struct.pack("<I", 50)
    assert data.count(prava) == 2  # místní hlavička a seznam na konci
    bomba.write_bytes(data.replace(prava, lez))
    for funkce in _knihovni_funkce(tmp_path).values():
        with pytest.raises(ValueError, match="jinou velikost"):
            funkce(bomba)


# --- kontrola čte jen to, co je v dokumentu vidět ------------------------------------------------


def test_kontrola_necte_pole_smazane_revize_ani_nahradni_podobu(tmp_path):
    doc = _dokument("Čistý text.")
    w = nsdecls("w")
    _vlozit_xml(
        doc,
        f'<w:p {w}><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        r"<w:r><w:instrText> PAGE \* MERGEFORMAT </w:instrText></w:r>"
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
    )
    _vlozit_xml(
        doc,
        f'<w:p {w}><w:del w:id="1" w:author="A"><w:r><w:delText>[DOPLNIT] * ve výši Kč</w:delText></w:r></w:del>'
        '<w:moveFrom w:id="2" w:author="A"><w:r><w:t>přesunuté * pryč</w:t></w:r></w:moveFrom>'
        "<w:r><w:t>Zbylý text.</w:t></w:r></w:p>",
    )
    nastav_cestinu(doc)
    cesta = tmp_path / "revize.docx"
    doc.save(str(cesta))
    assert zkontroluj_dokument(cesta) == []

    # Vložený text je vidět, takže se kontroluje
    _vlozit_xml(doc, f'<w:p {w}><w:ins w:id="3" w:author="A"><w:r><w:t>[DOPLNIT]</w:t></w:r></w:ins></w:p>')
    doc.save(str(cesta))
    assert [n.kod for n in zkontroluj_dokument(cesta)] == ["nevyplnene"]


def test_kontrola_bez_casti_se_styly_nespadne_a_hlasi_jazyk(tmp_path):
    zaklad = _uloz(tmp_path / "z.docx", "Text.")
    with zipfile.ZipFile(zaklad) as z:
        vztahy = re.sub(rb"<Relationship [^>]*styles\.xml[^>]*/>", b"", z.read("word/_rels/document.xml.rels"))
        typy = re.sub(rb"<Override [^>]*/word/styles\.xml[^>]*/>", b"", z.read("[Content_Types].xml"))
    bez = _prepis_casti(
        zaklad,
        tmp_path / "bez.docx",
        {"word/styles.xml": None, "word/_rels/document.xml.rels": vztahy, "[Content_Types].xml": typy},
    )
    assert [n.kod for n in zkontroluj_dokument(bez)] == ["jazyk"]
    opraveny = nastav_cestinu_souboru(bez)
    assert zkontroluj_dokument(opraveny) == []


def test_kontrola_pisma_vidi_i_hansi(tmp_path):
    doc = _dokument("Text s háčky.")
    rpr = doc.paragraphs[0].runs[0]._r.get_or_add_rPr()
    rpr.append(parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="Georgia" w:hAnsi="Arial"/>'))
    nastav_cestinu(doc)
    cesta = tmp_path / "pismo.docx"
    doc.save(str(cesta))
    nalezy = zkontroluj_dokument(cesta, ocekavane_pismo="Georgia")
    assert [n.kod for n in nalezy] == ["pismo"] and "Arial" in nalezy[0].zprava


# --- co je seznam a co není ----------------------------------------------------------------------


@pytest.mark.parametrize(
    "text",
    [
        "2. světová válka skončila v roce 1945.",
        "1. máj je svátek práce.",
        "15. 3. proběhlo jednání.",
        "28. 10. Den vzniku republiky",
        "  1. Odsazený mezerami",
        "2026. rok byl suchý.",
        "01. Zápis s nulou",
    ],
)
def test_radova_cislovka_a_datum_nejsou_seznam(tmp_path, text):
    doc = _dokument("Úvod.", text, "Závěr.")
    assert preved_natvrdo(doc) == 0
    assert doc.paragraphs[1].text == text
    nastav_cestinu(doc)
    cesta = tmp_path / "t.docx"
    doc.save(str(cesta))
    assert zkontroluj_dokument(cesta) == []


def test_radove_cislovky_pod_sebou_nejsou_seznam():
    doc = _dokument("1. světová válka začala v roce 1914.", "2. světová válka začala v roce 1939.")
    assert preved_natvrdo(doc) == 0


def test_seznam_s_malymi_pismeny_zustal_seznamem():
    doc = _dokument("1. dodat zboží,", "2. zaplatit cenu,", "3. převzít zásilku.")
    assert preved_natvrdo(doc) == 3
    assert _zobrazene(doc) == ["1. dodat zboží,", "2. zaplatit cenu,", "3. převzít zásilku."]


def test_inicialy_nejsou_rimska_cislice(tmp_path):
    radky = ("M. Novák", "V. Havel", "C. Dvořák", "IC. Nesmysl")
    doc = _dokument(*radky)
    assert preved_natvrdo(doc, fmt="upperRoman") == 0
    assert [p.text for p in doc.paragraphs] == list(radky)
    nastav_cestinu(doc)
    cesta = tmp_path / "t.docx"
    doc.save(str(cesta))
    assert zkontroluj_dokument(cesta) == []

    doc = _dokument("I. Úvod", "Text.", "II. Skutek", "Text.", "V. Havel", "III. Závěr", "IV. Podpisy", "V. Přílohy")
    assert preved_natvrdo(doc, fmt="upperRoman") == 5
    assert doc.paragraphs[4].text == "V. Havel"
    assert _zobrazene(doc)[-1] == "V. Přílohy"


@pytest.mark.parametrize(
    "radky",
    [
        ("1. Alfa", "2. Beta", "Nadpis", "1. Gama", "2. Delta", "3. Epsilon"),
        ("1. Kupující", "1. Zaplatí", "2. Převezme", "2. Prodávající", "3. Ostatní"),
        ("5. Pátý bod", "6. Šestý bod"),
        ("1. Úvod", "Text.", "2. světová válka začala.", "Text.", "3. Závěr"),
        ("1. První", "2. Druhý", "10. Desátý"),
    ],
)
def test_oddelene_seznamy_si_necha_kazdy_svoje_cisla(radky):
    doc = _dokument(*radky)
    preved_natvrdo(doc)
    assert _zobrazene(doc) == list(radky)


def test_pismena_zacinaji_pod_kazdym_bodem_znovu():
    radky = ("a) alfa", "b) beta", "Další bod.", "a) gama", "b) delta")
    doc = _dokument(*radky)
    assert preved_natvrdo(doc, fmt="lowerLetter") == 4
    assert _zobrazene(doc) == list(radky)


def test_jedno_vynechane_nebo_zdvojene_cislo_se_srovna():
    doc = _dokument("1. A", "2. B", "3. C", "5. D", "6. E", "6. F", "7. G")
    assert preved_natvrdo(doc) == 7
    assert _zobrazene(doc) == ["1. A", "2. B", "3. C", "4. D", "5. E", "6. F", "7. G"]


def test_cislo_v_poli_nebo_za_vlozenou_zmenou_se_necha_byt():
    doc = docx.Document()
    w = nsdecls("w")
    pole = (
        f'<w:p {w}><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ Bod </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>. Bod s polem</w:t></w:r></w:p>'
    )
    zmena = (
        f'<w:p {w}><w:ins w:id="1" w:author="A"><w:r><w:t>Podle bodu </w:t></w:r></w:ins>'
        "<w:r><w:t>1. Smlouvy</w:t></w:r></w:p>"
    )
    _vlozit_xml(doc, pole)
    _vlozit_xml(doc, zmena)
    pred = doc.element.body.xml
    assert preved_natvrdo(doc) == 0
    assert doc.element.body.xml == pred


def test_vypnute_cislovani_numid_nula_neni_cislovani(tmp_path):
    doc = _dokument("1. Ručně psaný bod")
    ocisluj(doc.paragraphs[0], 0)
    nastav_cestinu(doc)
    cesta = tmp_path / "t.docx"
    doc.save(str(cesta))
    assert [n.kod for n in zkontroluj_dokument(cesta)] == ["cislovani"]
    assert preved_natvrdo(doc) == 1
    assert _zobrazene(doc) == ["1. Ručně psaný bod"]


# --- pořadí prvků podle schématu -----------------------------------------------------------------


def _tagy(prvek) -> list[str]:
    return [e.tag.rpartition("}")[2] for e in prvek]


def test_jazyk_se_vlozi_na_spravne_misto_podle_schematu():
    doc = docx.Document()
    styly, nastaveni = doc.styles.element, doc.settings.element
    styly.remove(styly.find(qn("w:docDefaults")))
    styly.insert(0, parse_xml(f"<w:docDefaults {nsdecls('w')}><w:pPrDefault/></w:docDefaults>"))
    for jmeno in ("w:themeFontLang", "w:clrSchemeMapping", "w:decimalSymbol"):
        for prvek in nastaveni.findall(qn(jmeno)):
            nastaveni.remove(prvek)
    nastaveni.append(OxmlElement("w:clrSchemeMapping"))
    nastaveni.append(OxmlElement("w:decimalSymbol"))

    nastav_cestinu(doc)
    assert _tagy(styly.find(qn("w:docDefaults"))) == ["rPrDefault", "pPrDefault"]
    tagy = _tagy(nastaveni)
    assert tagy.index("themeFontLang") < tagy.index("clrSchemeMapping")
    assert tagy.index("themeFontLang") < tagy.index("shapeDefaults")


def test_novy_seznam_drzi_poradi_i_v_dokumentu_z_wordu_pro_mac():
    doc = docx.Document()
    numbering = doc.part.numbering_part.element
    numbering.append(OxmlElement("w:numIdMacAtCleanup"))
    novy_seznam(doc)
    novy_seznam(doc)
    tagy = _tagy(numbering)
    assert tagy == sorted(tagy, key=["numPicBullet", "abstractNum", "num", "numIdMacAtCleanup"].index)


# --- ukládání ------------------------------------------------------------------------------------


def _prava(cesta: Path) -> int:
    return stat.S_IMODE(os.stat(cesta).st_mode)


@jen_posix
def test_docasny_soubor_cte_jen_vlastnik_a_vystup_neni_spustitelny(tmp_path):
    vstup = _uloz(tmp_path / "v.docx", "Text")
    vstup.chmod(0o755)
    videno = []

    class Dokument:
        def save(self, cesta):
            videno.append(_prava(Path(cesta)))
            Path(cesta).write_bytes(b"x")

    vystup = _io.uloz_bezpecne(Dokument(), tmp_path / "o.docx", prava_podle=vstup)
    assert videno == [0o600]
    assert _prava(vystup) & 0o111 == 0


@jen_posix
def test_prepsani_pres_symbolicky_odkaz_zmeni_dokument_a_odkaz_necha(tmp_path):
    (tmp_path / "jinde").mkdir()
    skutecny = _uloz(tmp_path / "jinde" / "s.docx", "1. Bod")
    odkaz = tmp_path / "odkaz.docx"
    odkaz.symlink_to(skutecny)
    assert main(["uprav", str(odkaz), "--in-place"]) == 0
    assert odkaz.is_symlink()
    assert zkontroluj_dokument(skutecny) == []


@jen_posix
def test_vystup_ktery_je_jinym_jmenem_puvodni_soubor_se_odmitne(tmp_path):
    vstup = _uloz(tmp_path / "smlouva.docx", "1. Bod")
    puvodni = vstup.read_bytes()
    druhe_jmeno = tmp_path / "druhe.docx"
    os.link(vstup, druhe_jmeno)
    assert main(["uprav", str(vstup), "-o", str(druhe_jmeno)]) == 1
    assert main(["pdf", str(vstup), "-o", str(druhe_jmeno)]) == 1
    assert vstup.read_bytes() == druhe_jmeno.read_bytes() == puvodni
    if (tmp_path / "SMLOUVA.docx").exists():  # disk, který nerozlišuje velikost písmen
        assert main(["uprav", str(vstup), "-o", str(tmp_path / "SMLOUVA.docx")]) == 1
        assert vstup.read_bytes() == puvodni


def test_bez_urceneho_vystupu_se_neprepise_drivejsi_soubor(tmp_path):
    vstup = _uloz(tmp_path / "s.docx", "1. Bod")
    for jmeno in ("s-upraveno.docx", "s-cs.docx", "s-cislovano.docx", "s.pdf"):
        (tmp_path / jmeno).write_bytes(b"moje prace")
    for prikaz in ("uprav", "cestina", "cislovani", "pdf"):
        assert main([prikaz, str(vstup)]) == 0
    for jmeno in ("s-upraveno", "s-cs", "s-cislovano"):
        assert (tmp_path / f"{jmeno}.docx").read_bytes() == b"moje prace"
        assert (tmp_path / f"{jmeno}-2.docx").is_file()
    assert (tmp_path / "s.pdf").read_bytes() == b"moje prace"
    assert (tmp_path / "s-2.pdf").is_file()


def test_preruseni_pri_ukladani_necha_original_a_uklidi(tmp_path, monkeypatch):
    vstup = _uloz(tmp_path / "s.docx", "1. Bod")
    puvodni = vstup.read_bytes()

    def preruseno(*_):
        raise KeyboardInterrupt

    monkeypatch.setattr(os, "replace", preruseno)
    with pytest.raises(KeyboardInterrupt):
        nastav_cestinu_souboru(vstup, prepsat=True)
    assert vstup.read_bytes() == puvodni
    assert [p.name for p in tmp_path.iterdir()] == ["s.docx"]


def test_nezdareny_prevod_do_pdf_necha_drivejsi_pdf(tmp_path, monkeypatch):
    from reportlab.platypus import SimpleDocTemplate

    vstup = _uloz(tmp_path / "s.docx", "Text")
    pdf = tmp_path / "hotove.pdf"
    pdf.write_bytes(b"%PDF- moje")

    def rozbity(self, story, **_):
        Path(self.filename).write_bytes(b"napul")
        raise RuntimeError("disk je plný")

    monkeypatch.setattr(SimpleDocTemplate, "build", rozbity)
    with pytest.raises(RuntimeError):
        preved_do_pdf(vstup, pdf)
    assert pdf.read_bytes() == b"%PDF- moje"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["hotove.pdf", "s.docx"]


# --- PDF -----------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "volby",
    [
        {"velikost_pisma": float("nan")},
        {"velikost_pisma": float("inf")},
        {"velikost_pisma": 0.00001},
        {"radkovani": 0},
        {"radkovani": float("nan")},
        {"okraj_cm": -1},
        {"okraj_cm": 20},
    ],
)
def test_nesmyslne_rozmery_pdf_se_odmitnou(tmp_path, volby):
    vstup = _uloz(tmp_path / "s.docx", "Text")
    with pytest.raises(ValueError, match="musí být"):
        preved_do_pdf(vstup, tmp_path / "s.pdf", **volby)


_SEZNAM = """<w:abstractNum {w} w:abstractNumId="77">
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1.%2)"/></w:lvl>
</w:abstractNum>"""


def test_vnorene_urovne_a_cislovani_ze_stylu():
    doc = docx.Document()
    numbering = doc.part.numbering_part.element
    w = nsdecls("w")
    numbering.insert(0, parse_xml(_SEZNAM.format(w=w)))
    numbering.append(parse_xml(f'<w:num {w} w:numId="77"><w:abstractNumId w:val="77"/></w:num>'))
    numbering.append(
        parse_xml(
            f'<w:num {w} w:numId="78"><w:abstractNumId w:val="77"/>'
            '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride></w:num>'
        )
    )
    for text, nid, ilvl in (("A", 77, 0), ("B", 77, 1), ("C", 77, 1), ("D", 77, 0), ("E", 77, 1), ("F", 78, 0)):
        ocisluj(doc.add_paragraph(text), nid, ilvl)
    assert _v_pdf(doc) == ["1. A", "1.a) B", "1.b) C", "2. D", "2.a) E", "4. F"]

    doc = docx.Document()
    doc.add_paragraph("Ze stylu", style="List Number")
    doc.add_paragraph("Také", style="List Number")
    assert _v_pdf(doc) == ["1. Ze stylu", "2. Také"]


def test_pismena_za_z_pokracuji_jako_ve_wordu():
    from docx_cestina.pdf import _pismeno

    assert [_pismeno(n) for n in (1, 26, 27, 28, 53)] == ["a", "z", "aa", "bb", "aaa"]


def test_pdf_rekne_ze_v_nem_chybi_tabulka(tmp_path, capsys):
    doc = _dokument("Text")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "V tabulce"
    vstup = tmp_path / "t.docx"
    doc.save(str(vstup))
    assert main(["pdf", str(vstup)]) == 3
    assert "POZOR" in (chyba := capsys.readouterr().err) and "tabulky" in chyba

    with warnings.catch_warnings():
        warnings.simplefilter("error")
        preved_do_pdf(_uloz(tmp_path / "cisty.docx", "Text"))


def test_pdf_zvladne_odkaz_uvnitr_dokumentu(tmp_path):
    doc = _dokument("Viz ")
    doc.paragraphs[0]._p.append(
        parse_xml(f'<w:hyperlink {nsdecls("w")} w:anchor="kapitola"><w:r><w:t>kapitola 2</w:t></w:r></w:hyperlink>')
    )
    vstup = tmp_path / "o.docx"
    doc.save(str(vstup))
    assert preved_do_pdf(vstup).read_bytes().startswith(b"%PDF-")


# --- kontrola nové verze -------------------------------------------------------------------------

_VYDANI = {"tag_name": "v9.0.0", "html_url": "https://github.com/MikeJeGit/docx-cestina/releases/tag/v9.0.0"}


class _Odpoved(io.BytesIO):
    headers = {"ETag": '"e1"'}


def test_vypadek_site_nezapomene_novou_verzi(tmp_path, monkeypatch):
    odpovedi = [
        _Odpoved(json.dumps(_VYDANI).encode()),
        urllib.error.URLError("bez sítě"),
        urllib.error.HTTPError(verze.API_URL, 304, "Not Modified", {}, None),
    ]

    class Opener:
        def open(self, req, timeout):
            odpoved = odpovedi.pop(0)
            if isinstance(odpoved, Exception):
                raise odpoved
            return odpoved

    monkeypatch.setattr(verze, "_opener_pro", lambda url: Opener())
    monkeypatch.delenv("KONTROLA_VERZE", raising=False)
    for _ in range(3):
        v = verze.zkontroluj_verzi(
            "0.1.0", cache_cesta=tmp_path / "c.json", config_cesta=tmp_path / "cfg.json", vynutit=True
        )
        assert v is not None and v.nova == "9.0.0"
    assert odpovedi == []


@jen_posix
def test_mezipamet_nezapisuje_pres_nastrazeny_odkaz(tmp_path):
    cizi = tmp_path / "dulezity.txt"
    cizi.write_text("neprepsat")
    (tmp_path / "c.json.tmp").symlink_to(cizi)
    verze._uloz_cache(tmp_path / "c.json", {"checked_at": 1})
    assert cizi.read_text() == "neprepsat"
    assert json.loads((tmp_path / "c.json").read_text()) == {"checked_at": 1}


@pytest.mark.parametrize("adresa", ["file:///etc/hosts", "http://example.com/x", "ftp://example.com/x"])
def test_kontrola_verze_jde_jen_na_https(tmp_path, monkeypatch, adresa):
    monkeypatch.delenv("KONTROLA_VERZE", raising=False)
    with pytest.raises(ValueError, match="https"):
        verze.zkontroluj_verzi("0.1.0", api_url=adresa, cache_cesta=tmp_path / "c.json", config_cesta=tmp_path / "x")


def test_po_vypadku_site_jde_rucni_kontrola_verze_hned_zopakovat(tmp_path, monkeypatch):
    dotazy = []

    class Opener:
        def open(self, req, timeout):
            dotazy.append(req)
            raise urllib.error.URLError("bez sítě")

    monkeypatch.setattr(verze, "_opener_pro", lambda url: Opener())
    monkeypatch.delenv("KONTROLA_VERZE", raising=False)
    for ocekavano in (1, 2):
        verze.zkontroluj_verzi("0.1.0", cache_cesta=tmp_path / "c.json", config_cesta=tmp_path / "x")
        assert len(dotazy) == ocekavano


# --- nálezy z nezávislé kontroly -----------------------------------------------------------------


@pytest.mark.parametrize(
    "obal",
    [
        '<w:ins {w} w:id="1" w:author="E">{r}</w:ins>',
        '<w:fldSimple {w} w:instr="REF x">{r}</w:fldSimple>',
        "<w:sdt {w}><w:sdtContent>{r}</w:sdtContent></w:sdt>",
    ],
)
def test_cislo_uprostred_vety_a_datum_ve_zmene_zustanou(obal):
    def beh(text):
        return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'

    doc = _dokument("", "1. ")
    veta, datum = doc.paragraphs
    veta._p.append(parse_xml(obal.format(w=nsdecls("w"), r=beh("Článek "))))
    veta.add_run("1. uvádí podmínky.")
    datum._p.append(parse_xml(obal.format(w=nsdecls("w"), r=beh("ledna 2026"))))
    pred = doc.element.body.xml
    assert preved_natvrdo(doc) == 0
    assert doc.element.body.xml == pred


def test_pdf_zvladne_odkaz_bez_adresy(tmp_path):
    doc = _dokument("Viz ")
    doc.paragraphs[0]._p.append(
        parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="rId999"><w:r><w:t>web</w:t></w:r></w:hyperlink>')
    )
    vstup = tmp_path / "o.docx"
    doc.save(str(vstup))
    assert preved_do_pdf(vstup).read_bytes().startswith(b"%PDF-")


def test_cestina_i_na_znacce_odstavce_ve_stylu_tabulky_a_v_poznamkach(tmp_path):
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part

    w = nsdecls("w")
    en = '<w:rPr><w:lang w:val="en-US"/></w:rPr>'
    doc = _dokument("Text")
    doc.paragraphs[0]._p.get_or_add_pPr().append(parse_xml(f'<w:rPr {w}><w:lang w:val="en-US"/></w:rPr>'))
    doc.styles.element.append(
        parse_xml(
            f'<w:style {w} w:type="table" w:styleId="T"><w:name w:val="T"/>'
            f'<w:tblStylePr w:type="firstRow">{en}</w:tblStylePr></w:style>'
        )
    )
    blob = (
        f'<w:footnotes {w}><w:footnote w:id="2"><w:p><w:r>{en}<w:t xml:space="preserve"> Poznámka </w:t></w:r></w:p>'
        "</w:footnote></w:footnotes>"
    ).encode()
    typ = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
    doc.part.relate_to(
        Part(PackURI("/word/footnotes.xml"), typ, blob, doc.part.package),
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
    )
    nastav_cestinu(doc)
    cesta = tmp_path / "t.docx"
    doc.save(str(cesta))
    with zipfile.ZipFile(cesta) as z:
        for cast in ("document", "styles", "footnotes"):
            assert "en-US" not in z.read(f"word/{cast}.xml").decode(), cast
        assert "> Poznámka <" in z.read("word/footnotes.xml").decode()


def test_kontrola_pozna_anglicky_oznaceny_text(tmp_path):
    doc = _dokument("Celý text je označený jako anglický.")
    nastav_cestinu(doc)
    rpr = doc.paragraphs[0].runs[0]._r.get_or_add_rPr()
    rpr.append(parse_xml(f'<w:lang {nsdecls("w")} w:val="en-US"/>'))
    cesta = tmp_path / "t.docx"
    doc.save(str(cesta))
    assert [n.kod for n in zkontroluj_dokument(cesta)] == ["jazyk"]
    # Krátká anglická citace v českém textu chyba není
    doc.add_paragraph("Zbytek dokumentu je česky a je ho podstatně víc než té jedné anglické věty.")
    doc.save(str(cesta))
    assert zkontroluj_dokument(cesta) == []


def test_kontrola_najde_poskozene_xml_i_s_vypnutym_cislovanim(tmp_path):
    zaklad = _uloz(tmp_path / "z.docx", "Text.")
    rozbity = _prepis_casti(zaklad, tmp_path / "r.docx", {"word/document.xml": b"<w:document><neuzavreno"})
    assert [n.kod for n in zkontroluj_dokument(rozbity, vypnuta_pravidla={"cislovani"})] == ["soubor"]


def test_kontrola_cte_dokument_s_jinym_jmenem_hlavni_casti(tmp_path):
    doc = _dokument("Text [DOPLNIT].")
    nastav_cestinu(doc)
    zaklad = tmp_path / "z.docx"
    doc.save(str(zaklad))
    with zipfile.ZipFile(zaklad) as z:
        zmeny = {
            "word/document.xml": None,
            "word/_rels/document.xml.rels": None,
            "_rels/.rels": z.read("_rels/.rels").replace(b"word/document.xml", b"word/document2.xml"),
            "[Content_Types].xml": z.read("[Content_Types].xml").replace(b"document.xml", b"document2.xml"),
        }
        navic = {
            "word/document2.xml": z.read("word/document.xml"),
            "word/_rels/document2.xml.rels": z.read("word/_rels/document.xml.rels"),
        }
    jiny = _prepis_casti(zaklad, tmp_path / "j.docx", zmeny, navic)
    assert [n.kod for n in zkontroluj_dokument(jiny)] == ["nevyplnene"]


def test_cislo_v_tabulce_je_jen_upozorneni_protoze_ho_prevod_nechava(tmp_path):
    doc = _dokument("1. Bod")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "1. Položka"
    vstup, vystup = tmp_path / "t.docx", tmp_path / "o.docx"
    doc.save(str(vstup))
    assert main(["uprav", str(vstup), "-o", str(vystup)]) == 0
    assert [(n.uroven, n.kod) for n in zkontroluj_dokument(vystup)] == [("POZOR", "cislovani")]
    assert main(["lint", str(vystup)]) == 0


def test_kontrola_cte_zahlavi_a_slovo_nedoplnitelne_necha_byt(tmp_path):
    doc = _dokument("Seznam NEDOPLNITELNÝCH položek.")
    nastav_cestinu(doc)
    cesta = tmp_path / "t.docx"
    doc.save(str(cesta))
    assert zkontroluj_dokument(cesta) == []
    doc.sections[0].header.paragraphs[0].text = "Sp. zn. [DOPLNIT]"
    doc.save(str(cesta))
    assert [n.kod for n in zkontroluj_dokument(cesta)] == ["nevyplnene"]


def test_mala_rimska_a_velka_pismena():
    doc = _dokument("i. alfa", "ii. beta", "A) gama", "B) delta", "1. arabská")
    assert preved_natvrdo(doc, fmt="lowerRoman") == 2
    assert preved_natvrdo(doc, fmt="upperLetter") == 2
    assert [p.text for p in doc.paragraphs] == ["alfa", "beta", "gama", "delta", "1. arabská"]
    with pytest.raises(ValueError, match="neznám"):
        preved_natvrdo(doc, fmt="chicago")


def test_zmenu_cisla_prevod_ohlasi(tmp_path, capsys):
    vstup = _uloz(tmp_path / "s.docx", "1. A", "2. B", "4. C")
    assert main(["uprav", str(vstup)]) == 0
    chyba = capsys.readouterr().err
    assert "POZOR" in chyba and "první mělo pořadí 4 a teď má 3" in chyba
    beze_zmeny = _uloz(tmp_path / "b.docx", "1. A", "2. B", "Text", "1. C")
    assert main(["uprav", str(beze_zmeny)]) == 0
    assert capsys.readouterr().err == ""


def test_pdf_rekne_i_o_zahlavi_a_zalomeni_stranky(tmp_path, capsys):
    doc = _dokument("Text")
    doc.add_page_break()
    doc.sections[0].header.paragraphs[0].text = "Záhlaví"
    vstup = tmp_path / "t.docx"
    doc.save(str(vstup))
    assert main(["pdf", str(vstup)]) == 3
    chyba = capsys.readouterr().err
    assert "zalomení stránky" in chyba and "záhlaví" in chyba


def test_styly_s_tisici_znackami_nezaseknou_kontrolu(tmp_path):
    zaklad = _uloz(tmp_path / "z.docx", "Text.")
    with zipfile.ZipFile(zaklad) as z:
        styly = z.read("word/styles.xml").decode()
    zlo = styly.replace("<w:docDefaults>", "<!--" + "<w:docDefaults>" * 300_000 + "--><w:docDefaults>")
    zly = _prepis_casti(zaklad, tmp_path / "zly.docx", {"word/styles.xml": zlo.encode()})
    _spust("import sys; from docx_cestina import lint; lint(sys.argv[1])", zly, limit=15)


def test_tisice_seznamu_nezaseknou_prevod(tmp_path):
    telo = "".join(f"<w:p><w:r><w:t>{i % 2 * 4 + 1}. A</w:t></w:r></w:p>" for i in range(60_000))
    zaklad = _uloz(tmp_path / "z.docx", "ZNACKA")
    with zipfile.ZipFile(zaklad) as z:
        xml = z.read("word/document.xml").decode().replace("<w:p><w:r><w:t>ZNACKA</w:t></w:r></w:p>", telo)
    vstup = _prepis_casti(zaklad, tmp_path / "v.docx", {"word/document.xml": xml.encode()})
    kod = (
        "import sys; from docx_cestina import preved_cislovani_souboru as f\n"
        "try: f(sys.argv[1], sys.argv[2])\n"
        "except ValueError as e: print(e)"
    )
    assert "takový nezpracuji" in _spust(kod, vstup, tmp_path / "o.docx", limit=60)


def test_vypadek_site_prikaz_prizna(tmp_path, monkeypatch, capsys):
    class Opener:
        def open(self, req, timeout):
            raise urllib.error.URLError("bez sítě")

    monkeypatch.setattr(verze, "_opener_pro", lambda url: Opener())
    monkeypatch.setenv("XDG_CACHE_HOME", str(tmp_path))
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path))
    monkeypatch.delenv("KONTROLA_VERZE", raising=False)
    assert main(["zkontroluj-verzi"]) == 0
    assert "Nepodařilo se to ověřit" in capsys.readouterr().out


def test_zalomeni_radku_za_cislem_nezmizi():
    doc = _dokument("1.\nPředmět smlouvy", "Text", "2. \nCena", "Text", "3.\u00a0Závěr")
    assert preved_natvrdo(doc) == 2
    assert [p.text for p in doc.paragraphs] == ["1.\nPředmět smlouvy", "Text", "\nCena", "Text", "Závěr"]


def test_rucni_cislo_v_odstavci_cislovanem_stylem_se_nesmaze():
    doc = docx.Document()
    p = doc.add_paragraph("1. Článek první", style="List Number")
    assert preved_natvrdo(doc) == 0
    assert p.text == "1. Článek první"


@pytest.mark.parametrize("kde", ["zmena", "odkaz", "tabulka", "automaticke"])
def test_bod_ktery_nejde_prevest_neposune_dalsi_cisla(recwarn, kde):
    doc = _dokument("1. Předmět", "2. Cena")
    w = nsdecls("w")
    beh = "<w:r><w:t>3. Termín</w:t></w:r>"
    if kde == "zmena":
        _vlozit_xml(doc, f'<w:p {w}><w:ins w:id="1" w:author="A">{beh}</w:ins></w:p>')
    elif kde == "odkaz":
        _vlozit_xml(doc, f'<w:p {w}><w:hyperlink w:anchor="x">{beh}</w:hyperlink></w:p>')
    elif kde == "tabulka":
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "3. Termín"
    else:
        ocisluj(doc.add_paragraph("Termín"), novy_seznam(doc, start=3))
    doc.add_paragraph("4. Pokuta")
    doc.add_paragraph("5. Závěr")
    assert preved_natvrdo(doc) == 4
    assert _zobrazene(doc)[-2:] == ["4. Pokuta", "5. Závěr"]
    assert not recwarn.list


_OBALENY_TEXT = [
    "<w:p {w}><w:smartTag><w:r><w:t>JAN NOVÁK</w:t></w:r></w:smartTag></w:p>",
    '<w:p {w}><w:fldSimple w:instr="MERGEFIELD x"><w:r><w:t>JAN NOVÁK</w:t></w:r></w:fldSimple></w:p>',
    '<w:p {w}><w:ins w:id="1" w:author="A"><w:r><w:t>JAN NOVÁK</w:t></w:r></w:ins></w:p>',
    "<w:p {w}><w:sdt><w:sdtContent><w:r><w:t>JAN NOVÁK</w:t></w:r></w:sdtContent></w:sdt></w:p>",
    '<w:p {w}><w:hyperlink w:anchor="a"><w:smartTag><w:r><w:t>JAN NOVÁK</w:t></w:r></w:smartTag></w:hyperlink></w:p>',
    "<w:customXml {w}><w:p><w:r><w:t>JAN NOVÁK</w:t></w:r></w:p></w:customXml>",
    "<w:sdt {w}><w:sdtContent><w:p><w:r><w:t>JAN NOVÁK</w:t></w:r></w:p></w:sdtContent></w:sdt>",
]


@pytest.mark.parametrize("xml", _OBALENY_TEXT)
def test_pdf_prevede_text_z_poli_znacek_a_zmen(tmp_path, monkeypatch, capsys, xml):
    from reportlab.platypus import SimpleDocTemplate

    zapsano = []
    puvodni = SimpleDocTemplate.build

    def build(self, story, **volby):
        zapsano.extend(p.getPlainText() for p in story if hasattr(p, "text"))
        puvodni(self, story, **volby)

    monkeypatch.setattr(SimpleDocTemplate, "build", build)
    doc = _dokument("Před")
    _vlozit_xml(doc, xml.format(w=nsdecls("w")))
    doc.add_paragraph("Po")
    vstup = tmp_path / "t.docx"
    doc.save(str(vstup))
    assert main(["pdf", str(vstup)]) == 0
    assert zapsano == ["Před", "JAN NOVÁK", "Po"]
    assert capsys.readouterr().err == ""


@pytest.mark.parametrize(
    "xml",
    [
        "<w:altChunk {w}/>",
        '<w:p {w}><w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r></w:p>',
        "<w:p {w}><w:neznamyObal><w:r><w:t>Cena</w:t></w:r></w:neznamyObal></w:p>",
        "<w:neznamyObal {w}><w:p><w:r><w:t>Cena</w:t></w:r></w:p></w:neznamyObal>",
    ],
)
def test_pdf_ohlasi_kazdy_vynechany_obsah(tmp_path, capsys, xml):
    doc = _dokument("Text")
    _vlozit_xml(doc, xml.format(w=nsdecls("w")))
    vstup = tmp_path / "t.docx"
    doc.save(str(vstup))
    assert main(["pdf", str(vstup)]) == 3
    assert "POZOR: v PDF chybí" in capsys.readouterr().err
