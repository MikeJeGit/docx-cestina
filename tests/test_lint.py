"""Testy pro kontrolu (lint) českých DOCX dokumentů."""

from __future__ import annotations

import docx

from docx_cestina import nastav_cestinu, nevyplnena_mista, preved_natvrdo, zkontroluj_dokument


def test_nevyplnena_mista_detekce_a_vyjimky_podpisu():
    text = "\n".join(
        [
            "Smlouva byla uzavřena dne ___. ___. ______.",
            "Kupní cena ve výši Kč je splatná ihned.",
            "Údaj pro doplnění: {{jmeno}}.",
            "Chybí údaj: [DOPLNIT]",
            "V Praze dne ________",
            "________________________          ________________________",
            "za objednatele: ____________________",
        ]
    )
    chyby, pozor = nevyplnena_mista(text)
    assert len(chyby) == 4
    assert len(pozor) == 1
    assert "V Praze dne" in pozor[0]


def test_lint_spatny_dokument_hlasi_vsechny_chyby(tmp_path):
    spatny = tmp_path / "spatny.docx"
    doc = docx.Document()
    doc.add_paragraph("1. Schůze se koná v 16:15 \u2013 bez uvedení hod.")
    doc.add_paragraph("Poznámka s *hvězdičkou* a značkou [DOPLNIT].")
    doc.add_paragraph("Rozhodnutí nabylo účinnosti dne ___. ___. ______.")
    doc.save(str(spatny))

    nalezy = zkontroluj_dokument(spatny, ocekavane_pismo="Georgia")
    kody = {n.kod for n in nalezy}
    assert {"jazyk", "cislovani", "nevyplnene", "hvezdicka", "pomlcky", "cas_bez_hod"} <= kody
    chyby = [n for n in nalezy if n.uroven == "CHYBA"]
    assert len(chyby) >= 4


def test_lint_cisty_dokument_projde_bez_nalezu(tmp_path):
    dobry = tmp_path / "dobry.docx"
    doc = docx.Document()
    p1 = doc.add_paragraph("1. Schůze se koná dne 15. března 2026 v 16:15 hod. v Brně.")
    p2 = doc.add_paragraph("2. Zápis ověřil Jan Novák bez připomínek.")
    p3 = doc.add_paragraph("1. dubna 2026 nabývá usnesení účinnosti.")
    p4 = doc.add_paragraph("za spolek: ______________________")
    for p in (p1, p2, p3, p4):
        for r in p.runs:
            r.font.name = "Georgia"
    nastav_cestinu(doc)
    preved_natvrdo(doc)
    doc.save(str(dobry))

    nalezy = zkontroluj_dokument(dobry, ocekavane_pismo="Georgia")
    assert nalezy == []


def test_lint_vypnuti_pravidel_a_pismo(tmp_path):
    cesta = tmp_path / "typografie.docx"
    doc = docx.Document()
    p = doc.add_paragraph("Čas 14:00 \u2014 s pomlčkou.")
    p.runs[0].font.name = "Arial"
    nastav_cestinu(doc)
    doc.save(str(cesta))

    nalezy = zkontroluj_dokument(cesta, ocekavane_pismo="Georgia")
    assert {n.kod for n in nalezy} == {"pomlcky", "cas_bez_hod", "pismo"}

    bez = zkontroluj_dokument(
        cesta,
        ocekavane_pismo="Georgia",
        vypnuta_pravidla={"pomlcky", "cas_bez_hod", "pismo"},
    )
    assert bez == []


def test_lint_neplatny_soubor(tmp_path):
    rozbity = tmp_path / "rozbity.docx"
    rozbity.write_text("neni to zip", encoding="utf-8")
    nalezy = zkontroluj_dokument(rozbity)
    assert len(nalezy) == 1
    assert nalezy[0].uroven == "CHYBA"
    assert nalezy[0].kod == "soubor"
