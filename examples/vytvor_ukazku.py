"""Ukázkový skript: vytvoří smyšlený český DOCX, opraví jazyk i číslování, zkontroluje ho a vyexportuje PDF."""

from __future__ import annotations

import argparse
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from docx_cestina import (
    nastav_cestinu,
    novy_seznam,
    ocisluj,
    preved_do_pdf,
    preved_natvrdo,
    zkontroluj_dokument,
)


def vytvor_ukazkovy_dokument(vystup_docx: Path, vystup_pdf: Path | None = None) -> tuple[Path, Path | None]:
    doc = docx.Document()

    nadpis = doc.add_paragraph()
    nadpis.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_nadpis = nadpis.add_run("ZÁPIS ZE SCHŮZE SPOLKU PŘÁTEL TURISTIKY")
    r_nadpis.bold = True
    r_nadpis.font.name = "Georgia"
    r_nadpis.font.size = Pt(14)

    podnadpis = doc.add_paragraph()
    podnadpis.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_pod = podnadpis.add_run("konané dne 15. března 2026 v 16:30 hod. v Brně")
    r_pod.italic = True
    r_pod.font.name = "Georgia"

    uvod = doc.add_paragraph(
        "1. března 2026 byla rozeslána pozvánka všem členům. "
        "Schůze projednala plán jarních výletů a hospodaření za uplynulý rok."
    )
    uvod.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for r in uvod.runs:
        r.font.name = "Georgia"

    # Ručně napsané číslování, které převedeme na automatický seznam Wordu
    body = [
        "1. Zahájení schůze a kontrola usnášeníschopnosti: přítomno 18 ze 24 členů.",
        "2. Schválení trasy jarního pochodu přes Moravský kras s odjezdem v 08:15 hod.",
        "3. Údržba turistického značení na trase Skalní mlýn, Macocha a Sloup.",
        "4. Zpráva pokladníka: zůstatek pokladny činí 24 500 Kč, příspěvky jsou uhrazeny.",
    ]
    for text in body:
        p = doc.add_paragraph(text)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for r in p.runs:
            r.font.name = "Georgia"

    # Programově přidaný seznam s malými písmeny
    podnadpis_ukoly = doc.add_paragraph()
    r_u = podnadpis_ukoly.add_run("Přijatá usnesení:")
    r_u.bold = True
    r_u.font.name = "Georgia"

    pismena = novy_seznam(doc, fmt="lowerLetter", text="%1)")
    for text in (
        "Jana Dvořáková zajistí rezervaci autobusu nejpozději do 30. března 2026.",
        "Petr Svoboda připraví mapové podklady a rozpis občerstvení.",
        "Další členská schůze se uskuteční dne 12. října 2026 v 17:00 hod.",
    ):
        p = doc.add_paragraph(text)
        ocisluj(p, pismena)
        for r in p.runs:
            r.font.name = "Georgia"

    # Římsky číslovaný závěrečný oddíl
    rimsky = novy_seznam(doc, fmt="upperRoman", text="%1.")
    zaver_h = doc.add_paragraph()
    zaver_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_z = zaver_h.add_run("Závěr a podpisy")
    r_z.bold = True
    r_z.font.name = "Georgia"
    ocisluj(zaver_h, rimsky)

    zaver = doc.add_paragraph("Zápis byl ověřen bez připomínek. Příliš žluťoučký kůň úpěl ďábelské ódy.")
    for r in zaver.runs:
        r.font.name = "Georgia"

    podpis = doc.add_paragraph("za výbor spolku: __________________________")
    podpis.paragraph_format.space_before = Pt(18)
    for r in podpis.runs:
        r.font.name = "Georgia"

    nastav_cestinu(doc)
    pocet = preved_natvrdo(doc)
    assert pocet == 4, f"Očekávány 4 převedené odstavce, bylo {pocet}"

    vystup_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(vystup_docx))

    nalezy = zkontroluj_dokument(vystup_docx, ocekavane_pismo="Georgia")
    assert not nalezy, f"Ukázkový dokument nemá mít žádné nálezy: {nalezy}"

    pdf_cil = None
    if vystup_pdf is not None:
        pdf_cil = preved_do_pdf(vystup_docx, vystup_pdf)
    return vystup_docx, pdf_cil


def main() -> None:
    parser = argparse.ArgumentParser(description="Vytvoří smyšlený ukázkový DOCX a volitelně PDF.")
    parser.add_argument("vystup_docx", type=Path, help="Cesta k výstupnímu souboru DOCX.")
    parser.add_argument("--pdf", type=Path, default=None, help="Volitelná cesta k výstupnímu PDF.")
    args = parser.parse_args()
    docx_cesta, pdf_cesta = vytvor_ukazkovy_dokument(args.vystup_docx, args.pdf)
    print(f"DOCX: {docx_cesta}")
    if pdf_cesta:
        print(f"PDF: {pdf_cesta}")


if __name__ == "__main__":
    main()
