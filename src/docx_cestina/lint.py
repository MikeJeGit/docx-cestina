"""Obecná kontrola českých dokumentů DOCX (jazyk, číslování, nevyplněná místa, typografie)."""

from __future__ import annotations

import posixpath
import re
import zipfile
from collections import Counter
from collections.abc import Collection
from dataclasses import asdict, dataclass
from pathlib import Path

from docx.oxml import parse_xml
from docx.oxml.ns import qn

from ._io import over_velikost_casti
from .cislovani import kandidat, ma_numpr, rozdel_do_seznamu, viditelne_odstavce, viditelny_text

POMLCKY_RE = re.compile("[\u2013\u2014]")
CAS_BEZ_HOD_RE = re.compile(r"\b\d{1,2}:\d{2}\b(?!\s*hod)")
HVEZDICKA_RE = re.compile(r"\*")

PODPIS_CARA = re.compile(r"^[\s_.…]*$")
PODPIS_STITEK = re.compile(r"^(?!.*\b(?:dne|moci|výši|Kč)\b)[^_.…:\d]{1,40}:[_.…\s]+$")
# Sousední opakování ve výrazu nesmějí brát stejné znaky, jinak čas roste s třetí mocninou délky.
PODPIS_DATUM = re.compile(
    r"^V\s+[^\s_.…{][^_…{]{0,40}?\s+dne[_.…\s]*(?:[^\W\d_]+\s+(?=20\d\d$))?(?:20\d\d)?$"
)

NEVYPLNENA_PRAVIDLA = (
    (re.compile(r"_{3,}"), "podtržítka „___“"),
    (re.compile(r"\{\{|\}\}"), "šablonová značka {{ }}"),
    (re.compile(r"\bdne\s*(?:_+|\.{2,}|…+|\.\s*\.)"), "prázdné datum „dne . .“"),
    (re.compile(r"\.{4,}|…{2,}"), "tečky místo údaje"),
    (re.compile(r"\?{2,}"), "otazníky místo údaje"),
    (
        re.compile(r"\b(?:ve výši|částku|částky|částce|úplatu|úplata|úplaty)\s+(?:Kč|korun)", re.IGNORECASE),
        "částka bez čísla",
    ),
)
DOPLNIT_RE = (re.compile(r"\[?(?<![^\W_])DOPLNIT(?![^\W_])\]?"), "značka DOPLNIT")

IGNOROVANA_PISMA = {"Symbol", "Wingdings", "Courier New"}


@dataclass(frozen=True)
class Nalez:
    """Jeden nález kontroly dokumentu."""

    uroven: str  # "CHYBA" nebo "POZOR"
    kod: str
    zprava: str
    ukazka: str = ""

    def to_dict(self) -> dict[str, str]:
        return asdict(self)

    def formatuj(self, cesta: str | Path | None = None) -> str:
        prefix = f"{self.uroven} [{self.kod}]"
        if cesta is not None:
            prefix = f"{prefix} {cesta}"
        if self.ukazka:
            return f"{prefix}: {self.zprava} ({self.ukazka})"
        return f"{prefix}: {self.zprava}"


def _vztahy(zf: zipfile.ZipFile, cast: str) -> list[tuple[str, str]]:
    """Dvojice (druh, cesta v archivu) všeho, na co se část dokumentu odkazuje."""
    slozka, jmeno = posixpath.split(cast)
    soubor = posixpath.join(slozka, "_rels", f"{jmeno}.rels")
    if soubor not in zf.namelist():
        return []
    return [
        (
            vztah.get("Type", "").rpartition("/")[2],
            posixpath.normpath(posixpath.join("/", slozka, vztah.get("Target", ""))).lstrip("/"),
        )
        for vztah in parse_xml(zf.read(soubor))
        if vztah.get("TargetMode") != "External"
    ]


def _prevazne_jiny_jazyk(koren, jazyk: str) -> str | None:
    """Jazyk, kterým je přímo v textu označená víc než polovina dokumentu, pokud to není `jazyk`."""
    celkem, jine = 0, Counter()
    for beh in koren.iter(qn("w:r")):
        delka = sum(len(t.text or "") for t in beh.findall(qn("w:t")))
        celkem += delka
        lang = beh.find(f"{qn('w:rPr')}/{qn('w:lang')}")
        kod = lang.get(qn("w:val")) if lang is not None else None
        if kod and kod.lower() != jazyk.lower():
            jine[kod] += delka
    if jine and sum(jine.values()) * 2 > celkem:
        return jine.most_common(1)[0][0]
    return None


def _rucni_cisla(odstavce: list[tuple], ignorovat_data: bool) -> list[str]:
    """Texty odstavců s ručním číslem. Rozhoduje stejné pravidlo jako při převodu číslování."""
    nalezene: dict[int, str] = {}
    for fmt in ("decimal", "upperRoman"):
        kandidati = []
        poradi = 0
        for p_el, text in odstavce:
            if not text.strip():
                continue
            poradi += 1
            if not ma_numpr(p_el):
                k = kandidat(text, poradi, fmt, ignorovat_data=ignorovat_data)
                if k is not None:
                    kandidati.append((k, text))
        for (k, text), misto in zip(kandidati, rozdel_do_seznamu([k for k, _ in kandidati])):
            if misto is not None:
                nalezene[k.poradi] = text
    return [nalezene[i] for i in sorted(nalezene)]


def _kontext(text: str, start: int, end: int, okoli: int = 25) -> str:
    vyrez = text[max(0, start - okoli) : end + okoli].replace("\n", " ").strip()
    return f"„…{vyrez}…“"


def nevyplnena_mista(text: str, *, doplnit: bool = True) -> tuple[list[str], list[str]]:
    """Najde nevyplněná místa po odstavcích.

    Vrací dvojici (chyby, upozorneni_datum_podpisu). Samotné podpisové čáry projdou.
    """
    chyby: list[str] = []
    pozor: list[str] = []
    pravidla = NEVYPLNENA_PRAVIDLA + ((DOPLNIT_RE,) if doplnit else ())

    for radek in text.splitlines():
        t = radek.strip()
        if not t or PODPIS_CARA.match(t) or PODPIS_STITEK.match(t):
            continue
        if PODPIS_DATUM.match(t):
            pozor.append(f"datum podpisu k ručnímu doplnění: „{t[:60]}“")
            continue
        for pattern, popis in pravidla:
            shoda = pattern.search(t)
            if shoda:
                vyrez = t[max(0, shoda.start() - 35) : shoda.end() + 35]
                chyby.append(f"{popis}: „…{vyrez}…“")
                break

    return chyby, pozor


def zkontroluj_dokument(
    cesta: str | Path,
    *,
    jazyk: str = "cs-CZ",
    ocekavane_pismo: str | None = None,
    vypnuta_pravidla: Collection[str] | None = None,
    ignorovat_data: bool = True,
) -> list[Nalez]:
    """Zkontroluje jeden DOCX soubor a vrátí seznam nálezů. Soubor nikdy nemění."""
    vypnuto = set(vypnuta_pravidla or ())
    nalezy: list[Nalez] = []

    try:
        with zipfile.ZipFile(cesta) as zf:
            over_velikost_casti(zf)
            hlavni = next((c for druh, c in _vztahy(zf, "") if druh == "officeDocument"), "word/document.xml")
            koren = parse_xml(zf.read(hlavni))
            styly, vedlejsi = None, []
            for druh, cast in dict.fromkeys(_vztahy(zf, hlavni)):
                if druh == "styles":
                    styly = parse_xml(zf.read(cast))
                elif druh in ("header", "footer", "footnotes", "endnotes"):
                    vedlejsi.append(parse_xml(zf.read(cast)))
        odstavce = [(p, viditelny_text(p).strip("\n")) for p in viditelne_odstavce(koren)]
        # Záhlaví, zápatí a poznámky se kontrolují na text, ručně psaná čísla v nich nevadí
        texty = [t for _, t in odstavce] + [viditelny_text(p) for k in vedlejsi for p in viditelne_odstavce(k)]
    except Exception as exc:
        return [Nalez("CHYBA", "soubor", f"soubor nelze otevřít jako platný DOCX: {exc}")]

    dd = styly.find(qn("w:docDefaults")) if styly is not None else None

    if "jazyk" not in vypnuto:
        lang = dd.find(f"{qn('w:rPrDefault')}/{qn('w:rPr')}/{qn('w:lang')}") if dd is not None else None
        if lang is None or lang.get(qn("w:val")) != jazyk:
            nalezy.append(
                Nalez(
                    "CHYBA",
                    "jazyk",
                    f"jazyk {jazyk} chybí v docDefaults (opravte příkazem `docx-cestina cestina`)",
                )
            )
        elif jiny := _prevazne_jiny_jazyk(koren, jazyk):
            nalezy.append(
                Nalez(
                    "CHYBA",
                    "jazyk",
                    f"většina textu je přímo označená jako {jiny} (opravte příkazem `docx-cestina cestina`)",
                )
            )

    if "cislovani" not in vypnuto:
        telo = koren.find(qn("w:body"))
        v_textu = [(p, t) for p, t in odstavce if p.getparent() is telo]
        jinde = [(p, t) for p, t in odstavce if p.getparent() is not telo]
        natvrdo = _rucni_cisla(v_textu, ignorovat_data)
        if natvrdo:
            nalezy.append(
                Nalez(
                    "CHYBA",
                    "cislovani",
                    f"ručně psaná čísla bez automatického číslování ({len(natvrdo)} odst.)",
                    f"např. „{natvrdo[0][:45]}“",
                )
            )
        natvrdo = _rucni_cisla(jinde, ignorovat_data)
        if natvrdo:
            nalezy.append(
                Nalez(
                    "POZOR",
                    "cislovani",
                    f"ručně psaná čísla v tabulce nebo rámečku, převod je nechává být ({len(natvrdo)} odst.)",
                    f"např. „{natvrdo[0][:45]}“",
                )
            )

    text = "\n".join(texty)

    if "nevyplnene" not in vypnuto or "podpis_datum" not in vypnuto:
        chyby_mist, pozor_datum = nevyplnena_mista(text, doplnit=True)
        if "nevyplnene" not in vypnuto:
            for msg in chyby_mist[:10]:
                nalezy.append(Nalez("CHYBA", "nevyplnene", f"nevyplněné místo, {msg}"))
        if "podpis_datum" not in vypnuto:
            for msg in pozor_datum[:5]:
                nalezy.append(Nalez("POZOR", "podpis_datum", msg))

    if "hvezdicka" not in vypnuto:
        shoda = HVEZDICKA_RE.search(text)
        if shoda:
            nalezy.append(
                Nalez(
                    "CHYBA",
                    "hvezdicka",
                    "literální hvězdička v textu (možná nepřevedený Markdown)",
                    _kontext(text, shoda.start(), shoda.end()),
                )
            )

    if "pomlcky" not in vypnuto:
        shoda = POMLCKY_RE.search(text)
        if shoda:
            nalezy.append(
                Nalez(
                    "POZOR",
                    "pomlcky",
                    "em/en pomlčka (U+2013/U+2014) v textu",
                    _kontext(text, shoda.start(), shoda.end()),
                )
            )

    if "cas_bez_hod" not in vypnuto:
        shoda = CAS_BEZ_HOD_RE.search(text)
        if shoda:
            nalezy.append(
                Nalez(
                    "POZOR",
                    "cas_bez_hod",
                    "čas bez „hod.“ (např. „16:15 hod.“)",
                    _kontext(text, shoda.start(), shoda.end()),
                )
            )

    if ocekavane_pismo and "pismo" not in vypnuto:
        pisma = {
            rfonts.get(qn(atribut))
            for cast in (koren, dd)
            if cast is not None
            for rfonts in cast.iter(qn("w:rFonts"))
            for atribut in ("w:ascii", "w:hAnsi")
        } - IGNOROVANA_PISMA - {None, ""}
        cizi = sorted(f for f in pisma if ocekavane_pismo.lower() not in f.lower())
        if cizi:
            nalezy.append(
                Nalez(
                    "POZOR",
                    "pismo",
                    f"nalezeno jiné písmo ({', '.join(cizi)}), očekáváno {ocekavane_pismo}",
                )
            )

    return nalezy


lint = zkontroluj_dokument
