"""Automatické číslování odstavců v DOCX (nativní Word numbering přes w:numPr)."""

from __future__ import annotations

import re
import warnings
from collections.abc import Sequence
from dataclasses import dataclass, replace
from pathlib import Path

from docx.document import Document as DocumentType
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.parts.numbering import NumberingPart

from ._io import Upozorneni, otevri_docx, uloz_bezpecne, vyres_vystupni_cestu

# Zalomení řádku za číslem se za mezeru nepočítá, převod by ho smazal
VZOR_DECIMAL = re.compile(r"^(0|[1-9]\d{0,2})\.[^\S\n]+")
VZOR_ROMAN = re.compile(r"^([IVXLCDM]+)\.[^\S\n]+")
VZOR_LOWER_LETTER = re.compile(r"^([a-z])\)[^\S\n]+")

# „1. ledna 2026“, „15. 3. 2026“ i datum bez roku „28. 10. Den vzniku“
DATUM_ZACATEK = re.compile(
    r"^\d{1,2}\.\s+(?:\d{1,2}\.\s*\d{2,4}\b|(?:0?[1-9]|1[0-2])\.(?!\d)|"
    r"(?:ledna|února|března|dubna|května|června|července|srpna|září|října|listopadu|prosince)\b)",
    re.IGNORECASE,
)

_VYCHOZI_TEXT = {
    "decimal": "%1.",
    "upperRoman": "%1.",
    "lowerRoman": "%1.",
    "lowerLetter": "%1)",
    "upperLetter": "%1)",
    "bullet": "\u2022",
}

VZOR_LOWER_ROMAN = re.compile(r"^([ivxlcdm]+)\.[^\S\n]+")
VZOR_UPPER_LETTER = re.compile(r"^([A-Z])\)[^\S\n]+")

_VYCHOZI_VZOR = {
    "decimal": VZOR_DECIMAL,
    "upperRoman": VZOR_ROMAN,
    "lowerRoman": VZOR_LOWER_ROMAN,
    "lowerLetter": VZOR_LOWER_LETTER,
    "upperLetter": VZOR_UPPER_LETTER,
}

# Text, který ve výsledném dokumentu není vidět: smazaný sledovanou změnou nebo druhá, náhradní
# podoba téhož textového pole pro starší programy. Instrukce polí mají vlastní značku a nečtou se.
NEVIDITELNE = {
    qn("w:del"),
    qn("w:moveFrom"),
    qn("w:pPr"),
    qn("w:rPr"),
    "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback",
}
_ZNAKY = {
    qn("w:br"): "\n",
    qn("w:cr"): "\n",
    qn("w:tab"): "\t",
    qn("w:ptab"): "\t",
    qn("w:noBreakHyphen"): "-",
}


def viditelny_text(p_el) -> str:
    """Viditelný text odstavce i s odkazy, poli a vloženými změnami. Vnořené odstavce vynechá."""
    casti: list[str] = []

    def projdi(el) -> None:
        for child in el:
            if child.tag == qn("w:t"):
                casti.append(child.text or "")
            elif child.tag in _ZNAKY:
                casti.append(_ZNAKY[child.tag])
            elif child.tag != qn("w:p") and child.tag not in NEVIDITELNE:
                projdi(child)

    projdi(p_el)
    return "".join(casti)


def viditelne_odstavce(koren) -> list:
    """Všechny viditelné odstavce včetně tabulek a textových polí, v pořadí dokumentu."""
    nalezene: list = []

    def projdi(el) -> None:
        for child in el:
            if child.tag in NEVIDITELNE:
                continue
            if child.tag == qn("w:p"):
                nalezene.append(child)
            projdi(child)

    projdi(koren)
    return nalezene


def zajisti_numbering(doc: DocumentType):
    """Vrátí XML kořen word/numbering.xml; pokud v dokumentu chybí, vytvoří ho."""
    try:
        return doc.part.numbering_part.element
    except NotImplementedError:
        element = parse_xml(f"<w:numbering {nsdecls('w')}/>")
        part = NumberingPart(PackURI("/word/numbering.xml"), CT.WML_NUMBERING, element, doc.part.package)
        doc.part.relate_to(part, RT.NUMBERING)
        return doc.part.numbering_part.element


def novy_seznam(
    doc: DocumentType,
    fmt: str = "decimal",
    text: str | None = None,
    *,
    start: int = 1,
    zarovnani: str = "left",
    odsazeni_dxa: int = 0,
    prvni_radek_dxa: int = 0,
) -> int:
    """Vytvoří v dokumentu novou definici seznamu (abstractNum + num) a vrátí její numId."""
    numbering = zajisti_numbering(doc)
    lvl_text = _VYCHOZI_TEXT.get(fmt, "%1.") if text is None else text

    ids = [int(a.get(qn("w:abstractNumId"))) for a in numbering.findall(qn("w:abstractNum"))]
    aid = max(ids + [0]) + 1

    an = OxmlElement("w:abstractNum")
    an.set(qn("w:abstractNumId"), str(aid))

    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    for tag, val in (
        ("w:start", str(start)),
        ("w:numFmt", fmt),
        ("w:lvlText", lvl_text),
        ("w:lvlJc", zarovnani),
    ):
        el = OxmlElement(tag)
        el.set(qn("w:val"), val)
        lvl.append(el)

    ppr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(odsazeni_dxa))
    ind.set(qn("w:firstLine"), str(prvni_radek_dxa))
    ppr.append(ind)
    lvl.append(ppr)
    an.append(lvl)

    # Pořadí podle schématu: abstractNum, num a úplně na konci numIdMacAtCleanup
    konec = numbering.find(qn("w:numIdMacAtCleanup"))
    first_num = numbering.find(qn("w:num"))
    pred = first_num if first_num is not None else konec
    if pred is not None:
        pred.addprevious(an)
    else:
        numbering.append(an)

    nids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
    nid = max(nids + [0]) + 1

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(nid))
    ref = OxmlElement("w:abstractNumId")
    ref.set(qn("w:val"), str(aid))
    num.append(ref)
    if konec is not None:
        konec.addprevious(num)
    else:
        numbering.append(num)
    return nid


def ocisluj(paragraph, num_id: int, ilvl: int = 0) -> None:
    """Přiřadí odstavci automatické číslování Wordu (w:numPr)."""
    ppr = paragraph._p.get_or_add_pPr()
    old = ppr.find(qn("w:numPr"))
    if old is not None:
        ppr.remove(old)
    numpr = OxmlElement("w:numPr")
    ilvl_el = OxmlElement("w:ilvl")
    ilvl_el.set(qn("w:val"), str(ilvl))
    numpr.append(ilvl_el)
    numid_el = OxmlElement("w:numId")
    numid_el.set(qn("w:val"), str(num_id))
    numpr.append(numid_el)
    ppr._insert_numPr(numpr)


def hodnota_prvku(prvek, tag: str) -> str | None:
    nalezeny = prvek.find(qn(tag)) if prvek is not None else None
    return nalezeny.get(qn("w:val")) if nalezeny is not None else None


def cele_cislo(text: str | None, vychozi: int) -> int:
    """Číslo z dokumentu. Word čísluje od 0 do 32767, cokoli jiného je chyba nebo past."""
    if text is None or not re.fullmatch(r"\d{1,5}", text, re.ASCII) or int(text) > 32767:
        return vychozi
    return int(text)


def numpr_odstavce(paragraph) -> tuple[int, int] | None:
    """Vrátí (numId, úroveň) odstavce, i když číslování přichází ze stylu. `numId` 0 ho vypíná."""
    ppr_seznam = [paragraph._p.pPr]
    styl, videno = paragraph.style, set()
    while styl is not None and styl.style_id not in videno:
        videno.add(styl.style_id)
        ppr_seznam.append(styl.element.find(qn("w:pPr")))
        styl = styl.base_style
    ilvl = None
    for ppr in ppr_seznam:
        numpr = ppr.find(qn("w:numPr")) if ppr is not None else None
        if numpr is None:
            continue
        if ilvl is None:
            ilvl = hodnota_prvku(numpr, "w:ilvl")
        numid = hodnota_prvku(numpr, "w:numId")
        if numid is not None:
            nid = cele_cislo(numid, 0) if len(numid) <= 5 else 0
            return (nid, min(cele_cislo(ilvl, 0), 8)) if nid else None
    return None


def _ma_cislovani(paragraph) -> bool:
    return ma_numpr(paragraph._p) or numpr_odstavce(paragraph) is not None


def ma_numpr(p_el) -> bool:
    """Má odstavec sám automatické číslování? `numId` 0 ve Wordu znamená, že je vypnuté."""
    numpr = p_el.find(f"{qn('w:pPr')}/{qn('w:numPr')}")
    if numpr is None:
        return False
    numid = numpr.find(qn("w:numId"))
    return numid is None or numid.get(qn("w:val")) != "0"


_RIMSKE_HODNOTY = (
    (1000, "M"),
    (900, "CM"),
    (500, "D"),
    (400, "CD"),
    (100, "C"),
    (90, "XC"),
    (50, "L"),
    (40, "XL"),
    (10, "X"),
    (9, "IX"),
    (5, "V"),
    (4, "IV"),
    (1, "I"),
)


def rimske(n: int) -> str:
    """Římské číslo pro 1 až 3999, jinak obyčejné číslo."""
    if not 1 <= n <= 3999:
        return str(n)
    out = ""
    for hodnota, znak in _RIMSKE_HODNOTY:
        pocet, n = divmod(n, hodnota)
        out += znak * pocet
    return out


def _z_rimskych(text: str) -> int | None:
    """Hodnota římského čísla, nebo None, když tak žádné číslo zapsat nejde („IC“, „MMMMM“)."""
    if len(text) > 15:  # nejdelší je MMMDCCCLXXXVIII
        return None
    n, zbytek = 0, text
    for hodnota, znak in _RIMSKE_HODNOTY:
        while zbytek.startswith(znak):
            n += hodnota
            zbytek = zbytek[len(znak) :]
    return n if n and rimske(n) == text else None


@dataclass(frozen=True)
class Kandidat:
    """Odstavec, který začíná jako položka ručně psaného seznamu."""

    poradi: int  # kolikátý neprázdný odstavec to je
    hodnota: int
    zbytek: str  # text za číslem
    jiste_ne: bool = False  # datum, číslo v tabulce nebo ve sledované změně
    muze_byt_radova: bool = True  # za tečkou malé písmeno znamená „2. světová“, za závorkou ne
    pismeno_jmena: bool = False  # jediné římské písmeno, může to být iniciála („M. Novák“)

    @property
    def nejisty(self) -> bool:
        return self.pismeno_jmena or (self.muze_byt_radova and self.zbytek[:1].islower())

    @property
    def prvni_slovo(self) -> str:
        return self.zbytek.split(maxsplit=1)[0] if self.zbytek.strip() else ""


def _hodnota(fmt: str, znacka: str) -> int | None:
    if fmt in ("upperRoman", "lowerRoman"):
        return _z_rimskych(znacka.upper())
    if fmt in ("lowerLetter", "upperLetter"):
        return ord(znacka.lower()) - ord("a") + 1
    return int(znacka)


def kandidat(text: str, poradi: int, fmt: str = "decimal", *, ignorovat_data: bool = True) -> Kandidat | None:
    """Rozebere začátek odstavce, nebo vrátí None, když nezačíná číslem v daném formátu."""
    shoda = _VYCHOZI_VZOR[fmt].match(text)
    if not shoda:
        return None
    hodnota = _hodnota(fmt, shoda.group(1))
    if hodnota is None:
        return None
    return Kandidat(
        poradi=poradi,
        hodnota=hodnota,
        zbytek=text[shoda.end() :],
        jiste_ne=ignorovat_data and fmt == "decimal" and bool(DATUM_ZACATEK.match(text)),
        muze_byt_radova=fmt in ("decimal", "upperRoman"),
        pismeno_jmena=fmt in ("upperRoman", "lowerRoman") and len(shoda.group(1)) == 1,
    )


def _navazuje(prvni: Kandidat | None, druhy: Kandidat | None, *, hned: bool) -> bool:
    """Jsou to dvě po sobě jdoucí položky? Stejné první slovo znamená „1. etapa“, „2. etapa“."""
    return (
        prvni is not None
        and druhy is not None
        and not prvni.jiste_ne
        and not druhy.jiste_ne
        and druhy.hodnota == prvni.hodnota + 1
        and (not hned or druhy.poradi == prvni.poradi + 1)
        and prvni.prvni_slovo != druhy.prvni_slovo
    )


_MAX_OTEVRENYCH = 20
NEZNAME_CISLO = -1  # odstavec číslovaný už předtím Wordem
MAX_SEZNAMU = 3000


def rozdel_do_seznamu(kandidati: Sequence[Kandidat]) -> list[tuple[int, int] | None]:
    """Ke každému kandidátovi určí (kolikátý seznam, jeho první číslo), nebo None, když položkou není.

    Čísla mají po převodu vyjít stejně, jako byla napsaná. Jedinou výjimkou je jedno vynechané
    nebo zdvojené číslo uvnitř seznamu, to se srovná.
    """
    # „2. světová válka“ nebo „M. Novák“ projde, jen když vedle stojí předchozí nebo další položka.
    platny = []
    for i, k in enumerate(kandidati):
        pred = kandidati[i - 1] if i else None
        po = kandidati[i + 1] if i + 1 < len(kandidati) else None
        if k.jiste_ne:
            platny.append(False)
        elif not k.nejisty:
            platny.append(True)
        else:
            platny.append(
                _navazuje(pred, k, hned=not k.pismeno_jmena)
                or _navazuje(k, po, hned=not k.pismeno_jmena)
                or (_navazuje(pred, k, hned=False) and _navazuje(k, po, hned=False))
            )

    vysledek: list[tuple[int, int] | None] = []
    otevrene: list[list[int]] = []  # [kolikátý seznam, první číslo, poslední napsané číslo]
    vynechane: set[int] = set()  # čísla, která od poslední položky zůstala napsaná ručně
    pocet = 0
    for k, ok in zip(kandidati, platny):
        if not ok:
            vynechane.add(k.hodnota)
            vysledek.append(None)
            continue
        n = k.hodnota
        navazany = None
        if k.hodnota != 1:
            navazany = next((j for j in range(len(otevrene) - 1, -1, -1) if otevrene[j][2] == n - 1), None)
        if navazany is None and otevrene and not vynechane & {n - 1, NEZNAME_CISLO}:
            posledni = otevrene[-1][2]
            if n == posledni + 2 or (n == posledni and n != 1):
                navazany = len(otevrene) - 1
        if navazany is None:
            del otevrene[:-_MAX_OTEVRENYCH]
            otevrene.append([pocet, n, n])
            pocet += 1
        else:
            del otevrene[navazany + 1 :]
            otevrene[-1][2] = n
        vynechane.clear()
        vysledek.append((otevrene[-1][0], otevrene[-1][1]))
    return vysledek


_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_ZNAK_MISTO_PRVKU = {
    qn("w:tab"): "\t",
    qn("w:ptab"): "\t",
    qn("w:cr"): "\n",
    qn("w:noBreakHyphen"): "-",
}


# Prvky bez textu, které smí stát před ručním číslem. Cokoli jiného úvod odstavce ukončí.
_BEZ_TEXTU = {
    qn(f"w:{jmeno}")
    for jmeno in (
        "pPr",
        "proofErr",
        "bookmarkStart",
        "bookmarkEnd",
        "commentRangeStart",
        "commentRangeEnd",
        "permStart",
        "permEnd",
        "del",
        "moveFrom",
    )
}


def _uvodni_behy(paragraph) -> list:
    """Běžné běhy od začátku odstavce po první odkaz, pole, sledovanou změnu nebo jiný obsah.

    Do těch se nikdy nezasahuje, takže číslo schované v nich zůstane, jak je.
    """
    behy = []
    for prvek in paragraph._p:
        if prvek.tag == qn("w:r"):
            if prvek.find(qn("w:fldChar")) is not None:
                break
            behy.append(prvek)
        elif prvek.tag not in _BEZ_TEXTU:
            break
    return behy


def _textove_prvky(beh) -> list[tuple]:
    """Části běhu, které se čtou jako text: dvojice (prvek, jeho text).

    Obrázky, zalomení stránky, pole ani odkazy na poznámky sem nepatří, takže na ně
    odebrání ručního čísla nikdy nesáhne.
    """
    prvky = []
    for prvek in beh:
        if prvek.tag == qn("w:t"):
            prvky.append((prvek, prvek.text or ""))
        elif prvek.tag in _ZNAK_MISTO_PRVKU:
            prvky.append((prvek, _ZNAK_MISTO_PRVKU[prvek.tag]))
        elif prvek.tag == qn("w:br") and prvek.get(qn("w:type"), "textWrapping") == "textWrapping":
            prvky.append((prvek, "\n"))
    return prvky


def _odeber_zacatek(behy: list, delka: int) -> None:
    """Odebere z běhů prvních `delka` znaků textu a nic jiného."""
    zbyva = delka
    for beh in behy:
        for prvek, text in _textove_prvky(beh):
            if zbyva <= 0:
                return
            if prvek.tag != qn("w:t"):
                beh.remove(prvek)
                zbyva -= len(text)
                continue
            zbytek = text[zbyva:]
            zbyva -= len(text) - len(zbytek)
            if not zbytek:
                beh.remove(prvek)
                continue
            prvek.text = zbytek
            if zbytek != zbytek.strip():
                prvek.set(_XML_SPACE, "preserve")


def preved_natvrdo(
    doc: DocumentType,
    *,
    fmt: str = "decimal",
    text: str | None = None,
    ignorovat_data: bool = True,
    vzor: re.Pattern[str] | None = None,
) -> int:
    """Odstavce s ručně psaným číslem na začátku převede na automatický seznam. Vrátí počet.

    Každý seznam v dokumentu dostane vlastní číslování a začne číslem, kterým začínal. S vlastním
    `vzor` se čísla nečtou a všechny nalezené odstavce tvoří jeden seznam.
    """
    if vzor is None and fmt not in _VYCHOZI_VZOR:
        raise ValueError(f"Formát {fmt} neznám. Zadejte vlastní vzor, nebo jeden z: {', '.join(_VYCHOZI_VZOR)}")
    nalezene: list[tuple] = []  # (odstavec, úvodní běhy, délka čísla, kandidát)
    poradi = 0
    prevoditelne = {id(p._p): p for p in doc.paragraphs}
    for p_el in viditelne_odstavce(doc.element.body):
        cely = viditelny_text(p_el).lstrip("\n")
        if not cely.strip():
            continue
        poradi += 1
        paragraph = prevoditelne.get(id(p_el))
        behy = _uvodni_behy(paragraph) if paragraph is not None else []
        # Ruční číslo musí celé ležet v běžných bězích na začátku odstavce. Když je
        # schované v hypertextovém odkazu, odstavec se raději nechá být.
        uvod = "".join(cast for beh in behy for _, cast in _textove_prvky(beh))
        shoda = (vzor or _VYCHOZI_VZOR[fmt]).match(uvod)
        ocislovany = paragraph is not None and _ma_cislovani(paragraph)
        if vzor is not None:
            datum = ignorovat_data and fmt == "decimal" and DATUM_ZACATEK.match(cely)
            if shoda and not ocislovany and not datum:
                nalezene.append((paragraph, behy, shoda.end(), None))
            continue
        if ocislovany:
            k = Kandidat(poradi, NEZNAME_CISLO, "", jiste_ne=True)
        else:
            k = kandidat(cely, poradi, fmt, ignorovat_data=ignorovat_data)
            if k is not None and not shoda:
                # Číslo v tabulce, odkazu nebo sledované změně zůstane, ale řada s ním musí počítat
                k = replace(k, jiste_ne=True)
        if k is not None:
            nalezene.append((paragraph, behy, shoda.end() if shoda else 0, k))

    if vzor is not None:
        zarazeni: list[tuple[int, int] | None] = [(0, 1)] * len(nalezene)
    else:
        zarazeni = rozdel_do_seznamu([k for *_, k in nalezene])

    if len({misto[0] for misto in zarazeni if misto}) > MAX_SEZNAMU:
        raise ValueError(f"Dokument má přes {MAX_SEZNAMU} ručně číslovaných seznamů, takový nezpracuji.")

    seznamy: dict[int, int] = {}
    dalsi: dict[int, int] = {}
    zmenena: list[tuple[int, int]] = []
    pocet = 0
    for (paragraph, behy, delka, k), misto in zip(nalezene, zarazeni):
        if misto is None:
            continue
        seznam, start = misto
        if seznam not in seznamy:
            seznamy[seznam] = novy_seznam(doc, fmt=fmt, text=text, start=start)
            dalsi[seznam] = start
        if k is not None and k.hodnota != dalsi[seznam]:
            zmenena.append((k.hodnota, dalsi[seznam]))
        dalsi[seznam] += 1
        _odeber_zacatek(behy, delka)
        ocisluj(paragraph, seznamy[seznam])
        pocet += 1
    if zmenena:
        warnings.warn(
            "V číselné řadě něco chybělo nebo bylo dvakrát, proto se část čísel posunula: "
            f"odstavců {len(zmenena)}, první mělo pořadí {zmenena[0][0]} a teď má {zmenena[0][1]}. "
            "Zkontrolujte v textu odkazy jako „podle bodu 5“.",
            Upozorneni,
            stacklevel=2,
        )
    return pocet


preved_cislovani = preved_natvrdo


def preved_cislovani_souboru(
    vstup: str | Path,
    vystup: str | Path | None = None,
    *,
    prepsat: bool = False,
    fmt: str = "decimal",
    text: str | None = None,
    ignorovat_data: bool = True,
) -> tuple[Path, int]:
    """Otevře DOCX, převede ručně psané číslování na automatické a uloží do nového souboru."""
    src = Path(vstup)
    dst = vyres_vystupni_cestu(src, vystup, prepsat=prepsat, pripona="-cislovano")
    doc = otevri_docx(src)
    pocet = preved_natvrdo(doc, fmt=fmt, text=text, ignorovat_data=ignorovat_data)
    uloz_bezpecne(doc, dst, prava_podle=src)
    return dst, pocet
