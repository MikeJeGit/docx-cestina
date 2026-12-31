"""Jednoduchý převod DOCX do PDF bez Wordu a LibreOffice přes ReportLab.

Podporuje odstavce, tučné, kurzívu, odkazy, zarovnání, odsazení a automatické číslované
i odrážkové seznamy. Nepřibaluje žádná písma: používá buď písmo zadané přes `font_dir` /
`font_path`, nebo dostupné systémové TrueType písmo s podporou české diakritiky.

Omezení: tabulky, vložené obrázky a záhlaví/zápatí se nepřevádějí.
"""

from __future__ import annotations

import hashlib
import math
import re
import warnings
from dataclasses import dataclass
from pathlib import Path
from html import unescape
from xml.sax.saxutils import escape, quoteattr

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.text.hyperlink import Hyperlink
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from ._io import Upozorneni, je_stejny_soubor, otevri_docx, volna_cesta, zapis_bezpecne
from .cislovani import cele_cislo, hodnota_prvku, numpr_odstavce, rimske, viditelne_odstavce, viditelny_text

_ODKAZ_VEN = re.compile(r"(?:https?://|mailto:)", re.IGNORECASE)



@dataclass(frozen=True)
class SadaPisma:
    """Cesty k řezům TrueType písma pro ReportLab."""

    regular: Path
    bold: Path
    italic: Path
    bold_italic: Path


_SYSTEMOVE_KANDIDATY: tuple[tuple[str, str], ...] = (
    # macOS
    ("/System/Library/Fonts/Supplemental", "Georgia"),
    ("/System/Library/Fonts/Supplemental", "Times New Roman"),
    ("/System/Library/Fonts/Supplemental", "Arial"),
    # Linux
    ("/usr/share/fonts/truetype/dejavu", "DejaVuSerif"),
    ("/usr/share/fonts/truetype/liberation", "LiberationSerif"),
    ("/usr/share/fonts/truetype/dejavu", "DejaVuSans"),
    ("/usr/share/fonts/truetype/liberation", "LiberationSans"),
    ("/usr/share/fonts/TTF", "DejaVuSerif"),
    ("/usr/share/fonts/dejavu", "DejaVuSerif"),
    # Windows
    ("C:/Windows/Fonts", "georgia"),
    ("C:/Windows/Fonts", "times"),
    ("C:/Windows/Fonts", "arial"),
)


def _najdi_rez(adresar: Path, zaklad: str, vzory: tuple[str, ...]) -> Path | None:
    for vzor in vzory:
        kandidat = adresar / vzor.format(f=zaklad)
        if kandidat.is_file():
            return kandidat
    # Case-insensitive fallback
    if adresar.is_dir():
        mapovani = {p.name.lower(): p for p in adresar.iterdir() if p.is_file() and p.suffix.lower() == ".ttf"}
        for vzor in vzory:
            klic = vzor.format(f=zaklad).lower()
            if klic in mapovani:
                return mapovani[klic]
    return None


def _sada_ze_slozky(adresar: Path, rodina: str) -> SadaPisma | None:
    regular = _najdi_rez(
        adresar,
        rodina,
        ("{f}-Regular.ttf", "{f}-Medium.ttf", "{f}.ttf", "{f} Regular.ttf"),
    )
    if regular is None:
        return None
    bold = (
        _najdi_rez(
            adresar,
            rodina,
            ("{f}-Bold.ttf", "{f} Bold.ttf", "{f}bd.ttf", "{f}b.ttf"),
        )
        or regular
    )
    italic = (
        _najdi_rez(
            adresar,
            rodina,
            ("{f}-Italic.ttf", "{f}-MediumItalic.ttf", "{f} Italic.ttf", "{f}i.ttf", "{f}-Oblique.ttf"),
        )
        or regular
    )
    bold_italic = (
        _najdi_rez(
            adresar,
            rodina,
            (
                "{f}-BoldItalic.ttf",
                "{f} Bold Italic.ttf",
                "{f}bi.ttf",
                "{f}z.ttf",
                "{f}-BoldOblique.ttf",
            ),
        )
        or bold
    )
    return SadaPisma(regular=regular, bold=bold, italic=italic, bold_italic=bold_italic)


def _odhadni_rodinu_ve_slozce(adresar: Path) -> str | None:
    if not adresar.is_dir():
        return None
    ttf = sorted(p for p in adresar.iterdir() if p.is_file() and p.suffix.lower() == ".ttf")
    for p in ttf:
        stem = p.stem
        for suffix in ("-Regular", "-Medium", " Regular"):
            if stem.endswith(suffix):
                return stem[: -len(suffix)]
    return ttf[0].stem if ttf else None


def najdi_pismo(
    *,
    font_dir: str | Path | None = None,
    font_family: str | None = None,
    font_path: str | Path | None = None,
) -> SadaPisma:
    """Najde TrueType písmo (všechny dostupné řezy) ze zadané cesty, složky nebo systému."""
    if font_path is not None:
        p = Path(font_path).expanduser()
        if not p.is_file():
            raise FileNotFoundError(f"Soubor písma neexistuje: {p}")
        return SadaPisma(regular=p, bold=p, italic=p, bold_italic=p)

    if font_dir is not None:
        adresar = Path(font_dir).expanduser()
        if not adresar.is_dir():
            raise FileNotFoundError(f"Složka s písmy neexistuje: {adresar}")
        rodina = font_family or _odhadni_rodinu_ve_slozce(adresar)
        if rodina:
            sada = _sada_ze_slozky(adresar, rodina)
            if sada is not None:
                return sada
        raise FileNotFoundError(
            f"Ve složce {adresar} nebylo nalezeno TrueType písmo"
            + (f" rodiny „{font_family}“." if font_family else ".")
        )

    if font_family is not None:
        for system_dir, _ in _SYSTEMOVE_KANDIDATY:
            sada = _sada_ze_slozky(Path(system_dir), font_family)
            if sada is not None:
                return sada
        raise FileNotFoundError(
            f"Systémové TrueType písmo „{font_family}“ nebylo nalezeno. Zadejte --font-dir nebo --font."
        )

    for system_dir, rodina in _SYSTEMOVE_KANDIDATY:
        sada = _sada_ze_slozky(Path(system_dir), rodina)
        if sada is not None:
            return sada

    raise FileNotFoundError(
        "Nebylo nalezeno žádné systémové TrueType písmo s českou diakritikou. "
        "Zadejte složku s .ttf písmy přes --font-dir nebo soubor přes --font."
    )


# Obaly, které jen něco říkají o svém obsahu: pole, značky, formuláře a vložené sledované změny
_OBALY = {
    qn(f"w:{jmeno}")
    for jmeno in ("ins", "moveTo", "smartTag", "fldSimple", "sdt", "sdtContent", "customXml", "bdo", "dir")
}


def _odstavce_textu(rodic, doc):
    """Odstavce hlavního textu i z obalů, v pořadí dokumentu. Tabulky a textová pole vynechá."""
    for prvek in rodic:
        if prvek.tag == qn("w:p"):
            yield Paragraph(prvek, doc._body)
        elif prvek.tag in _OBALY:
            yield from _odstavce_textu(prvek, doc)


def _obsah_odstavce(rodic, paragraph):
    """Běhy a odkazy odstavce i z obalů, v pořadí dokumentu."""
    for prvek in rodic:
        if prvek.tag == qn("w:r"):
            yield Run(prvek, paragraph)
        elif prvek.tag == qn("w:hyperlink"):
            yield Hyperlink(prvek, paragraph)
        elif prvek.tag in _OBALY:
            yield from _obsah_odstavce(prvek, paragraph)


def _runs_html(paragraph) -> str:
    out: list[str] = []
    p_el = getattr(paragraph, "_p", None)
    for item in paragraph.iter_inner_content() if p_el is None else _obsah_odstavce(p_el, paragraph):
        if hasattr(item, "fragment"):  # odkaz; na `address` se ptát nejde, bez cíle v dokumentu spadne
            text = escape(viditelny_text(item._hyperlink) if p_el is not None else item.text)
            try:
                url = (item.address or "") + (f"#{item.fragment}" if item.fragment else "")
            except KeyError:  # odkaz, jehož adresa v dokumentu chybí
                url = ""
            if not _ODKAZ_VEN.match(url):  # odkaz uvnitř dokumentu v PDF nemá kam vést
                out.append(text.replace("\n", "<br/>"))
                continue
            out.append(f'<a href={quoteattr(url)} color="blue"><u>{text}</u></a>')
            continue
        t = escape(item.text).replace("\n", "<br/>")
        if item.bold:
            t = f"<b>{t}</b>"
        if item.italic:
            t = f"<i>{t}</i>"
        out.append(t)
    return "".join(out)


def _najdi_num(doc, nid: int):
    """Vrátí (w:num, jeho w:abstractNum) pro dané numId, nebo (None, None)."""
    try:
        el = doc.part.numbering_part.element
    except NotImplementedError:
        return None, None
    for num in el.findall(qn("w:num")):
        ref = num.find(qn("w:abstractNumId"))
        if num.get(qn("w:numId")) == str(nid) and ref is not None:
            for abstract_num in el.findall(qn("w:abstractNum")):
                if abstract_num.get(qn("w:abstractNumId")) == ref.get(qn("w:val")):
                    return num, abstract_num
            break
    return None, None


def _uroven(rodic, ilvl: int):
    for lvl in rodic.findall(qn("w:lvl")) if rodic is not None else ():
        if lvl.get(qn("w:ilvl")) == str(ilvl):
            return lvl
    return None


def _numbering_lvl(doc, nid: int, ilvl: int = 0):
    return _uroven(_najdi_num(doc, nid)[1], ilvl)


def _pismeno(n: int, velke: bool = False) -> str:
    """Písmeno jako ve Wordu: a až z, potom aa, bb, cc."""
    if not 1 <= n <= 780:
        return str(n)
    znak = chr(ord("a") + (n - 1) % 26) * ((n - 1) // 26 + 1)
    return znak.upper() if velke else znak


def _cislo_textem(n: int, fmt: str) -> str:
    if fmt == "upperRoman":
        return rimske(n)
    if fmt == "lowerRoman":
        return rimske(n).lower()
    if fmt in ("lowerLetter", "upperLetter"):
        return _pismeno(n, velke=fmt == "upperLetter")
    if fmt == "decimalZero":
        return f"{n:02d}"
    return str(n)


class _Cislovani:
    """Počítá čísla odstavců stejně jako Word, včetně vnořených úrovní."""

    def __init__(self, doc) -> None:
        self._doc = doc
        self._definice: dict[int, tuple] = {}
        self._stav: dict[object, dict[int, int]] = {}
        self._zahajene: set[tuple[int, int]] = set()

    def _uroven(self, nid: int, ilvl: int) -> tuple[str, str, int, bool]:
        """Vrátí (formát, vzor textu, první číslo, začít znovu) pro úroveň seznamu."""
        num, abstract_num = self._definice[nid]
        prepis = None
        for kandidat in num.findall(qn("w:lvlOverride")) if num is not None else ():
            if kandidat.get(qn("w:ilvl")) == str(ilvl):
                prepis = kandidat
        lvl = _uroven(prepis, ilvl)
        if lvl is None:
            lvl = _uroven(abstract_num, ilvl)
        fmt = hodnota_prvku(lvl, "w:numFmt") or "decimal"
        vzor = hodnota_prvku(lvl, "w:lvlText")
        if vzor is None:
            vzor = "\u2022" if fmt == "bullet" else f"%{ilvl + 1}."
        znovu = hodnota_prvku(prepis, "w:startOverride")
        return fmt, vzor, cele_cislo(znovu, cele_cislo(hodnota_prvku(lvl, "w:start"), 1)), znovu is not None

    def znacka(self, nid: int, ilvl: int) -> tuple[str, str]:
        """Posune počítadlo a vrátí (formát, text před odstavcem)."""
        if nid not in self._definice:
            self._definice[nid] = _najdi_num(self._doc, nid)
        abstract_num = self._definice[nid][1]
        # Seznamy se stejnou definicí ve Wordu číslují společně, pokud si neřeknou o nový začátek
        klic = ("num", nid) if abstract_num is None else ("abstract", abstract_num.get(qn("w:abstractNumId")))
        stav = self._stav.setdefault(klic, {})

        fmt, vzor, start, znovu = self._uroven(nid, ilvl)
        if fmt == "bullet":
            # Odrážky z písem Symbol a Wingdings leží v soukromé oblasti a jiné písmo je nemá
            je_soukroma = any("\ue000" <= znak <= "\uf8ff" for znak in vzor)
            return fmt, "\u2022" if je_soukroma or not vzor.strip() else vzor[:10]

        if ilvl not in stav or (znovu and (nid, ilvl) not in self._zahajene):
            stav[ilvl] = start
        else:
            stav[ilvl] += 1
        self._zahajene.add((nid, ilvl))
        for hlubsi in [u for u in stav if u > ilvl]:
            del stav[hlubsi]
        if fmt == "none":
            return fmt, ""

        def dosad(shoda: re.Match[str]) -> str:
            u = int(shoda.group(1)) - 1
            fmt_u, _, start_u, _ = self._uroven(nid, u)
            return _cislo_textem(stav.get(u, start_u), fmt_u)

        return fmt, re.sub(r"%([1-9])", dosad, vzor[:100])


def _co_v_pdf_chybi(doc, prevedene: list[tuple]) -> list[str]:
    telo = doc.element.body
    return [
        nazev
        for nazev, vyraz in (
            ("tabulky", ".//w:tbl"),
            ("obrázky nebo textová pole", ".//w:drawing | .//w:pict | .//w:object"),
            ("poznámky pod čarou", ".//w:footnoteReference | .//w:endnoteReference"),
            ("vzorce", ".//*[local-name()='oMath']"),
            ("zvláštní znaky (symboly)", ".//w:sym"),
            ("obsah vložený z jiného souboru", ".//w:altChunk"),
            ("zalomení stránky", ".//w:br[@w:type='page'] | .//w:pageBreakBefore"),
        )
        if telo.xpath(vyraz)
    ] + [
        nazev
        for nazev, chybi in (("záhlaví nebo zápatí", _ma_zahlavi(doc)), ("část textu", _chybi_text(doc, prevedene)))
        if chybi
    ]


def _bez_mezer(text: str) -> str:
    return "".join(text.split())


def _chybi_text(doc, prevedene: list[tuple]) -> bool:
    """Porovná text zapsaný do PDF s tím, co je v dokumentu vidět. Tabulky a rámečky se hlásí zvlášť."""
    if any(_bez_mezer(unescape(re.sub(r"<[^>]+>", "", obsah))) != _bez_mezer(text) for obsah, text in prevedene):
        return True
    v_textu = sum(
        1
        for p in viditelne_odstavce(doc.element.body)
        if viditelny_text(p).strip() and not any(True for _ in p.iterancestors(qn("w:tbl"), qn("w:p")))
    )
    return v_textu != sum(1 for _, text in prevedene if text.strip())


def _ma_zahlavi(doc) -> bool:
    return any(
        vztah.reltype.rpartition("/")[2] in ("header", "footer")
        and not vztah.is_external
        and any((t.text or "").strip() for t in vztah.target_part.element.iter(qn("w:t")))
        for vztah in doc.part.rels.values()
    )


def _mez(hodnota: float, dolni: float, horni: float) -> float:
    return max(dolni, min(horni, hodnota))


def _registruj_sadu(sada: SadaPisma) -> str:
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    otisk = hashlib.sha1(
        "|".join(str(p.resolve()) for p in (sada.regular, sada.bold, sada.italic, sada.bold_italic)).encode()
    ).hexdigest()[:10]
    rodina = f"DocxCestina_{otisk}"

    if rodina not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont(rodina, str(sada.regular)))
        pdfmetrics.registerFont(TTFont(f"{rodina}-B", str(sada.bold)))
        pdfmetrics.registerFont(TTFont(f"{rodina}-I", str(sada.italic)))
        pdfmetrics.registerFont(TTFont(f"{rodina}-BI", str(sada.bold_italic)))
        pdfmetrics.registerFontFamily(
            rodina,
            normal=rodina,
            bold=f"{rodina}-B",
            italic=f"{rodina}-I",
            boldItalic=f"{rodina}-BI",
        )
    return rodina


def preved_do_pdf(
    vstup: str | Path,
    vystup: str | Path | None = None,
    *,
    font_dir: str | Path | None = None,
    font_family: str | None = None,
    font_path: str | Path | None = None,
    velikost_pisma: float = 12.0,
    radkovani: float | None = None,
    okraj_cm: float = 2.5,
) -> Path:
    """Převede jednoduchý DOCX do PDF pomocí ReportLab a TrueType písma s češtinou.

    Co převod neumí (tabulky, obrázky), v PDF vynechá a upozorní na to varováním `Upozorneni`.
    Bez `vystup` vznikne vedle dokumentu nové PDF, existující se nepřepíše.
    """
    try:
        from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import cm
        from reportlab.pdfbase import pdfmetrics
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
    except ImportError as exc:
        raise ImportError(
            "Pro převod do PDF doinstalujte knihovnu reportlab: pip install reportlab"
        ) from exc

    src = Path(vstup)
    dst = volna_cesta(src.with_suffix(".pdf")) if vystup is None else Path(vystup)
    if je_stejny_soubor(dst, src):
        raise ValueError("Výstupní PDF nesmí přepsat vstupní soubor.")

    if not (math.isfinite(velikost_pisma) and 1 <= velikost_pisma <= 200):
        raise ValueError("Velikost písma musí být 1 až 200 bodů.")
    if radkovani is not None and not (math.isfinite(radkovani) and 0 < radkovani <= 500):
        raise ValueError("Řádkování musí být kladné číslo, nejvýš 500 bodů.")
    if not (math.isfinite(okraj_cm) and 0 <= okraj_cm <= 8):
        raise ValueError("Okraj musí být 0 až 8 cm.")
    efektivni_radkovani = (
        round(velikost_pisma * (15.5 / 12.0), 2) if radkovani is None else float(radkovani)
    )
    vychozi_odstup = round(velikost_pisma * 0.5, 2)
    vychozi_odsazeni_seznamu = round(velikost_pisma * 1.5, 2)

    sada = najdi_pismo(font_dir=font_dir, font_family=font_family, font_path=font_path)
    jmeno_pisma = _registruj_sadu(sada)

    zarovnani_mapa = {
        WD_ALIGN_PARAGRAPH.RIGHT: TA_RIGHT,
        WD_ALIGN_PARAGRAPH.CENTER: TA_CENTER,
        WD_ALIGN_PARAGRAPH.JUSTIFY: TA_JUSTIFY,
    }

    doc = otevri_docx(src)
    story = []
    cislovani = _Cislovani(doc)
    okraj = okraj_cm * cm
    sirka = A4[0] - 2 * okraj

    prevedene: list[tuple[str, str]] = []  # (zapsaný obsah, viditelný text), ke kontrole na konci
    for p in _odstavce_textu(doc.element.body, doc):
        text = viditelny_text(p._p)
        pf = p.paragraph_format
        # Rozměry z dokumentu se drží v mezích stránky, jinak by podvržená hodnota převod zasekla
        after = _mez(pf.space_after.pt if pf.space_after is not None else vychozi_odstup, 0, 300)
        before = _mez(pf.space_before.pt if pf.space_before is not None else 0, 0, 300)
        numpr = numpr_odstavce(p)
        ma_cislo = numpr is not None

        if not text.strip() and not ma_cislo:
            story.append(Spacer(1, velikost_pisma))
            continue

        vychozi_li = vychozi_odsazeni_seznamu * (numpr[1] + 1) if numpr is not None else 0
        li = _mez(pf.left_indent.pt if pf.left_indent is not None else vychozi_li, -okraj, sirka * 0.8)
        fi = pf.first_line_indent.pt if pf.first_line_indent is not None else 0
        fi = _mez(fi, -okraj - max(li, 0), sirka * 0.8 - max(li, 0))

        styl = ParagraphStyle(
            "docx_p",
            fontName=jmeno_pisma,
            fontSize=velikost_pisma,
            leading=efektivni_radkovani,
            alignment=zarovnani_mapa.get(p.alignment, TA_LEFT),
            spaceAfter=after,
            spaceBefore=before,
            leftIndent=li,
            firstLineIndent=fi,
            bulletIndent=vychozi_odsazeni_seznamu * numpr[1] if numpr is not None else 0,
            bulletFontName=jmeno_pisma,
            bulletFontSize=velikost_pisma,
            keepWithNext=1 if pf.keep_with_next else 0,
        )

        obsah = _runs_html(p)
        prevedene.append((obsah, text))
        if fi < 0 and "\t" in text:
            sirka_mezery = pdfmetrics.stringWidth("\u00a0", jmeno_pisma, velikost_pisma) or pdfmetrics.stringWidth(
                " ", jmeno_pisma, velikost_pisma
            )
            if not sirka_mezery > 0:
                sirka_mezery = velikost_pisma / 4
            sirka_pred = pdfmetrics.stringWidth(text.split("\t")[0], jmeno_pisma, velikost_pisma)
            pocet_mezer = min(500, max(1, int((li - sirka_pred) / sirka_mezery)))
            obsah = obsah.replace("\t", "\u00a0" * pocet_mezer, 1)

        if ma_cislo:
            fmt, znacka = cislovani.znacka(*numpr)
            if fmt == "bullet":
                story.append(Paragraph(obsah, styl, bulletText=znacka))
                continue
            if not znacka:
                story.append(Paragraph(obsah, styl))
                continue

            if p.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                styl.leftIndent = 0
                cislo_html = f"<b>{escape(znacka)}</b>" if p.runs and p.runs[0].bold else escape(znacka)
                story.append(Paragraph(f"{cislo_html} {obsah}".strip(), styl))
            else:
                story.append(Paragraph(obsah, styl, bulletText=znacka))
        else:
            story.append(Paragraph(obsah, styl))

    def sestav(cesta: str) -> None:
        SimpleDocTemplate(
            cesta,
            pagesize=A4,
            leftMargin=okraj,
            rightMargin=okraj,
            topMargin=okraj,
            bottomMargin=okraj,
        ).build(story)

    zapis_bezpecne(sestav, dst, prava_podle=src)
    chybi = _co_v_pdf_chybi(doc, prevedene)
    if chybi:
        warnings.warn(f"v PDF chybí, co převod neumí: {', '.join(chybi)}", Upozorneni, stacklevel=2)
    return dst
