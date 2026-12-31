"""Nastavení jazyka dokumentu DOCX (výchozí cs-CZ) pro kontrolu pravopisu ve Wordu."""

from __future__ import annotations

from pathlib import Path

from docx.document import Document as DocumentType
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from ._io import otevri_docx, uloz_bezpecne, vyres_vystupni_cestu


# Co smí podle schématu OOXML stát až za daným prvkem. Word pořadí prvků vyžaduje.
_ZA_LANG = ("eastAsianLayout", "specVanish", "oMath", "rPrChange")
_ZA_THEME_FONT_LANG = (
    "clrSchemeMapping",
    "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures",
    "forceUpgrade",
    "captions",
    "readModeInkLockDown",
    "smartTagType",
    "schemaLibrary",
    "shapeDefaults",
    "doNotEmbedSmartTags",
    "decimalSymbol",
    "listSeparator",
    "docId",
    "chartTrackingRefBased",
)


def _najdi_nebo_vytvor(rodic, tag: str, *, na_zacatek: bool = False, pred: tuple[str, ...] = ()):
    """Najde podřízený prvek, nebo ho založí: na začátku, před prvky `pred`, jinak na konci."""
    prvek = rodic.find(qn(tag))
    if prvek is not None:
        return prvek
    prvek = OxmlElement(tag)
    if na_zacatek:
        rodic.insert(0, prvek)
        return prvek
    for dalsi in rodic:
        if isinstance(dalsi.tag, str) and dalsi.tag.rpartition("}")[2] in pred:
            dalsi.addprevious(prvek)
            return prvek
    rodic.append(prvek)
    return prvek


def _nastav_lang_prvek(lang, jazyk: str, *, vsechny_atributy: bool = False) -> None:
    if vsechny_atributy:
        for attr in ("w:val", "w:eastAsia", "w:bidi"):
            lang.set(qn(attr), jazyk)
        return
    lang.set(qn("w:val"), jazyk)
    for attr in ("w:eastAsia", "w:bidi"):
        if lang.get(qn(attr)) is not None:
            lang.set(qn(attr), jazyk)


def _uprav_jazyk_v_prvku(element, jazyk: str) -> None:
    for lang in element.iter(qn("w:lang")):
        _nastav_lang_prvek(lang, jazyk)


def _uprav_poznamky(doc: DocumentType, jazyk: str) -> None:
    """Totéž v poznámkách pod čarou, vysvětlivkách a komentářích."""
    for vztah in doc.part.rels.values():
        if vztah.is_external or vztah.reltype.rpartition("/")[2] not in ("footnotes", "endnotes", "comments"):
            continue
        cast = vztah.target_part
        if isinstance(cast, XmlPart):
            _uprav_jazyk_v_prvku(cast.element, jazyk)
        elif b"lang" in cast.blob:
            koren = etree.fromstring(cast.blob, etree.XMLParser(resolve_entities=False))
            _uprav_jazyk_v_prvku(koren, jazyk)
            cast._blob = etree.tostring(koren, xml_declaration=True, encoding="UTF-8", standalone=True)


def nastav_cestinu(doc: DocumentType, jazyk: str = "cs-CZ") -> DocumentType:
    """Nastaví jazyk dokumentu (výchozí cs-CZ) v docDefaults, stylech, nastavení a bězích textu."""
    styles_el = doc.styles.element
    doc_defaults = _najdi_nebo_vytvor(styles_el, "w:docDefaults", na_zacatek=True)
    rpr_default = _najdi_nebo_vytvor(doc_defaults, "w:rPrDefault", na_zacatek=True)
    rpr = _najdi_nebo_vytvor(rpr_default, "w:rPr")
    lang = _najdi_nebo_vytvor(rpr, "w:lang", pred=_ZA_LANG)
    _nastav_lang_prvek(lang, jazyk, vsechny_atributy=True)

    for style in doc.styles:
        _uprav_jazyk_v_prvku(style.element, jazyk)

    settings_el = doc.settings.element
    tfl = _najdi_nebo_vytvor(settings_el, "w:themeFontLang", pred=_ZA_THEME_FONT_LANG)
    tfl.set(qn("w:val"), jazyk)

    _uprav_jazyk_v_prvku(doc.element.body, jazyk)

    _uprav_poznamky(doc, jazyk)

    for section in doc.sections:
        for part_attr in (
            "header",
            "footer",
            "first_page_header",
            "first_page_footer",
            "even_page_header",
            "even_page_footer",
        ):
            hf = getattr(section, part_attr, None)
            if hf is not None and not hf.is_linked_to_previous:
                _uprav_jazyk_v_prvku(hf._element, jazyk)

    doc.core_properties.language = jazyk
    return doc


cestina = nastav_cestinu


def nastav_cestinu_souboru(
    vstup: str | Path,
    vystup: str | Path | None = None,
    *,
    prepsat: bool = False,
    jazyk: str = "cs-CZ",
) -> Path:
    """Otevře DOCX, nastaví jazyk a uloží do nového souboru (nebo na místo při prepsat=True)."""
    src = Path(vstup)
    dst = vyres_vystupni_cestu(src, vystup, prepsat=prepsat, pripona="-cs")
    doc = otevri_docx(src)
    nastav_cestinu(doc, jazyk=jazyk)
    return uloz_bezpecne(doc, dst, prava_podle=src)
