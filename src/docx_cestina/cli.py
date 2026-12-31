"""Příkazová řádka pro docx-cestina."""

from __future__ import annotations

import argparse
import json
import sys
import warnings
from collections.abc import Sequence
from pathlib import Path

from . import __version__
from ._io import Upozorneni, otevri_docx, uloz_bezpecne, vyres_vystupni_cestu
from .cestina import nastav_cestinu, nastav_cestinu_souboru
from .cislovani import preved_cislovani_souboru, preved_natvrdo
from .lint import zkontroluj_dokument
from .pdf import preved_do_pdf


KOD_NEUPLNE_PDF = 3  # PDF vzniklo, ale něco z dokumentu v něm chybí


def _pridej_vystupni_volby(parser: argparse.ArgumentParser) -> None:
    skupina = parser.add_mutually_exclusive_group()
    skupina.add_argument(
        "-o",
        "--output",
        dest="vystup",
        help="Cesta k výstupnímu souboru DOCX (bez volby se vytvoří nový soubor vedle vstupního).",
    )
    skupina.add_argument(
        "-i",
        "--in-place",
        action="store_true",
        dest="prepsat",
        help="Přepsat původní soubor na místě. Bez této volby se původní soubor nikdy nepřepisuje.",
    )


def _over_vstup(cesta: str) -> None:
    """Ověří, že vstup existuje a je to soubor DOCX, jinak vyhodí chybu s českou zprávou."""
    soubor = Path(cesta)
    if not soubor.exists():
        raise FileNotFoundError(f"Soubor neexistuje: {cesta}")
    if not soubor.is_file():
        raise ValueError(f"Není to soubor (čekám dokument DOCX): {cesta}")


def _sestav_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docx-cestina",
        description="Čeština (cs-CZ), automatické číslování, kontrola a jednoduchý PDF převod pro DOCX.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="prikaz", required=True)

    p_cs = sub.add_parser("cestina", help="Nastaví dokumentu český pravopis (cs-CZ).")
    p_cs.add_argument("vstup", help="Vstupní soubor DOCX.")
    _pridej_vystupni_volby(p_cs)
    p_cs.add_argument("--jazyk", default="cs-CZ", help="Kód jazyka (výchozí: cs-CZ).")

    p_cis = sub.add_parser("cislovani", help="Převede ručně psaná čísla odstavců na automatické číslování Wordu.")
    p_cis.add_argument("vstup", help="Vstupní soubor DOCX.")
    _pridej_vystupni_volby(p_cis)
    p_cis.add_argument(
        "--format",
        dest="fmt",
        default="decimal",
        choices=("decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"),
        help="Formát číslování (výchozí: decimal).",
    )
    p_cis.add_argument(
        "--zahrnout-data",
        action="store_true",
        help="Nepřeskakovat odstavce začínající českým datem (např. „1. ledna 2026“).",
    )

    p_uprav = sub.add_parser("uprav", help="Nastaví češtinu i automatické číslování v jednom kroku.")
    p_uprav.add_argument("vstup", help="Vstupní soubor DOCX.")
    _pridej_vystupni_volby(p_uprav)
    p_uprav.add_argument("--jazyk", default="cs-CZ", help="Kód jazyka (výchozí: cs-CZ).")
    p_uprav.add_argument(
        "--format",
        dest="fmt",
        default="decimal",
        choices=("decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"),
        help="Formát číslování (výchozí: decimal).",
    )
    p_uprav.add_argument(
        "--zahrnout-data",
        action="store_true",
        help="Nepřeskakovat odstavce začínající českým datem.",
    )

    p_lint = sub.add_parser("lint", help="Zkontroluje DOCX (jazyk, číslování, prázdná místa, typografie).")
    p_lint.add_argument("vstupy", nargs="+", help="Jeden nebo více souborů DOCX.")
    p_lint.add_argument("--jazyk", default="cs-CZ", help="Očekávaný kód jazyka (výchozí: cs-CZ).")
    p_lint.add_argument("--pismo", default=None, help="Volitelně kontrolovat očekávané písmo (např. Georgia).")
    p_lint.add_argument(
        "--bez",
        action="append",
        default=[],
        metavar="KOD",
        help="Vypnout konkrétní pravidlo (např. pomlcky, cas_bez_hod). Lze zadat vícekrát.",
    )
    p_lint.add_argument("--strict", action="store_true", help="Vrátit návratový kód 1 i při upozornění (POZOR).")
    p_lint.add_argument("--json", action="store_true", dest="jako_json", help="Vypsat výsledek jako JSON.")

    p_pdf = sub.add_parser("pdf", help="Převede jednoduchý DOCX do PDF přes ReportLab.")
    p_pdf.add_argument("vstup", help="Vstupní soubor DOCX.")
    p_pdf.add_argument("-o", "--output", dest="vystup", help="Výstupní soubor PDF (výchozí: stejný název s .pdf).")
    p_pdf.add_argument("--font-dir", help="Složka s TrueType písmy (.ttf).")
    p_pdf.add_argument("--font-family", help="Název rodiny písma (např. Georgia, DejaVuSerif, LiberationSerif).")
    p_pdf.add_argument("--font", dest="font_path", help="Cesta ke konkrétnímu souboru .ttf.")
    p_pdf.add_argument("--velikost", type=float, default=12.0, help="Velikost písma v bodech (výchozí: 12.0).")

    p_ver = sub.add_parser("zkontroluj-verzi", help="Zkontroluje, zda na GitHubu vyšla novější verze.")
    p_ver.add_argument("--json", action="store_true", dest="jako_json", help="Vypsat výsledek jako JSON.")

    return parser


def _proved(args: argparse.Namespace) -> int:
    """Provede příkaz nad dokumentem a vrátí návratový kód."""
    rc = 0
    if args.prikaz != "lint":
        _over_vstup(args.vstup)

    if args.prikaz == "cestina":
        cil = nastav_cestinu_souboru(args.vstup, args.vystup, prepsat=args.prepsat, jazyk=args.jazyk)
        print(f"{args.jazyk}: {cil}")

    elif args.prikaz == "cislovani":
        cil, pocet = preved_cislovani_souboru(
            args.vstup,
            args.vystup,
            prepsat=args.prepsat,
            fmt=args.fmt,
            ignorovat_data=not args.zahrnout_data,
        )
        print(f"Převedeno {pocet} odstavců: {cil}")

    elif args.prikaz == "uprav":
        src = Path(args.vstup)
        dst = vyres_vystupni_cestu(src, args.vystup, prepsat=args.prepsat, pripona="-upraveno")
        doc = otevri_docx(src)
        nastav_cestinu(doc, jazyk=args.jazyk)
        pocet = preved_natvrdo(doc, fmt=args.fmt, ignorovat_data=not args.zahrnout_data)
        uloz_bezpecne(doc, dst, prava_podle=src)
        print(f"{args.jazyk}, převedeno {pocet} odstavců: {dst}")

    elif args.prikaz == "lint":
        vysledky_json: dict[str, list[dict[str, str]]] = {}
        for cesta in args.vstupy:
            nalezy = zkontroluj_dokument(
                cesta,
                jazyk=args.jazyk,
                ocekavane_pismo=args.pismo,
                vypnuta_pravidla=args.bez,
            )
            vysledky_json[cesta] = [n.to_dict() for n in nalezy]
            for n in nalezy:
                if n.uroven == "CHYBA" or (args.strict and n.uroven == "POZOR"):
                    rc = 1
                if not args.jako_json:
                    print(n.formatuj(cesta))
        if args.jako_json:
            print(json.dumps(vysledky_json, ensure_ascii=False, indent=2))
        elif rc == 0 and all(not v for v in vysledky_json.values()):
            print("OK: bez nálezů.")

    elif args.prikaz == "pdf":
        cil = preved_do_pdf(
            args.vstup,
            args.vystup,
            font_dir=args.font_dir,
            font_family=args.font_family,
            font_path=args.font_path,
            velikost_pisma=args.velikost,
        )
        print(f"PDF: {cil}")
    return rc


def main(argv: Sequence[str] | None = None) -> int:
    parser = _sestav_parser()
    args = parser.parse_args(argv)

    if args.prikaz == "zkontroluj-verzi":
        from .verze import je_povolena, zkontroluj_verzi

        vypadky: list[bool] = []
        vysledek = zkontroluj_verzi(__version__, pri_vypadku=lambda: vypadky.append(True))
        if args.jako_json:
            payload = (
                {
                    "aktualni": vysledek.aktualni,
                    "nova": vysledek.nova,
                    "novejsi": True,
                    "odkaz": vysledek.odkaz,
                    "aktualizace": vysledek.aktualizace,
                }
                if vysledek is not None
                else {"aktualni": __version__, "nova": None, "novejsi": False}
            )
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            return 0
        if vysledek is not None:
            print(vysledek.zprava())
        elif not je_povolena(vychozi=True):
            print("Kontrola verze je vypnutá (KONTROLA_VERZE=0 nebo config.json).")
        elif vypadky:
            print("Nepodařilo se to ověřit, GitHub neodpověděl. Zkuste to později.")
        else:
            print(f"Novější verzi jsem na GitHubu nenašel, máte {__version__}.")
        return 0

    pripominka = None
    if not getattr(args, "jako_json", False):
        from .verze import spust_pripominku_na_pozadi

        pripominka = spust_pripominku_na_pozadi(__version__)

    rc = 0
    try:
        with warnings.catch_warnings(record=True) as zachycena:
            warnings.simplefilter("always", Upozorneni)
            rc = _proved(args)
        for u in zachycena:
            if issubclass(u.category, Upozorneni):
                print(f"POZOR: {u.message}", file=sys.stderr)
                if args.prikaz == "pdf":
                    rc = KOD_NEUPLNE_PDF
    except (FileNotFoundError, ValueError, ImportError, OSError) as exc:
        print(f"Chyba: {exc}", file=sys.stderr)
        rc = 1
    except Exception as exc:
        # Poškozený nebo podvržený dokument: uživatel má dostat větu, ne výpis chyby Pythonu.
        print(
            f"Chyba: soubor se nepodařilo zpracovat, nejspíš to není platný dokument DOCX "
            f"({type(exc).__name__}: {exc})",
            file=sys.stderr,
        )
        rc = 1
    finally:
        if pripominka is not None:
            pripominka.join(timeout=3.2)

    return rc


if __name__ == "__main__":
    sys.exit(main())
