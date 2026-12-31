"""Čeština (cs-CZ), automatické číslování, kontrola a PDF převod pro DOCX."""

from ._io import Upozorneni
from .cestina import cestina, nastav_cestinu, nastav_cestinu_souboru
from .cislovani import (
    novy_seznam,
    ocisluj,
    preved_cislovani,
    preved_cislovani_souboru,
    preved_natvrdo,
    zajisti_numbering,
)
from .lint import Nalez, lint, nevyplnena_mista, zkontroluj_dokument
from .pdf import najdi_pismo, preved_do_pdf

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "Nalez",
    "Upozorneni",
    "cestina",
    "lint",
    "najdi_pismo",
    "nastav_cestinu",
    "nastav_cestinu_souboru",
    "nevyplnena_mista",
    "novy_seznam",
    "ocisluj",
    "preved_cislovani",
    "preved_cislovani_souboru",
    "preved_do_pdf",
    "preved_natvrdo",
    "zajisti_numbering",
    "zkontroluj_dokument",
]
