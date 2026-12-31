"""Spuštění CLI přes `python -m docx_cestina`."""

import sys

from .cli import main

if __name__ == "__main__":
    sys.exit(main())
