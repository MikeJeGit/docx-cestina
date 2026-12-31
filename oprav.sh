#!/bin/sh
# Opraví jeden dokument bez znalosti Pythonu: sh oprav.sh dokument.docx
# Při prvním spuštění si do složky .venv stáhne, co potřebuje. Původní dokument nemění.
set -eu
slozka="$(cd "$(dirname "$0")" && pwd)"
if [ $# -ne 1 ]; then
    echo "Napište: sh oprav.sh, mezeru, a do okna přetáhněte dokument .docx" >&2
    exit 2
fi
program="$slozka/.venv/bin/docx-cestina"
if [ ! -x "$program" ]; then
    python=""
    for jmeno in python3 python3.14 python3.13 python3.12 python3.11 python3.10; do
        if "$jmeno" -c 'import sys; sys.exit(sys.version_info < (3, 10))' >/dev/null 2>&1; then
            python="$jmeno"
            break
        fi
    done
    if [ -z "$python" ]; then
        echo "Chybí Python 3.10 nebo novější. Stáhněte ho z https://www.python.org/downloads/ a zkuste to znovu." >&2
        exit 1
    fi
    echo "První spuštění, chvíli to potrvá..."
    "$python" -m venv "$slozka/.venv"
    "$slozka/.venv/bin/python" -m pip install --quiet --disable-pip-version-check "$slozka"
fi
"$program" uprav -- "$1"
