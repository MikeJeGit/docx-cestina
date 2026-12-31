"""Hlídá, že návod v README jde projít krok za krokem (česky i anglicky)."""

from __future__ import annotations

import re
from pathlib import Path

KOREN = Path(__file__).resolve().parent.parent
README = (KOREN / "README.md").read_text(encoding="utf-8")
CESKY, ANGLICKY = README.split("## English Summary", 1)


def _bloky_prikazu(text: str) -> list[str]:
    return re.findall(r"```bash\n(.*?)```", text, flags=re.DOTALL)


def test_readme_instaluje_pytest_drive_nez_ho_pousti():
    for jazyk, text in (("česky", CESKY), ("anglicky", ANGLICKY)):
        prikazy = "\n".join(_bloky_prikazu(text))
        assert "pytest" in prikazy, jazyk
        # pytest je jen v doplňku [dev]; návod ho musí nainstalovat dřív, než radí testy pustit
        assert '.[dev]"' in prikazy, jazyk
        assert prikazy.index('.[dev]"') < prikazy.index("bin/pytest"), jazyk
        # mimo bloky příkazů se pytest spouštět neradí
        mimo_bloky = re.sub(r"```bash\n.*?```", "", text, flags=re.DOTALL)
        assert "bin/pytest" not in mimo_bloky, jazyk

    pyproject = (KOREN / "pyproject.toml").read_text(encoding="utf-8")
    dev = pyproject.split("dev = [", 1)[1].split("]", 1)[0]
    assert "pytest" in dev


def test_readme_rychly_start_je_cesky_i_anglicky_stejny():
    def rychly_start(text: str, nadpis: str) -> str:
        return _bloky_prikazu(text.split(nadpis, 1)[1])[0]

    cs = rychly_start(CESKY, "## Rychlý start")
    en = rychly_start(ANGLICKY, "### Quick Start")
    assert cs == en
    assert "examples/vytvor_ukazku.py" in cs
    assert (KOREN / "examples" / "vytvor_ukazku.py").is_file()
    for text in (CESKY, ANGLICKY):
        assert "Python 3.10" in text
    assert 'requires-python = ">=3.10"' in (KOREN / "pyproject.toml").read_text(encoding="utf-8")
