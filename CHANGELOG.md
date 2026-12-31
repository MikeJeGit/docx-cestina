# Changelog

Všechny významné změny v tomto projektu jsou zapsané v tomto souboru.

## [0.1.0] - 2026-12-31

První veřejná verze.

### Ochrana dokumentů
- Původní soubor se bez `--in-place` nepřepíše ani přes `-o` s jinou velikostí písmen v názvu nebo přes odkaz.
- Bez `-o` se nepřepíše ani dřívější kopie nebo PDF téhož jména, nový soubor dostane číslo.
- DOCX i PDF se nejdřív celé zapíšou stranou a teprve potom nahradí cíl. Při chybě zůstane původní soubor celý.
- `--in-place` na symbolický odkaz upraví dokument, na který odkaz ukazuje.
- Dokument po rozbalení větší než 500 MB (text nad 50 MB) nebo archiv, který o své velikosti lže, se odmítne.

### Přidáno
- Srovnání s ruční opravou ve Wordu v README, i s tím, co u nás chybí.
- Nastavení českého jazyka (`cs-CZ`) v `docDefaults`, stylech, textu, záhlaví, zápatí a poznámkách i ve vlastnostech dokumentu DOCX.
- Převod ručně psaných čísel odstavců na nativní Word číslování (`w:numPr`) včetně automatického vytvoření `word/numbering.xml`. Každý seznam má vlastní číslování; data, řadové číslovky a iniciály zůstanou, jak jsou.
- Kontrola viditelného textu (`lint`) na jazyk, ruční číslování, nevyplněná místa, hvězdičky, em/en pomlčky, formát času a jednotnost písma.
- Volitelný převod jednoduchých DOCX dokumentů do PDF přes ReportLab s použitím systémových nebo uživatelských TrueType písem; řádkování se automaticky přizpůsobuje velikosti písma (`--velikost`). Na vynechaný obsah převod upozorní.
- Kontrola nové verze na GitHubu jen z příkazové řádky (`docx-cestina zkontroluj-verzi`, volitelná připomínka vypnutá ve výchozím stavu; import a knihovna nikdy nevolají síť).
- Ukázková animace (`docs/ukazka.gif`) v README (CS i EN).
- CLI příkaz `docx-cestina`, ukázkový skript `examples/vytvor_ukazku.py` a skript `oprav.sh` pro spuštění bez programování.
