![docx čeština: word si myslí, že píšu anglicky. Generujete DOCX přes AI? Word vám nejspíš podtrhá skoro celý český text.](docs/hlavicka.png)

# Čeština pro Word (docx-cestina)

<!-- HVEZDY odznak cs docx-cestina -->
<!-- /HVEZDY -->

**Otevřená alternativa k ruční opravě jazyka a číslování ve Wordu: češtinu i číslování spraví jedním příkazem.**

Word přestane červeně podtrhávat český text a z ručně napsaných „1.“, „2.“ bude opravdové číslování.

[Česky](#příběh) | [English](#english-summary)

## Příběh

**Co mě sralo.** Vyrobíte dokument v Pythonu nebo přes AI, otevřete ho a Word podtrhá celý text, protože si myslí, že je anglicky. Nový soubor z knihovny `python-docx` má totiž nastavenou angličtinu (`en-US`, ověřeno 25. 12. 2026 na verzi 1.2.0). A ručně napsané „1.“, „2.“ se při první úpravě rozsype. Obojí jde ve Wordu spravit, ale ručně.

**Co jsem s tím udělal.** Napsal jsem si nástroj, který v dokumentu nastaví češtinu a z ručních čísel udělá číslování Wordu.

**Co z toho máte vy.** Stáhnete si ho zadarmo. Vedle dokumentu vznikne opravená kopie, kterou Word kontroluje česky a která se při úpravách čísluje sama. Datum „1. ledna 2026“ ani „2. světová válka“ na začátku odstavce se za seznam nepovažuje.

![Vlevo dokument s česky psanými slovy podtrženými červeně a ručními čísly 1, 2, 3, 5, 6, 7. Po příkazu docx-cestina uprav je vpravo dokument bez podtržení, očíslovaný 1 až 6.](docs/ukazka.gif)

![Smyšlený zápis ze schůze s českým číslováním a diakritikou](docs/snimek.png)

## Spuštění na Macu, když neprogramujete

1. Nahoře na stránce klikněte na zelené **Code**, pak **Download ZIP**, a stažený soubor rozbalte.
2. Otevřete Terminál (najdete ho přes Spotlight) a napište `sh` a mezeru.
3. Do okna přetáhněte soubor `oprav.sh` z rozbalené složky a za něj svůj dokument `.docx`. Stiskněte Enter.

Vedle dokumentu se objeví kopie s koncovkou `-upraveno`. Poprvé to potřebuje internet, stáhnou se dvě knihovny. Dokument zůstává u vás v počítači. Když v Macu chybí Python, skript napíše, odkud ho stáhnout.

## Co umí

- **Čeština** v celém dokumentu: text, tabulky, záhlaví, zápatí, poznámky pod čarou i styly.
- **Číslování:** ručně psaná čísla v textu převede na automatická. Každý seznam začne číslem, kterým začínal. Data, řadové číslovky a iniciály („M. Novák“) nechá být.
- **Kontrola (`lint`)** dokument nemění a najde, co jste zapomněli: `___`, `{{ }}`, `dne . .`, `DOPLNIT`, částku bez čísla, hvězdičky z Markdownu, dlouhé pomlčky nebo čas bez „hod.“.
- **PDF (`pdf`)** z jednoduchého dokumentu, bez Wordu a LibreOffice. Když v PDF něco chybí, třeba tabulka, příkaz to řekne a vrátí kód 3.

Původní soubor se nepřepíše, dokud si o to neřeknete volbou `--in-place`. Když už kopie s daným jménem existuje, nová dostane číslo.

## Srovnání s ruční opravou ve Wordu

Placenou službu, která by dělala přesně tohle, jsem nenašel. Proto srovnávám s tím, co byste jinak dělali ručně.

| | Čeština pro Word | Ručně ve Wordu |
|---|---|---|
| Navíc u nás | Jeden příkaz nastaví češtinu v celém dokumentu a hodí se do skriptu | Jazyk se nastavuje [pro vybraný text](https://support.microsoft.com/en-us/word/check-spelling-and-grammar-in-a-different-language) |
| Navíc u nás | Najde nevyplněná místa a ručně psaná čísla | Procházíte dokument očima |
| Stejné | Čeština pro kontrolu pravopisu a číslování, které se samo přepočítá | [Totéž](https://support.microsoft.com/cs-cz/word/define-new-bullets-numbers-and-multilevel-lists) |
| Tady zatím zaostáváme | Převádí jen jednoduché číslování v hlavním textu, tabulky a vnořené seznamy nechává být | [Víceúrovňové seznamy](https://support.microsoft.com/cs-cz/word/define-new-bullets-numbers-and-multilevel-lists) a výsledek rovnou vidíte |
| Tady zatím zaostáváme | PDF jen z textu a seznamů, bez tabulek, obrázků a záhlaví | PDF i ze složitě vysázeného dokumentu |

Kde za Wordem zaostáváme, to se dá změnit: kód je tady na GitHubu. Napište do [Issues](https://github.com/MikeJeGit/docx-cestina/issues), nebo rovnou pošlete úpravu.

Postupy ve Wordu jsou z podpory Microsoftu, ověřené 24. 12. 2026.

## Rychlý start

Potřebujete Python 3.10 nebo novější (`python3 --version`).

```bash
git clone https://github.com/MikeJeGit/docx-cestina.git && cd docx-cestina
python3 -m venv .venv && .venv/bin/pip install -e ".[pdf]"
.venv/bin/python examples/vytvor_ukazku.py ukazka.docx --pdf ukazka.pdf
.venv/bin/docx-cestina lint ukazka.docx --pismo Georgia
```

Na vlastním dokumentu:

```bash
.venv/bin/docx-cestina uprav dokument.docx      # čeština i číslování, vznikne dokument-upraveno.docx
.venv/bin/docx-cestina cestina dokument.docx    # jen čeština, vznikne dokument-cs.docx
.venv/bin/docx-cestina cislovani dokument.docx  # jen číslování, vznikne dokument-cislovano.docx
.venv/bin/docx-cestina lint dokument.docx       # kontrola, při chybě vrátí kód 1
.venv/bin/docx-cestina pdf dokument.docx        # jednoduché PDF
```

Jméno výstupu určíte přes `-o`. Soubor, který tak výslovně zadáte, se přepíše. Další volby vypíše `docx-cestina uprav --help`.

### Z Pythonu

```python
import docx
from docx_cestina import nastav_cestinu, novy_seznam, ocisluj, preved_natvrdo, zkontroluj_dokument

doc = docx.Document()
doc.add_paragraph("1. První bod smlouvy")
doc.add_paragraph("2. Druhý bod smlouvy")

nastav_cestinu(doc)
preved_natvrdo(doc)

# Vlastní seznam s římskými číslicemi
rimsky = novy_seznam(doc, fmt="upperRoman", text="%1.")
p = doc.add_paragraph("Závěrečná ustanovení")
ocisluj(p, rimsky)

doc.save("smlouva.docx")
nalezy = zkontroluj_dokument("smlouva.docx")
```

## Co hlídá kontrola

| Kód | Úroveň | Co hlídá |
|---|---|---|
| `jazyk` | CHYBA | Dokument nemá nastavenou češtinu, nebo je většina textu označená jiným jazykem |
| `cislovani` | CHYBA | Ručně psaná čísla (`1. `, `I. `); v tabulkách a rámečcích jen POZOR |
| `nevyplnene` | CHYBA | Nevyplněná místa (`___`, `{{ }}`, `dne . .`, `....`, `??`, `ve výši Kč`, `DOPLNIT`) |
| `hvezdicka` | CHYBA | Znak `*` v textu, často nepřevedený Markdown |
| `podpis_datum` | POZOR | Prázdné datum u podpisu (`V Praze dne ____`) |
| `pomlcky` | POZOR | Dlouhé pomlčky (`U+2013`, `U+2014`) |
| `cas_bez_hod` | POZOR | Čas ve tvaru `16:15` bez `hod.` |
| `pismo` | POZOR | Jiné písmo než zadané přes `--pismo` |

Pravidlo vypnete přes `--bez KOD`, třeba `--bez pomlcky`.

## Než to pustíte na důležitý dokument

- Když v ruční řadě jedno číslo chybí (3, 5) nebo je dvakrát, řada se srovná a příkaz to ohlásí. Odkazy v textu typu „podle bodu 5“ nepřepisuje, projděte je.
- Češtinu dostane i cizojazyčná citace, kterou jste si schválně označili třeba jako angličtinu.
- Úprava ruší platnost elektronického podpisu vloženého v dokumentu. S `--in-place` se na Macu ztratí i štítky z Finderu.
- Dokument s více než 50 MB textu po rozbalení se odmítne, je to ochrana proti souborům vyrobeným na zahlcení počítače. Kdo zpracovává cizí soubory na serveru, ať přidá vlastní limit času a paměti.
- Kontrola písma (`--pismo`) nevidí písmo, které si dokument bere z motivu Wordu.
- PDF potřebuje písmo `.ttf` s českými znaky, ze systému nebo přes `--font-dir` a `--font`.

## Co Mike plánuje, až bude čas (nebo jej předběhněte)

- **Tabulky a vnořené seznamy:** ručně psaná čísla v nich dnes kontrola jen ohlásí, převod je zatím neumí.
- **Tabulky, obrázky a záhlaví v PDF:** dnes se vynechají a příkaz na to upozorní.
- **Cizí jazyk v citacích:** dnes se přepne na češtinu všechno, chybí volba, která ho nechá být.
- **Spuštění přetažením na Windows:** `oprav.sh` je pro Mac, na Windows jde zatím jen postup přes Python a vyzkoušený tam není.

Chcete něco z toho dřív? Pošlete úpravu, nebo napište do [Issues](https://github.com/MikeJeGit/docx-cestina/issues).

## Kontrola nové verze

Knihovna ani běžné příkazy na internet nechodí. Na novou verzi se zeptáte GitHubu sami:

```bash
.venv/bin/docx-cestina zkontroluj-verzi
```

Nic nestahuje, jen odpoví, a ptá se nejvýš jednou za 24 hodin. Výsledek si pamatuje v `~/.cache/docx-cestina/`. Připomínku při běžných příkazech zapne proměnná `KONTROLA_VERZE=1` nebo soubor `~/.config/docx-cestina/config.json` s obsahem `{"kontrola_verze": true}`, hodnoty `0` a `false` kontrolu vypnou úplně.

## Jak přispět

Chyby a nápady pište do Issues, úpravy posílejte jako Pull Request. Ke každé opravě přidejte test se smyšleným dokumentem, bez skutečných osobních údajů.

```bash
.venv/bin/pip install -e ".[dev]"
.venv/bin/pytest -v
```

## Licence

Kód je pod licencí [MIT](LICENSE). Závislosti: `python-docx` (MIT) a s ním `lxml` (BSD-3-Clause), pro PDF navíc `reportlab` (BSD-3-Clause). Žádné písmo se nepřibaluje.

## Dejte hvězdičku

Jestli vám to ušetřilo čas nebo nervy, dejte tomu hvězdičku, tlačítko Star je nahoře na stránce. Poznám podle ní, že to někdo používá, a ostatní projekt snáz najdou.

<!-- HVEZDY graf cs docx-cestina -->
<!-- /HVEZDY -->

---

## English Summary

![Czech for DOCX: Word thinks I'm writing English. Generating Czech DOCX with AI? Word will likely underline most of it.](docs/hlavicka-en.png)

<!-- HVEZDY odznak en docx-cestina -->
<!-- /HVEZDY -->

**An open alternative to fixing the language and numbering by hand in Word: one command takes care of both.**

Word stops underlining your Czech text in red, and hand-typed "1.", "2." become real numbering.

### The story

**What pissed me off.** You generate a document in Python or with AI, open it, and Word underlines the whole text because it thinks it is English. A new file from the `python-docx` library is set to `en-US` (checked on 25 December 2026 with version 1.2.0). And hand-typed "1.", "2." falls apart with the first edit. Word can fix both, but only by hand.

**What I did about it.** I wrote a tool that marks the document as Czech and turns typed numbers into Word numbering.

**What you get.** A free download. It writes a fixed copy next to your document, and Word spell-checks that copy in Czech and renumbers it as you edit. A paragraph starting with a date ("1. ledna 2026") or an ordinal ("2. světová válka") is not mistaken for a list.

![On the left, a Czech document with red spelling underlines and hand-typed numbers 1, 2, 3, 5, 6, 7. After running docx-cestina uprav, the copy on the right has no underlines and is numbered 1 to 6.](docs/ukazka-en.gif)

The document in the pictures is Czech on purpose. The command prints its messages in Czech.

![Made-up minutes in Czech with English labels: a date left as typed, real Word numbering and a list with letters](docs/snimek-en.png)

### Running it on a Mac if you don't write code

1. Click the green **Code** button at the top of the page, then **Download ZIP**, and unzip the file.
2. Open Terminal (Spotlight finds it) and type `sh` and a space.
3. Drag `oprav.sh` from the unzipped folder into the window, then your `.docx` file, and press Enter.

The fixed copy appears next to your document with `-upraveno` in its name. The first run needs the internet to download two libraries. Your document stays on your computer. If Python is missing, the script tells you where to get it.

### What it does

- **Czech everywhere** in the document: text, tables, headers, footers, footnotes and styles.
- **Numbering:** typed numbers in the main text become automatic. Every list starts with the number it started with. Dates, ordinals and initials ("M. Novák") are left alone.
- **`lint`** never changes the file and finds what you forgot: `___`, `{{ }}`, `DOPLNIT` (Czech for "fill in"), a missing amount, Markdown asterisks, long dashes.
- **`pdf`** makes a PDF from a simple document without Word or LibreOffice, tells you when something, such as a table, was left out, and exits with code 3.

The original is never overwritten unless you ask for it with `--in-place`. If a copy with the same name already exists, the new one gets a number.

### Compared with fixing it by hand in Word

I found no paid service that does exactly this, so the comparison is with the manual work.

| | docx-cestina | By hand in Word |
|---|---|---|
| Extra here | One command sets Czech in the whole document and fits into a script | You set the language [for the selected text](https://support.microsoft.com/en-us/word/check-spelling-and-grammar-in-a-different-language) |
| Extra here | Finds blanks and hand-typed numbers | You read through the document |
| Same | Czech spell-checking and numbering that updates itself | [The same](https://support.microsoft.com/cs-cz/word/define-new-bullets-numbers-and-multilevel-lists) |
| Where we still lag behind | Simple numbering in the main text only, no tables or nested lists | [Multilevel lists](https://support.microsoft.com/cs-cz/word/define-new-bullets-numbers-and-multilevel-lists), and you see the result right away |
| Where we still lag behind | PDF with text and lists only, no tables, images or headers | PDF from complex layouts too |

None of that is set in stone, the code is right here. Tell me [in Issues](https://github.com/MikeJeGit/docx-cestina/issues) or send a change. The Word column comes from Microsoft's support pages, checked on 24 December 2026.

### Quick Start

You need Python 3.10 or newer (`python3 --version`).

```bash
git clone https://github.com/MikeJeGit/docx-cestina.git && cd docx-cestina
python3 -m venv .venv && .venv/bin/pip install -e ".[pdf]"
.venv/bin/python examples/vytvor_ukazku.py ukazka.docx --pdf ukazka.pdf
.venv/bin/docx-cestina lint ukazka.docx --pismo Georgia
```

On your own document (`uprav` means fix, `cestina` sets the language only, `cislovani` the numbering only):

```bash
.venv/bin/docx-cestina uprav dokument.docx
```

### Before you run it on something important

- If a typed sequence skips one number (3, 5) or repeats it, the list is evened out and the command says so. References in the text such as "see point 5" are not rewritten, so check them.
- A quote you deliberately marked as English becomes Czech too.
- Editing breaks an electronic signature embedded in the document. With `--in-place`, Finder tags on a Mac are lost.
- Documents with more than 50 MB of unpacked text are refused, to stop files built to choke your computer. If you process strangers' files on a server, add your own time and memory limits.

### What Mike plans when he finds the time (or beat him to it)

- **Tables and nested lists:** `lint` reports typed numbers there, but the conversion can't handle them yet.
- **Tables, images and headers in PDF:** left out today, with a warning.
- **Foreign-language quotes:** everything switches to Czech today; an option to keep them is missing.
- **Drag and drop on Windows:** `oprav.sh` is for the Mac. On Windows only the Python route is available, and I haven't tested it there.

Want one of these sooner? Send a change or write [in Issues](https://github.com/MikeJeGit/docx-cestina/issues).

### Version check

The library and the everyday commands never go online. `docx-cestina zkontroluj-verzi` asks GitHub for the latest release, at most once every 24 hours, and downloads nothing.

### Contributing

Issues and pull requests are welcome. Add a test with a made-up document to every fix.

```bash
.venv/bin/pip install -e ".[dev]"
.venv/bin/pytest -v
```

[MIT License](LICENSE). Dependencies: `python-docx` (MIT) with `lxml` (BSD-3-Clause), and `reportlab` (BSD-3-Clause) for PDF. No fonts are bundled.

### Give it a star

If this saved you some time or nerves, give it a star, the button is at the top of the page. It tells me somebody uses it, and it helps others find the project.

<!-- HVEZDY graf en docx-cestina -->
<!-- /HVEZDY -->

<sub>Projekt není nijak spojený s Microsoftem a názvy Microsoft a Word patří svému vlastníkovi. This project is not affiliated with Microsoft; the names Microsoft and Word belong to their owner.</sub>
