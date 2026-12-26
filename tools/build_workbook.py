# ============================================================================
# Remez for Excel
# File: build_workbook.py
# Author: Angel Hernandez (me@angelhernandezm.com)
# Description:
# Builds Remez.xlsm, or puts changed VBA into the one that is there.
#
# License: MIT
# ============================================================================
#
# MIT License
#
# Copyright (c) 2026 Angel Hernandez
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to deal
# in the Software without restriction, including without limitation the rights
# to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
# copies of the Software, and to permit persons to whom the Software is
# furnished to do so, subject to the following conditions:
#
# The above copyright notice and this permission notice shall be included in all
# copies or substantial portions of the Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
# SOFTWARE.
# ============================================================================

"""Build Remez.xlsm from the VBA in src/ and the texts in a checkout of the Python Remez.

    pip install flask anthropic xlsxwriter
    python tools/build_workbook.py --remez ../Remez

Leave out --remez to put changed VBA into the workbook that is already there.
Everything countable is worked out by the Python Remez's own code, so both apps agree.
"""

import argparse
import json
import re
import sqlite3
import sys
import tempfile
import unicodedata
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import xlsxwriter

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import vba_project  # noqa: E402

PAGE, CARD, INK, SOFT, LINE, BLUE, WASH = "#F7F8FB", "#FFFFFF", "#1B2133", "#5A637A", "#D9DEEA", "#23408E", "#E6EBF8"
CELL_LIMIT = 32767
MODULES = [("RemezData", "module"), ("RemezRefs", "module"), ("RemezLibrary", "module"), ("RemezGematria", "module"),
           ("RemezTools", "module"), ("RemezMeridian", "module"), ("RemezHistory", "module"), ("RemezMain", "module"),
           ("CDict", "class"), ("CLink", "class"), ("CPage", "class"), ("frmRemez", "form")]
SUFFIX = {"module": ".bas", "class": ".cls", "form": ".frm", "workbook": ".cls", "sheet": ".cls"}


# The data sheets -------------------------------------------------------------------------

def key(book, chapter, verse):
    """Pack a verse's place into one number, as VerseKey does in RemezData.bas.

    Args:
        book: The book's number, from 0.
        chapter: The chapter.
        verse: The verse.

    Returns:
        The verse key.
    """
    return book * 1_000_000 + chapter * 1000 + verse


def data_sheets(db):
    """Collect the content of the hidden sheets. Each one is read by RemezData.bas or by the lookup that needs it.

    Args:
        db: The Python Remez's database.

    Returns:
        A dict from each sheet's name, without data_, to its rows.
    """
    from remez import books, gematria
    from remez.build import DATA, VERSIONS

    # Runs a query and returns its rows as tuples.
    rows = lambda sql, *values: [tuple(r) for r in db.execute(sql, values)]  # noqa: E731
    sheets, place = {}, {}
    sheets["Versions"] = [(code, name, note) for code, name, _lang, note in VERSIONS]

    aliases = defaultdict(list)
    for alias, name in books._LOOKUP.items():
        aliases[name].append(alias)
    sources = {b: " ".join(filter(None, rest)) for b, *rest in
               rows("SELECT book, source, note FROM book_sources WHERE version = 'ETH'")}
    sheets["Books"] = [(i, name, "|" + "|".join(aliases[name]) + "|", sources.get(i, ""))
                       for i, name in enumerate(books.NAMES)]

    for code, *_ in VERSIONS:
        out = []
        for verse_id, book, chapter, verse, text, numbered in rows(
                "SELECT id, book, chapter, verse, text, numbered FROM verses WHERE version = ? "
                "ORDER BY book, chapter, verse", code):
            out.append((key(book, chapter, verse), text) + (() if numbered else ("p",)))
            place[verse_id] = len(out)
        sheets[code] = out

    sheets["Words"] = vocabulary(rows)
    numbers = defaultdict(dict)
    for value, code, verse_id, phrase in rows(
            "SELECT n.value, v.version, v.id, min(n.phrase) FROM numbers n JOIN verses v ON v.id = n.verse_id "
            "GROUP BY n.value, v.id ORDER BY n.value"):
        assert not set(":|") & set(phrase), phrase
        numbers[value, code][place[verse_id]] = phrase
    sheets["Numbers"] = [(str(value), code, "|".join(f"{r}:{p}" for r, p in sorted(found.items())))
                         for (value, code), found in numbers.items()]
    sheets["Meanings"] = [(n["number"], n["theme"], n["in_text"], n["tradition"], "|".join(n["verses"]))
                          for n in json.loads((DATA / "numbers.json").read_text(encoding="utf-8"))]

    sheets["Hebrew"] = [(w, value, uses, key(*first)) for w, value, uses, *first in rows(
        "SELECT h.word, h.value, h.uses, v.book, v.chapter, v.verse FROM hebrew_words h "
        "JOIN verses v ON v.id = h.first_verse ORDER BY h.uses DESC, h.word")]

    links = defaultdict(list)
    for row in rows("SELECT * FROM cross_references"):
        start, first, last = key(*row[0:3]), key(*row[3:6]), key(*row[6:9])
        links[start].append(f"{first}{'' if last == first else f'-{last}'}:{row[9]}")
    sheets["Links"] = [(start, "|".join(found)) for start, found in sorted(links.items())]

    sheets["Fold"] = folding(gematria)
    sheets["Prompt"] = [((ROOT / "src" / "prompt.txt").read_text(encoding="utf-8").strip(),)]
    sheets["Tools"] = tools()
    for name, content in sheets.items():
        longest = max(len(str(cell)) for row in content for cell in row)
        assert longest <= CELL_LIMIT, f"{name} has a cell of {longest} characters"
    return sheets


def tools():
    """Describe the lookups that the AI can ask for, as Meridian's RegisterTool wants them.

    Returns:
        A list of names, descriptions and JSON Schemas.
    """
    shared = {"REFERENCE": {"type": "string", "description": "One reference, such as John 3:16, Genesis 1:1-2:3, Psalms 23 or 1 Enoch 10."},
              "VERSION": {"type": "string", "enum": ["KJV", "ETH"], "description": "Version code. Default KJV."}}
    out = []
    for tool in json.loads((ROOT / "src" / "tools.json").read_text(encoding="utf-8")):
        properties = {name: shared[given] if isinstance(given, str) else given for name, given in tool["properties"].items()}
        schema = {"type": "object", "properties": properties, "required": tool["required"], "additionalProperties": False}
        out.append((tool["name"], tool["description"], json.dumps(schema, ensure_ascii=False)))
    return out


def vocabulary(rows):
    """List every word with its stem, and how many verses of each English version use it.

    Args:
        rows: A function that runs a query and returns its rows.

    Returns:
        A list of words, stems, and verses in the KJV and in the ETH.
    """
    counts = defaultdict(lambda: [0, 0])
    for version, word, verses in rows("SELECT version, word, verses FROM words"):
        counts[word][version == "ETH"] = verses
    searched = set()
    for (text,) in rows("SELECT text FROM verses WHERE version <> 'WLC'"):
        searched.update(re.findall(r"[^\W_]+", text.lower()))
    memory = sqlite3.connect(":memory:")
    memory.execute("CREATE VIRTUAL TABLE t USING fts5(word, tokenize='porter unicode61')")
    memory.execute("CREATE VIRTUAL TABLE v USING fts5vocab(t, 'instance')")
    listed = sorted(searched)
    memory.executemany("INSERT INTO t(rowid, word) VALUES (?, ?)", enumerate(listed, 1))
    stems = {listed[doc - 1]: term for term, doc in memory.execute("SELECT term, doc FROM v WHERE offset = 0")}
    return [(w, stems.get(w, ""), *counts[w]) for w in sorted(searched | set(counts))]


def folding(gematria):
    """List accented letters with their plain forms, so that the VBA needs no Unicode tables of its own.

    Args:
        gematria: The Python Remez's gematria module.

    Returns:
        A list of character codes and plain letters.
    """
    out = []
    ranges = [(0xC0, 0x250), (0x370, 0x400), (0x1E00, 0x2000), (0xFB1D, 0xFB50)]
    for code in (c for low, high in ranges for c in range(low, high)):
        letter = chr(code)
        plain = unicodedata.normalize("NFKD", letter.casefold() if code < 0xFB00 else letter)
        plain = "".join(c for c in plain if not unicodedata.combining(c)).replace("ς", "σ").strip()
        if code < 0x250 and letter.isupper():
            plain = plain.upper()
        if plain and plain != letter:
            out.append((code, plain))
    return out


# The sheets people see ----------------------------------------------------------------------

def visible_sheets(book, library):
    """Add the sheets that people see: the start page, the formulas, the history and the texts' sources.

    Args:
        book: The xlsxwriter workbook.
        library: The Python Remez's lookups, which work out the values that the formulas show at first.
    """
    base = {"font_name": "Segoe UI", "font_size": 11, "font_color": INK, "bg_color": PAGE, "valign": "top"}
    # Makes a cell format from the common one and whatever is different.
    style = lambda **extra: book.add_format(base | extra)  # noqa: E731
    plain, soft = style(text_wrap=True), style(font_color=SOFT, text_wrap=True)
    title, section = style(font_size=26, bold=True), style(font_size=14, bold=True)
    head = style(bold=True, bg_color=BLUE, font_color="#FFFFFF", valign="vcenter")
    entry = style(bg_color=CARD, border=1, border_color=LINE, text_wrap=True, valign="vcenter")
    result = style(bg_color=WASH, border=1, border_color=LINE, text_wrap=True, valign="vcenter", font_name="Palatino Linotype",
                   font_size=12)
    hebrew = style(bg_color=WASH, border=1, border_color=LINE, text_wrap=True, valign="vcenter", font_name="Times New Roman",
                   font_size=16, reading_order=2, align="right")

    home = book.add_worksheet("Remez")
    home.set_vba_name("shHome")
    home.hide_gridlines(2)
    home.set_column("A:XFD", 9, plain)
    home.set_column("A:A", 4, plain)
    home.set_column("B:B", 58, plain)
    home.set_column("C:C", 3, plain)
    home.set_column("D:D", 62, plain)
    home.set_row(1, 44)
    home.write_rich_string("B2", style(font_size=28, font_color=BLUE, font_name="Times New Roman"), "רמז ",
                           style(font_size=26, bold=True), " Remez", title)
    home.write("B3", "A Bible study companion inside Excel. Ask in English, Spanish or Hebrew, compare texts, find patterns, "
               "look up biblical numbers and follow cross-references.", soft)
    home.set_row(2, 50)
    home.set_row(4, 48)
    home.insert_textbox("B5", "Open Remez", {
        "width": 190, "height": 52, "x_offset": 2, "y_offset": 4, "fill": {"color": BLUE}, "line": {"none": True},
        "font": {"name": "Segoe UI", "size": 14, "bold": True, "color": "#FFFFFF"},
        "align": {"vertical": "middle", "horizontal": "center"}})
    home.write("B7", "If nothing happens, choose Enable Content in the yellow bar above, then press the button.", soft)
    home.set_row(6, 34)
    home.write("B9", "How it works", section)
    for row, line in enumerate((
            "You ask a question in the dialog.",
            "Meridian, called through COM, sends it to the AI model.",
            "The AI asks for lookups. Excel runs them on the texts stored in this workbook and sends back the results.",
            "The AI explains what was found. Every boxed verse is read from the workbook, never written by the AI."), 9):
        home.write(row, 1, f"{row - 8}.  {line}", plain)
        home.set_row(row, 34)
    home.write("D9", "What needs what", section)
    for row, line in enumerate((
            "Ask needs Meridian 1.1.0 and an API key. The README has the setup steps.",
            "Compare, Patterns, Numbers and Cross-references work without either, and without a connection.",
            "The Formulas sheet shows Remez as ordinary worksheet functions.",
            "The History sheet keeps every question and lookup. Double-click one to open it again."), 9):
        home.write(row, 3, line, plain)

    formulas = book.add_worksheet("Formulas")
    formulas.set_vba_name("shFormulas")
    formulas.hide_gridlines(2)
    formulas.set_column("A:XFD", 9, plain)
    formulas.set_column("A:A", 3, plain)
    formulas.set_column("B:B", 30, plain)
    formulas.set_column("C:C", 12, plain)
    formulas.set_column("D:D", 90, plain)
    formulas.write("B2", "Remez in a cell", title)
    formulas.set_row(1, 40)
    formulas.merge_range("B3:D3", "Change the white cells. These functions read the stored texts and never call the AI.", soft)

    # The text of a passage, as VERSE gives it.
    verse = lambda ref, code: " ".join(v["text"] for v in library.passage(ref, code)["verses"])  # noqa: E731
    # The number of verses with all the words, as VERSESWITH gives it.
    with_words = lambda q, code: (lambda f: f["total"] if f["matched"] == "all" else 0)(library.search(q, code))  # noqa: E731
    blocks = [
        ("Reference", "Version", '=VERSE(…)', "VERSE", [("John 3:16", "KJV"), ("Genesis 1:1", "WLC"), ("1 Enoch 1:9", "ETH")],
         lambda a, b: verse(a, b)),
        ("Hebrew or Greek word", "", '=GEMATRIAOF(…)', "GEMATRIAOF", [("חי", ""), ("דוד", ""), ("Ἰησοῦς", "")],
         lambda a, b: library.gematria(a)["total"]["standard"]),
        ("Word or phrase", "Version", '=VERSESWITH(…)', "VERSESWITH",
         [("covenant", "KJV"), ('"living water"', "KJV"), ("Watchers", "ETH")], with_words)]
    row = 4
    for first, second, third, function, examples, answer in blocks:
        formulas.write_row(row, 1, (first, second, third), head)
        formulas.set_row(row, 22)
        for a, b in examples:
            row += 1
            formulas.write_string(row, 1, a, entry)
            formulas.write_string(row, 2, b, entry)
            given = f"B{row + 1}" + (f",C{row + 1}" if second else "")
            formulas.write_formula(row, 3, f"={function}({given})", hebrew if b == "WLC" else result, answer(a, b))
            formulas.set_row(row, 68 if function == "VERSE" else 24)
        row += 2

    history = book.add_worksheet("History")
    history.set_vba_name("shHistory")
    history.hide_gridlines(2)
    for column, width in zip("ABCDEFG", (17, 17, 44, 80, 34, 10, 26)):
        history.set_column(f"{column}:{column}", width, plain)
    history.set_column("H:H", None, plain, {"hidden": True})
    history.write("A1", "History", title)
    history.set_row(0, 40)
    history.write_string("A2", "Double-click a row to open it in Remez again. Delete any rows you don't want to keep.",
                         style(font_color=SOFT))
    history.write_row("A4", ("When", "Tool", "Asked", "Answer", "Lookups the AI asked for", "Seconds", "Conversation", "Reopen"), head)
    history.set_row(3, 22)
    history.freeze_panes(4, 0)

    about = book.add_worksheet("About")
    about.set_vba_name("shAbout")
    about.hide_gridlines(2)
    about.set_column("A:XFD", 9, plain)
    about.set_column("A:A", 3, plain)
    about.set_column("B:B", 110, plain)
    about.write("B2", "About the texts", title)
    about.set_row(1, 40)
    lines = (ROOT / "src" / "about.txt").read_text(encoding="utf-8").strip().split("\n")
    for row, line in enumerate(lines, 3):
        about.write_string(row, 1, line.lstrip("# "), section if line.startswith("#") else plain)
        about.set_row(row, 24 if line.startswith("#") else 17 * (len(line) // 118 + 1) + 3)


# Putting it together ---------------------------------------------------------------------------

def project(sheets):
    """Build the VBA project: one module for the workbook, one for each sheet, and the ones in src/.

    Args:
        sheets: The code name of each sheet, in order.

    Returns:
        The content of vbaProject.bin.
    """
    def read(name, kind):
        """Read a module from src/. A sheet without a file there gets an empty module.

        Args:
            name: The module's name.
            kind: Its kind: workbook, sheet, module, class or form.

        Returns:
            The module, as vba_project.build takes it.
        """
        path = ROOT / "src" / (name + SUFFIX[kind])
        source = path.read_text(encoding="utf-8") if path.exists() else ""
        assert source.isascii(), f"{path.name} must be plain ASCII: VBA source is not Unicode. Use ChrW() instead."
        return {"name": name, "kind": kind, "source": source}

    modules = [read("ThisWorkbook", "workbook")] + [read(name, "sheet") for name in sheets]
    modules += [read(name, kind) for name, kind in MODULES]
    modules[-1]["form"] = {"width": 760, "height": 540, "caption": "Remez"}
    return vba_project.build("RemezWorkbook", modules)


def replace_parts(path, change):
    """Rewrite some of the files inside the workbook. The others stay as they are.

    Args:
        path: The workbook.
        change: A dict from a file's name to a function that takes its old content and returns the new one.
    """
    with zipfile.ZipFile(path) as old:
        parts = {name: old.read(name) for name in old.namelist()}
    for name, edit in change.items():
        parts[name] = edit(parts[name])
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as new:
        for name, content in parts.items():
            new.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), content, zipfile.ZIP_DEFLATED, 9)


def attach_macro(drawing):
    """Make the Open Remez box run its macro. xlsxwriter has no option for that.

    Args:
        drawing: The XML of the sheet's drawing.

    Returns:
        The XML with the macro in it.
    """
    assert drawing.count(b'<xdr:sp macro=""') == 1
    return drawing.replace(b'<xdr:sp macro=""', b'<xdr:sp macro="[0]!OpenRemez"')


def sheet_modules(path):
    """Read the code names of a workbook's sheets.

    Args:
        path: The workbook.

    Returns:
        The names, in order.
    """
    with zipfile.ZipFile(path) as book:
        count = sum(name.startswith("xl/worksheets/sheet") for name in book.namelist())
        return [re.search(rb'codeName="(\w+)"', book.read(f"xl/worksheets/sheet{i + 1}.xml")[:2000])[1].decode()
                for i in range(count)]


def main():
    """Build the workbook, or put changed VBA into the one that is there, as the command line says."""
    options = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    options.add_argument("--remez", type=Path, help="a checkout of github.com/angelhernandezm/Remez")
    options.add_argument("--output", type=Path, default=ROOT / "Remez.xlsm")
    given = options.parse_args()
    if not given.remez:             # only the VBA changed: put it into the workbook that is already there
        replace_parts(given.output, {"xl/vbaProject.bin": lambda _: project(sheet_modules(given.output))})
        return
    sys.path.insert(0, str(given.remez.resolve()))
    from remez.build import build
    from remez.library import Library

    with tempfile.TemporaryDirectory() as folder:
        build(Path(folder) / "remez.db")
        library = Library(Path(folder) / "remez.db")
        data = data_sheets(library._db)
        book = xlsxwriter.Workbook(given.output, {"strings_to_formulas": False, "strings_to_numbers": False,
                                                  "strings_to_urls": False})
        book.set_properties({"title": "Remez", "subject": "Bible study in Excel, with Meridian", "author": "Angel Hernandez",
                             "created": datetime(2026, 12, 25)})
        book.set_vba_name("ThisWorkbook")
        visible_sheets(book, library)
        for name, content in data.items():
            sheet = book.add_worksheet(f"data_{name}")
            sheet.set_vba_name(f"sh{name}")
            sheet.very_hidden()
            for row, cells in enumerate(content):
                sheet.write_row(row, 0, cells)
        vba = Path(folder) / "vbaProject.bin"
        vba.write_bytes(project([s.vba_codename for s in book.worksheets()]))
        book.add_vba_project(str(vba))
        book.close()
        library._db.close()
    replace_parts(given.output, {"xl/drawings/drawing1.xml": attach_macro})
    print(f"{given.output} is {given.output.stat().st_size / 1e6:.1f} MB")


if __name__ == "__main__":
    main()
