# ============================================================================
# Remez for Excel
# File: compare_with_python.py
# Author: Angel Hernandez (me@angelhernandezm.com)
# Description:
# Tests that every lookup gives the same result as the Python Remez.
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

"""Run the workbook's VBA in LibreOffice and compare every lookup with the Python Remez.

    python tests/compare_with_python.py --remez ../Remez

Needs LibreOffice with its Python bridge (python3-uno). This checks the lookups. ask_through_meridian.py checks
the Ask tab's side, and the dialog needs Excel on Windows. --remez-python is an interpreter that has Flask, if this one doesn't.
"""

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from contextlib import contextmanager
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
STARTING = threading.Lock()
REFS = ["John 3:16", "john 3.16-18", "Génesis 1:1-2:3", "Salmos 23", "Genesis 1-2", "1 Cor 13:4–7", "II Samuel 7:12", "First John 4:8",
        "Enoch 6:1", "Jude 5", "Jude 14-15", "Jude", "Psalm 151", "Psalm 15:1", "", "hello", "Genesis", "Hezekiah 3:16", "John 3:18-16",
        "3:16", "John 3:16; DROP TABLE", "Jubilees 1 ¶5", "Jubilees Prologue ¶1", "Reve 13:18", "1 Reyes 8", "Éxodo 20 : 1 - 3", "Jude 1:3",
        "Song of Solomon 2", "John 3 16", "Apocalipsis 1:1", "Mal 4", "1John 1:1-2:2", "Philemon 1-3", "John 3:16-4:2"]
CASES = [("ref", r, "", "KJV") for r in REFS]
CASES += [("passage", *c) for c in (("Gen 1:1", "", "KJV"), ("Gen 1:1", "", "WLC"), ("1 Enoch 1:9", "", "ETH"), ("Jubilees 1:5", "", "ETH"),
          ("Psalms 1-150", "", "KJV"), ("John 3:99", "", "KJV"), ("1 Enoch 1", "", "KJV"), ("John 1:1", "", "WLC"),
          ("Malachi 4:1", "", "WLC"), ("Joel 2:28", "", "WLC"), ("Song of Solomon 2", "", "KJV"))]
CASES += [("number", str(n), "", v) for n in (1, 7, 40, 666, 888, 37, 0, 144000) for v in ("KJV", "ETH")]
CASES += [("gematria", w, "", "KJV") for w in ("חי", "דָּוִד", "נרון קסר", "אליעזר", "Ἰησοῦς", "λόγος", "שלום", "אחד", "hello", "ᾠδή", "עַל־פְּנֵי")]
CASES += [("links", r, "", v) for r, v in (("Genesis 22:8", "KJV"), ("Genesis 1", "KJV"), ("Isaiah 53:5-6", "ETH"), ("1 Enoch 1:9", "ETH"),
          ("Psalms 119:1-20", "KJV"))]
CASES += [("shared", "Exodus 14:21-31", "Joshua 3:14-17", "KJV"), ("shared", "Genesis 6:1-8", "1 Enoch 6", "ETH")]
CASES += [("differ", r, "", "KJV") for r in ("Genesis 1", "John 1:1-18", "Psalms 23", "Romans 8")]
SEARCHES = [("search", '"living water"', "", "KJV"), ("search", "Nebuchadnezzar", "Daniel", "KJV"), ("search", "leviathan spaceship", "", "KJV"),
            ("search", "spaceship", "", "KJV"), ("search", "heavens Watchers", "", "ETH"), ("search", '"', "", "KJV"),
            ("search", "a* OR b", "", "KJV"), ("search", "god's", "", "KJV"), ("search", "“kingdom of heaven”", "", "KJV"),
            ("pattern", "covenant", "", "KJV"), ("pattern", '"son of man"', "", "ETH"), ("pattern", "living water", "", "KJV"),
            ("pattern", "zzz", "", "KJV"), ("pattern", "light", "", "KJV")]


# What the Python Remez says --------------------------------------------------------------------

def expected(remez, target):
    """Run every case through the Python Remez and save the results, written as Bench.bas writes them.

    Args:
        remez: The checkout of the Python Remez.
        target: The JSON file to write.
    """
    sys.path.insert(0, str(remez))
    from remez.build import build
    from remez.library import Library
    from remez.refs import parse
    with tempfile.TemporaryDirectory() as folder:
        build(Path(folder) / "remez.db")
        library = Library(Path(folder) / "remez.db")

        def books(rows):
            """Write how many verses each book has.

            Args:
                rows: The books, as the Python Remez lists them.

            Returns:
                The books and their numbers, with commas between them.
            """
            return ", ".join(f"{b['book']} {b['verses']}" for b in rows)

        def runs(line, code):
            """Find the words that only one version has.

            Args:
                line: A verse, as compare_versions gives it.
                code: The version's code.

            Returns:
                The words, with slashes between the runs.
            """
            return " / ".join(r["text"] for r in line["texts"][code] if r["differs"])

        def one(kind, a, b, code):
            """Run one case.

            Args:
                kind: Which lookup, such as passage or search.
                a: Its first input.
                b: Its second input, or nothing.
                code: The version's code.

            Returns:
                The parts of the result with bars between them.
            """
            if kind == "ref":
                r = parse(a)
                return f"{r.book}|{r.chapter * 1000 + r.verse}|{r.end_chapter * 1000 + r.end_verse}"
            if kind == "passage":
                v = library.passage(a, code)["verses"]
                return f"{len(v)}|{v[0]['ref']}|{v[-1]['ref']}|" + " ".join(x["text"] for x in v)
            if kind == "search":
                f = library.search(a, code, b or None)
                return "|".join([f["matched"], str(f["total"])] + [v["ref"] for v in f["verses"]])
            if kind == "pattern":
                f = library.word_pattern(a, code)
                forms = ", ".join(f"{x['form']} ({x['uses']})" for x in f["forms"])
                return "|".join([str(f["uses"]), str(f["verses"]), forms, f["first"]["ref"], f["last"]["ref"], books(f["books"])]
                                + [f"{w['word']} {w['verses']}" for w in f["company"]])
            if kind == "number":
                f = library.number(int(a), code)
                return "|".join([str(f["total"]), (f["entry"] or {"theme": ""})["theme"], books(f["books"])]
                                + [f"{v['ref']} {v['phrase']}" for v in f["verses"]])
            if kind == "gematria":
                f = library.gematria(a)
                return "|".join([str(f["total"].get(k, 0)) for k in ("standard", "large_finals", "ordinal", "small")]
                                + [" + ".join(str(x["value"]) for x in w["letters"]) for w in f["words"]]
                                + [f"{w['word']} {w['uses']} {w['first']}" for w in f.get("same_value", [])])
            if kind == "links":
                f = library.cross_references(a, code)
                return f["note"] + "".join(f"|{x['ref']} {x['votes']} {x['text']}" for x in f["links"])
            if kind == "shared":
                return "".join(f"|{w['word']} {w['verses_in_bible']}" for w in library.compare_passages(a, b, code)["shared_words"])
            return "".join(f"|{runs(x, 'KJV')} // {runs(x, 'ETH')}" for x in library.compare_versions(a, ["KJV", "ETH"])["lines"])

        out = []
        for case in CASES + SEARCHES:
            try:
                out.append(one(*case))
            except (LookupError, ValueError):
                out.append("ERROR")
        target.write_text(json.dumps(out), encoding="utf-8")


# What the VBA says -------------------------------------------------------------------------------

@contextmanager
def open_workbook(port, workbook):
    """Open the workbook in LibreOffice with the test module in it, and close both afterwards.

    Args:
        port: A free port for talking to LibreOffice.
        workbook: The workbook. A copy of it is opened.

    Yields:
        A function that finds one of the test module's functions by its name.
    """
    import uno
    from com.sun.star.beans import PropertyValue

    macros = PropertyValue()
    macros.Name, macros.Value = "MacroExecutionMode", 4
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as profile:
        office = subprocess.Popen(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{profile}",
                                   f"--accept=socket,host=localhost,port={port};urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        try:
            with STARTING:                  # finding the bridge's services isn't safe from two threads at once
                local = uno.getComponentContext()
                resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
            for attempt in range(120):
                try:
                    context = resolver.resolve(f"uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext")
                    break
                except Exception:
                    time.sleep(0.25)
            desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
            own = shutil.copy(workbook, f"{profile}/{port}.xlsm")       # a file that another process has open doesn't always load
            document = desktop.loadComponentFromURL(f"file://{own}", "_blank", 0, (macros,))
            source = "Option VBASupport 1\n" + (ROOT / "tests" / "Bench.bas").read_text()
            document.BasicLibraries.getByName("RemezWorkbook").insertByName("Bench", source)
            yield lambda name: document.getScriptProvider().getScript(
                f"vnd.sun.star.script:RemezWorkbook.Bench.{name}?language=Basic&location=document")
            document.close(True)
            desktop.terminate()
            office.wait(20)
        finally:
            office.kill()


def actual(cases, port, workbook):
    """Run cases through the workbook's VBA.

    Args:
        cases: The cases to run.
        port: A free port for talking to LibreOffice.
        workbook: The workbook.

    Returns:
        The results, in the order of the cases.
    """
    with open_workbook(port, workbook) as function:
        bench = function("Bench")
        return [bench.invoke(case, (), ())[0] for case in cases]


def without_dialog(folder):
    """Make a copy of the workbook that doesn't open the dialog by itself, which LibreOffice can't show.

    Args:
        folder: Where to put the copy.

    Returns:
        The copy's path.
    """
    sys.path.insert(0, str(ROOT / "tools"))
    import vba_project
    copy = Path(folder) / "test.xlsm"
    shutil.copy(ROOT / "Remez.xlsm", copy)
    build, vba_project.build = vba_project.build, lambda name, modules: build(
        name, [m | ({"source": ""} if m["name"] == "ThisWorkbook" else {}) for m in modules])
    import build_workbook
    build_workbook.replace_parts(copy, {"xl/vbaProject.bin": lambda _: build_workbook.project(build_workbook.sheet_modules(copy))})
    return copy


def main():
    """Compare the workbook with the Python Remez and print what differs.

    Returns:
        The exit code: 0 if every result is the same, or else 1.
    """
    options = argparse.ArgumentParser()
    options.add_argument("--remez", type=Path, required=True)
    options.add_argument("--remez-python", default=sys.executable)
    options.add_argument("--expected", type=Path)
    given = options.parse_args()
    if given.expected:
        return expected(given.remez.resolve(), given.expected)
    from concurrent.futures import ThreadPoolExecutor
    with tempfile.TemporaryDirectory() as folder, ThreadPoolExecutor(3) as pool:
        wanted = Path(folder) / "expected.json"
        copy = without_dialog(folder)
        python = pool.submit(subprocess.run, [given.remez_python, __file__, "--remez", str(given.remez), "--expected", str(wanted)], check=True)
        first, second = pool.submit(actual, CASES, 2101, copy), pool.submit(actual, SEARCHES, 2102, copy)
        python.result()
        found, wanted = first.result() + second.result(), json.loads(wanted.read_text(encoding="utf-8"))
    wrong = 0
    for case, vba, python in zip(CASES + SEARCHES, found, wanted, strict=True):
        if case[0] == "search":         # both rank with BM25, but over different sets of verses, so the order can differ
            vba, python = vba.split("|")[:2], python.split("|")[:2]
        if case[0] == "pattern":        # words with equal scores may come in either order
            vba, python = sorted(vba.split("|")), sorted(python.split("|"))
        if vba != python:
            wrong += 1
            print(f"DIFFERENT {case}\n   VBA    {str(vba)[:700]}\n   Python {str(python)[:700]}")
    print(f"{len(found) - wrong} of {len(found)} results are the same.")
    return 1 if wrong else 0


if __name__ == "__main__":
    sys.exit(main())
