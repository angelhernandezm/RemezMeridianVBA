# ============================================================================
# Remez for Excel
# File: vba_project.py
# Author: Angel Hernandez (me@angelhernandezm.com)
# Description:
# Writes the workbook's VBA project without Excel.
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

"""Write a vbaProject.bin from plain VBA source, without Excel.

The file is an OLE compound file (MS-CFB) that holds the VBA project (MS-OVBA) and, for the dialog, an empty
UserForm (MS-OFORMS). Only source code is stored, with no compiled code, so Excel compiles it the first time
the workbook is opened.
"""

import struct
import uuid

CODEPAGE = "cp1252"
NOT_COMPILED = b"\xcc\x61\xff\xff\x00\x00\x00"      # _VBA_PROJECT: version 0xFFFF means "no usable compiled code"

WORKBOOK, SHEET = "{00020819-0000-0000-C000-000000000046}", "{00020820-0000-0000-C000-000000000046}"
CLASS = "{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
FORM = "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}"

REFERENCES = [
    ("VBA", r"*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\Program Files\Common Files\Microsoft Shared\VBA"
            r"\VBA7.1\VBE7.DLL#Visual Basic For Applications"),
    ("Excel", r"*\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\Program Files\Microsoft Office\root\Office16"
              r"\EXCEL.EXE#Microsoft Excel 16.0 Object Library"),
    ("stdole", r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation"),
    ("Office", r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files\Common Files\Microsoft Shared"
               r"\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library"),
]
MSFORMS = r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#C:\WINDOWS\system32\FM20.DLL#Microsoft Forms 2.0 Object Library"
MSFORMS_ID = uuid.UUID("0D452EE1-E08F-101A-852E-02608C4D0BB4").bytes_le


# Compression (MS-OVBA 2.4.1) ---------------------------------------------------

def compress(data):
    """Compress a stream the way a VBA project stores its source.

    Args:
        data: The bytes to compress.

    Returns:
        The compressed bytes: a signature byte and one chunk for every 4,096 bytes.
    """
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body = _compress_chunk(chunk)
        if len(body) < 4096:
            out += struct.pack("<H", 0xB000 | (len(body) - 1)) + body
        else:
            out += struct.pack("<H", 0x3FFF) + chunk.ljust(4096, b"\x00")
    return bytes(out)


def _compress_chunk(chunk):
    """Compress up to 4,096 bytes. Text that repeats is replaced by its distance and length.

    Args:
        chunk: The bytes to compress.

    Returns:
        The chunk's compressed bytes, without its header.
    """
    out, at, seen = bytearray(), 0, {}

    def remember(position):
        """Note where three bytes start, so that a repeat of them can point back here.

        Args:
            position: Where they start in the chunk.
        """
        seen.setdefault(chunk[position:position + 3], []).append(position)

    while at < len(chunk):
        flags, tokens = 0, bytearray()
        for bit in range(8):
            if at >= len(chunk):
                break
            offset_bits = max(4, (at - 1).bit_length()) if at else 4
            longest = (0xFFFF >> offset_bits) + 3
            best, offset = 0, 0
            for candidate in reversed(seen.get(chunk[at:at + 3], [])[-64:]):
                n = 3
                while n < longest and at + n < len(chunk) and chunk[candidate + n] == chunk[at + n]:
                    n += 1
                if n > best:
                    best, offset = n, at - candidate
            if best >= 3:
                flags |= 1 << bit
                tokens += struct.pack("<H", (offset - 1) << (16 - offset_bits) | (best - 3))
            else:
                best = 1
                tokens.append(chunk[at])
            for position in range(at, at + best):
                if position + 3 <= len(chunk):
                    remember(position)
            at += best
        out.append(flags)
        out += tokens
    return bytes(out)


# Obfuscation of the protection fields (MS-OVBA 2.4.3) ----------------------------

def _obfuscate(data, project_id, seed):
    """Encode one of the project's protection fields. Excel expects them encoded even when nothing is protected.

    Args:
        data: The field's value.
        project_id: The project's id, with its braces.
        seed: Any byte. The same one always gives the same result.

    Returns:
        The encoded field, in hexadecimal.
    """
    key = sum(project_id.encode("ascii")) & 0xFF
    version, project_key = seed ^ 2, seed ^ key
    out = [seed, version, project_key]
    plain, one, two = key, project_key, version
    for value in b"\x07" * ((seed & 6) // 2) + struct.pack("<I", len(data)) + data:
        coded = value ^ ((two + plain) & 0xFF)
        out.append(coded)
        two, one, plain = one, coded, value
    return "".join(f"{b:02X}" for b in out)


# The project's own streams --------------------------------------------------------

def _record(identifier, data):
    """Write one record of the dir stream.

    Args:
        identifier: The record's number.
        data: The record's content.

    Returns:
        The number, the content's size and the content.
    """
    return struct.pack("<HI", identifier, len(data)) + data


def _both(identifier, text, reserved):
    """Write a text as two records: in the project's code page and in Unicode.

    Args:
        identifier: The number of the first record.
        text: The text.
        reserved: The number of the Unicode record.

    Returns:
        Both records.
    """
    return _record(identifier, text.encode(CODEPAGE)) + _record(reserved, text.encode("utf-16-le"))


def _library(text):
    """Write the path of a type library with its size in front.

    Args:
        text: The library's id and path.

    Returns:
        The size and the path.
    """
    raw = text.encode(CODEPAGE)
    return struct.pack("<I", len(raw)) + raw


def _dir_stream(name, modules, codepage=1252):
    """Write the dir stream: the project's settings, the libraries it uses and its modules.

    Args:
        name: The project's name.
        modules: The modules, as build takes them.
        codepage: The code page that the source is stored in.

    Returns:
        The stream, not yet compressed.
    """
    out = _record(0x01, struct.pack("<I", 3)) + _record(0x02, struct.pack("<I", 0x409))
    out += _record(0x14, struct.pack("<I", 0x409)) + _record(0x03, struct.pack("<H", codepage))
    out += _record(0x04, name.encode(CODEPAGE)) + _both(0x05, "", 0x40) + _record(0x06, b"") + _record(0x3D, b"")
    out += _record(0x07, bytes(4)) + _record(0x08, bytes(4)) + struct.pack("<HIIH", 0x09, 4, 1, 1) + _both(0x0C, "", 0x3C)
    for library, path in REFERENCES:
        out += _both(0x16, library, 0x3E) + _record(0x0D, _library(path) + bytes(6))
    extended = _library(MSFORMS) + bytes(6) + MSFORMS_ID + struct.pack("<I", 1)
    out += _both(0x16, "MSForms", 0x3E) + _record(0x33, MSFORMS.encode(CODEPAGE))
    out += _record(0x2F, _library(r"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##") + bytes(6))
    out += _both(0x16, "MSForms", 0x3E) + _record(0x30, extended)
    out += _record(0x0F, struct.pack("<H", len(modules))) + _record(0x13, b"\xff\xff")
    for module in modules:
        out += _record(0x19, module["name"].encode(CODEPAGE)) + _record(0x47, module["name"].encode("utf-16-le"))
        out += _both(0x1A, module["name"], 0x32) + _both(0x1C, "", 0x48) + _record(0x31, bytes(4))
        out += _record(0x1E, bytes(4)) + _record(0x2C, b"\xff\xff")
        out += _record(0x21 if module["kind"] == "module" else 0x22, b"") + _record(0x2B, b"")
    return out + _record(0x10, b"")


def _header(module):
    """Write the attributes that come before a module's source. Excel hides them in the editor.

    Args:
        module: The module, as build takes it.

    Returns:
        The lines, each with its line break.
    """
    name, kind = module["name"], module["kind"]
    lines = [f'Attribute VB_Name = "{name}"']
    if kind != "module":
        base = {"workbook": WORKBOOK, "sheet": SHEET, "class": CLASS}.get(kind)
        if kind == "form":      # any two ids do: Excel makes the real ones when it compiles the form
            base = "".join("{%s}" % str(uuid.uuid5(uuid.NAMESPACE_URL, f"remez/{name}/{n}")).upper() for n in (1, 2))
        document = kind in ("workbook", "sheet")
        flags = {"GlobalNameSpace": False, "Creatable": False, "PredeclaredId": document or kind == "form",
                 "Exposed": document, "TemplateDerived": False, "Customizable": document}
        lines.append(f'Attribute VB_Base = "0{base}"')
        lines += [f"Attribute VB_{flag} = {value}" for flag, value in flags.items()]
    return "".join(line + "\r\n" for line in lines)


def _project_stream(name, modules):
    """Write the PROJECT stream: a list of the modules, and the settings of the editor.

    Args:
        name: The project's name.
        modules: The modules, as build takes them.

    Returns:
        The stream.
    """
    project_id = "{%s}" % str(uuid.uuid5(uuid.NAMESPACE_URL, name)).upper()
    lines = [f'ID="{project_id}"']
    package = False
    for module in modules:
        kind = module["kind"]
        if kind in ("workbook", "sheet"):
            lines.append(f"Document={module['name']}/&H00000000")
        elif kind == "form":
            if not package:
                lines.append("Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}")
                package = True
            lines.append(f"BaseClass={module['name']}")
        else:
            lines.append(f"{'Class' if kind == 'class' else 'Module'}={module['name']}")
    lines += [f'Name="{name}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              f'CMG="{_obfuscate(bytes(4), project_id, 0x45)}"', f'DPB="{_obfuscate(bytes(1), project_id, 0x8B)}"',
              f'GC="{_obfuscate(bytes([0xFF]), project_id, 0xD1)}"', "", "[Host Extender Info]",
              "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", "", "[Workspace]"]
    lines += [f"{m['name']}=0, 0, 0, 0, C" + (", 0, 0, 0, 0, C" if m["kind"] == "form" else "") for m in modules]
    return "".join(line + "\r\n" for line in lines).encode(CODEPAGE)


# An empty UserForm ----------------------------------------------------------------

def _form_streams(form):
    """Write the design of the dialog.

    Its controls are created by its own code, so the stored design is only an empty window, byte for byte like one
    that Excel saves.

    Args:
        form: A dict with the form's name, caption, and width and height in points.

    Returns:
        A dict from each stream's name to its content.
    """
    width, height = form["width"], form["height"]       # points
    himetric = struct.pack("<ii", round(width * 2540 / 72), round(height * 2540 / 72))
    version = 2         # Excel refuses the form unless ShapeCookie in the design and TypeInfoVer in the frame are the same
    mask = 1 << 3 | 1 << 10 | 1 << 11 | 1 << 26 | 1 << 27     # NextAvailableID, two sizes, ShapeCookie, DrawBuffer
    data = struct.pack("<IIII", mask, 1, version, 32000) + himetric + bytes(8)
    f = struct.pack("<BBH", 0, 4, len(data)) + data + bytes(2) + bytes(8)
    twips = (round(width * 20), round(height * 20))
    frame = (f"VERSION 5.00\r\nBegin {FORM} {form['name']} \r\n   Caption         =   \"{form['caption']}\"\r\n"
             f"   ClientHeight    =   {twips[1]}\r\n   ClientLeft      =   120\r\n   ClientTop       =   465\r\n"
             f"   ClientWidth     =   {twips[0]}\r\n   StartUpPosition =   2  'CenterScreen\r\n"
             f"   TypeInfoVer     =   {version}\r\nEnd\r\n")
    kind = b"\x19\x00\x00\x00Microsoft Forms 2.0 Form\x00\x10\x00\x00\x00Embedded Object\x00" + bytes(4)
    compobj = (b"\x01\x00\xfe\xff\x03\x0a\x00\x00\xff\xff\xff\xff" + bytes(16) + kind
               + b"\xf4\x39\xb2\x71" + bytes(12))
    return {"f": f, "o": b"", "\x01CompObj": compobj, "\x03VBFrame": frame.encode(CODEPAGE)}


def build(name, modules):
    """Write a whole VBA project.

    Args:
        name: The project's name.
        modules: Dicts with name, kind (workbook, sheet, module, class or form) and source. A form also has form, a
            dict with its caption, width and height.

    Returns:
        The content of vbaProject.bin.
    """
    tree = {"VBA": {"dir": compress(_dir_stream(name, modules)), "_VBA_PROJECT": NOT_COMPILED},
            "PROJECT": _project_stream(name, modules),
            "PROJECTwm": b"".join(m["name"].encode(CODEPAGE) + b"\0" + m["name"].encode("utf-16-le") + b"\0\0"
                                  for m in modules) + b"\0\0"}
    for module in modules:
        source = _header(module) + module["source"].replace("\r\n", "\n").replace("\n", "\r\n")
        tree["VBA"][module["name"]] = compress(source.encode(CODEPAGE))
        if module["kind"] == "form":
            tree[module["name"]] = _form_streams(module["form"] | {"name": module["name"]})
    return compound_file(tree)


# The container (MS-CFB, version 3) --------------------------------------------------

FREE, END, FAT_SECTOR, NONE = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


def compound_file(tree):
    """Pack streams and folders into one file, as Windows programs do.

    Args:
        tree: A dict from names to contents: bytes for a stream, another dict for a folder.

    Returns:
        The file's bytes.
    """
    entries = []        # [name, type, child, left, right, red, content]

    def add(name, kind, content=b""):
        """Add an entry to the directory.

        Args:
            name: The entry's name.
            kind: 1 for a folder, 2 for a stream or 5 for the root.
            content: A stream's bytes.

        Returns:
            The entry's number.
        """
        entries.append({"name": name, "type": kind, "child": NONE, "left": NONE, "right": NONE, "red": False,
                        "content": content, "start": 0 if kind == 1 else END, "size": len(content)})
        return len(entries) - 1

    def fill(parent, branch):
        """Add everything in a folder, and the folders inside it.

        Args:
            parent: The number of the folder's entry.
            branch: The folder's names and contents.
        """
        ids = []
        for name in sorted(branch, key=lambda n: (len(n), n.upper())):
            value = branch[name]
            if isinstance(value, dict):
                ids.append(add(name, 1))
                fill(ids[-1], value)
            else:
                ids.append(add(name, 2, value))
        full_levels = (len(ids) + 1).bit_length() - 1       # nodes below the last full level are red

        def balance(low, high, level):
            """Arrange part of the folder's sorted entries as a balanced red-black tree, which the format asks for.

            Args:
                low: The first entry of the part.
                high: One past its last entry.
                level: How deep in the tree the part is, from 0.

            Returns:
                The number of the part's top entry, or NONE if the part is empty.
            """
            if low >= high:
                return NONE
            middle = (low + high) // 2
            node = entries[ids[middle]]
            node["left"], node["right"] = balance(low, middle, level + 1), balance(middle + 1, high, level + 1)
            node["red"] = level >= full_levels
            return ids[middle]

        entries[parent]["child"] = balance(0, len(ids), 0)

    root = add("Root Entry", 5)
    fill(root, tree)

    fat, sectors = [], []

    def store(data, size=512):
        """Append a chain of sectors.

        Args:
            data: The bytes to store.
            size: The size of a sector.

        Returns:
            The number of the first sector, or END if there are no bytes.
        """
        if not data:
            return END
        first, count = len(sectors), (len(data) + size - 1) // size
        for i in range(count):
            sectors.append(data[i * size:(i + 1) * size].ljust(size, b"\0"))
            fat.append(first + i + 1 if i + 1 < count else END)
        return first

    mini, mini_fat = bytearray(), []
    for entry in entries:
        content = entry["content"]
        if entry["type"] != 2 or not content:
            continue
        if len(content) >= 4096:
            entry["start"] = store(content)
        else:
            entry["start"], count = len(mini_fat), (len(content) + 63) // 64
            mini_fat += [entry["start"] + i + 1 if i + 1 < count else END for i in range(count)]
            mini += content.ljust(count * 64, b"\0")
    entries[0]["start"], entries[0]["size"] = store(bytes(mini)), len(mini)
    mini_fat += [FREE] * (-len(mini_fat) % 128)
    mini_start = store(struct.pack(f"<{len(mini_fat)}I", *mini_fat))

    directory = b""
    for entry in entries:
        raw = (entry["name"] + "\0").encode("utf-16-le")
        directory += raw.ljust(64, b"\0") + struct.pack("<HBB3I", len(raw), entry["type"], 0 if entry["red"] else 1,
                                                       entry["left"], entry["right"], entry["child"])
        directory += bytes(36) + struct.pack("<IQ", entry["start"], entry["size"])
    empty = struct.pack("<64xHBB3I", 0, 0, 0, NONE, NONE, NONE).ljust(128, b"\0")
    directory += empty * (-len(entries) % 4)
    directory_start = store(directory)

    fat_sectors = 1
    while fat_sectors * 128 < len(fat) + fat_sectors:
        fat_sectors += 1
    assert fat_sectors <= 109, "the project is too large for this simple writer"
    fat_start = len(sectors)
    fat += [FAT_SECTOR] * fat_sectors
    fat += [FREE] * (fat_sectors * 128 - len(fat))
    difat = [fat_start + i for i in range(fat_sectors)] + [FREE] * (109 - fat_sectors)
    header = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(16) + struct.pack(
        "<HHHHH6xIIIIIIIII", 0x3E, 3, 0xFFFE, 9, 6, 0, fat_sectors, directory_start, 0, 4096,
        mini_start, len(mini_fat) // 128, END, 0) + struct.pack("<109I", *difat)
    return header + b"".join(sectors) + struct.pack(f"<{len(fat)}I", *fat)
