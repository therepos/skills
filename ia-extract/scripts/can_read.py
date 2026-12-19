#!/usr/bin/env python3
"""Say what this code sandbox can open, and check files before reading them.

Usage:
    python can_read.py                    what the sandbox has
    python can_read.py <file> [file ...]  what each file is and whether it can be read here

For each file it prints the type found from the file's own first bytes (not from
its name), the size, and one verdict: CAN READ, CAN READ WITH LIMITS or CANNOT READ,
with the reason. It opens nothing for writing and prints no content of the file.

This file contains no backslash character. If a viewer shows one, the viewer
added it: remove it before running.
"""
import importlib
import logging
import os
import sys
import zipfile

logging.disable(logging.CRITICAL)
LF = bytes([10])
MODULES = [
    ("openpyxl", "workbooks (.xlsx, .xlsm)"),
    ("pandas", "listings and CSV files"),
    ("xlrd", "old workbooks (.xls)"),
    ("pyxlsb", "binary workbooks (.xlsb)"),
    ("olefile", "saved emails (.msg)"),
    ("pypdf", "PDF text"),
    ("PyPDF2", "PDF text"),
    ("fitz", "PDF text and page pictures"),
    ("pdfplumber", "PDF tables"),
    ("docx", "Word documents (.docx)"),
    ("pptx", "PowerPoint files (.pptx)"),
    ("PIL", "pictures"),
    ("pytesseract", "text in scanned pages and pictures"),
    ("msoffcrypto", "files protected with a password (the password is still needed)"),
    ("py7zr", "7z archives"),
]
BIG_SHEET = 150 * 1024 * 1024
BIG_CSV = 200 * 1024 * 1024


def have(name):
    try:
        importlib.import_module(name)
        return True
    except Exception:
        return False


def sandbox():
    print("Python " + sys.version.split()[0])
    print("Module | present | used for")
    for name, use in MODULES:
        print(f"{name} | {'yes' if have(name) else 'NO'} | {use}")
    pdf = any(have(m) for m in ("pypdf", "PyPDF2", "fitz", "pdfplumber"))
    print()
    print("Summary:")
    print("  Workbooks: " + ("yes" if have("openpyxl") else "NO"))
    print("  Saved emails by script: " + ("yes" if have("olefile") else "NO - report the header fields as NOT READ"))
    print("  PDF text by code: " + ("yes" if pdf else "NO - read PDFs by plain reading and say so"))
    print("  Scanned pages by code: " + ("yes" if have("pytesseract") else "NO - look at the page as a picture, or say it was not read"))
    print("  Password-protected files: " + ("yes, with the password" if have("msoffcrypto") else "NO - ask for a copy with no password"))


def size_text(n):
    if n >= 1024 * 1024:
        return f"{n / 1024 / 1024:,.1f} MB"
    return f"{n / 1024:,.1f} KB"


def utf16(s):
    return s.encode("utf-16-le")


def count_lines(path):
    n = 0
    last = b""
    with open(path, "rb") as fh:
        while True:
            block = fh.read(4 * 1024 * 1024)
            if not block:
                break
            n += block.count(LF)
            last = block[-1:]
    if last and last != LF:
        n += 1
    return n


def check_zip(path, size):
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            locked = any(i.flag_bits & 1 for i in z.infolist())
    except zipfile.BadZipFile:
        return "damaged zip or Office file", "CANNOT READ", "the file is cut off or damaged. Ask for it again."
    if locked:
        return "zip archive with a password", "CANNOT READ", "ask for the files without a password."
    if "xl/workbook.xml" in names or "xl/workbook.bin" in names:
        if "xl/workbook.bin" in names:
            ok = have("pyxlsb")
            return "binary workbook (.xlsb)", "CAN READ" if ok else "CANNOT READ", "" if ok else "ask for a copy saved as .xlsx."
        sheets = sum(1 for n in names if n.startswith("xl/worksheets/sheet"))
        pics = sum(1 for n in names if n.startswith("xl/media/"))
        emb = sum(1 for n in names if n.startswith("xl/embeddings/"))
        notes = [f"{sheets} sheets", f"{pics} pictures"]
        if emb:
            notes.append(f"{emb} embedded files, which code does not open: ask for them as separate files")
        if not have("openpyxl"):
            return "workbook", "CANNOT READ", "openpyxl is not installed."
        if size > BIG_SHEET:
            return "workbook", "CAN READ WITH LIMITS", "; ".join(notes) + "; very large, so read one sheet at a time in read-only mode."
        return "workbook", "CAN READ WITH LIMITS" if emb else "CAN READ", "; ".join(notes)
    if "word/document.xml" in names:
        pics = sum(1 for n in names if n.startswith("word/media/"))
        return "Word document", "CAN READ", f"{pics} pictures inside, look at each" if pics else "no pictures inside"
    if "ppt/presentation.xml" in names:
        return "PowerPoint file", "CAN READ", f"{sum(1 for n in names if n.startswith('ppt/slides/slide'))} slides"
    return "zip archive", "CAN READ", f"{len(names)} files inside. Check each one after unpacking."


def ole_streams(path):
    """Names of the streams in an old-format Office file, or None when olefile is missing or fails."""
    if not have("olefile"):
        return None
    try:
        ole = importlib.import_module("olefile").OleFileIO(path)
        names = ["/".join(x) for x in ole.listdir()]
        ole.close()
        return names
    except Exception:
        return None


def check_ole(path):
    names = ole_streams(path)
    if names is None:
        with open(path, "rb") as fh:
            data = fh.read()
        names = [n for n in ("EncryptedPackage", "__substg1.0_", "WordDocument", "Workbook", "PowerPoint Document") if utf16(n) in data]
    has = lambda word: any(word in n for n in names)
    if has("EncryptedPackage"):
        ok = have("msoffcrypto")
        return ("Office file protected with a password", "CAN READ WITH LIMITS" if ok else "CANNOT READ",
                "needs the password." if ok else "ask for a copy saved with no password.")
    if has("__substg1.0_"):
        ok = have("olefile")
        return "saved email (.msg)", "CAN READ" if ok else "CAN READ WITH LIMITS", (
            "read it with read_msg.py." if ok else "olefile is missing, so the sender and sent time cannot be read. Report them as NOT READ.")
    if has("WordDocument"):
        return "old Word document (.doc)", "CANNOT READ", "ask for a copy saved as .docx or PDF."
    if has("PowerPoint Document"):
        return "old PowerPoint file (.ppt)", "CANNOT READ", "ask for a copy saved as .pptx or PDF."
    if has("Workbook") or "Book" in names:
        ok = have("xlrd")
        return ("old workbook (.xls)", "CAN READ WITH LIMITS" if ok else "CANNOT READ",
                "values only. If it will not open it has a password: ask for a copy saved as .xlsx with none." if ok else "ask for a copy saved as .xlsx.")
    return "old Office format", "CANNOT READ", "ask for a copy in a current format."


def check_pdf(path):
    with open(path, "rb") as fh:
        data = fh.read()
    if b"/Encrypt" in data:
        note = "the PDF is protected. Text may not come out. Check the page count and the first page."
    else:
        note = ""
    pages = None
    chars = None
    for mod in ("pypdf", "PyPDF2"):
        if not have(mod):
            continue
        try:
            reader = importlib.import_module(mod).PdfReader(path)
            pages = len(reader.pages)
            chars = sum(len((reader.pages[i].extract_text() or "").strip()) for i in range(min(pages, 5)))
        except Exception as e:
            return "PDF", "CAN READ WITH LIMITS", ((note + " " if note else "") + f"code could not open it ({type(e).__name__}): "
                                                   "it may be damaged or protected. Try plain reading. If that fails too, ask for the file again.")
        break
    if pages is None:
        return "PDF", "CAN READ WITH LIMITS", (note + " " if note else "") + "no PDF module ran here, so read it by plain reading and state the page count you saw."
    if chars is not None and chars < 50 * min(pages, 5):
        return "PDF", "CAN READ WITH LIMITS", f"{pages} pages. The first pages hold little or no text: likely scanned. Look at the pages as pictures and say which were unclear. {note}".strip()
    return "PDF", "CAN READ", f"{pages} pages, text present. {note}".strip()


def check_text(path, size):
    with open(path, "rb") as fh:
        head = fh.read(200000)
    if bytes([0]) in head and not head.startswith((bytes([0xFF, 0xFE]), bytes([0xFE, 0xFF]))):
        return "unknown binary file", "CANNOT READ", "the type is not recognised. Ask what it is."
    enc = "utf-8"
    lines = count_lines(path)
    if head.startswith((bytes([0xFF, 0xFE]), bytes([0xFE, 0xFF]))):
        enc = "UTF-16 (read it with encoding utf-16)"
        with open(path, encoding="utf-16", errors="replace") as fh:
            lines = sum(1 for _line in fh)
        head = head.decode("utf-16", errors="replace").encode("utf-8")
    else:
        try:
            head[:-4].decode("utf-8")
        except UnicodeDecodeError:
            enc = "not UTF-8 (try cp1252)"
    first = head.split(LF, 1)[0]
    seps = {",": first.count(b","), "tab": first.count(bytes([9])), ";": first.count(b";"), "|": first.count(b"|")}
    sep = max(seps, key=seps.get)
    kind = "delimited text or CSV" if seps[sep] else "text"
    note = f"{lines:,} lines; encoding {enc}"
    if seps[sep]:
        note += f"; separator '{sep}', {seps[sep] + 1} columns in the first line"
    if size > BIG_CSV:
        return kind, "CAN READ WITH LIMITS", note + "; very large, so read it in chunks (profile_listing.py does this by itself)."
    return kind, "CAN READ", note


def check(path):
    if not os.path.isfile(path):
        return "-", "NOT FOUND", "no file at this path in the sandbox. Ask for its link."
    size = os.path.getsize(path)
    if size == 0:
        return "empty file", "CANNOT READ", "the file has no content. Ask for it again."
    with open(path, "rb") as fh:
        head = fh.read(8)
    if head[:4] == bytes([0x50, 0x4B, 0x03, 0x04]):
        return check_zip(path, size)
    if head[:8] == bytes([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]):
        return check_ole(path)
    if head[:5] == b"%PDF-":
        return check_pdf(path)
    if head[:3] == bytes([0xFF, 0xD8, 0xFF]) or head[:8] == bytes([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]) or head[:4] in (b"GIF8", b"II*" + bytes([0]), b"MM" + bytes([0]) + b"*"):
        return "picture", "CAN READ WITH LIMITS", "look at it. Text in a picture is read by eye: say if any of it was unclear."
    if head[:6] == bytes([0x37, 0x7A, 0xBC, 0xAF, 0x27, 0x1C]):
        ok = have("py7zr")
        return "7z archive", "CAN READ" if ok else "CANNOT READ", "may need a password." if ok else "ask for the files unpacked, or as a zip."
    return check_text(path, size)


def main():
    files = sys.argv[1:]
    if not files:
        sandbox()
        return
    print("File | size | type found | verdict | note")
    tally = {}
    for f in files:
        try:
            if os.path.isdir(f):
                kind, verdict, note = "folder", "CANNOT READ", "this is a folder. Give the files inside it."
            else:
                kind, verdict, note = check(f)
        except Exception as e:
            kind, verdict, note = "-", "CANNOT READ", f"the check itself failed ({type(e).__name__}). Treat the file as not read and say so."
        size = size_text(os.path.getsize(f)) if os.path.isfile(f) else "-"
        tally[verdict] = tally.get(verdict, 0) + 1
        print(f"{os.path.basename(f)} | {size} | {kind} | {verdict} | {note}")
    print()
    print("Total: " + ", ".join(f"{v} {k}" for k, v in tally.items()) + f" of {len(files)} files.")
    print("Every file that is not CAN READ goes in the reading log, with the reason.")


if __name__ == "__main__":
    main()
