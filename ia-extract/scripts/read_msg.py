#!/usr/bin/env python3
"""Read a saved Outlook email (.msg) with code.

Plain reading of a .msg often misses the sender and the sent time. This script
reads them from the file's own properties.

Usage:
    python read_msg.py <file.msg> [hours ahead of UTC, for example 8]

Prints the sender, recipients, sent time, subject, attachment names, the number
of earlier emails quoted in the body, and the body text. It reports what the
file holds. It never builds or guesses an address.

This file contains no backslash character. If a viewer shows one, the viewer
added it: remove it before running.
"""
import datetime
import html
import re
import struct
import sys

try:
    import olefile
except ImportError:
    raise SystemExit("olefile is not installed. Say so to the user. Do not guess the header fields.")

TAB, LF, CR, NUL = chr(9), chr(10), chr(13), chr(0)
WS = "[ " + TAB + LF + chr(11) + chr(12) + CR + "]"  # any white space


def text_prop(ole, base, pid):
    for suffix, enc in (("001F", "utf-16-le"), ("001E", "cp1252")):
        name = f"{base}__substg1.0_{pid}{suffix}"
        if ole.exists(name):
            return ole.openstream(name).read().decode(enc, "replace").rstrip(NUL)
    return None


def fixed_props(ole, stream, header_len):
    out = {}
    if not ole.exists(stream):
        return out
    data = ole.openstream(stream).read()
    for off in range(header_len, len(data) - 15, 16):
        tag, _flags, val = struct.unpack("<IIQ", data[off:off + 16])
        out[tag] = val
    return out


def filetime(val):
    return datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=val // 10)


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    path = sys.argv[1]
    offset = float(sys.argv[2]) if len(sys.argv) > 2 else None
    ole = olefile.OleFileIO(path)

    def show_time(label, val):
        if val is None:
            print(f"{label}: NOT IN FILE")
            return
        utc = filetime(val)
        line = f"{label}: {utc:%d %b %Y %H:%M:%S} UTC"
        if offset is not None:
            local = utc + datetime.timedelta(hours=offset)
            line += f" | {local:%d %b %Y %H:%M:%S} local (UTC{offset:+g})"
        print(line)

    print(f"File: {path}")
    print(f"Subject: {text_prop(ole, '', '0037') or 'NOT IN FILE'}")
    print(f"Sender name: {text_prop(ole, '', '0C1A') or text_prop(ole, '', '0042') or 'NOT IN FILE'}")
    smtp = text_prop(ole, "", "5D01") or text_prop(ole, "", "5D02")
    print(f"Sender email address: {smtp or 'NOT IN FILE (do not construct one)'}")

    top = fixed_props(ole, "__properties_version1.0", 32)
    show_time("Sent", top.get(0x00390040))
    show_time("Delivered", top.get(0x0E060040))
    show_time("File saved (not the sent time)", top.get(0x30070040))

    kinds = {1: "To", 2: "Cc", 3: "Bcc"}
    recips = sorted({e[0] for e in ole.listdir() if e[0].startswith("__recip_version1.0_")})
    print(f"Recipients: {len(recips)}")
    for d in recips:
        p = fixed_props(ole, f"{d}/__properties_version1.0", 8)
        kind = kinds.get(p.get(0x0C150003, 0) & 0xFFFFFFFF, "?")
        name = text_prop(ole, d + "/", "3001")
        addr = text_prop(ole, d + "/", "39FE")
        print(f"  {kind}: {name} | {addr or 'address not in file'}")

    atts = sorted({e[0] for e in ole.listdir() if e[0].startswith("__attach_version1.0_")})
    print(f"Attachments: {len(atts)}")
    for d in atts:
        name = text_prop(ole, d + "/", "3707") or text_prop(ole, d + "/", "3704") or "(no name, may be an embedded picture or email)"
        print(f"  {name}")

    body = text_prop(ole, "", "1000")
    if body is None and ole.exists("__substg1.0_10130102"):
        raw = ole.openstream("__substg1.0_10130102").read()
        for enc in ("utf-8", "cp1252"):
            try:
                html_text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            html_text = raw.decode("cp1252", "replace")
        html_text = re.sub(r"(?is)<(?P<tag>style|script|head).*?</(?P=tag)>", "", html_text)
        html_text = re.sub(r"(?i)<br[^>]*>|</p>|</div>|</tr>|</li>", LF, html_text)
        html_text = re.sub(r"(?i)</td>", " | ", html_text)
        body = html.unescape(re.sub(r"<[^>]+>", "", html_text))
        body = re.sub("[ " + TAB + chr(160) + "]+", " ", body)
        body = re.sub(LF + WS + "*" + LF + "+", LF, body)
        print("Body source: HTML part of the file (formatting removed).")
    if body is None:
        print("Body: not readable by this script. Read the body another way and say so.")
    else:
        earlier = len(re.findall("(?im)^" + WS + "*(From|De|Von)" + WS + "*:" + WS, body))
        print(f"Earlier emails quoted in the body (lines starting 'From:'): {earlier}")
        print("---- Body ----")
        print(body.strip())
    ole.close()


if __name__ == "__main__":
    main()
