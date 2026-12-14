#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""
one2md.py - convert OneNote .one section files to Markdown.

  * Pure Python 3.10+, standard library only, no third-party packages.
  * Fully offline: opens no sockets, spawns no processes, never writes next to the inputs.
  * Read-only on the input; writes only inside the output folder you name.
  * Does not need OneNote installed. Works on any OS.

Usage
  python one2md.py INPUT OUTPUT_DIR
      INPUT = a .one file, or a folder (searched recursively) of .one files.
      Get .one files with OneNote: File > Export > Notebook > OneNote Package (*.onepkg), then
      on Windows run   expand -F:* MyNotebook.onepkg C:\\path\\to\\folder   to unpack it.

Output: OUTPUT_DIR/<folders>/<Section>/<Page title>.md, each with a small front-matter block
(title, section, level, order, created, modified). Text, headings, bold/italic/strike, links, bulleted
and numbered lists, to-do tags, and tables are kept; underline, colour, highlight and alignment become
small HTML tags (<u>, <span style="color:...">, <mark>, <p align>). Images are saved to each section's
images/ folder and linked (--no-images to skip). Ink drawings and attached files are NOT extracted - a
"[... omitted]" marker is left in the text. Sub-pages are written flat (see `level`).

Format notes: reads the MS-ONESTORE "revision store" format that desktop OneNote writes (the format
inside .onepkg exports). Password-protected sections cannot be read and are skipped.
Written from the public [MS-ONESTORE] / [MS-ONE] specifications; checked against pyOneNote's parser.
"""

from __future__ import annotations

import argparse
import hashlib
import mmap
import re
import struct
import sys
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path

# ------------------------------------------------------------------ low level format

MAGIC_LIST = 0xA4567AB1F5F7F4C4
ONE_TYPE = uuid.UUID("7B5C52E4-D88C-4DA7-AEB1-5378D02996D3")
TOC2_TYPE = uuid.UUID("43FF2FA1-EFD9-4C76-9EE2-10EA5722765F")
REVSTORE_FORMAT = uuid.UUID("109ADD3F-911B-49F5-A5D0-1791EDC8AED8")
MAX_NODES = 5_000_000


class FormatError(Exception):
    pass


def u32(d, o):
    return struct.unpack_from("<I", d, o)[0]


def u64(d, o):
    return struct.unpack_from("<Q", d, o)[0]


class Node:
    __slots__ = ("id", "size", "stpf", "cbf", "bt", "off", "ref")


def _ref_len(stpf, cbf):
    return {0: 8, 1: 4, 2: 2, 3: 4}[stpf] + {0: 4, 1: 8, 2: 1, 3: 2}[cbf]


def _read_ref(d, o, stpf, cbf):
    if stpf == 0:
        stp, n = u64(d, o), 8
    elif stpf == 1:
        stp, n = u32(d, o), 4
    elif stpf == 2:
        stp, n = struct.unpack_from("<H", d, o)[0] * 8, 2
    else:
        stp, n = u32(d, o) * 8, 4
    o += n
    if cbf == 0:
        cb = u32(d, o)
    elif cbf == 1:
        cb = u64(d, o)
    elif cbf == 2:
        cb = d[o] * 8
    else:
        cb = struct.unpack_from("<H", d, o)[0] * 8
    return stp, cb


def iter_list(d, stp, cb):
    """Yield the Nodes of a FileNodeList, following its fragments."""
    seen = set()
    count = 0
    while True:
        if stp in seen or stp <= 0 or cb < 36 or stp + cb > len(d):
            raise FormatError("bad file node list")
        seen.add(stp)
        if u64(d, stp) != MAGIC_LIST:
            raise FormatError("bad list magic")
        end = stp + cb
        pos = stp + 16
        while pos + 4 <= end - 20:
            h = u32(d, pos)
            nid = h & 0x3FF
            if nid in (0, 0xFF):
                break
            n = Node()
            n.id, n.size = nid, (h >> 10) & 0x1FFF
            n.stpf, n.cbf, n.bt = (h >> 23) & 3, (h >> 25) & 3, (h >> 27) & 0xF
            n.off, n.ref = pos + 4, None
            if n.size < 4 or pos + n.size > end - 20:
                if end - 20 - pos < 40:
                    break  # trailing padding inside the fragment
                raise FormatError("bad node size")
            if n.bt in (1, 2):
                n.ref = _read_ref(d, n.off, n.stpf, n.cbf)
            count += 1
            if count > MAX_NODES:
                raise FormatError("too many nodes")
            yield n
            pos += n.size
        nstp, ncb = struct.unpack_from("<QI", d, end - 20)
        if nstp == 0xFFFFFFFFFFFFFFFF:
            return
        stp, cb = nstp, ncb


def _xguid(d, o):
    return (uuid.UUID(bytes_le=bytes(d[o:o + 16])), u32(d, o + 16))


class PropSet:
    def __init__(self):
        self.p = {}

    def get(self, k, default=None):
        return self.p.get(k, default)


class Obj:
    __slots__ = ("oid", "jcid", "props")

    def __init__(self, oid, jcid, props):
        self.oid, self.jcid, self.props = oid, jcid, props


class Space:
    def __init__(self, gosid):
        self.gosid, self.objs, self.roots = gosid, {}, {}
        self.files = {}  # oid -> (FileDataReference, extension) of embedded file data


def _id_stream(d, pos, gid):
    hdr = u32(d, pos)
    pos += 4
    count, ext, nos = hdr & 0xFFFFFF, (hdr >> 30) & 1, (hdr >> 31) & 1
    if count > (len(d) - pos) // 4:
        raise FormatError("bad id stream")
    ids = []
    for _ in range(count):
        v = u32(d, pos)
        pos += 4
        n, gi = v & 0xFF, v >> 8
        ids.append(None if (gi == 0 and n == 0) else (gid.get(gi), n))
    return ids, pos, ext, nos


class _Streams:
    def __init__(self, a, b, c):
        self.lists, self.i = (a, b, c), [0, 0, 0]

    def take(self, which, count):
        lst = self.lists[which]
        if lst is None:
            raise FormatError("missing id stream")
        a = self.i[which]
        self.i[which] += count
        return lst[a:a + count]


def _read_value(d, pos, prid, st, depth=0):
    if depth > 8:
        raise FormatError("property nesting too deep")
    t = (prid >> 26) & 0x1F
    if t == 1:
        return None, pos
    if t == 2:
        return bool(prid >> 31), pos
    if t == 3:
        return d[pos], pos + 1
    if t == 4:
        return bytes(d[pos:pos + 2]), pos + 2
    if t == 5:
        return bytes(d[pos:pos + 4]), pos + 4
    if t == 6:
        return bytes(d[pos:pos + 8]), pos + 8
    if t == 7:
        n = u32(d, pos)
        if n > len(d) - pos:
            raise FormatError("bad property length")
        return bytes(d[pos + 4:pos + 4 + n]), pos + 4 + n
    if t in (8, 0xA, 0xC):
        got = st.take({8: 0, 0xA: 1, 0xC: 2}[t], 1)
        return (got[0] if got else None), pos
    if t in (9, 0xB, 0xD):
        n = u32(d, pos)
        return st.take({9: 0, 0xB: 1, 0xD: 2}[t], n), pos + 4
    if t == 0x10:
        n = u32(d, pos)
        pos += 4
        out = []
        if n:
            if n > len(d):
                raise FormatError("bad array")
            sub = u32(d, pos)
            pos += 4
            for _ in range(n):
                v, pos = _read_value(d, pos, sub, st, depth + 1)
                out.append(v)
        return out, pos
    if t == 0x11:
        return _read_propset(d, pos, st, depth + 1)
    raise FormatError("unknown property type 0x%X" % t)


def _read_propset(d, pos, st, depth=0):
    cnt = struct.unpack_from("<H", d, pos)[0]
    pos += 2
    prids = [u32(d, pos + 4 * i) for i in range(cnt)]
    pos += 4 * cnt
    ps = PropSet()
    for pr in prids:
        v, pos = _read_value(d, pos, pr, st, depth)
        ps.p[pr & 0x7FFFFFFF] = v
    return ps, pos


def _parse_props(d, stp, gid):
    oids, pos, ext, nos = _id_stream(d, stp, gid)
    osids = ctx = None
    if not nos:
        osids, pos, _, _ = _id_stream(d, pos, gid)
    if ext:
        ctx, pos, _, _ = _id_stream(d, pos, gid)
    return _read_propset(d, pos, _Streams(oids, osids, ctx))[0]


class Store:
    """One .one file: a set of object spaces (the section itself + one per page)."""

    def __init__(self, data):
        self.d = data
        if len(data) < 1024:
            raise FormatError("file too small")
        ft = uuid.UUID(bytes_le=bytes(data[:16]))
        if ft not in (ONE_TYPE, TOC2_TYPE):
            raise FormatError("not a OneNote file")
        ff = uuid.UUID(bytes_le=bytes(data[48:64]))
        if ff != REVSTORE_FORMAT:
            raise FormatError("unsupported packaging (%s); export with desktop OneNote" % ff)
        self.spaces, self.root_gosid, self.filedata = {}, None, {}
        stp, cb = struct.unpack_from("<QI", data, 172)
        if stp != 0xFFFFFFFFFFFFFFFF:
            self._root(stp, cb)

    def _root(self, stp, cb):
        d = self.d
        for n in iter_list(d, stp, cb):
            if n.id == 0x004:
                self.root_gosid = _xguid(d, n.off)
            elif n.id == 0x090:  # FileDataStoreListReferenceFND: images and attachments
                self._filedata(*n.ref)
            elif n.id == 0x008:
                gosid = _xguid(d, n.off + _ref_len(n.stpf, n.cbf))
                sp = self.spaces.setdefault(gosid, Space(gosid))
                for m in iter_list(d, *n.ref):
                    if m.id == 0x010:
                        self._revlist(sp, *m.ref)

    def _filedata(self, stp, cb):
        d = self.d
        for n in iter_list(d, stp, cb):
            if n.id != 0x094 or n.ref is None:  # FileDataStoreObjectReferenceFND
                continue
            o = n.off + _ref_len(n.stpf, n.cbf)
            guid = uuid.UUID(bytes_le=bytes(d[o:o + 16]))
            start, size = n.ref
            if start + 36 > len(d) or start + size > len(d):
                continue
            length = u64(d, start + 16)  # FileDataStoreObject: guidHeader, cbLength, unused, reserved, data
            if start + 36 + length <= len(d):
                self.filedata[guid] = (start + 36, length)

    def file_bytes(self, ref):
        """Bytes for a FileDataReference such as '<ifndf>{GUID}', or None."""
        m = re.fullmatch(r"<ifndf>\{([0-9A-Fa-f-]{36})\}", ref or "")
        loc = self.filedata.get(uuid.UUID(m.group(1))) if m else None
        return bytes(self.d[loc[0]:loc[0] + loc[1]]) if loc else None

    def _revlist(self, sp, stp, cb):
        """Read the revisions of one object space.

        Only revisions in the default context are the live page. Revisions in any other context
        (RevisionManifestStart7FND with a non-zero gctxid) are page-history snapshots that reuse the
        same object ids with older content, so they are skipped rather than merged in.
        """
        d = self.d
        live = True
        for n in iter_list(d, stp, cb):
            i = n.id
            if i in (0x01B, 0x01E):  # RevisionManifestStart4FND / Start6FND: default context
                live = True
            elif i == 0x01F:  # RevisionManifestStart7FND: Start6 fields, then gctxid
                ctx = _xguid(d, n.off + 46)
                live = ctx[0].int == 0 and ctx[1] == 0
            elif i == 0x07C:  # ObjectDataEncryptionKeyV2FNDX
                raise FormatError("password-protected section")
            elif not live:
                continue
            elif i == 0x0B0:
                self._group(sp, *n.ref)
            elif i == 0x05A:
                sp.roots[u32(d, n.off + 20)] = _xguid(d, n.off)

    def _group(self, sp, stp, cb):
        d = self.d
        gid = {}
        for n in iter_list(d, stp, cb):
            i = n.id
            if i == 0x07C:
                raise FormatError("password-protected section")
            if i == 0x022:
                gid = {}
            elif i == 0x024:
                gid[u32(d, n.off)] = uuid.UUID(bytes_le=bytes(d[n.off + 4:n.off + 20]))
            elif i in (0x0A4, 0x0A5, 0x0C4, 0x0C5):
                o = n.off + _ref_len(n.stpf, n.cbf)
                v = u32(d, o)
                jcid = u32(d, o + 4)
                if not (jcid >> 17) & 1:  # not a property-set object
                    continue
                oid = (gid.get(v >> 8), v & 0xFF)
                sp.objs[oid] = Obj(oid, jcid, _parse_props(d, n.ref[0], gid))
            elif i in (0x072, 0x073):  # ObjectDeclarationFileData3(Large)RefCountFND
                o, end = n.off, n.off + n.size - 4
                v = u32(d, o)
                o += 8 + (1 if i == 0x072 else 4)
                strings = []
                for _ in range(2):  # FileDataReference, Extension (StringInStorageBuffer)
                    cch = u32(d, o)
                    if o + 4 + 2 * cch > end:
                        raise FormatError("bad file data reference")
                    strings.append(bytes(d[o + 4:o + 4 + 2 * cch]).decode("utf-16-le", "replace"))
                    o += 4 + 2 * cch
                sp.files[(gid.get(v >> 8), v & 0xFF)] = tuple(strings)


# ------------------------------------------------------------------ property / object ids

J_SECTION, J_PAGESERIES = 0x60007, 0x60008
J_PAGE, J_OUTLINE, J_OE, J_RICH = 0x6000B, 0x6000C, 0x6000D, 0x6000E
J_IMAGE, J_NUMLIST, J_OUTLINEGROUP = 0x60011, 0x60012, 0x60019
J_TABLE, J_ROW, J_CELL, J_TITLE, J_EMBED = 0x60022, 0x60023, 0x60024, 0x6002C, 0x60035
J_PAGEMANIFEST, J_INK = 0x60037, 0x60014
MAX_DEPTH = 200

K_ELEM, K_CONTENT = 0x24001C20, 0x24001C1F
K_UNI, K_ASCII = 0x1C001C22, 0x1C003498
K_RUNIDX, K_RUNFMT = 0x1C001E12, 0x24001E13
K_PSTYLE, K_PSTYLEID = 0x2000342C, 0x1C00345A
K_BOLD, K_ITALIC, K_UNDER, K_STRIKE = 0x08001C04, 0x08001C05, 0x08001C06, 0x08001C07
K_SUP, K_SUB, K_FONT, K_HYPER = 0x08001C08, 0x08001C09, 0x1C001C0A, 0x08001E14
K_LISTNODES, K_LISTFMT = 0x24001C26, 0x1C001C1A
K_TAGS, K_ACTIONSTATUS = 0x40003489, 0x10003470
K_PAGEKIDS, K_PAGEMETA = 0x2C001D63, 0x24003442
K_CACHEDTITLE, K_LEVEL = 0x1C001CF3, 0x14001DFF
K_MODIFIED, K_CREATED_FT = 0x14001D7A, 0x18001C65
K_OFFX, K_OFFY = 0x14001C14, 0x14001C15
K_MAXWIDTH, K_WIDTH_SET = 0x14001C1B, 0x08001CBD
K_ALT, K_IMGNAME, K_FILENAME = 0x1C001E58, 0x1C001DD7, 0x1C001D9C
K_PICTURE, K_COLOR, K_HIGHLIGHT, K_ALIGN = 0x20001C3F, 0x14001C0C, 0x14001C0D, 0x0C003477

MONO = ("consolas", "courier", "lucida console", "monaco", "menlo", "cascadia", "source code", "fira code")


def _s(b):
    if b is None:
        return ""
    return bytes(b).decode("utf-16-le", "replace").rstrip("\x00")


def _kids(sp, o, key):
    """Child objects (in order) referenced by property `key`."""
    out = []
    for oid in o.props.get(key) or []:
        c = sp.objs.get(oid) if oid else None
        if c is not None:
            out.append(c)
    return out


def _one(sp, o, key):
    v = o.props.get(key)
    return sp.objs.get(v) if isinstance(v, tuple) else None


def _time32(b):
    try:
        return (datetime(1980, 1, 1, tzinfo=timezone.utc) + timedelta(seconds=struct.unpack("<I", b)[0])).strftime("%Y-%m-%d %H:%M")
    except Exception:
        return ""


def _filetime(b):
    try:
        t = struct.unpack("<Q", b)[0]
        return (datetime(1601, 1, 1, tzinfo=timezone.utc) + timedelta(microseconds=t // 10)).strftime("%Y-%m-%d %H:%M")
    except Exception:
        return ""


# ------------------------------------------------------------------ rendering

_ESC = re.compile(r"([\\`*_\[\]<])")
_LINESTART = re.compile(r"^([ \t]*)(#{1,6}\s|>|[-+*]\s|\d+[.)]\s)", re.M)
_CTRL = re.compile(r"[\x00-\x08\x0e-\x1f\x7f\ufffc\ufeff]")


def _escape_linestart(m):
    """Stop a line start being read as Markdown syntax: '1. x' -> '1\\. x', '# x' -> '\\# x'."""
    lead, mark = m.group(1), m.group(2)
    if mark[0].isdigit():
        return lead + mark[:-2] + "\\" + mark[-2:]
    return lead + "\\" + mark


class Stats:
    def __init__(self):
        self.images = self.files = self.drawings = self.other = self.saved = 0
        self.media = None  # callable(space, image object) -> relative path of the saved image


def _clean(t):
    t = t.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n").replace("\u2028", "\n")
    return _CTRL.sub("", t)


def _run_style(sp, oid):
    o = sp.objs.get(oid) if oid else None
    p = o.props if o else PropSet()
    font = _s(p.get(K_FONT)).lower()
    return {
        "b": bool(p.get(K_BOLD)), "i": bool(p.get(K_ITALIC)), "s": bool(p.get(K_STRIKE)),
        "link": bool(p.get(K_HYPER)), "mono": any(m in font for m in MONO),
        "u": bool(p.get(K_UNDER)), "color": _rgb(p.get(K_COLOR), "000000"), "hl": _rgb(p.get(K_HIGHLIGHT), "FFFFFF"),
    }


def _rgb(v, default):
    """COLORREF bytes -> 'RRGGBB', or None for automatic / the default colour."""
    if not isinstance(v, (bytes, bytearray)) or len(v) != 4 or bytes(v) == b"\xff\xff\xff\xff":
        return None
    c = "%02X%02X%02X" % (v[0], v[1], v[2])
    # White text is nearly always on a shaded table cell, and shading is not exported, so it
    # would become invisible: treat it like the default colour.
    return None if c in (default, "FFFFFF" if default == "000000" else default) else c


def _wrap(text, style, in_heading):
    if not text.strip():
        return text
    lead = text[:len(text) - len(text.lstrip())]
    trail = text[len(text.rstrip()):]
    core = text.strip()
    if style["mono"] and not in_heading:
        core = "`" + core.replace("`", "'") + "`"
    else:
        core = _ESC.sub(r"\\\1", core)
        if not in_heading:
            if style["b"] and style["i"]:
                core = "***" + core + "***"
            elif style["b"]:
                core = "**" + core + "**"
            elif style["i"]:
                core = "*" + core + "*"
        if style["s"]:
            core = "~~" + core + "~~"
        if not in_heading and not style.get("link"):
            # Markdown has no underline / colour / highlight: use a few simple HTML tags that
            # md2one.py turns back into OneNote formatting.
            if style.get("color"):
                core = '<span style="color:#%s">%s</span>' % (style["color"], core)
            if style.get("hl"):
                core = "<mark>%s</mark>" % core if style["hl"] == "FFFF00" else \
                    '<mark style="background:#%s">%s</mark>' % (style["hl"], core)
            if style.get("u"):
                core = "<u>%s</u>" % core
    return lead + core + trail


_HYPER = re.compile('\ufddfHYPERLINK "([^"]*)"')


def rich_text(sp, o, heading=False):
    """Return (markdown_text, plain_text, is_all_monospace) for a RichText object."""
    # Run boundaries count code units of the stored text (UTF-16 units, or bytes for the ASCII
    # form), so slice the raw bytes and decode each run; slicing the decoded str would drift by
    # one character after every emoji or other non-BMP character.
    uni = o.props.get(K_UNI)
    if uni is not None:
        raw, unit, enc = bytes(uni), 2, "utf-16-le"
    else:
        raw, unit, enc = bytes(o.props.get(K_ASCII) or b""), 1, "cp1252"
    total = len(raw) // unit
    fmts = o.props.get(K_RUNFMT) or []
    idx = o.props.get(K_RUNIDX)
    bounds = list(struct.unpack("<%dI" % (len(idx) // 4), bytes(idx))) if idx else []

    def piece(a, b):
        return raw[a * unit:b * unit].decode(enc, "replace")

    runs, start = [], 0
    n = max(len(fmts), 1)
    for i in range(n):
        end = bounds[i] if i < len(bounds) else total
        end = min(max(end, start), total)
        runs.append((piece(start, end), _run_style(sp, fmts[i] if i < len(fmts) else None)))
        start = end
    if start < total:
        runs.append((piece(start, total), _run_style(sp, None)))

    md, plain, link, all_mono, any_text = [], [], None, True, False
    for rtext, st in runs:
        # inline hyperlinks are encoded as: U+FDDF HYPERLINK "url" <label>
        while True:
            m = _HYPER.search(rtext)
            if not m:
                break
            pre = rtext[:m.start()]
            if pre:
                md.append(_wrap(_clean(pre), st, heading))
                plain.append(_clean(pre))
            link = m.group(1)
            rtext = rtext[m.end():]
        rtext = _clean(rtext.replace("\ufddf", ""))
        if not st["link"] and link and rtext.strip():
            link = None
        if rtext:
            any_text = True
            all_mono = all_mono and st["mono"]
            plain.append(rtext)
            if link and st["link"]:
                label = _wrap(rtext, dict(st, b=False, i=False, s=False, mono=False, u=False), True)
                md.append("[%s](%s)" % (label.strip(), link.replace(" ", "%20").replace(")", "%29")))
            else:
                md.append(_wrap(rtext, st, heading))
    return "".join(md), "".join(plain), (all_mono and any_text)


def _heading_level(sp, o):
    ps = _one(sp, o, K_PSTYLE)
    sid = _s(ps.props.get(K_PSTYLEID)).lower() if ps else ""
    m = re.fullmatch(r"h([1-6])", sid)
    return int(m.group(1)) if m else 0


def _is_numbered(sp, oe):
    for ln in _kids(sp, oe, K_LISTNODES):
        fmt = ln.props.get(K_LISTFMT)
        if fmt:
            return "\ufffd" in bytes(fmt).decode("utf-16-le", "replace"), True
    return False, False


def _tag_state(rich):
    """None if no to-do tag, else True (done) / False (open)."""
    for ps in rich.props.get(K_TAGS) or []:
        if isinstance(ps, PropSet) and K_ACTIONSTATUS in ps.p:
            v = ps.p[K_ACTIONSTATUS]
            return bool(v and bytes(v)[0] & 1) if isinstance(v, (bytes, bytearray)) else bool(v)
    return None


class Renderer:
    def __init__(self, sp, stats, active=None):
        self.sp, self.stats, self.blocks = sp, stats, []
        self.active = set() if active is None else active  # objects being rendered (cycle guard)
        self.in_cell = False

    # blocks: ("list"|"para"|"code"|"head"|"table", text)
    def add(self, kind, text):
        if kind == "code" and self.blocks and self.blocks[-1][0] == "code":
            self.blocks[-1] = ("code", self.blocks[-1][1] + "\n" + text)
        else:
            self.blocks.append((kind, text))

    def text(self):
        out = []
        for i, (kind, t) in enumerate(self.blocks):
            if kind == "code":
                t = "```\n" + t + "\n```"
            if i:
                sep = "\n" if kind == "list" and self.blocks[i - 1][0] == "list" else "\n\n"
                out.append(sep)
            out.append(t)
        return "".join(out).strip() + "\n"

    def container(self, o, depth=0, ldepth=0):
        """Render any node whose children live in ElementChildNodes."""
        for c in _kids(self.sp, o, K_ELEM):
            self.node(c, depth, ldepth)

    def node(self, o, depth=0, ldepth=0):
        # A well-formed page is a tree; a damaged file can link back to an ancestor. Skip such
        # back-links and cap the depth so a bad file is reported instead of crashing the run.
        if o.oid in self.active:
            return
        if len(self.active) >= MAX_DEPTH:
            raise FormatError("page nesting too deep")
        self.active.add(o.oid)
        try:
            self._node(o, depth, ldepth)
        finally:
            self.active.discard(o.oid)

    def _node(self, o, depth, ldepth):
        j = o.jcid
        if j == J_OE:
            self.oe(o, depth, ldepth)
        elif j in (J_OUTLINE, J_OUTLINEGROUP):
            self.container(o, depth, ldepth)
        elif j == J_TABLE:
            self.table(o)
        elif j == J_IMAGE:
            label = _s(o.props.get(K_ALT)) or _s(o.props.get(K_IMGNAME))
            label = re.sub(r"\s+", " ", _clean(label)).strip()
            if len(label) > 80:
                label = label[:77] + "..."
            path = self.stats.media(self.sp, o) if self.stats.media else None
            if path:
                self.stats.saved += 1
                self.add("para", "![%s](%s)" % (re.sub(r"[\[\]\\]", "", label), path))
            else:
                self.stats.images += 1
                self.add("para", "[image omitted%s]" % (": " + label.replace("]", ")") if label else ""))
        elif j == J_EMBED:
            self.stats.files += 1
            self.add("para", "[attachment omitted: %s]" % (_clean(_s(o.props.get(K_FILENAME))).strip() or "file"))
        elif j == J_INK:
            self.stats.drawings += 1
            self.add("para", "[drawing or handwriting omitted]")
        elif j != J_TITLE:
            self.stats.other += 1
            self.add("para", "[unsupported content omitted]")

    def oe(self, oe, depth, ldepth):
        sp = self.sp
        numbered, is_list = _is_numbered(sp, oe)
        parts, plains, heading, mono_line, todo, align = [], [], 0, False, None, 0
        for c in _kids(sp, oe, K_CONTENT):
            if c.jcid == J_RICH:
                heading = heading or _heading_level(sp, c)
                a = c.props.get(K_ALIGN)
                align = align or (a if isinstance(a, int) else 0)
                md, plain, mono = rich_text(sp, c, heading=bool(heading))
                if md.strip():
                    parts.append(md.strip("\n"))
                    plains.append(plain.strip("\n"))
                    mono_line = mono and not is_list
                if todo is None:
                    todo = _tag_state(c)
            else:
                self.node(c, depth, ldepth)  # table / image / file nested in an OE
        text = " ".join(parts)
        child_ld = ldepth
        if text.strip():
            if mono_line:  # code block: use the plain text, Markdown escapes would show literally
                self.add("code", " ".join(plains).replace("```", "'''"))
            elif heading:
                self.add("head", "#" * heading + " " + text.replace("\n", " "))
            else:
                text = _LINESTART.sub(_escape_linestart, text) if not is_list and todo is None else text
                ind = "    " * ldepth
                body = text.replace("\n", "  \n" + ind + ("  " if is_list or todo is not None else ""))
                if is_list or todo is not None:
                    box = "" if todo is None else ("[x] " if todo else "[ ] ")
                    self.add("list", ind + ("1. " if numbered else "- ") + box + body)
                    child_ld = ldepth + 1
                elif align in (1, 2) and not ldepth and not self.in_cell:
                    self.add("para", '<p align="%s">%s</p>' % ({1: "center", 2: "right"}[align],
                                                               text.replace("\n", "<br>")))
                else:
                    self.add("para", ind + body)
        for c in _kids(sp, oe, K_ELEM):
            self.node(c, depth + 1, child_ld)

    def cell_text(self, cell):
        r = Renderer(self.sp, self.stats, self.active)
        r.in_cell = True
        r.container(cell)
        t = "<br>".join(b[1].replace("\n", "<br>").strip() for b in r.blocks if b[1].strip())
        return t.replace("|", "\\|")

    def table(self, tbl):
        rows = []
        for row in _kids(self.sp, tbl, K_ELEM):
            if row.jcid == J_ROW:
                rows.append([self.cell_text(c) for c in _kids(self.sp, row, K_ELEM) if c.jcid == J_CELL])
        if not rows:
            return
        w = max(len(r) for r in rows)
        rows = [r + [""] * (w - len(r)) for r in rows]
        lines = ["| " + " | ".join(rows[0]) + " |", "|" + " --- |" * w]
        lines += ["| " + " | ".join(r) + " |" for r in rows[1:]]
        self.add("table", "\n".join(lines))


class Page:
    def __init__(self):
        self.title, self.level, self.created, self.modified, self.md = "", 1, "", "", ""


def _page_title(sp, page_obj):
    for c in _kids(sp, page_obj, K_ELEM):
        if c.jcid == J_TITLE:
            r = Renderer(sp, Stats())
            for oe in _kids(sp, c, K_ELEM):
                for rt in _kids(sp, oe, K_CONTENT):
                    if rt.jcid == J_RICH:
                        r.blocks.append(("para", rich_text(sp, rt, heading=True)[1].strip()))
            return " ".join(b[1] for b in r.blocks if b[1]).strip()
    return ""


def _inches(v):
    return ("%.2f" % v).rstrip("0").rstrip(".") + "in"


def box_marker(x, y, w=None):
    """Position of one text box / picture on the page, as a Markdown comment md2one understands."""
    return "<!-- box x=%s y=%s%s -->" % (_inches(max(0.0, x)), _inches(max(0.0, y)),
                                          " w=%s" % _inches(w) if w and w > 0 else "")


def render_page(sp, stats, meta):
    pg = Page()
    manifest = sp.objs.get(sp.roots.get(1))
    if manifest is None or manifest.jcid != J_PAGEMANIFEST:
        manifest = next((o for o in sp.objs.values() if o.jcid == J_PAGEMANIFEST), None)
    page_obj = None
    if manifest is not None:
        for c in _kids(sp, manifest, K_CONTENT):
            if c.jcid == J_PAGE:
                page_obj = c
                break
    if page_obj is None:
        return None
    pg.title = _clean(_page_title(sp, page_obj)).strip()
    if meta is not None:
        pg.title = pg.title or _clean(_s(meta.props.get(K_CACHEDTITLE))).strip()
        lv = meta.props.get(K_LEVEL)
        pg.level = struct.unpack("<I", bytes(lv))[0] if lv else 1
        ct = meta.props.get(K_CREATED_FT)
        pg.created = _filetime(ct) if ct else ""
    mt = page_obj.props.get(K_MODIFIED)
    pg.modified = _time32(bytes(mt)) if mt else ""
    r = Renderer(sp, stats)
    kids = [c for c in _kids(sp, page_obj, K_ELEM) if c.jcid != J_TITLE]

    def f(o, k):
        v = o.props.get(k)
        return struct.unpack("<f", bytes(v))[0] if isinstance(v, (bytes, bytearray)) and len(v) == 4 else 0.0

    def pos(o):
        return (round(f(o, K_OFFY), 1), f(o, K_OFFX))

    multi = len(kids) > 1
    for c in sorted(kids, key=pos):
        if multi:  # several boxes on the page: record where each one sits (units are half-inches)
            r.add("box", box_marker(f(c, K_OFFX) / 2, f(c, K_OFFY) / 2,
                                    f(c, K_MAXWIDTH) / 2 if c.props.get(K_WIDTH_SET) else None))
        n = len(r.blocks)
        r.node(c)
        if multi and len(r.blocks) == n:  # box rendered nothing (e.g. empty outline): drop its marker
            r.blocks.pop()
    pg.md = r.text()
    return pg


def section_pages(store, stats):
    """Yield Page objects of one .one file in the order OneNote shows them."""
    root = store.spaces.get(store.root_gosid)
    if root is None:
        return
    sec = root.objs.get(root.roots.get(1))
    if sec is None:
        return
    for series in _kids(root, sec, K_ELEM):
        if series.jcid != J_PAGESERIES:
            continue
        metas = _kids(root, series, K_PAGEMETA)
        gos = [g for g in (series.props.get(K_PAGEKIDS) or []) if g]
        for i, g in enumerate(gos):
            sp = store.spaces.get(g)
            if sp is None:
                continue
            pg = render_page(sp, stats, metas[i] if i < len(metas) else None)
            if pg:
                yield pg


# ------------------------------------------------------------------ files & CLI

_BAD = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = re.compile(r"^(con|prn|aux|nul|com\d|lpt\d)$", re.I)


def safe_name(name, fallback="Untitled", limit=100):
    n = _BAD.sub("-", name).strip(" .")
    n = re.sub(r"\s+", " ", n)[:limit].strip(" .")
    if not n or set(n) <= {"-"}:
        n = fallback
    if _RESERVED.match(n.split(".")[0]):
        n = "_" + n
    return n


def front_matter(pg, section, order=None):
    def q(v):
        return '"' + v.replace("\\", "\\\\").replace('"', '\\"') + '"'
    lines = ["---", "title: " + q(pg.title or "Untitled"), "section: " + q(section), "level: %d" % pg.level]
    if order is not None:
        lines.append("order: %d" % order)
    if pg.created:
        lines.append("created: " + pg.created)
    if pg.modified:
        lines.append("modified: " + pg.modified)
    return "\n".join(lines + ["---", ""])


class _ImageSaver:
    """Saves page images as SECTION/images/<content hash>.<ext> and returns the relative link."""

    def __init__(self, store, target, out_root):
        self.store, self.dir, self.root = store, target / "images", out_root.resolve()

    def __call__(self, sp, img):
        ref = img.props.get(K_PICTURE)
        ref, ext = sp.files.get(ref, (None, "")) if isinstance(ref, tuple) else (None, "")
        data = self.store.file_bytes(ref)
        if not data:
            return None
        ext = ext.lower() if re.fullmatch(r"\.[A-Za-z0-9]{1,5}", ext or "") else ".bin"
        name = hashlib.sha256(data).hexdigest()[:16] + ext
        dest = (self.dir / name).resolve()
        if self.root not in dest.parents:
            raise FormatError("refusing to write outside the output folder")
        if not dest.exists():
            self.dir.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(data)
        return "images/" + name


def convert_file(path, out_root, rel_dir, stats, front=True, images=True):
    size = path.stat().st_size
    if size == 0:
        return 0, "empty file"
    with open(path, "rb") as f, mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ) as mm:
        store = Store(mm)
        section = safe_name(path.stem, "Section")
        target = out_root.joinpath(*[safe_name(p) for p in rel_dir], section)
        if images:
            stats.media = _ImageSaver(store, target, out_root)
        used, n = set(), 0
        for pg in section_pages(store, stats):
            base = safe_name(pg.title)
            name, k = base, 2
            while name.lower() in used:
                name, k = "%s (%d)" % (base, k), k + 1
            used.add(name.lower())
            dest = (target / (name + ".md")).resolve()
            if out_root.resolve() not in dest.parents:  # belt and braces: never write outside
                raise FormatError("refusing to write outside the output folder")
            target.mkdir(parents=True, exist_ok=True)
            body = (front_matter(pg, path.stem, n + 1) if front else "") + pg.md
            dest.write_text(body, encoding="utf-8", newline="\n")
            n += 1
        stats.media = None
        return n, ""


def main(argv=None):
    ap = argparse.ArgumentParser(description="Convert OneNote .one files to Markdown (offline, read-only).")
    ap.add_argument("input", help=".one file or a folder containing .one files")
    ap.add_argument("output", help="folder to write Markdown into (created if needed)")
    ap.add_argument("--no-front-matter", action="store_true")
    ap.add_argument("--no-images", action="store_true", help="leave an [image omitted] marker instead of saving images")
    a = ap.parse_args(argv)

    src, out = Path(a.input), Path(a.output)
    if src.is_dir():
        files = sorted(p for p in src.rglob("*.one") if p.is_file() and "recyclebin" not in str(p).lower())
        base = src
    elif src.is_file():
        files, base = [src], src.parent
    else:
        sys.exit("Input not found: %s" % src)
    if not files:
        sys.exit("No .one files found.")
    if out.is_dir() and any(out.iterdir()):
        print("Note: %s is not empty; pages with the same name will be overwritten.\n" % out)
    out.mkdir(parents=True, exist_ok=True)
    try:
        if out.resolve() in src.resolve().parents or out.resolve() == src.resolve():
            sys.exit("Output folder must not contain the input.")
    except OSError:
        pass

    stats, total, problems = Stats(), 0, []
    for f in files:
        rel = f.parent.relative_to(base).parts
        try:
            n, note = convert_file(f, out, rel, stats, front=not a.no_front_matter, images=not a.no_images)
            total += n
            print("%-60s %3d pages%s" % (str(Path(*rel, f.name))[:60], n, ("  (" + note + ")") if note else ""))
        except Exception as e:  # one unreadable section must not stop the others
            problems.append((f, str(e)))
            print("%-60s SKIPPED: %s" % (str(Path(*rel, f.name))[:60], e))
    print("\n%d pages written to %s" % (total, out))
    if stats.saved:
        print("%d images saved next to the pages (in each section's images folder)." % stats.saved)
    if stats.images or stats.files or stats.drawings or stats.other:
        print("Not extracted (text only), marked in the text: %d images, %d attached files, "
              "%d drawings/handwriting, %d other items." % (stats.images, stats.files, stats.drawings, stats.other))
    if problems:
        print("%d file(s) skipped (password-protected or unreadable)." % len(problems))
    return 1 if problems and not total else 0


if __name__ == "__main__":
    sys.exit(main())
