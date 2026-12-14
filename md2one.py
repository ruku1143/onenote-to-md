#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""
md2one.py - prepare a folder of Markdown files for import into OneNote (step 1 of 2).

  * Pure Python 3.10+, standard library only. Offline: opens no sockets, spawns no processes.
  * Reads only the Markdown folder; writes only inside the staging folder you name.

Usage
  python md2one.py MARKDOWN_DIR STAGE_DIR

Each folder of .md files becomes a OneNote section (folders above it become section groups) and each
file becomes a page. The result is OneNote page XML in STAGE_DIR plus a manifest.json. Step 2,
import-to-onenote.ps1, then creates a NEW notebook from it with the desktop OneNote app on Windows.

Front matter written by one2md.py (title, level, order, created) is used when present: the page
title, sub-page level, page order and original creation date. Files without it work too: the title
comes from a leading "# Heading" or else the file name.

Markdown understood: headings, paragraphs and line breaks, bold / italic / strikethrough, inline code,
links, bulleted and numbered lists (nested), to-do items "- [ ]" / "- [x]", tables, fenced code
blocks, block quotes. Anything else is kept as plain text: nothing is dropped. Raw HTML in the
Markdown is shown as text, never passed to OneNote as markup.
"""

from __future__ import annotations

import argparse
import base64
import html
import json
import re
import struct
import sys
import urllib.parse
from pathlib import Path

from one2md import safe_name

NS = "http://schemas.microsoft.com/office/onenote/2013/onenote"
MAX_LEVEL = 3

# ------------------------------------------------------------------ front matter

_FM = re.compile(r"---[ \t]*\n(.*?)\n---[ \t]*(?:\n|$)", re.S)


def split_front_matter(text):
    """Return (dict, body). Only simple `key: value` lines are read (what one2md writes)."""
    text = text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    m = _FM.match(text)
    if not m:
        return {}, text
    meta = {}
    for line in m.group(1).split("\n"):
        k, sep, v = line.partition(":")
        if not sep or not re.fullmatch(r"[A-Za-z_][\w-]*", k.strip()):
            continue
        v = v.strip()
        if len(v) >= 2 and v[0] == v[-1] == '"':
            v = re.sub(r"\\(.)", r"\1", v[1:-1])
        elif len(v) >= 2 and v[0] == v[-1] == "'":
            v = v[1:-1].replace("''", "'")
        meta[k.strip().lower()] = v
    return meta, text[m.end():]


# ------------------------------------------------------------------ inline Markdown -> OneNote HTML

_INLINE = re.compile(r"""
  (?P<esc>\\[!-/:-@\[-`{-~])
| (?P<code>(?P<ticks>`+)(?P<ctext>.+?)(?P=ticks))
| (?P<auto><(?P<aurl>(?:https?|mailto|onenote):[^<>\s]+)>)
| (?P<link>\[(?P<ltext>(?:\\.|[^\[\]\\])*)\]\((?P<lurl><[^<>\n]*>|(?:\\.|[^()\s\\]|\([^()\s]*\))*)(?:\s+"[^"]*")?\))
| (?P<bi>\*\*\*(?=\S)(?P<bitext>.+?)(?<=\S)\*\*\*)
| (?P<b>\*\*(?=\S)(?P<btext>.+?)(?<=\S)\*\*|__(?=\S)(?P<btext2>.+?)(?<=\S)__)
| (?P<i>\*(?=[^\s*])(?P<itext>.+?)(?<=[^\s*])\*|(?<!\w)_(?=\S)(?P<itext2>.+?)(?<=\S)_(?!\w))
| (?P<s>~~(?=\S)(?P<stext>.+?)(?<=\S)~~)
| (?P<u><u>(?P<utext>.+?)</u>)
| (?P<mark><mark(?:\s+style="background(?:-color)?:\s*\#(?P<mcol>[0-9A-Fa-f]{6})\s*;?")?>(?P<mtext>.+?)</mark>)
| (?P<color><span\s+style="color:\s*\#(?P<ccol>[0-9A-Fa-f]{6})\s*;?">(?P<coltext>.+?)</span>)
""", re.X)

_BAD_SCHEMES = ("javascript", "vbscript", "data")


def _esc(t):
    return html.escape(t, quote=False)


def _span(style, inner):
    return "<span style='%s'>%s</span>" % (style, inner)


def _href(url):
    url = re.sub(r"\\([!-/:-@\[-`{-~])", r"\1", url.strip().strip("<>"))
    scheme = re.match(r"([A-Za-z][A-Za-z0-9+.-]*):", url)
    if scheme and scheme.group(1).lower() in _BAD_SCHEMES:
        return None
    return url


def inline(text):
    """Convert one line of inline Markdown to the HTML subset OneNote accepts inside <one:T>."""
    out, pos = [], 0
    for m in _INLINE.finditer(text):
        out.append(_esc(text[pos:m.start()]))
        pos = m.end()
        g = m.lastgroup
        if m.group("esc"):
            out.append(_esc(m.group("esc")[1]))
        elif m.group("code"):
            c = m.group("ctext")
            if len(c) > 2 and c[0] == c[-1] == " ":
                c = c[1:-1]
            out.append(_span("font-family:Consolas", _esc(c)))
        elif m.group("auto"):
            u = _href(m.group("aurl"))
            out.append('<a href="%s">%s</a>' % (html.escape(u), _esc(u)) if u else _esc(m.group("aurl")))
        elif m.group("link"):
            label = inline(m.group("ltext"))
            u = _href(m.group("lurl"))
            out.append('<a href="%s">%s</a>' % (html.escape(u), label) if u else label)
        elif m.group("bi"):
            out.append(_span("font-weight:bold;font-style:italic", inline(m.group("bitext"))))
        elif m.group("b"):
            out.append(_span("font-weight:bold", inline(m.group("btext") or m.group("btext2"))))
        elif m.group("i"):
            out.append(_span("font-style:italic", inline(m.group("itext") or m.group("itext2"))))
        elif m.group("s"):
            out.append(_span("text-decoration:line-through", inline(m.group("stext"))))
        elif m.group("u"):
            out.append(_span("text-decoration:underline", inline(m.group("utext"))))
        elif m.group("mark"):
            out.append(_span("background:#%s" % (m.group("mcol") or "FFFF00").upper(), inline(m.group("mtext"))))
        elif m.group("color"):
            out.append(_span("color:#%s" % m.group("ccol").upper(), inline(m.group("coltext"))))
        else:  # pragma: no cover - every alternative is handled above
            out.append(_esc(m.group(g)))
    out.append(_esc(text[pos:]))
    return "".join(out)


# ------------------------------------------------------------------ block Markdown -> outline tree

class OE:
    """One OneNote outline element: a paragraph, list item, heading, code line or table."""

    def __init__(self, html_text="", style="p", lst=None, tag=None, rows=None, image=None, align=None, box=None):
        self.html, self.style, self.list, self.tag, self.rows = html_text, style, lst, tag, rows
        self.box = box  # (x, y, width or None) in inches: marks the start of a positioned text box
        self.image, self.align = image, align  # image: (format, bytes, (w, h) in points or None)
        self.children, self.extra = [], []  # extra: raw continuation lines of a list item


_FENCE = re.compile(r"^([ \t]*)(`{3,}|~{3,})")
_HEAD = re.compile(r"^ {0,3}(#{1,6})(?:[ \t]+(.*?))?(?:[ \t]+#+)?[ \t]*$")
_SETEXT = re.compile(r"^ {0,3}(=+|-+)[ \t]*$")
_HR = re.compile(r"^ {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$")
_ITEM = re.compile(r"^([ \t]*)([-+*]|\d{1,9}[.)])(?:[ \t]+(.*))?$")
_TASK = re.compile(r"^\[([ xX])\](?:[ \t]+|$)")
_TSEP = re.compile(r"^[ \t]*\|?[ \t]*:?-+:?[ \t]*(\|[ \t]*:?-+:?[ \t]*)*\|?[ \t]*$")
_QUOTE = re.compile(r"^[ \t]*>[ \t]?(.*)$")
_BOX = re.compile(r"^[ \t]*<!--[ \t]*box[ \t]+x=(\d+(?:\.\d+)?)in[ \t]+y=(\d+(?:\.\d+)?)in"
                  r"(?:[ \t]+w=(\d+(?:\.\d+)?)in)?[ \t]*-->[ \t]*$")
_ALIGNED = re.compile(r'^[ \t]*<p\s+align="(center|right|left)">(.*)</p>[ \t]*$', re.I)
_IMAGE = re.compile(r'!\[(?P<alt>(?:\\.|[^\[\]\\])*)\]\((?P<src><[^<>\n]*>|[^()\s]+)(?:\s+"[^"]*")?\)')


def segment_oes(seg, images=None, **kw):
    """Turn one line of Markdown into OEs: text runs, and a separate OE for each image."""
    out, pos = [], 0
    for m in _IMAGE.finditer(seg):
        if seg[pos:m.start()].strip():
            out.append(OE(inline(seg[pos:m.start()].strip()), **kw))
        pos = m.end()
        img = images(m.group("src")) if images else None
        alt = re.sub(r"\\(.)", r"\1", m.group("alt"))
        out.append(OE(image=img, **kw) if img else OE(_esc("[image not found: %s]" % (alt or m.group("src"))), **kw))
    if seg[pos:].strip() or not out:
        out.append(OE(inline(seg[pos:].strip()), **kw))
    return out


def _split_hard_breaks(lines):
    """Join soft-wrapped lines; a line ending in two spaces or a backslash starts a new segment."""
    segs, cur = [], []
    for ln in lines:
        hard = ln.endswith("  ") or (ln.endswith("\\") and not ln.endswith("\\\\"))
        piece = ln.rstrip()
        if piece.endswith("\\") and hard:
            piece = piece[:-1].rstrip()
        cur.append(piece.strip())
        if hard:
            segs.append(" ".join(p for p in cur if p))
            cur = []
    if cur:
        segs.append(" ".join(p for p in cur if p))
    return [s for s in segs if s] or [""]


def _cells(row):
    row = row.strip()
    if row.startswith("|"):
        row = row[1:]
    if row.endswith("|") and not row.endswith("\\|"):
        row = row[:-1]
    return [c.strip() for c in re.split(r"(?<!\\)\|", row)]


def parse_blocks(text, images=None):
    """Parse Markdown into a list of top-level OEs (children nested by indentation).

    images: optional callable(src) -> (format, bytes, size) used to load ![alt](src) images.
    """
    lines = text.expandtabs(4).split("\n")
    root, stack, para = [], [], []
    state = {"para_indent": 0, "item": None, "fence": None}

    def attach(oe, indent, push=False):
        while stack and stack[-1][0] >= indent:
            stack.pop()
        (stack[-1][1].children if stack else root).append(oe)
        if push:
            stack.append((indent, oe))

    def flush():
        if para:
            for seg in _split_hard_breaks(para):
                for oe in segment_oes(seg, images):
                    attach(oe, state["para_indent"])
            para.clear()

    def end_item():
        state["item"] = None

    i = 0
    while i < len(lines):
        line = lines[i]
        i += 1
        fence = state["fence"]
        if fence is not None:
            indent, mark, body = fence
            if line.strip().startswith(mark[0] * len(mark)) and not line.strip().strip(mark[0]):
                for code in body or [""]:
                    attach(OE(_esc(code).replace(" ", "&nbsp;"), "code"), indent)
                state["fence"] = None
            else:
                body.append(line[indent:] if line[:indent].strip() == "" else line.lstrip())
            continue
        if not line.strip():
            flush()
            end_item()
            continue
        indent = len(line) - len(line.lstrip(" "))
        m = _FENCE.match(line)
        if m:
            flush()
            end_item()
            state["fence"] = (len(m.group(1)), m.group(2), [])
            continue
        if para and _SETEXT.match(line):
            level = "h1" if line.strip()[0] == "=" else "h2"
            title = " ".join(p.strip() for p in para)
            para.clear()
            attach(OE(inline(title), level), 0)
            continue
        if _HR.match(line):
            flush()
            end_item()
            continue
        m = _HEAD.match(line)
        if m:
            flush()
            end_item()
            attach(OE(inline((m.group(2) or "").strip()), "h%d" % len(m.group(1))), 0)
            continue
        if "|" in line and i < len(lines) and _TSEP.match(lines[i]) and "-" in lines[i]:
            flush()
            end_item()
            rows = [_cells(line)]
            i += 1  # skip the separator row
            while i < len(lines) and lines[i].strip() and "|" in lines[i]:
                rows.append(_cells(lines[i]))
                i += 1
            attach(OE(style=None, rows=rows), indent)
            continue
        m = _ITEM.match(line)
        if m and not (para and m.group(2)[0].isdigit() and not m.group(2).startswith("1")):
            flush()
            content = m.group(3) or ""
            tag = None
            t = _TASK.match(content)
            if t:
                tag, content = t.group(1) != " ", content[t.end():]
            kind = "number" if m.group(2)[0].isdigit() else "bullet"
            item = OE(lst=kind if tag is None else None, tag=tag)
            item.extra.append(content)
            attach(item, len(m.group(1)), push=True)
            state["item"] = item
            continue
        b = _BOX.match(line)
        if b:  # start of a new text box at a fixed position on the page
            flush()
            end_item()
            stack.clear()
            w = float(b.group(3)) if b.group(3) else None
            root.append(OE(box=(min(float(b.group(1)), 100.0), min(float(b.group(2)), 400.0),
                                min(w, 40.0) if w else None)))
            continue
        a = _ALIGNED.match(line)
        if a:
            flush()
            end_item()
            for part in re.split(r"<br\s*/?>", a.group(2), flags=re.I):
                for oe in segment_oes(part, images, align=a.group(1).lower()):
                    attach(oe, indent)
            continue
        q = _QUOTE.match(line)
        if q and not para:
            flush()
            end_item()
            attach(OE(_span("font-style:italic", inline(q.group(1).strip()))), indent)
            continue
        if state["item"] is not None and not para:
            state["item"].extra.append(line.strip() + ("  " if line.endswith("  ") else ""))
            continue
        if not para:
            state["para_indent"] = indent
        para.append(line.lstrip(" "))
    flush()
    if state["fence"] is not None:  # unclosed fence: keep the text
        indent, _, body = state["fence"]
        for code in body:
            attach(OE(_esc(code).replace(" ", "&nbsp;"), "code"), indent)
    _finish_items(root, images)
    for n in _walk(root):
        if n.rows is not None:  # table cells: split <br> lines and images into OEs
            n.rows = [[[oe for part in re.split(r"<br\s*/?>", cell, flags=re.I) for oe in segment_oes(part, images)]
                       for cell in row] for row in n.rows]
    return root


def _walk(nodes):
    for n in nodes:
        yield n
        yield from _walk(n.children)


def _finish_items(nodes, images=None):
    for n in nodes:
        if n.extra:
            oes = [oe for seg in _split_hard_breaks(n.extra) for oe in segment_oes(seg, images)]
            first = oes.pop(0)
            n.html, n.image = first.html, first.image
            n.children[:0] = oes
            n.extra = []
        _finish_items(n.children, images)


# ------------------------------------------------------------------ OneNote XML

STYLES = {  # name: (font, size, color, bold, italic)
    "p": ("Calibri", "11.0", "automatic", False, False),
    "h1": ("Calibri Light", "20.0", "#1E4E79", False, False),
    "h2": ("Calibri Light", "14.0", "#2E75B5", False, False),
    "h3": ("Calibri Light", "12.0", "#1F3763", False, False),
    "h4": ("Calibri Light", "12.0", "#2F5496", False, True),
    "h5": ("Calibri", "11.0", "#2E75B5", False, False),
    "h6": ("Calibri", "11.0", "#2E75B5", False, True),
    "code": ("Consolas", "9.0", "automatic", False, False),
}


def _attr(v):
    return html.escape(str(v), quote=True)


def _cdata(s):
    return "<![CDATA[" + s.replace("]]>", "]]]]><![CDATA[>") + "]]>"


class _PageXml:
    def __init__(self):
        self.styles, self.tags, self.out = {}, False, []

    def style(self, name):
        if name not in self.styles:
            self.styles[name] = len(self.styles)
        return self.styles[name]

    def oe(self, n, number=1):
        w = self.out.append
        align = ' alignment="%s"' % n.align if n.align in ("center", "right") else ""
        w('<one:OE quickStyleIndex="%d"%s>' % (self.style(n.style or "p"), align))
        if n.tag is not None:
            self.tags = True
            w('<one:Tag index="0" completed="%s"/>' % ("true" if n.tag else "false"))
        if n.list == "bullet":
            w('<one:List><one:Bullet bullet="2" fontSize="11.0"/></one:List>')
        elif n.list == "number":
            w('<one:List><one:Number numberSequence="0" numberFormat="##." fontSize="11.0" text="%d."/></one:List>' % number)
        if n.rows is not None:
            self.table(n.rows)
        elif n.image is not None:
            self.image(*n.image)
        else:
            w("<one:T>%s</one:T>" % _cdata(n.html))
        if n.children:
            self.children(n.children)
        w("</one:OE>")

    def children(self, nodes):
        self.out.append("<one:OEChildren>")
        number = 0
        for n in nodes:
            number = number + 1 if n.list == "number" else 0
            self.oe(n, number)
        self.out.append("</one:OEChildren>")

    def image(self, fmt, data, size):
        w = self.out.append
        w('<one:Image format="%s">' % fmt)
        if size:
            w('<one:Size width="%.1f" height="%.1f" isSetByUser="true"/>' % size)
        w("<one:Data>%s</one:Data></one:Image>" % base64.b64encode(data).decode("ascii"))

    def table(self, rows):
        w = self.out.append
        width = max(len(r) for r in rows)
        rows = [r + [""] * (width - len(r)) for r in rows]
        w('<one:Table bordersVisible="true"><one:Columns>')
        for c in range(width):
            longest = max(max((len(_plain(o.html)) for o in r[c]), default=0) for r in rows)
            if any(o.image for r in rows for o in r[c]):
                longest = max(longest, 40)
            w('<one:Column index="%d" width="%.1f"/>' % (c, min(300.0, max(60.0, longest * 6.5))))
        w("</one:Columns>")
        for ri, row in enumerate(rows):
            w("<one:Row>")
            for cell in row:
                w("<one:Cell><one:OEChildren>")
                for oe in cell or [OE()]:
                    if ri == 0 and oe.html and oe.image is None:
                        oe.html = _span("font-weight:bold", oe.html)
                    self.oe(oe)
                w("</one:OEChildren></one:Cell>")
            w("</one:Row>")
        w("</one:Table>")


def page_xml(title, blocks):
    """Return the OneNote 2013 page XML (without the page ID, which the importer adds)."""
    px = _PageXml()
    outlines = [[None, []]]  # content before the first box marker goes in an unpositioned outline
    for b in blocks:
        if b.box is not None:
            outlines.append([b.box, []])
        else:
            outlines[-1][1].append(b)
    for z, (box, items) in enumerate(o for o in outlines if o[1]):
        px.out.append("<one:Outline>")
        if box:
            x, y, w = box
            px.out.append('<one:Position x="%.1f" y="%.1f" z="%d"/>' % (x * 72, y * 72, z))
            if w:
                px.out.append('<one:Size width="%.1f" height="15.0" isSetByUser="true"/>' % (w * 72))
        px.children(items)
        px.out.append("</one:Outline>")
    head = ['<?xml version="1.0" encoding="utf-8"?>', '<one:Page xmlns:one="%s">' % NS]
    if px.tags:
        head.append('<one:TagDef index="0" type="0" symbol="3" fontColor="automatic" '
                    'highlightColor="none" name="To Do"/>')
    for name, idx in px.styles.items():
        font, size, color, bold, italic = STYLES[name]
        head.append('<one:QuickStyleDef index="%d" name="%s" fontColor="%s" highlightColor="automatic" '
                    'font="%s" fontSize="%s" spaceBefore="0.0" spaceAfter="0.0"%s%s/>'
                    % (idx, name, color, _attr(font), size, ' bold="true"' if bold else "",
                       ' italic="true"' if italic else ""))
    head.append("<one:Title><one:OE><one:T>%s</one:T></one:OE></one:Title>" % _cdata(_esc(title)))
    return "\n".join(head) + "\n" + "".join(px.out) + "\n</one:Page>\n"


# ------------------------------------------------------------------ files & CLI

def _plain(h):
    return html.unescape(re.sub(r"<[^>]+>", "", h)).replace("\xa0", " ").strip()


IMAGE_FORMATS = {".png": "png", ".jpg": "jpg", ".jpeg": "jpg", ".gif": "gif", ".bmp": "bmp", ".emf": "emf"}
MAX_IMAGE = 25 * 1024 * 1024
MAX_WIDTH_PT = 480.0


def image_size(data, fmt):
    """Natural size in points (96 dpi), scaled down to MAX_WIDTH_PT, or None if unknown."""
    try:
        if fmt == "png" and data[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", data[16:24])
        elif fmt == "gif" and data[:3] == b"GIF":
            w, h = struct.unpack("<HH", data[6:10])
        elif fmt == "bmp" and data[:2] == b"BM":
            w, h = struct.unpack("<ii", data[18:26])
        elif fmt == "jpg" and data[:2] == b"\xff\xd8":
            i, w = 2, 0
            while i + 9 < len(data) and data[i] == 0xFF:
                marker, seglen = data[i + 1], struct.unpack(">H", data[i + 2:i + 4])[0]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h, w = struct.unpack(">HH", data[i + 5:i + 9])
                    break
                i += 2 + seglen
            if not w:
                return None
        elif fmt == "emf" and len(data) >= 40:
            left, top, right, bottom = struct.unpack("<iiii", data[24:40])  # rclFrame, 0.01 mm
            w, h = (right - left) / 2540 * 96, (bottom - top) / 2540 * 96
        else:
            return None
    except struct.error:
        return None
    w, h = abs(w) * 0.75, abs(h) * 0.75
    if w <= 0 or h <= 0:
        return None
    if w > MAX_WIDTH_PT:
        w, h = MAX_WIDTH_PT, h * MAX_WIDTH_PT / w
    return (w, h)


def image_index(root):
    """Image files under the Markdown folder by lower-case file name (unique names only).

    one2md names images by content hash, so a link still resolves after a page has been moved
    to another folder during restructuring."""
    seen = {}
    for f in root.rglob("*"):
        if f.is_file() and f.suffix.lower() in IMAGE_FORMATS:
            key = f.name.lower()
            seen[key] = None if key in seen else f
    return {k: v for k, v in seen.items() if v is not None}


def image_loader(md_file, root, index):
    """Return a loader for ![](src) links in md_file. Only files inside root are ever read."""
    root = root.resolve()

    def load(src):
        src = urllib.parse.unquote(src.strip().strip("<>"))
        if not src or re.match(r"[A-Za-z][A-Za-z0-9+.-]*:", src) or src.startswith(("/", "\\")):
            return None  # web links, absolute paths and drive letters are not followed
        path = (md_file.parent / src).resolve()
        if root not in path.parents or not path.is_file():
            path = index.get(Path(src.replace("\\", "/")).name.lower())
        if path is None or root not in path.resolve().parents:
            return None
        fmt = IMAGE_FORMATS.get(path.suffix.lower())
        if fmt is None or path.stat().st_size > MAX_IMAGE:
            return None
        data = path.read_bytes()
        return fmt, data, image_size(data, fmt)
    return load


def convert_page(path, root=None, index=None):
    """Return (title, level, order, created_iso, xml) for one Markdown file."""
    meta, body = split_front_matter(path.read_text(encoding="utf-8", errors="replace"))
    images = image_loader(path, root or path.parent, index or {})
    blocks = parse_blocks(body, images)
    title = meta.get("title", "").strip()
    k = 1 if blocks and blocks[0].box is not None else 0  # skip a leading box marker
    if len(blocks) > k and blocks[k].style == "h1" and not blocks[k].children and blocks[k].rows is None:
        first = _plain(blocks[k].html)
        if not title or first == title:  # the leading heading is the title: don't repeat it
            title = title or first
            blocks = blocks[:k] + blocks[k + 1:]
    title = title or path.stem
    try:
        level = min(MAX_LEVEL, max(1, int(meta.get("level", "1"))))
    except ValueError:
        level = 1
    try:
        order = int(meta["order"])
    except (KeyError, ValueError):
        order = None
    created = None
    m = re.fullmatch(r"(\d{4}-\d\d-\d\d)[ T](\d\d:\d\d)(?::\d\d)?Z?", meta.get("created", "").strip())
    if m:
        created = "%sT%s:00.000Z" % m.groups()
    return title, level, order, created, page_xml(title, blocks)


def _onenote_name(name, fallback):
    return re.sub(r"[#%&]", "-", safe_name(name, fallback)).strip(" .-") or fallback


def collect(src):
    """Group the Markdown files into sections: {(group names..., section name): [files]}."""
    sections = {}
    for f in sorted(src.rglob("*")):
        rel = f.relative_to(src)
        if not f.is_file() or f.suffix.lower() not in (".md", ".markdown"):
            continue
        if any(p.startswith(".") for p in rel.parts):  # .git, .obsidian, hidden files
            continue
        folders = rel.parts[:-1] or (src.resolve().name,)
        key = tuple(_onenote_name(p, "Section") for p in folders)
        sections.setdefault(key, []).append(f)
    return sections


def main(argv=None):
    ap = argparse.ArgumentParser(description="Prepare Markdown files for import into a new OneNote notebook.")
    ap.add_argument("markdown", help="folder of .md files (sub-folders become sections / section groups)")
    ap.add_argument("stage", help="new or empty folder to write the import files into")
    a = ap.parse_args(argv)

    src, stage = Path(a.markdown), Path(a.stage)
    if not src.is_dir():
        sys.exit("Markdown folder not found: %s" % src)
    if stage.exists() and (not stage.is_dir() or any(stage.iterdir())):
        sys.exit("Staging folder must be new or empty: %s" % stage)
    if stage.resolve() == src.resolve() or src.resolve() in stage.resolve().parents:
        sys.exit("Staging folder must not be inside the Markdown folder.")
    sections = collect(src)
    if not sections:
        sys.exit("No .md files found.")

    index = image_index(src)
    pages_dir = stage / "pages"
    pages_dir.mkdir(parents=True)
    manifest, count, problems = [], 0, []
    for key in sorted(sections, key=lambda k: [p.lower() for p in k]):
        pages = []
        for f in sections[key]:
            try:
                title, level, order, created, xml = convert_page(f, src, index)
            except Exception as e:  # report and carry on with the other pages
                problems.append(f)
                print("SKIPPED %s: %s" % (f.relative_to(src), e))
                continue
            pages.append((order is None, order or 0, created or "", title.lower(), title, level, created, xml))
        pages.sort(key=lambda p: p[:4])
        entries = []
        for _, _, _, _, title, level, created, xml in pages:
            count += 1
            name = "pages/%05d.xml" % count
            (stage / name).write_text(xml, encoding="utf-8", newline="\n")
            entries.append({"file": name, "title": title, "level": level, "created": created})
        manifest.append({"groups": list(key[:-1]), "name": key[-1], "pages": entries})
        print("%-60s %3d pages" % ("/".join(key)[:60], len(entries)))
    (stage / "manifest.json").write_text(
        json.dumps({"version": 1, "sections": manifest}, ensure_ascii=False, indent=1), encoding="utf-8")
    print("\n%d pages prepared in %s" % (count, stage))
    if problems:
        print("%d file(s) skipped." % len(problems))
    print("Next, on Windows with desktop OneNote:\n  powershell -ExecutionPolicy Bypass -File import-to-onenote.ps1 "
          "-Stage \"%s\" -Notebook \"C:\\OneNoteImport\\My notebook\"" % stage)
    return 1 if problems and not count else 0


if __name__ == "__main__":
    sys.exit(main())
