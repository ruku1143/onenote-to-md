#!/usr/bin/env python3
"""
md2one.py - prepare a folder of Markdown files for import into OneNote (step 1 of 2).

  * Pure Python 3.9+, standard library only. Offline: opens no sockets, spawns no processes.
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
import html
import json
import re
import sys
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
        else:  # pragma: no cover - every alternative is handled above
            out.append(_esc(m.group(g)))
    out.append(_esc(text[pos:]))
    return "".join(out)


# ------------------------------------------------------------------ block Markdown -> outline tree

class OE:
    """One OneNote outline element: a paragraph, list item, heading, code line or table."""

    def __init__(self, html_text="", style="p", lst=None, tag=None, rows=None):
        self.html, self.style, self.list, self.tag, self.rows = html_text, style, lst, tag, rows
        self.children, self.extra = [], []  # extra: raw continuation lines of a list item


_FENCE = re.compile(r"^([ \t]*)(`{3,}|~{3,})")
_HEAD = re.compile(r"^ {0,3}(#{1,6})(?:[ \t]+(.*?))?(?:[ \t]+#+)?[ \t]*$")
_SETEXT = re.compile(r"^ {0,3}(=+|-+)[ \t]*$")
_HR = re.compile(r"^ {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$")
_ITEM = re.compile(r"^([ \t]*)([-+*]|\d{1,9}[.)])(?:[ \t]+(.*))?$")
_TASK = re.compile(r"^\[([ xX])\](?:[ \t]+|$)")
_TSEP = re.compile(r"^[ \t]*\|?[ \t]*:?-+:?[ \t]*(\|[ \t]*:?-+:?[ \t]*)*\|?[ \t]*$")
_QUOTE = re.compile(r"^[ \t]*>[ \t]?(.*)$")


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


def parse_blocks(text):
    """Parse Markdown into a list of top-level OEs (children nested by indentation)."""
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
                attach(OE(inline(seg)), state["para_indent"])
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
    _finish_items(root)
    return root


def _finish_items(nodes):
    for n in nodes:
        if n.extra:
            segs = _split_hard_breaks(n.extra)
            n.html = inline(segs[0])
            n.children[:0] = [OE(inline(s)) for s in segs[1:]]
            n.extra = []
        _finish_items(n.children)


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
        w('<one:OE quickStyleIndex="%d">' % self.style(n.style or "p"))
        if n.tag is not None:
            self.tags = True
            w('<one:Tag index="0" completed="%s"/>' % ("true" if n.tag else "false"))
        if n.list == "bullet":
            w('<one:List><one:Bullet bullet="2" fontSize="11.0"/></one:List>')
        elif n.list == "number":
            w('<one:List><one:Number numberSequence="0" numberFormat="##." fontSize="11.0" text="%d."/></one:List>' % number)
        if n.rows is not None:
            self.table(n.rows)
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

    def table(self, rows):
        w = self.out.append
        width = max(len(r) for r in rows)
        rows = [r + [""] * (width - len(r)) for r in rows]
        w('<one:Table bordersVisible="true"><one:Columns>')
        for c in range(width):
            longest = max(len(re.sub(r"[*_`\\]", "", r[c])) for r in rows)
            w('<one:Column index="%d" width="%.1f"/>' % (c, min(300.0, max(60.0, longest * 6.5))))
        w("</one:Columns>")
        for ri, row in enumerate(rows):
            w("<one:Row>")
            for cell in row:
                w("<one:Cell><one:OEChildren>")
                parts = re.split(r"<br\s*/?>", cell, flags=re.I) or [""]
                for part in parts:
                    h = inline(part.strip())
                    if ri == 0 and h:
                        h = _span("font-weight:bold", h)
                    w('<one:OE quickStyleIndex="%d"><one:T>%s</one:T></one:OE>' % (self.style("p"), _cdata(h)))
                w("</one:OEChildren></one:Cell>")
            w("</one:Row>")
        w("</one:Table>")


def page_xml(title, blocks):
    """Return the OneNote 2013 page XML (without the page ID, which the importer adds)."""
    px = _PageXml()
    if blocks:
        px.out.append("<one:Outline>")
        px.children(blocks)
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


def convert_page(path):
    """Return (title, level, order, created_iso, xml) for one Markdown file."""
    meta, body = split_front_matter(path.read_text(encoding="utf-8", errors="replace"))
    blocks = parse_blocks(body)
    title = meta.get("title", "").strip()
    if blocks and blocks[0].style == "h1" and not blocks[0].children:
        first = _plain(blocks[0].html)
        if not title or first == title:  # the leading heading is the title: don't repeat it
            title = title or first
            blocks = blocks[1:]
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

    pages_dir = stage / "pages"
    pages_dir.mkdir(parents=True)
    manifest, count, problems = [], 0, []
    for key in sorted(sections, key=lambda k: [p.lower() for p in k]):
        pages = []
        for f in sections[key]:
            try:
                title, level, order, created, xml = convert_page(f)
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
