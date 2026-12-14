"""Tests for md2one.py. Standard library only: python -m unittest discover -s tests"""

import json
import os
import re
import struct
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import md2one as m  # noqa: E402

ONE = "{%s}" % m.NS


def tree(md):
    """Parse Markdown and return a simple nested view: (style, list, tag, html, children)."""
    def view(n):
        body = n.html if n.rows is None else [[[o.html for o in cell] for cell in r] for r in n.rows]
        return (n.style, n.list, n.tag, body, [view(c) for c in n.children])
    return [view(n) for n in m.parse_blocks(md)]


def page(md, title="T"):
    xml = m.page_xml(title, m.parse_blocks(md))
    return xml, ET.fromstring(xml.split("\n", 1)[1].encode())


class Inline(unittest.TestCase):
    def test_formatting(self):
        self.assertEqual(m.inline("**b** *i* ~~s~~ `c`"),
                         "<span style='font-weight:bold'>b</span> <span style='font-style:italic'>i</span> "
                         "<span style='text-decoration:line-through'>s</span> "
                         "<span style='font-family:Consolas'>c</span>")
        self.assertEqual(m.inline("***bi***"), "<span style='font-weight:bold;font-style:italic'>bi</span>")

    def test_links(self):
        self.assertEqual(m.inline("[a *b*](https://x.y/?a=1&b=2)"),
                         '<a href="https://x.y/?a=1&amp;b=2">a <span style=\'font-style:italic\'>b</span></a>')
        self.assertEqual(m.inline("<https://x.y>"), '<a href="https://x.y">https://x.y</a>')
        self.assertEqual(m.inline("[bad](javascript:alert(1))"), "bad")

    def test_raw_html_and_escapes_are_text(self):
        self.assertEqual(m.inline("<script>x</script> & \\*not\\*"), "&lt;script&gt;x&lt;/script&gt; &amp; *not*")
        self.assertEqual(m.inline("snake_case_name"), "snake_case_name")

    def test_one2md_escapes_round_trip(self):
        self.assertEqual(m.inline("a\\_b \\[c\\] \\<d>"), "a_b [c] &lt;d&gt;")


class RichFormatting(unittest.TestCase):
    def test_underline_colour_highlight_tags(self):
        self.assertEqual(m.inline("<u>u</u>"), "<span style='text-decoration:underline'>u</span>")
        self.assertEqual(m.inline("<mark>h</mark>"), "<span style='background:#FFFF00'>h</span>")
        self.assertEqual(m.inline('<mark style="background:#00ff00">g</mark>'),
                         "<span style='background:#00FF00'>g</span>")
        self.assertEqual(m.inline('<span style="color:#FA0000">**r**</span>'),
                         "<span style='color:#FA0000'><span style='font-weight:bold'>r</span></span>")

    def test_other_html_stays_text(self):
        self.assertEqual(m.inline('<span style="font-size:99px">x</span>'),
                         '&lt;span style="font-size:99px"&gt;x&lt;/span&gt;')
        self.assertEqual(m.inline('<mark onclick="x">y</mark>'), '&lt;mark onclick="x"&gt;y&lt;/mark&gt;')

    def test_alignment(self):
        t = m.parse_blocks('<p align="center">Mid<br>dle</p>\n\n<p align="right">R</p>')
        self.assertEqual([(n.html, n.align) for n in t], [("Mid", "center"), ("dle", "center"), ("R", "right")])
        _, root = page('<p align="center">c</p>')
        self.assertEqual([o.get("alignment") for o in root.iter(ONE + "OE") if o.get("alignment")], ["center"])


PNG = (b"\x89PNG\r\n\x1a\n" + b"\x00\x00\x00\rIHDR" + struct.pack(">II", 1280, 640) + b"\x08\x02\x00\x00\x00")


class Boxes(unittest.TestCase):
    def test_markers_become_positioned_outlines(self):
        md = "intro\n\n<!-- box x=0.62in y=1.7in w=3.71in -->\n\n- a\n- b\n\n<!-- box x=5in y=1.7in -->\n\nright"
        _, root = page(md)
        outs = root.findall(ONE + "Outline")
        self.assertEqual(len(outs), 3)
        self.assertIsNone(outs[0].find(ONE + "Position"))  # text before the first marker: normal box
        p1, p2 = outs[1].find(ONE + "Position"), outs[2].find(ONE + "Position")
        self.assertEqual((p1.get("x"), p1.get("y")), ("44.6", "122.4"))  # inches * 72
        self.assertEqual(outs[1].find(ONE + "Size").get("width"), "267.1")
        self.assertIsNone(outs[2].find(ONE + "Size"))
        self.assertEqual([c.tag.replace(ONE, "") for c in outs[1]], ["Position", "Size", "OEChildren"])

    def test_marker_resets_list_nesting_and_title_detection(self):
        t = m.parse_blocks("<!-- box x=1in y=1in -->\n\n- a\n\n<!-- box x=5in y=1in -->\n\n    - b")
        self.assertEqual([(n.box, n.html) for n in t], [((1.0, 1.0, None), ""), (None, "a"),
                                                       ((5.0, 1.0, None), ""), (None, "b")])
        with tempfile.TemporaryDirectory() as d:
            f = Path(d, "p.md")
            f.write_text("<!-- box x=1in y=1in -->\n# Heading title\n\ntext", encoding="utf-8")
            title, *_, xml = m.convert_page(f)
            self.assertEqual(title, "Heading title")
            self.assertEqual(xml.count("Heading title"), 1)

    def test_other_comments_and_bad_markers_stay_text(self):
        self.assertIn("&lt;!-- box x=-1in", page("<!-- box x=-1in y=2in -->")[0])
        self.assertIn("&lt;!-- note --&gt;", page("<!-- note -->")[0])


class Images(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name, "notes")
        (self.root / "Sec" / "images").mkdir(parents=True)
        (self.root / "Sec" / "images" / "abc123.png").write_bytes(PNG)
        Path(self.tmp.name, "secret.png").write_bytes(PNG)

    def tearDown(self):
        self.tmp.cleanup()

    def load(self, md_rel, src):
        f = self.root / md_rel
        f.parent.mkdir(parents=True, exist_ok=True)
        return m.image_loader(f, self.root, m.image_index(self.root))(src)

    def test_relative_image_and_size(self):
        fmt, data, size = self.load("Sec/page.md", "images/abc123.png")
        self.assertEqual((fmt, data), ("png", PNG))
        self.assertEqual(size, (480.0, 240.0))  # 1280x640 px -> 960x480 pt, scaled to 480 wide

    def test_moved_page_still_finds_image_by_name(self):
        self.assertIsNotNone(self.load("Other/Deeper/page.md", "images/abc123.png"))

    def test_never_reads_outside_the_markdown_folder(self):
        for src in ("../../secret.png", "../secret.png", str(Path(self.tmp.name, "secret.png")),
                    "C:\\secret.png", "https://example.com/a.png", "file:///etc/passwd"):
            self.assertIsNone(self.load("Sec/page.md", src), src)

    def test_image_xml(self):
        oes = m.segment_oes("before ![a](images/abc123.png) after",
                            m.image_loader(self.root / "Sec" / "p.md", self.root, {}))
        self.assertEqual([("img" if o.image else o.html) for o in oes], ["before", "img", "after"])
        xml, root = page("![a](x.png)")  # missing image -> visible note, not dropped
        self.assertIn("[image not found: a]", xml)
        _, root = page("x")
        px = m._PageXml()
        px.children([oes[1]])
        frag = ET.fromstring('<r xmlns:one="%s">%s</r>' % (m.NS, "".join(px.out)))
        img = frag.find(".//%sImage" % ONE)
        self.assertEqual(img.get("format"), "png")
        self.assertEqual([c.tag.replace(ONE, "") for c in img], ["Size", "Data"])


class Blocks(unittest.TestCase):
    def test_headings_and_paragraphs(self):
        self.assertEqual(tree("# H\n\ntext\nmore\n\n## H2"),
                         [("h1", None, None, "H", []), ("p", None, None, "text more", []), ("h2", None, None, "H2", [])])

    def test_setext_heading(self):
        self.assertEqual(tree("Title\n=====")[0][:4], ("h1", None, None, "Title"))

    def test_hard_breaks_become_separate_paragraphs(self):
        self.assertEqual([t[3] for t in tree("one  \ntwo\\\nthree")], ["one", "two", "three"])

    def test_nested_lists_any_indent(self):
        for ind in ("  ", "    "):
            t = tree("- a\n%s- b\n%s%s1. c\n- d" % (ind, ind, ind))
            self.assertEqual(t[0][:4], ("p", "bullet", None, "a"))
            self.assertEqual(t[0][4][0][:4], ("p", "bullet", None, "b"))
            self.assertEqual(t[0][4][0][4][0][:4], ("p", "number", None, "c"))
            self.assertEqual(t[1][3], "d")

    def test_todo_items(self):
        t = tree("- [ ] open\n- [x] done")
        self.assertEqual([(x[1], x[2], x[3]) for x in t], [(None, False, "open"), (None, True, "done")])

    def test_list_item_continuation_and_child_paragraph(self):
        t = tree("- first  \n  second\n\n    child para")
        self.assertEqual(t[0][3], "first")
        self.assertEqual([c[3] for c in t[0][4]], ["second", "child para"])

    def test_code_fence_keeps_spaces_and_markup(self):
        t = tree("```\nif x:\n    y = **1**\n```")
        self.assertEqual([(x[0], x[3]) for x in t],
                         [("code", "if&nbsp;x:"), ("code", "&nbsp;&nbsp;&nbsp;&nbsp;y&nbsp;=&nbsp;**1**")])

    def test_table(self):
        t = tree("| a | b \\| c |\n| --- | --- |\n| 1 | x<br>y |")
        self.assertEqual(t[0][3], [[["a"], ["b | c"]], [["1"], ["x", "y"]]])

    def test_quote_and_rule(self):
        t = tree("> quoted\n\n---\n\nafter")
        self.assertEqual([x[3] for x in t], ["<span style='font-style:italic'>quoted</span>", "after"])


class Xml(unittest.TestCase):
    def test_page_structure_and_order(self):
        xml, root = page("# H\n\n- [x] done\n- b\n\n| a |\n| - |\n| 1 |\n\n```\nc\n```")
        kids = [c.tag.replace(ONE, "") for c in root]
        self.assertEqual(kids[0], "TagDef")  # TagDef, then QuickStyleDefs, then Title, then Outline
        self.assertEqual(kids[-2:], ["Title", "Outline"])
        self.assertEqual(set(kids[1:-2]), {"QuickStyleDef"})
        used = {oe.get("quickStyleIndex") for oe in root.iter(ONE + "OE") if oe.get("quickStyleIndex")}
        defined = {d.get("index") for d in root.iter(ONE + "QuickStyleDef")}
        self.assertEqual(used, defined)
        oe = next(o for o in root.iter(ONE + "OE") if o.find(ONE + "Tag") is not None)
        self.assertEqual([c.tag.replace(ONE, "") for c in oe], ["Tag", "T"])  # Tag before T
        self.assertIsNotNone(root.find(".//%sTable/%sColumns/%sColumn" % (ONE, ONE, ONE)))

    def test_cdata_terminator_in_text(self):
        xml, root = page("a ]]> b")
        self.assertIn("a ]]&gt; b", "".join(t.text for t in root.iter(ONE + "T")))

    def test_numbered_list_text(self):
        _, root = page("1. a\n2. b\n3. c")
        self.assertEqual([n.get("text") for n in root.iter(ONE + "Number")], ["1.", "2.", "3."])


class Files(unittest.TestCase):
    def write(self, root, rel, text):
        p = Path(root, rel)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(text, encoding="utf-8")

    def test_front_matter_title_level_order(self):
        with tempfile.TemporaryDirectory() as d:
            self.write(d, "a.md", '---\ntitle: "Say \\"hi\\""\nlevel: 2\norder: 3\ncreated: 2021-01-05 16:53\n---\n# Say "hi"\n\nbody')
            title, level, order, created, xml = m.convert_page(Path(d, "a.md"))
            self.assertEqual((title, level, order, created), ('Say "hi"', 2, 3, "2021-01-05T16:53:00.000Z"))
            self.assertEqual(xml.count("Say &quot;hi&quot;") + xml.count('Say "hi"'), 1)  # heading not repeated

    def test_title_from_heading_or_file_name(self):
        with tempfile.TemporaryDirectory() as d:
            self.write(d, "x.md", "# From heading\n\ntext")
            self.write(d, "plain name.md", "just text")
            self.assertEqual(m.convert_page(Path(d, "x.md"))[0], "From heading")
            self.assertEqual(m.convert_page(Path(d, "plain name.md"))[0], "plain name")

    def test_cli_sections_order_and_safety(self):
        with tempfile.TemporaryDirectory() as d:
            src, stage = Path(d, "notes"), Path(d, "stage")
            self.write(src, "Work/Projects/b.md", "---\ntitle: B\norder: 2\n---\nb")
            self.write(src, "Work/Projects/a.md", "---\ntitle: A\norder: 1\n---\na")
            self.write(src, "Work/c#1.md", "c")
            self.write(src, "top.md", "t")
            self.write(src, ".obsidian/ignored.md", "x")
            self.assertEqual(m.main([str(src), str(stage)]), 0)
            man = json.loads(Path(stage, "manifest.json").read_text(encoding="utf-8"))
            secs = {tuple(s["groups"] + [s["name"]]): [p["title"] for p in s["pages"]] for s in man["sections"]}
            self.assertEqual(secs, {("notes",): ["top"], ("Work",): ["c#1"], ("Work", "Projects"): ["A", "B"]})
            files = sorted(p.relative_to(stage).as_posix() for p in stage.rglob("*") if p.is_file())
            self.assertEqual(files, ["manifest.json", "pages/00001.xml", "pages/00002.xml",
                                     "pages/00003.xml", "pages/00004.xml"])
            with self.assertRaises(SystemExit):  # stage must be new or empty
                m.main([str(src), str(stage)])
            with self.assertRaises(SystemExit):  # stage must not be inside the Markdown folder
                m.main([str(src), str(src / "stage")])

    def test_section_names_safe_for_onenote(self):
        self.assertEqual(m._onenote_name("a/b#c%d", "S"), "a-b-c-d")
        self.assertEqual(m._onenote_name("..", "S"), "S")


SAMPLES = os.environ.get("ONE2MD_SAMPLES")


@unittest.skipUnless(SAMPLES, "set ONE2MD_SAMPLES to an unpacked TestNotebook sample")
class RoundTrip(unittest.TestCase):
    def test_every_word_survives(self):
        import one2md
        with tempfile.TemporaryDirectory() as d:
            md, stage = Path(d, "md"), Path(d, "stage")
            one2md.main([SAMPLES, str(md)])
            self.assertEqual(m.main([str(md), str(stage)]), 0)
            man = json.loads(Path(stage, "manifest.json").read_text(encoding="utf-8"))
            files = {p["title"]: p["file"] for s in man["sections"] for p in s["pages"]}
            self.assertEqual(len(files), len(list(md.rglob("*.md"))))
            for f in md.rglob("*.md"):
                meta, body = m.split_front_matter(f.read_text(encoding="utf-8"))
                root = ET.parse(stage / files[meta["title"]]).getroot()
                links = re.findall(r"!\[[^\]]*\]\([^)]*\)", body)
                self.assertEqual(len(links), len(list(root.iter(ONE + "Image"))), f.name)  # every image arrives
                body = re.sub(r"!\[[^\]]*\]\([^)]*\)", " ", body)
                body = re.sub(r"</?(?:u|mark|span|p)\b[^>]*>", " ", body)  # formatting tags, not words
                body = re.sub(r"<!-- box [^>]*-->", " ", body)  # layout markers, not words
                text = " ".join(re.sub(r"<(?:a href=\"([^\"]*)\")?[^>]*>", r" \1 ", t.text or "")
                                for t in root.iter(ONE + "T"))
                import html
                have = set(re.findall(r"[^\W_]+", html.unescape(text).lower()))
                want = set(re.findall(r"[^\W_]+", body.lower())) - {"x", "1", "br"}
                self.assertFalse(want - have, f.name)


if __name__ == "__main__":
    unittest.main()
