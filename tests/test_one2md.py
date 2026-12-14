"""Tests for one2md.py. Standard library only: python -m unittest discover -s tests

The rendering tests build OneNote objects in memory, so no .one files are needed. The sample tests
run only when ONE2MD_SAMPLES points at an unpacked copy of the TestNotebook sample from
alxnbl/onenote-md-exporter (sample/TestNotebook.onepkg, unpacked with `expand` or `cabextract`).
"""

import os
import re
import struct
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import one2md as m  # noqa: E402


class _Page:
    """Builds an in-memory object space."""

    def __init__(self):
        self.sp = m.Space(None)
        self.n = 0

    def obj(self, jcid, props=None):
        self.n += 1
        ps = m.PropSet()
        ps.p.update(props or {})
        o = m.Obj(("g", self.n), jcid, ps)
        self.sp.objs[o.oid] = o
        return o

    def style(self, **kw):
        return self.obj(0, {getattr(m, "K_" + k.upper()): v for k, v in kw.items()})

    def rich(self, text, runs=None, bounds=None):
        props = {m.K_UNI: text.encode("utf-16-le")}
        if runs:
            props[m.K_RUNFMT] = [r.oid for r in runs]
        if bounds:
            props[m.K_RUNIDX] = struct.pack("<%dI" % len(bounds), *bounds)
        return self.obj(m.J_RICH, props)

    def oe(self, *content, children=()):
        return self.obj(m.J_OE, {m.K_CONTENT: [c.oid for c in content], m.K_ELEM: [c.oid for c in children]})

    def render(self, *nodes):
        r = m.Renderer(self.sp, m.Stats())
        for n in nodes:
            r.node(n)
        return r.text(), r.stats


def u16len(s):
    return len(s.encode("utf-16-le")) // 2


class Rendering(unittest.TestCase):
    def test_monospace_line_is_plain_code_block(self):
        p = _Page()
        mono = p.style(font="Consolas".encode("utf-16-le"))
        text, _ = p.render(p.oe(p.rich("x = a_b * 2", [mono])))
        self.assertEqual(text, "```\nx = a_b * 2\n```\n")

    def test_run_boundaries_after_emoji(self):
        p = _Page()
        plain, bold = p.style(), p.style(bold=True)
        rt = p.rich("hi \U0001F600 BOLD", [plain, bold], [u16len("hi \U0001F600 ")])
        self.assertEqual(m.rich_text(p.sp, rt)[0], "hi \U0001F600 **BOLD**")

    def test_markdown_escaped_on_every_line(self):
        p = _Page()
        text, _ = p.render(p.oe(p.rich("one\n# two\n- three\n1. four")))
        self.assertEqual(text, "one  \n\\# two  \n\\- three  \n1\\. four\n")

    def test_ink_and_unknown_content_are_marked_and_counted(self):
        p = _Page()
        text, stats = p.render(p.obj(m.J_INK), p.obj(0x60099))
        self.assertIn("[drawing or handwriting omitted]", text)
        self.assertIn("[unsupported content omitted]", text)
        self.assertEqual((stats.drawings, stats.other), (1, 1))

    def test_cyclic_object_graph_does_not_recurse_forever(self):
        p = _Page()
        outline = p.obj(m.J_OUTLINE)
        outline.props.p[m.K_ELEM] = [outline.oid]
        p.render(outline)  # must return, not raise RecursionError

    def test_nested_list(self):
        p = _Page()
        lst = p.obj(0x60012, {m.K_LISTFMT: "•".encode("utf-16-le")})
        child = p.oe(p.rich("child"))
        child.props.p[m.K_LISTNODES] = [lst.oid]
        parent = p.oe(p.rich("parent"), children=[child])
        parent.props.p[m.K_LISTNODES] = [lst.oid]
        text, _ = p.render(parent)
        self.assertEqual(text, "- parent\n    - child\n")


class FileNames(unittest.TestCase):
    def test_safe_name(self):
        self.assertEqual(m.safe_name("../../etc/passwd"), "-..-etc-passwd")
        self.assertEqual(m.safe_name("a/b\\c:d"), "a-b-c-d")
        self.assertEqual(m.safe_name("CON"), "_CON")
        self.assertEqual(m.safe_name("lpt1.txt"), "_lpt1.txt")
        self.assertEqual(m.safe_name("  ...  "), "Untitled")
        self.assertLessEqual(len(m.safe_name("x" * 500)), 100)


class Cli(unittest.TestCase):
    def test_not_a_onenote_file_is_skipped_and_nothing_written(self):
        with tempfile.TemporaryDirectory() as d:
            src, out = Path(d, "in"), Path(d, "out")
            src.mkdir()
            Path(src, "fake.one").write_bytes(b"\0" * 4096)
            self.assertEqual(m.main([str(src), str(out)]), 1)
            self.assertEqual(list(out.rglob("*.md")), [])

    def test_output_inside_input_tree_is_refused(self):
        with tempfile.TemporaryDirectory() as d:
            Path(d, "a.one").write_bytes(b"\0" * 4096)
            with self.assertRaises(SystemExit):
                m.main([str(Path(d, "a.one")), d])


SAMPLES = os.environ.get("ONE2MD_SAMPLES")


@unittest.skipUnless(SAMPLES, "set ONE2MD_SAMPLES to an unpacked TestNotebook sample")
class SampleNotebook(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.out = Path(cls.tmp.name)
        m.main([SAMPLES, str(cls.out)])

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def read(self, rel):
        return (self.out / rel).read_text(encoding="utf-8")

    def test_current_version_not_page_history(self):
        # These pages have older versions in page history; only the current one has this text.
        self.assertIn("Checkbox checked", self.read("Special,Char+Sec/Special,Char+Sec page.md"))
        self.assertIn("Evolution d'internet", self.read("Text/Présentation V0.4.md"))

    def test_password_protected_section_skipped(self):
        self.assertFalse((self.out / "PasswordProtected").exists())

    def test_tables_and_headings(self):
        self.assertIn("| Alfreds Futterkiste | Maria Anders | Germany |", self.read("Tables/Simple table.md"))
        self.assertIn("## Title 2", self.read("Text/Text font.md"))

    def test_images_saved_and_linked(self):
        page = self.read("Tables/Simple table.md")
        link = re.search(r"!\[[^\]]*\]\((images/[0-9a-f]{16}\.png)\)", page)
        self.assertIsNotNone(link)
        self.assertTrue((self.out / "Tables" / link.group(1)).read_bytes().startswith(b"\x89PNG"))
        saved = list(self.out.rglob("images/*"))
        self.assertGreaterEqual(len(saved), 30)
        self.assertFalse(any("[image omitted" in f.read_text(encoding="utf-8") for f in self.out.rglob("*.md")))

    def test_underline_colour_highlight_alignment(self):
        font = self.read("Text/Text font.md")
        self.assertIn("<u>Underline text</u>", font)
        self.assertIn('<span style="color:#FA0000">Red text</span>', font)
        self.assertIn("<mark>Text highlighted yellow</mark>", self.read("Text/Highlight.md"))
        align = self.read("Text/Alignment.md")
        self.assertIn('<p align="right">Right</p>', align)
        self.assertIn('<p align="center">Center</p>', align)
        self.assertNotIn("color:#FFFFFF", self.read("Tables/Réalisateurs.md") + "".join(
            f.read_text(encoding="utf-8") for f in self.out.rglob("*.md")))

    def test_box_positions(self):
        page = self.read("Text/Multiple write zone.md")
        self.assertEqual(re.findall(r"<!-- box [^>]*-->", page),
                         ["<!-- box x=0.62in y=1.7in w=3.71in -->", "<!-- box x=5in y=1.7in -->",
                          "<!-- box x=5.75in y=4.95in -->"])
        self.assertNotIn("<!-- box", self.read("Text/Text font.md"))  # single box: no markers

    def test_drawings_marked(self):
        self.assertIn("[drawing or handwriting omitted]", self.read("Drawing/Pen writing.md"))


if __name__ == "__main__":
    unittest.main()
