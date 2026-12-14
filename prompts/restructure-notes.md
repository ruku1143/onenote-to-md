# Prompt: restructure exported notes with Claude

Use this after `one2md.py` and before `md2one.py`. Give Claude (for example in Cowork) the whole
export folder, including the `images` folders, and optionally a PDF export of the original notebook
(OneNote: File > Export > Notebook > PDF). Change `my-notes-clean` and the top-level structure to suit.
Then prepare the import from the new folder: `py md2one.py my-notes-clean my-stage`.

---

```text
I'm reorganising my OneNote notebook. Attached is a folder of Markdown files exported from it,
with an `images` folder inside each section (and optionally a PDF of the original notebook so you
can see how the pages looked). Please tidy up, restructure and improve the layout of my notes, then
save the result as a NEW folder called `my-notes-clean`. The folder will be imported straight back
into OneNote by a script, so please follow the format rules below exactly.

WHAT TO DO
1. Organise the notebook into a clear structure. I'd like this top level (adjust only if it clearly
   doesn't fit my notes):
   00 Inbox, 10 Projects, 20 Areas, 30 Resources, 40 Archive, 99 Review.
2. Merge duplicate or overlapping pages, split pages that cover several unrelated topics, and give
   every page a clear, specific title.
3. Improve each page's layout: logical headings, short paragraphs, bulleted or numbered lists where
   they help, tables for structured info, to-do checkboxes for actions.
4. Fix obvious typos and formatting mess, but keep my wording and meaning. Do not invent facts,
   dates, numbers or advice, and do not drop information. If something is unclear or looks
   outdated, keep it and put it in 99 Review rather than deleting it.

FOLDER AND FILE RULES (the import depends on these)
- Folders become OneNote section groups / sections: a folder containing .md files becomes a
  section; folders above it become section groups. Keep nesting to at most 3 levels.
- Each .md file becomes one page. File names: plain words, no / \ : * ? " < > | # % &.
- Start every page with this front matter:
    ---
    title: "Page title"
    level: 1
    order: 1
    created: 2021-01-05 16:53
    ---
  * title: the page title. Don't repeat it as a "# Heading" at the top of the page.
  * level: 1 for a normal page, 2 or 3 for a sub-page of the page just before it in the same section.
  * order: the page's position within its section (1, 2, 3 ...).
  * created: keep the original value from the source page. When you merge pages, keep the earliest.
    Omit it for brand-new pages.

MARKDOWN THE IMPORTER UNDERSTANDS (use only this)
- Headings: ## and ### (use # sparingly)
- **bold**, *italic*, ~~strikethrough~~, `inline code`, [link text](https://...)
- Bulleted lists (- item), numbered lists (1. item), nested with 4 spaces
- To-dos: - [ ] open item / - [x] done item
- Tables with a header row:
    | Column | Column |
    | --- | --- |
    | value | value |
  (use <br> for a line break inside a cell)
- Code blocks in ``` fences
- Underline, colour, highlight and alignment, written exactly like this:
    <u>underlined</u>
    <span style="color:#C00000">coloured text</span>
    <mark>yellow highlight</mark>  or  <mark style="background:#00FF00">other colour</mark>
    <p align="center">centred paragraph</p>
  Keep these where I used them, and feel free to use <mark> for genuinely important points.
  Don't use any other HTML; it will show up as raw text.

PAGE LAYOUT (TEXT BOXES)
- Some pages contain lines like <!-- box x=5in y=1.7in --> (sometimes with w=3.5in). Each one
  marks the start of a separate text box in OneNote and where it sat on the page, measured from the
  top-left corner. Everything after a marker, up to the next marker, was in that box. Use them to
  understand the original layout (e.g. two boxes at the same y are side-by-side columns).
- If you keep a page's layout as it is, keep each marker on its own line directly above its content.
- If you reorganise a page into a cleaner single flow (usually better), remove ALL markers from that
  page; it will then import as one normal text box. Never leave a page with markers that no longer
  match its content.
- Only add markers yourself for a genuinely side-by-side layout, e.g. two columns with
  <!-- box x=0.5in y=1.2in w=3.5in --> and <!-- box x=4.5in y=1.2in w=3.5in -->.
- Don't use any other HTML comments; they would show up as text.

IMAGES
- Keep every image link exactly as written, e.g. ![alt text](images/1a2b3c4d5e6f7a8b.png).
  Don't rename, convert or delete image files. Copy each section's `images` folder into the new
  structure (you can put all images in one shared `images` folder if that's simpler). Image links
  keep working when a page moves, because files are found by name.
- Place each image next to the text it belongs to. You may describe what an image shows in nearby
  text, but don't replace the image with your description.

PLACEHOLDERS
- Lines like [attachment omitted: ...], [drawing or handwriting omitted] or
  [unsupported content omitted] mark things that couldn't be exported. Keep them on the page they
  belong to, so I know to copy those across by hand.

WHEN YOU'RE DONE
Give me a short summary:
1. The new folder tree (sections and page titles).
2. Which original pages were merged, split or moved, and where they ended up.
3. Anything you put in 99 Review and why.
4. Any images or placeholders you weren't sure where to put.
5. Which pages kept their original text-box layout (box markers) and which were flattened.
```
