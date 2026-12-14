# onenote-to-md

Convert OneNote `.one` section files to Markdown. Offline, read-only on your files, one Python file,
standard library only (Python 3.10+). No OneNote install, no Microsoft account, no network, no pandoc.

```
python one2md.py INPUT OUTPUT_DIR
```

`INPUT` is a `.one` file or a folder (searched recursively). Output is
`OUTPUT_DIR/<folders>/<Section>/<Page title>.md`, each file starting with a small front-matter block
(`title`, `section`, `level`, `created`, `modified`). Sub-pages are written flat; `level` records the depth.

## Getting `.one` files
In desktop OneNote: **File > Export > Notebook > OneNote Package (\*.onepkg)**, then on Windows:

```
expand -F:* MyNotebook.onepkg C:\path\to\folder
```

## What is converted
Text, headings, bold / italic / strikethrough, monospace (as code), links (including links to other
OneNote pages), bulleted and numbered lists with nesting, to-do tags (`[ ]` / `[x]`), tables.

**Images** are saved next to the pages in each section's `images/` folder (named by content, so the
same picture is stored once) and linked where they sat on the page: `![alt text](images/1a2b3c.png)`.
Use `--no-images` to leave an `[image omitted]` marker instead.

Markdown has no underline, colour, highlight or alignment, so those are written as a few simple HTML
tags that `md2one.py` turns back into OneNote formatting:
`<u>underlined</u>`, `<span style="color:#C00000">coloured</span>`, `<mark>highlighted</mark>`
(`<mark style="background:#00FF00">` for other highlight colours) and
`<p align="center">centred paragraph</p>`. White text is left plain (table-cell shading is not exported).

**Page layout:** on a page with more than one text box (or picture / attachment placed on the page),
each one starts with a marker giving its position from the page's top-left corner, and its width if
it was set by hand: `<!-- box x=5in y=1.7in w=3.5in -->`. Pages with a single box have no markers.
`md2one.py` turns each marker into a separate OneNote text box at that position; remove a page's
markers to import it as one normal box.

## What is not
Ink drawings / handwriting and attached files are not extracted; an `[attachment omitted: ...]` or
`[drawing or handwriting omitted]` marker stays in the text, and anything else the converter does not
recognise becomes `[unsupported content omitted]`. Totals are printed at the end, so nothing is dropped
silently. Password-protected sections are skipped (unlock them in OneNote first). Fonts, font sizes,
table-cell shading and column widths are not kept.
Only the current version of each page is read; page-history versions stored in the file are ignored.

## Going back: Markdown into a new OneNote notebook
Two steps. Nothing is sent anywhere, and no existing notebook is opened, changed or deleted.

1. **Prepare** (any OS): `python md2one.py MARKDOWN_DIR STAGE_DIR`
   Each folder of `.md` files becomes a section, folders above it become section groups, each file a
   page. Uses one2md's front matter when present (title, sub-page level, page order, created date);
   plain Markdown files work too (title from a leading `# Heading`, else the file name).
2. **Import** (Windows, desktop OneNote from Microsoft 365 / OneNote 2016):
   ```
   powershell -ExecutionPolicy Bypass -File import-to-onenote.ps1 -Stage STAGE_DIR -Notebook "C:\OneNoteImport\My notes" -DryRun
   powershell -ExecutionPolicy Bypass -File import-to-onenote.ps1 -Stage STAGE_DIR -Notebook "C:\OneNoteImport\My notes"
   ```
   `-DryRun` only lists what would be created. The real run creates the notebook folder (it must not
   exist yet) through the OneNote app's local COM interface, and the notebook opens in OneNote.

Converted: headings, paragraphs, bold / italic / strikethrough, inline code, links, nested bulleted and
numbered lists, to-do items (as OneNote To Do tags), tables, code blocks (Consolas), block quotes,
images (`![alt](path)`: PNG, JPEG, GIF, BMP, EMF up to 25 MB, scaled to at most 480 pt wide), and
the underline / colour / highlight / alignment tags listed above. Anything else stays as plain text:
other HTML is shown as text, not as markup. Images are only read from inside the Markdown folder (never
web links or paths outside it); if a page was moved, its images are found by file name. If OneNote
rejects a page's images, alignment or box positions, the importer retries that page without them and
says so.
Attachments and drawings cannot come back: their `[... omitted]` markers stay as text.
`onenote:` links still point at the original notebook.

### Tips for restructuring the Markdown with Claude
A ready-to-paste prompt that follows all of these rules is in
[`prompts/restructure-notes.md`](prompts/restructure-notes.md).

* Give Claude the whole export folder, including the `images/` folders.
* Ask it to keep `![...](images/...)` links and the `<u>`, `<mark>`, `<span style="color:...">` and
  `<p align>` tags as they are. Moving a page to another folder is fine: images are found by name.
* Box markers (`<!-- box ... -->`) should either stay directly above their box's content, or all be
  removed from a page that is rewritten into a single flow.
* For extra context, also export the notebook as PDF (File > Export > Notebook > PDF) and share it,
  so Claude can see how the pages originally looked.

## Safety properties
* Opens no sockets and starts no processes (`grep` the source for `socket`, `subprocess`, `urllib`).
* Never modifies or writes beside the input; writes only inside the output folder. Re-running into a
  folder that already has output overwrites pages of the same name (a note is printed); use a new
  folder each time.
* Output file names are sanitised (no `..`, path separators, reserved Windows names) and every
  destination is checked to be inside the output folder before writing.
* The parser is bounds-checked and treats the file as untrusted; a malformed file is reported and
  skipped (pages already written from it stay) and the run carries on with the next one.

## Status
Reads the desktop "revision store" format ([MS-ONESTORE]) only, which is what `.onepkg` exports contain.
Files saved in the OneNote-for-web/cloud packaging are rejected with a clear message.
Written from the public [MS-ONESTORE]/[MS-ONE] specifications and cross-checked against the
Apache-2.0 [pyOneNote](https://github.com/DissectMalware/pyOneNote) parser for structure.
Tested on the sample notebooks from
[alxnbl/onenote-md-exporter](https://github.com/alxnbl/onenote-md-exporter) (text, tables, lists, links, tags,
attachments, drawings, page history, a password-protected and a corrupt section); please sanity-check
output against your own notebooks before relying on it.

## Tests
```
python -m unittest discover -s tests
```
Set `ONE2MD_SAMPLES` to an unpacked copy of that repo's `sample/TestNotebook.onepkg` to also run the
end-to-end checks.

## Contributing
Bug reports and pull requests are welcome; see [CONTRIBUTING.md](CONTRIBUTING.md). Please never attach
real notebooks or exported notes. To report a security problem, see [SECURITY.md](SECURITY.md).

## License
[MIT](LICENSE). OneNote and Microsoft 365 are trademarks of Microsoft; this project is not affiliated
with or endorsed by Microsoft.

[MS-ONESTORE]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-onestore/
[MS-ONE]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-one/
