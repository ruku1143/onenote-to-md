# onenote-to-md

Convert OneNote `.one` section files to Markdown. Offline, read-only on your files, one Python file,
standard library only (Python 3.9+). No OneNote install, no Microsoft account, no network, no pandoc.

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

## What is not
Images, ink drawings / handwriting and attached files are not extracted; an `[image omitted: ...]`,
`[attachment omitted: ...]` or `[drawing or handwriting omitted]` marker stays in the text, and anything
else the converter does not recognise becomes `[unsupported content omitted]`. Totals are printed at
the end, so nothing is dropped silently. Password-protected sections are skipped (unlock them in
OneNote first). Underline, colours and highlighting are dropped.
Only the current version of each page is read; page-history versions stored in the file are ignored.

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
Tested on the sample notebooks from alxnbl/onenote-md-exporter (text, tables, lists, links, tags,
attachments, drawings, page history, a password-protected and a corrupt section); please sanity-check
output against your own notebooks before relying on it.

## Tests
```
python -m unittest discover -s tests
```
Set `ONE2MD_SAMPLES` to an unpacked copy of that repo's `sample/TestNotebook.onepkg` to also run the
end-to-end checks.
No licence has been chosen yet.
