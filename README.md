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
Images, ink drawings and attached files are not extracted; a `[image omitted: ...]` or
`[attachment omitted: ...]` marker stays in the text and the totals are printed at the end.
Password-protected sections are skipped. Underline, colours and highlighting are dropped.
Only the current version of each page is read (not page history).

## Safety properties
* Opens no sockets and starts no processes (`grep` the source for `socket`, `subprocess`, `urllib`).
* Never modifies or writes beside the input; writes only inside the output folder.
* Output file names are sanitised (no `..`, path separators, reserved Windows names) and every
  destination is checked to be inside the output folder before writing.
* The parser is bounds-checked and treats the file as untrusted; malformed files raise an error and are
  skipped rather than crashing the run.

## Status
Reads the desktop "revision store" format ([MS-ONESTORE]) only, which is what `.onepkg` exports contain.
Files saved in the OneNote-for-web/cloud packaging are rejected with a clear message.
Written from the public [MS-ONESTORE]/[MS-ONE] specifications and cross-checked against the
Apache-2.0 [pyOneNote](https://github.com/DissectMalware/pyOneNote) parser for structure.
Tested only on the sample notebook from alxnbl/onenote-md-exporter (text, tables, lists, links, tags,
attachments, drawings); please sanity-check output against your own notebooks before relying on it.
No licence has been chosen yet.
