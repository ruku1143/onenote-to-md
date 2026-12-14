# Contributing

Bug reports and pull requests are welcome.

## Ground rules
* **Never share real notes.** Do not attach notebooks, `.one` / `.onepkg` files or exported Markdown
  from your own notes to issues or pull requests. Reproduce problems with a small test file, or
  describe the structure (for example "a table inside a numbered list") instead.
* **Standard library only.** `one2md.py` and `md2one.py` must keep working with a plain
  Python 3.10+ install: no third-party packages.
* **Offline and read-only.** No network access, no subprocesses, and no writes outside the output
  folder. See "Safety properties" in the README.
* `import-to-onenote.ps1` must stay ASCII-only and must never open, change or delete an existing
  notebook.

## Running the tests
```
python -m unittest discover -s tests
```
To also run the end-to-end tests, unpack `sample/TestNotebook.onepkg` from
[alxnbl/onenote-md-exporter](https://github.com/alxnbl/onenote-md-exporter) and point the
`ONE2MD_SAMPLES` environment variable at the unpacked folder.

Please add a test for each bug fix or new feature.
