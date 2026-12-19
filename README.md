# msdoc2docx — pure-Python .doc to .docx converter

[![PyPI](https://img.shields.io/pypi/v/msdoc2docx.svg)](https://pypi.org/project/msdoc2docx/)
[![Python](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://pypi.org/project/msdoc2docx/)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)

**`msdoc2docx` converts legacy Microsoft Word 97–2003 `.doc` files to modern
`.docx` files in pure Python — no Microsoft Word, no LibreOffice, no Java, no
COM, and zero third-party dependencies.**

```console
pip install msdoc2docx
doc2docx input.doc
```

Yes, a pure-Python `.doc` → `.docx` converter exists. Most existing answers
tell you to shell out to LibreOffice (`soffice --convert-to docx`) or automate
Microsoft Word through `pywin32`. `msdoc2docx` instead parses the Word binary
format directly, following Microsoft's published
[MS-DOC](https://learn.microsoft.com/openspecs/office_file_formats/ms-doc/ccd7b486-7881-484c-a137-51170af7cc22)
specification, and writes the `.docx` package with the Python standard library
only.

That means it runs anywhere Python 3.10+ runs:

- Linux servers, Docker images, and CI pipelines without installing an office suite
- AWS Lambda, Google Cloud Functions, and other serverless platforms
- Windows and macOS machines without Microsoft Word
- Sandboxed environments where spawning external processes is not allowed

> **Note:** the PyPI distribution is named **`msdoc2docx`**. The import name and
> command are `doc2docx`. This project is unrelated to the older
> [`doc2docx`](https://pypi.org/project/doc2docx/) package on PyPI, which
> requires Microsoft Word to be installed and does not work on Linux.

## Quick start

### Command line

```console
pip install msdoc2docx

doc2docx input.doc                         # writes input.docx beside it
doc2docx input.doc -o output.docx
doc2docx batch ./docs -o ./out --recursive # convert a whole folder
```

### Python

```python
from doc2docx import convert

convert("input.doc", "output.docx")
```

### Read a `.doc` file with python-docx

[python-docx](https://github.com/python-openxml/python-docx) cannot open the
old binary `.doc` format. Convert first, then use python-docx as usual:

```python
from doc2docx import convert
from docx import Document

convert("legacy.doc", "legacy.docx")
for paragraph in Document("legacy.docx").paragraphs:
    print(paragraph.text)
```

## How it compares

| Tool | Pure Python | No external software | Works on Linux / serverless | Keeps formatting | Output |
| --- | :---: | :---: | :---: | :---: | --- |
| **msdoc2docx** | ✅ | ✅ | ✅ | ✅ | `.docx` |
| LibreOffice (`soffice --convert-to`) | ❌ | ❌ needs LibreOffice (~500 MB) | ⚠️ heavy | ✅ | `.docx` |
| `pywin32` + Word COM | ❌ | ❌ needs Microsoft Word | ❌ Windows only | ✅ | `.docx` |
| `doc2docx` (older PyPI package) | ❌ | ❌ needs Microsoft Word | ❌ Windows/macOS only | ✅ | `.docx` |
| `antiword` / `catdoc` | ❌ | ❌ C binaries | ✅ | ❌ text only | text |
| `textract` | ❌ | ❌ wraps antiword | ✅ | ❌ text only | text |
| Aspose.Words | ❌ | ✅ | ✅ | ✅ | `.docx` (commercial license) |

## What gets converted

- Text, character and paragraph formatting, fonts, and styles
- Numbered and bulleted lists, tables, page layout, sections, headers, and footers
- Footnotes, endnotes, comments, bookmarks, and common fields
- Inline and floating images (PNG, JPEG, BMP, TIFF, EMF, WMF), text boxes, and
  many preset shapes
- Embedded OLE objects and document metadata (title, author, dates, …)
- Password-protected documents (XOR, RC4, RC4 CryptoAPI) when you supply the password

Anything that cannot be converted faithfully is reported in a structured
diagnostic report instead of being silently dropped. See
[detailed feature coverage](#detailed-feature-coverage) and
[current limitations](#current-limitations).

## FAQ

### Is there a pure-Python library to convert `.doc` to `.docx`?

Yes — `msdoc2docx`. Install it with `pip install msdoc2docx`. It has no runtime
dependencies outside the Python standard library and does not call Word,
LibreOffice, or any other program.

### How do I convert `.doc` to `.docx` in Python without LibreOffice?

```python
from doc2docx import convert
convert("input.doc", "output.docx")
```

### How do I convert `.doc` to `.docx` on Linux without Microsoft Word?

`pip install msdoc2docx` and run `doc2docx input.doc`. Nothing else needs to be
installed.

### Can I use it in AWS Lambda or a slim Docker image?

Yes. The package is pure Python with zero dependencies, so it fits in a
Lambda deployment package or a `python:3.x-slim` image without system packages.

### Why can't python-docx open my `.doc` file?

python-docx only reads the Office Open XML (`.docx`) format. Legacy `.doc` files
use a binary format. Convert them with `msdoc2docx` first, then open the result
with python-docx.

### How is this different from the `doc2docx` package on PyPI?

The older [`doc2docx`](https://pypi.org/project/doc2docx/) package drives an
installed copy of Microsoft Word, so it only works on Windows and macOS with Word
present. `msdoc2docx` implements the file format itself and works everywhere.
Note that both use the import name `doc2docx`, so do not install both in the
same environment.

### Does it handle `.xls` and `.ppt` too?

Use the sister projects [`msxls2xlsx`](https://github.com/HuiTurn/xls2xlsx)
(`.xls` → `.xlsx`) and [`ppt2pptx`](https://github.com/HuiTurn/ppt2pptx)
(`.ppt` → `.pptx`), which share the same API and CLI style.

## Command-line reference

Choose the output path and save a JSON report:

```console
doc2docx input.doc -o output.docx --report report.json
```

For a password-protected document, prefer a UTF-8 password file so the secret
does not appear in the process command line:

```console
doc2docx protected.doc --password-file password.txt
```

Inspect a source file without converting it:

```console
doc2docx inspect input.doc --json
```

Convert a directory while preserving its relative layout and write one JSON
summary for successful and failed files:

```console
doc2docx batch input-directory -o output-directory --recursive --report batch.json
```

## Python API reference

```python
from doc2docx import convert

result = convert("input.doc", "output.docx", password="secret")
print(result.report.to_dict())
```

The source document is opened read-only. The destination and JSON reports are
written through temporary files and atomically replaced after validation or
serialization; the converter will not overwrite the input file. Report paths
are also checked against source and output paths, including every input and
destination in batch mode.

## Detailed feature coverage

- Reads CFB/OLE Word documents with deterministic, bounded parsers.
- Opens XOR-obfuscated, classic RC4, and RC4 CryptoAPI password-protected
  documents when a password is supplied.
- Preserves text, common character and paragraph formatting, fonts, styles,
  native numbered and bulleted lists, tables, page layout, section page and
  line numbering, paragraph text frames, floating table positioning, headers,
  and footers.
- Converts footnotes and endnotes—including custom separators, placement, and
  numbering controls—plus comments, named bookmarks, safe document-local
  reference fields, common date/metadata/page/statistic fields, and positioned
  textboxes (including drawing-canvas groups flattened to a filled underlay
  plus independently positioned children) to native WordprocessingML structures.
- Preserves core document metadata such as title, author, subject, keywords,
  revision, and creation/modification dates.
- Restores inline and floating PNG, JPEG, BMP/DIB, TIFF, EMF, and WMF pictures
  in the main document and header/footer stories, including rotation, flips,
  tight/through wrap polygons (bounding-rectangle contour when OfficeArt omits
  vertices), empty PictureFrame shapes used only for wrap (no BLIP), and common
  floating preset shapes such as polygons, diamonds, stars (5/8/16-point),
  arrows (left/up/down/left-right/up-down, striped, notched, and curved
  right/left/up/down), smile faces, ribbons, arrow callouts, folded corners,
  action buttons (blank through navigation/document icons), brackets/braces,
  explosions/seals, no-symbol/math symbols, chevrons, bevels, waves,
  lightning bolts, suns, moons, cubes/cans/donuts, flowchart
  process/decision/data/document and extended flowchart symbols (sort, merge,
  delay, display, punched tape, etc.), lines, and plaques. Path-only and
  adjustment-formula presets (including diamonds, flowcharts, classic and modern cans,
  cubes, donuts, chevrons, pentagons, plaques, and cardinal/left-right arrows)
  are emitted as Word-style `<v:shapetype>` references with authoritative VML
  geometry (including Word SaveAs `<v:handles>`), and OfficeArt
  `adjustValue`/`adjust2Value` are passed through as VML `adj` (sparse/short
  forms are filled from the preset default on emit, e.g. `,14040` →
  `5400,14040`, `8100` → `8100,5400`) so lid depth and arrow geometry match
  the source.
- Preserves confirmed embedded OLE ObjectPool storages as native DOCX embedded
  objects, and retains Macintosh PICT payloads for consumers that can render
  them.
- Produces a structured diagnostic report for unsupported, repaired, or
  approximated source features.
- Writes deterministic OPC packages using only the Python standard library at
  runtime.

## Current limitations

Grouped/custom OfficeArt geometry and advanced drawing effects remain
incomplete. Unsupported geometry with reliable OfficeArt vertices is emitted
as an exact VML path in the shape's native coordinate space (including
`nf`/`ns` from path NoFill/NoLine escapes); geometry with only a wrap contour
is retained as an explicitly diagnosed contour approximation; geometry without
such evidence is deferred. Linked or unanchored OLE storages are not activated or guessed;
only confirmed embedded-object anchors are packaged. Macintosh PICT images are
retained as original media, although rendering them depends on support in the
DOCX consumer. The legacy macro story has no safe WordprocessingML equivalent
and is deliberately omitted. Fields that can execute actions or access
external content are kept as cached text. Some legacy layout behavior can only
be approximated in WordprocessingML and is called out in the conversion report.

See [CHANGELOG.md](CHANGELOG.md) for milestone and release details.

## Related projects

`doc2docx` follows the same package and command conventions as
[xls2xlsx](https://github.com/HuiTurn/xls2xlsx) and
[ppt2pptx](https://github.com/HuiTurn/ppt2pptx):

| Distribution | Python package / CLI | Conversion |
| --- | --- | --- |
| `msdoc2docx` | `doc2docx` | DOC to DOCX |
| `msxls2xlsx` | `xls2xlsx` | XLS to XLSX/XLSM |
| `ppt2pptx` | `ppt2pptx` | PPT to PPTX |

The projects share a consistent API, CLI structure, report format, and exit
status conventions. Their conversion engines remain separate because the Word,
Excel, and PowerPoint binary formats use different data models.

## Development

Run the standard-library test suite from a source checkout:

```console
PYTHONPATH=src python -m unittest discover -v
```

Build distributable artifacts with:

```console
python -m build
```

Real-document regression tests may use LibreOffice to create or render test
artifacts, but LibreOffice is not used by the converter itself.

### Word bilateral visual compare (Windows)

Authoritative page-image regression uses Microsoft Word COM only from
`scripts/` and optional tests. Install the optional visual stack into a local
venv, then compare a source `.doc` against the converter's `.docx`:

```console
python -m venv .venv
.venv\Scripts\python -m pip install -r scripts/requirements-visual.txt
$env:PYTHONPATH = (Resolve-Path .\src)
.venv\Scripts\python scripts\word_bilateral_compare.py input.doc -o evidence\case
```

The tool opens independent read-only temporary copies of the source DOC and
output DOCX, exports both to PDF with the same Word instance, rasterizes at a
fixed DPI, and writes per-page reference/actual/diff/overlay images plus a
`manifest.json` that includes SHA-256 hashes, page metrics (MAE/RMSE/changed
pixel ratio/SSIM), structure counts, and the conversion report diagnostics.
LibreOffice rendering remains a development aid only and is not treated as
release-level fidelity proof.

## Specifications

- [MS-DOC: Word Binary File Format](https://learn.microsoft.com/openspecs/office_file_formats/ms-doc/ccd7b486-7881-484c-a137-51170af7cc22)
- [MS-ODRAW: Office Drawing Binary File Format](https://learn.microsoft.com/openspecs/office_file_formats/ms-odraw/)
