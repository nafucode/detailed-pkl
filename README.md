# Packing List PDF Tool

A single-page web application that converts elevator packing-list Excel files
(`.xlsx`) into clean, print-ready A4 PDFs. The tool re-extracts the data
from the workbook (it does not simply "print the sheet"), reorganises it
into a consistent international-trade layout, and outputs a Unicode-capable
PDF that can be shared with customers.

Backend: **FastAPI + openpyxl + ReportLab** – no Microsoft Excel, no
LibreOffice, no external AI APIs.

## Features

- Drag-and-drop or click-to-upload `.xlsx` files (max 20 MB).
- Auto-detects the packing-list worksheet (`装箱单`, `Packing List`, or any
  sheet whose name contains `装箱` / `packing`). When multiple candidates
  exist, the user is presented with a dropdown.
- Content-driven Excel parsing: field labels are matched by text, not by
  cell coordinates, so shifted layouts still work. Merged cells are
  supported. Common data-cleaning quirks (Excel autofill numbers, invisible
  whitespace, stray formulas) are normalised.
- Interactive preview of contract / project / manufacturing / model / total
  package + item counts, plus a package summary table.
- PDF settings: document title, cover page, footer, page numbers, primary
  colour (default `#1F4E78`), optional company name and logo.
- In-browser PDF preview and one-click download. Filename defaults to
  `{Manufacturing No.}_Packing_List.pdf`.
- Content-safe uploads: filename sanitised, extension + ZIP signature
  checked, transient temp directories, no persistence.
- Automated tests (`pytest`) with the reference workbook.

## Project layout

```
packing-list-pdf/
├── app/
│   ├── main.py                # FastAPI entry-point
│   ├── api/parse.py           # /api/parse and /api/generate-pdf
│   ├── services/
│   │   ├── excel_parser.py    # openpyxl-based parser
│   │   ├── pdf_generator.py   # ReportLab generator
│   │   └── validators.py      # upload + workbook validation
│   ├── models/packing_list.py # dataclasses
│   ├── templates/index.html   # front-end shell
│   └── static/                # app.js, styles.css
├── tests/
│   ├── test_excel_parser.py
│   ├── test_pdf_generator.py
│   └── fixtures/sample.xlsx   # reference workbook
├── uploads/                   # transient temp dir (kept empty in git)
├── Dockerfile
├── docker-compose.yml
├── requirements.txt
└── README.md
```

## Running locally

Requires Python 3.12 (3.10+ works too).

```bash
pip install -r requirements.txt
uvicorn app.main:app --reload
```

Then open <http://localhost:8000>.

## Running with Docker

```bash
docker compose up --build
```

Open <http://localhost:8000> once the container is up. The image
pre-installs the DejaVu font family so English / digits / Chinese all
render correctly in the generated PDF.

## Tests

```bash
python -m pytest
```

The test-suite parses `tests/fixtures/sample.xlsx` and checks:

- The `装箱单` worksheet is auto-detected.
- Contract, manufacturing, model, project and dimensions are recognised
  from a summary block whose labels may live in different columns.
- 13 packages are detected and Package `12-1` / `12-2` / `12-3` have the
  expected item counts (2, 12, 33+27).
- The generated PDF is a valid file, is 12–18 pages long, contains all
  key identifiers and a proper footer with page numbers.
- No page contains stray `"None"`/`"nan"` strings.
- The input `.xlsx` is untouched (size and mtime unchanged).

## Excel format the parser understands

The parser expects a workbook that contains one worksheet with a packing
list. Any of these are matched automatically:

- `装箱单`, `Packing List`, `PACKING LIST`
- Any sheet name containing `装箱` or `packing` (case-insensitive)

Inside that sheet the parser looks for **label text**, not fixed rows.
Recognised labels (case- and punctuation-insensitive; may live in any
column, may be merged, may hold the value in the same cell) include:

| Field | Aliases |
|---|---|
| Contract No. | `Contract No.`, `CONTRACT NO.`, `Contract Number` |
| Project No. | `Project No.`, `Project Number` |
| Manufacturing No. | `Manufacturing No.`, `MANUF NO.`, `Equipment No.` |
| Elevator Model | `Elevator Model`, `Model` |
| Floors / Stops / Doors | `Floors/Stops/Doors`, `F/S/D` |
| Car Inside Size | `Car Inside Size`, `Car Inside Size CW x CD x CH` |
| Car Entrance Size | `Car Entrance Size` |

A **Package** block begins with a row whose first non-empty cell equals
`PACKING LIST` followed within a few rows by a `Package No.` label. Item
tables are detected by a header row that contains at least `No.`,
`Description` and `Qty`. Everything under that header row up to the next
`PACKING LIST`, `Signature`, `Prepared by`, `Remarks` marker – or four
consecutive blank rows – is treated as item detail.

Rows with only an auto-filled sequence number are preserved as reserved
line-items so that quantities in the source workbook survive
round-tripping. Empty values are rendered as blank cells; the strings
`None`, `nan` and lone `0` never appear in the output PDF.

## PDF layout

- A4 portrait, ~13 mm margins.
- Body font 8.5–9 pt, headers 9–10 pt, title 15–17 pt.
- Optional cover page with document summary and package-summary table.
- Per-package pages start with a bold blue title, three rows of
  field/value cells (contract, model, project, package no., status,
  manufacturing no., description), and an item table with columns
  `No. · Code · Description · Specification · Qty · Unit · Remarks`.
- Long packages are allowed to spill onto a second page; the title and
  table header repeat (`(Continued)`), individual rows never split.
- Every package finishes with a four-column signature row (`Prepared by`,
  `Checked by`, `Approved by`, `Date`) and a Remarks strip.
- Footer: contract on the left, manufacturing number centred, `Page X of
  Y` on the right (all optional).

## Common errors

| Message | Meaning |
|---|---|
| `Unsupported file format` | Not a `.xlsx` file, or not an OOXML zip container. |
| `File exceeds 20 MB` | Uploaded file is larger than the configured limit. |
| `No packing list worksheet found` | No sheet whose name matches the packing-list patterns. |
| `The workbook is encrypted or damaged` | openpyxl could not open the file. |
| `No package information found` | The workbook was parsed but contained no `PACKING LIST` blocks. |
| `Unable to identify the item table` | Unexpected structure the parser could not decode; see server logs. |
| `PDF generation failed` | ReportLab raised an error; server logs contain the traceback. |

The web UI shows a user-facing message only; the full traceback stays in
the server log.

## File privacy

Uploaded files (Excel, logo image) and the generated PDF are written to
throw-away temp directories under the OS temp folder and deleted as soon
as the corresponding HTTP response has been sent. The service does not
persist customer files, does not read external links, does not evaluate
Excel macros, and does not call any third-party API.
