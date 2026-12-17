# Audit Offline Tool

English | [中文](README.zh-CN.md)

Four offline utilities for auditors and accountants: **automatic contra-account generation**, **bank statement reconciliation**, **aging analysis**, and **bank confirmation letters**.

Runs entirely offline — no network calls, no ledger data ever leaves the machine. Source workbooks are opened read-only; results are written to a new file.

![Interface](docs/images/preview-home.png)

## Features

### Contra-account generation

Reads a journal (sequential ledger), groups entries by voucher number, matches debit against credit within each voucher, and derives the contra account for every line.

- Splits entries into blocks by voucher number and validates that debits equal credits
- One-to-one matching takes the contra account directly; one-to-many is split row by row in FIFO order, so every row balances against its own contra account
- Accepts two separate amount columns (debit / credit), or a single amount column plus a direction column
- Negative (red-ink) amounts are flipped automatically
- Vouchers that do not balance are flagged as a whole, with a dedicated sheet listing the difference and a likely cause (difference test / divide-by-2 / divide-by-9)

![Contra account](docs/images/preview-counterparty.png)

### Bank statement reconciliation

Matches the journal for one bank account against the bank statement, in both directions.

- Amount and direction must agree; journal dates may fall from 15 days before to 31 days after the bank transaction date
- Within the date window, candidate pairs are scored on evidence: unique amount, same day, strong summary match, counterparty name, serial number, sequence number
- Repeated identical amounts are disambiguated by sequence number; an explicit business date inside the summary can override the usual window
- Combination matching (one-to-many, many-to-many) is accepted **only when the combination is unique** — anything ambiguous is left for manual review
- Recognises bank-side reversals, journal-side reversals, FX differences (no reconciliation needed) and outstanding items
- Rows that cannot be interpreted are listed separately and excluded from calculation

![Bank statement](docs/images/preview-bank.png)

### Aging analysis

Reads a receivables / payables ledger, reconstructs which open items make up the closing balance,
and ages each of them against a base date.

- Groups by account + counterparty
- Converts debit and credit into a single signed net movement (receivable: debit − credit; payable: credit − debit), so red-ink entries become negative and are treated as collections
- Settles collections against the **oldest** open item first (FIFO), then ages whatever remains
- Base date is configurable (default 31 December); buckets are four annual bands or six monthly bands
- Opening balances are either lumped into the oldest band and flagged, or carried forward from a prior-period aging schedule
- Negative balances (collections exceeding invoicing) are kept out of the aging table and listed separately for reclassification
- Missing dates, opening balances without a source, and near-duplicate counterparty names are all listed for manual review

![Aging analysis](docs/images/preview-aging.png)

### Bank confirmation

Generates a 14-item bank confirmation letter (Word `.docx`) per bank from a short account list.

- Enter company and audit-firm details once: year, base date, reference prefix, reply address, contact, phone, postcode, email
- Enter bank accounts: bank name, account no., currency, account type, balance, rate, remark — accounts sharing the same bank name are grouped into one letter
- Item 1 (bank deposits) is filled from the account rows; items 2–14 are always filled with "无" (none) — edit the document afterwards if a bank has any
- Numbering runs prefix + sequence; one `.docx` per bank, no Microsoft Office required

![Bank confirmation](docs/images/preview-confirmation.png)

## Usage

### Run the executable

Download `AuditOfflineTool-v1.9.0.exe` from [Releases](../../releases) and double-click it.

- Single file, 40 MB — no Python installation, no fonts to install
- Windows 10 / 11, scales automatically with the display DPI
- Reads `.xlsx` and `.xls`

### Run from source

```bash
pip install openpyxl xlrd pillow python-docx
python main.py
```

Requires Python 3.10 or later.

### Self-test

```bash
python main.py --selftest
```

Runs all four tools against the sample workbooks in `样例数据/` and writes the log to `自检结果.txt`.

## Output

Results are written to the same folder as the source workbook:

```
<original name>_对方科目结果.xlsx        contra-account result
<original name>_银行流水核对结果.xlsx     reconciliation result
<original name>_账龄分析结果.xlsx        aging analysis result
```
Bank confirmations are written per bank into the output folder:
```
<bank name>-银行询证函.docx              bank confirmation (14-item format)
```

If a file with that name already exists, a numeric suffix is appended. **The source file is never modified, and previous results are never overwritten.**

Each contra-account or bank-reconciliation result workbook contains:

| Sheet | Content |
|---|---|
| 核对汇总 | Summary: item / count pairs, warnings, colour legend |
| 结果明细 | Row-by-row status with reasoning; header frozen, filters enabled |
| 借贷不平凭证 | Contra-account mode only: vouchers whose debits do not equal credits |
| 数据错误清单 | Only the rows that could not be processed |

Row colours: light blue = debit side, light red = error, light yellow = group-level match, orange = anomalous input.

The aging result uses its own sheets: a summary matrix (counterparty × bucket), item-level detail
traceable to the source row, a direction-anomaly sheet, and a manual-review sheet.

Each bank confirmation is a standalone `.docx` (14-item format) written to the output folder — ready to print and stamp.

## Build

```bash
pip install openpyxl xlrd pillow python-docx pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed \
  --name "审计离线工具箱" \
  --icon assets/icon.ico \
  --version-file version_info.txt \
  --add-data "assets/hero.png;assets" \
  --add-data "assets/icon.ico;assets" \
  --add-data "assets/fonts;assets/fonts" \
  --collect-data docx \
  --hidden-import PIL.Image --hidden-import PIL.ImageDraw --hidden-import PIL.PngImagePlugin \
  main.py
```

The icon can be regenerated with `python make_icon.py` — sizes 16/24/32/48/64 are stored as DIB and 128/256 as PNG, otherwise Explorer falls back to a generic icon.

## Project layout

```
main.py                 UI (tkinter): home / contra account / bank statement / aging / confirmation / about
engine/
  textutil.py           Amount, date and direction parsing; summary similarity; name normalisation
  tableio.py            Workbook reading, header detection, field auto-mapping, styled output
  counterparty.py       Contra-account generation
  bank.py               Bank statement reconciliation
  aging.py              Aging analysis
  confirmation.py       Bank confirmation letter generation
tests/
  make_samples.py       Generates the sample workbooks
  test_edge.py          Edge cases: header not on row 1, textual amounts, red ink, many-to-many
  test_rules.py         Sequence disambiguation, dates inside summaries, combination matching
  test_nn.py            N:N unique combinations and unbalanced-voucher diagnostics
  make_aging_samples.py Generates the receivables ledger sample
version_info.txt        Windows file-version resource (product name, version, copyright)
assets/
  hero.png              Home page artwork
  icon.ico              Application icon (7 sizes)
  fonts/                Bundled font and its OFL licence
样例数据/                Synthetic ledgers ready to run against
```

## Design notes

Three deliberate trade-offs:

1. **One-to-many is split into rows.** When a single entry maps to several contra accounts, it is split in FIFO order so every row balances on its own, instead of cramming several accounts into one row.
2. **Combination matching requires uniqueness.** If an amount can be composed in more than one way, the match is abandoned rather than picking the most plausible-looking combination.
3. **No sub-block splitting.** Unbalanced vouchers are flagged as a whole, with the difference and a likely cause, instead of being split into sub-blocks and processed further.

## Disclaimer

The tool performs mechanical matching only. **It does not replace professional judgement.**

- Rows marked "group-level match" or "combination match" are inferred from aggregate amounts and require manual review
- Rows marked "unreconciled" or "input error" may be outstanding items, or may indicate a problem with the data itself
- The completeness and authenticity of the source ledgers is outside the scope of this tool

For audit, review or any other professional purpose, conclusions should rest on manual verification and professional judgement.

## License

Code is released under the [MIT License](LICENSE).

The bundled Noto Sans SC font is licensed under the SIL Open Font License 1.1, copyright Adobe. The full licence is included at `assets/fonts/OFL.txt`. The font is registered to the running process only and is never installed system-wide.
