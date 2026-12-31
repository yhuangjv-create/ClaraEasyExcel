# ClaraEasyExcel

<div align="center">

![Version](https://img.shields.io/badge/version-1.27.0-blue)
[![License: Commercial](https://img.shields.io/badge/license-commercial-blue.svg)](./LICENSE)
![Python](https://img.shields.io/badge/python-3.11%2B-blue)
![Platform](https://img.shields.io/badge/platform-windows-blue)

**A lightweight Excel sidecar assistant — floating, always-on-top, no installation required.**

English · [中文](./README_CN.md) · [Changelog](#changelog)

</div>

---

ClaraEasyExcel is a small **float-sidecar window** that sits next to Microsoft Excel and helps
novice Excel users write common internal formulas and everyday VBA macros. It offers:

- **Intent detection** — type "lookup" or "匹配" and ClaraEasyExcel recommends VLOOKUP
- **Say it, it is written (v2.0)** — "给A列求和" lands as `=SUM($A$2:$A$87)` in the cell you left selected
- **Step-by-step wizards** — no need to memorize parameter order or quotes
- **Built-in tips & warnings** — why the lookup table should use `$`, when to use FALSE vs TRUE
- **Live error diagnosis** — Excel returns `#N/A`? ClaraEasyExcel tells you why and how to fix it
- **One-click write** — formula lands in your active cell, perfect

We ship as a **pure sidecar** (not an Excel add-in) — one PyInstaller EXE, no installation
and no deployment hassle; the first **Run now** completes Excel's VBA trust setting for you.
See [Why a sidecar?](#why-a-sidecar-not-an-excel-add-in).

---

## Table of contents

- [Why a sidecar?](#why-a-sidecar-not-an-excel-add-in)
- [Pricing &amp; licence (lifetime VIP)](#pricing--licence-lifetime-vip)
- [Features](#features)
- [Architecture](#architecture)
- [Quick start](#quick-start)
- [Roadmap](#roadmap)
- [License](#license)
- [Changelog](#changelog)

---

## Why a sidecar, not an Excel add-in?

|                       | Sidecar (this project) | Excel add-in (VSTO / Office JS) |
|-----------------------|:----------------------:|:-------------------------------:|
| Dev environment       | Python + PySide6 + pywin32 | VS + Office Dev Tools / Node + Yeoman |
| Deployment            | One PyInstaller EXE     | ClickOnce / MSI + trust-center hoops |
| GUI freedom           | Full Qt widget set     | WPF only (VSTO) / HTML sandbox (Office JS) |
| Excel cross-version   | COM stable 2007 → 365  | Office JS spec shifts between versions |
| External / LLM calls  | Zero friction          | Office JS sandbox restrictions |

The sidecar path is **simpler to build, simpler to ship, simpler to extend**.
COM automation has been stable since Excel 2007 and will almost certainly remain
stable for a decade — we rely on that.

---

## Pricing & licence (lifetime VIP)

> In one line: **¥9.9 per PC, paid once** — five free runs (each click on **Run now** counts as one), then pay by scanning and the PC is a lifetime VIP: no further charges, free upgrades.

- **Per-PC licence.** The machine code is derived from Windows `MachineGuid`, the C: volume serial and the CPU name; a VIP code only unlocks the PC it was issued for — copying the app to another machine makes the code useless.
- **5 free runs.** Opening the app is free; the counter only drops when the tool is actually used — one run per click on **Run now**. After the fifth run every feature locks and the activation window opens; without a code the app cannot run anything (and the window also gates the next launch).
- **¥9.9, paid once.** The activation window shows the WeChat Pay and Alipay QR codes directly.
- **How to activate.** Click **VIP** in the title bar (or wait for the window at launch) → copy the **machine code** and send it to the author → the author replies with the **activation code** or a `.lic` file → paste it (Ctrl+V) or click **Import file**, then **Activate VIP**.
- **The VIP promise.** This PC keeps working forever, no further charges, free upgrades (reinstalling Windows or swapping the disk changes the machine code — the author re-issues a code for free).
- **Anti-tamper.**
  - Codes are **Ed25519 signatures**: the private key stays with the author (`tools/vip_private_key.txt`, git-ignored) while the app only embeds the public key `mkr/license.py: PUBLIC_KEY`. Reversing the EXE yields the public key and nothing else, so nobody can mint codes; each code is bound to one machine code and dies on any other PC.
  - The trial counter and VIP state are written to three independent places (registry, `%APPDATA%`, `%LOCALAPPDATA%`) and HMAC-signed together with the machine code, so editing the number, deleting a copy or forging the content is detected and treated as "trial used up" (activation still works). That HMAC key is local: extracting it at most buys free launches, never a VIP code.
  - A code is 103 characters (the signature itself), hence the paste box and the `.lic` import.

Author-side key generation (`tools/make_key.py` and the private key are not shipped in the installer):

```powershell
python tools\make_key.py 3F7A-91C2-0B54-DE18
# machine code: 3F7A-91C2-0B54-DE18
# VIP code:     SKP6IIIFLC7JDZGSKXSW6B354RZRJ4KHAVP4F5Y2KQGQKVD2ETP2...
# licence file: licences\ClaraEasyExcel-VIP-3F7A91C20B54DE18.lic
```

- `python tools\make_key.py --genkey` creates a new key pair (replace `PUBLIC_KEY` in `mkr/license.py` and rebuild; older codes stop working).
- `licences/` and `tools/vip_private_key.txt` are git-ignored. **Back the private key up** — losing it means shipping a new key pair.
- **Free upgrades without a server.** The app can ask the public release repository for the newest version, compare tags and offer a one-click upgrade; it never uploads anything, and it stays silent when offline. **Automatic checking is off by default** — tick **Check for updates automatically** in Settings, or press **Check now**.

---

## Features

### Smart command (v2.0 — say it, it is written)

Type the ask into the sidecar and press Enter; the formula is generated from the sheet's
real data and written into the cell Excel still has selected.

| You type | What lands in the selected cell |
|----------|---------------------------------|
| `给A列求和` / `sum column A` | `=SUM($A$2:$A$87)` — header skipped, real extent |
| `A列大于100的个数` | `=COUNTIF($A$2:$A$87,">100")` |
| `B列等于已完成的求和` | `=SUMIF($B$2:$B$87,"=已完成")` |
| `C列有多少个不重复的值` | `=SUMPRODUCT(($C$2:$C$87<>"")/COUNTIF($C$2:$C$87,$C$2:$C$87&""))` |
| `求第8行最大值` / `max of row 8` | `=MAX($B$8:$H$8)` — row 8's real strip |
| `本行求和` (cursor at the row end) | `=SUM($A$8:$G$8)` — the strip to its left |
| `A8:C8求和` | `=SUM($A$8:$C$8)` — an explicit rectangle |
| `本列平均值` (cursor at the bottom) | `=AVERAGE($D$2:$D$40)` — the block above |

Rules: aggregates are sum / average / count / non-empty count / max / min / median /
product / standard deviation; a target is named by `A列`, `第3列`, `column C`, `第8行`,
`row 8`, `本列` / `本行` or an explicit range (`A2:A100`, `A8:C8`); one condition per
sentence (`大于 小于 等于 包含 不含`, or `>= <= != > < =`). Nothing runs without a named
target — a bare `求和` still only lists cards — and the formula never references its own
cell. Offline, deterministic, `Ctrl+Z` undoes.

### Formula engine (v1.14.0 — 43 guided formulas + complete official catalog)

The home screen opens on the 31 **VBA automation** cards; the **Formulas** tab sits to their right. The formula tab still shows just the 43 bespoke guided cards. Search by function name to reach every name in Microsoft's [official alphabetical catalog](https://support.microsoft.com/en-us/excel/excel-functions-alphabetical), archived offline in `mkr/formulas/catalog.py`. The source has 517 function rows; seven rows contain two names (such as `FIND, FINDB`), producing **524 distinct names** after expansion. Existing guided formulas and aliases are reused, and **477 additional generic entries** cover the rest without flooding the home screen with hundreds of cards.

Generic entries use the same output-cell → preview → write → diagnose flow, but truthfully accept raw arguments rather than pretending to be bespoke wizards. Argument signatures and version support are never guessed; the wizard directs users to their installed Excel's function prompt, preserves literal arguments, and allows empty arguments for zero-argument functions. Exact-name search results rank before intent and substring matches.

Each guided formula ships with a complete **guide → write → diagnose** pipeline:

| Formula | Intent keywords (examples) | Wizard steps | Diagnostics |
|---------|----------------------------|--------------|-------------|
| **VLOOKUP** | match / lookup / vlookup | 5 steps | `#N/A` / `#REF!` / `#VALUE!` |
| **XLOOKUP** | xlookup / modern lookup / leftward lookup | 6 steps (Office 365 / 2021 only) | `#N/A` / `#NAME?` (unsupported version) |
| **INDEX+MATCH** | index / match / flexible lookup | 5 steps | `#N/A` / `#VALUE!` — works on any Excel |
| **Multi-condition / reverse lookup** | multi-condition / two conditions / reverse lookup | 8 steps (XLOOKUP or legacy LOOKUP) | `#N/A` (no match) / `#VALUE!` (uneven ranges) / `#NAME?` (no XLOOKUP) |
| **Conditional / distinct counting** | distinct / unique / multi-condition / wildcard | 8 steps (UNIQUE/FILTER or SUMPRODUCT) | `#VALUE!` (uneven ranges) / `#NAME?` (no UNIQUE) / `#DIV/0!` (blank rows) |
| **SUMIF** | sumif / conditional sum | 4 steps | `#VALUE!` / `#NAME?` |
| **SUMIFS** | sumifs / multiple-condition sum | 6 steps | `#VALUE!` (range size mismatch) |
| **COUNTIF** | countif / conditional count | 3 steps | `#VALUE!` |
| **COUNTIFS** | countifs / multiple-condition count | 5 steps | `#VALUE!` |
| **AVERAGEIF** | averageif / conditional average | 4 steps | `#DIV/0!` (no match) |
| **IFERROR** | iferror / #N/A / error fallback | 3 steps | `#NAME?` |
| **IFS** | ifs / multi-condition branching | 6 steps (Excel 2016+) | `#NAME?` (unsupported version) |
| **CONCAT / CONCATENATE** | concat / concatenate / join text | 2 steps | `#NAME?` → CONCATENATE fallback |
| **LEFT / RIGHT / MID** | left / right / mid / substring | 5 steps | `#VALUE!` |
| **FIND / SEARCH** | find / search / position | 5 steps | `#VALUE!` (not found) |
| **SUBTOTAL** | subtotal / hidden-row summary | 3 steps | `#VALUE!` (invalid function number) |
| **NOW / TODAY** | now / today / current time or date | 2 steps | volatile — auto-refresh |
| **SUM / AVERAGE / COUNT / COUNTA / MAX / MIN / SUMPRODUCT** | sum / average / count / aggregate | 2 steps | numeric-text preflight and verified aggregate repairs |
| **IF / AND / OR / NOT** | if / and / or / not | 2–4 steps | bare-text results / missing closing parentheses |
| **ROUND / ROUNDUP / ROUNDDOWN / TEXT** | round / text / number format | 3 steps | confirmed numeric-text arguments / format-code quotes |
| **TRIM / CLEAN / LEN / UPPER / LOWER / PROPER / VALUE** | trim / clean / length / text case | 2 steps | Unicode NBSP / bare text / numeric conversion |
| **DATE / YEAR / MONTH / DAY** | date / year / month / day | 2–4 steps | confirmed numeric-argument conversion |

Each formula also carries syntax definition, usage examples, usage tips, and
**auto-absolute (`$`) range anchoring** — copy the formula down a column and the
lookup table won't shift by accident.

Home cards use an editorial common-use ranking informed by
[Microsoft's essential-formula guidance](https://excel.cloud.microsoft/create/en/blog/essential-formulas/),
[Exceljet's 101 functions](https://exceljet.net/articles/101-excel-functions),
[Spreadsheeto](https://spreadsheeto.com/excel-functions/), and
[Ablebits](https://www.ablebits.com/office-addins-blog/useful-excel-functions-examples/).
This is not a claim of measured global call frequency. Exact-name intent matches outrank substring matches,
and the generic IFERROR repair remains last.

### VBA automation (v1.26.4 — thirty-one macros)

The home screen puts **VBA automation** first and **Formulas** second, and opens on VBA automation. Every macro follows the same path: a few parameters → press **Run now** → readable code is generated and statically checked → a `Clara_*` module is inserted → it runs → one click undoes it. The filled-in form is now the only page in the flow: the **Generate code** button and the separate code-preview page are gone.

**The first run needs no Excel settings.** The app turns on “Trust access to the VBA project
object model” itself (per-user registry `HKCU\Software\Microsoft\Office\<version>\Excel\Security\AccessVBOM=1`,
written for every installed Office version; no admin rights, no change to macro security).

Excel reads that flag only at start-up and writes its cached copy back on Quit, so when **Run now**
finds it not yet in effect it restarts Excel once in this order: save the workbooks → close Excel →
write the value → reopen the same workbooks (saved files come back as they were, the active file
in front). One time only. An untitled workbook with unsaved edits is never thrown away for that
restart — you are asked to save it first — and folder-level macros (batch merge, …) use a separate
instance instead of touching the Excel you already have open.

When the value is locked by policy the automatic switch fails and the form says why: tick “Trust access
to the VBA project object model” in Excel's Trust Center by hand, then press **Run now** again — no
restart of the app needed.

Search is shared by both modes: a keyword always queries formulas and macro templates together, macro cards carry a `VBA` badge, and clicking a result opens the matching wizard or macro setup page. The mode button only decides what the empty state lists.

| Macro | Parameters | Behaviour |
|-------|------------|-----------|
| Merge every sheet | Summary name, header handling, name prefix | Visible sheets only, pasted as values |
| Split a sheet by column values into several sheets | Source sheet, column, header | Cleans illegal sheet-name characters and de-duplicates |
| Rename sheets in bulk | Prefix, separator, start number | Visible sheets only; skips names already in use |
| Delete blank rows | Worksheet, key column | Whole-row blank unless a key column is chosen |
| Find & replace in a range | Sheet, range, find/replace, case, whole cell | Touches only the selected range |
| Export PDF | Source file (optional), one per sheet or one workbook, output folder | Runs without an open workbook; defaults to a `PDF` folder beside the source |
| Merge every Excel file in a folder | Folder, sheet name or number, header rows, source column, summary name | Reads every Excel file (open ones as they currently are), merges one sheet, and saves `Summary_timestamp.xlsx` into that folder; optionally adds a source-file column |
| Split into separate workbooks | Source file, source sheet, column, header rows, naming style (custom/pinyin/original order), number of digits, leading text, output folder | Runs without an open workbook; three naming styles with optional numbered files; pinyin uses Excel's locale-aware sort engine; one `.xlsx` per value in the source file's folder (or the chosen folder); names cleaned and never overwritten |
| Analyse: rows that partly match, de-duplicated by rule | Source sheet, key columns, keep first/last, header rows, result name | Writes to a new sheet; blank key columns compare whole rows |
| Unmerge and fill down | Worksheet, range | Each former merged area is filled with its top-left value |
| Merge blank or identical cells downwards | Worksheet, range, content (identical/blank/both), alignment | Merges identical neighbours, lets a filled cell swallow the blanks right below it, or both (content is picked with radio dots); text sits in one of nine positions |
| Number rows before plain or merged cells | Worksheet, number column (the numbers go here), style (digits/Chinese/upper/lower), start number | Numbers are written into the column you pick (e.g. A8:A13); a merged cell in the column on its right makes the number just as tall, so one block keeps one number; an empty column on the right or existing text stops the run with a hint |
| Amount in financial words | Worksheet, amount range, where the words go (cell below / same cell) | 235.67 → 贰佰叁拾伍元陆角柒分; whole yuan gets 整, a missing jiao gets 零, negatives get 负; write below or replace the cell |
| Scramble data into look-alike values | Worksheet, range, scope (selection/sheet/file), scrambling (all random / identical stay identical) | Real data becomes plausible fakes: 9887 → 8652, 张三 → 李强, 计算机学院 → 计算数据学院; formulas and merged blocks are skipped |
| Mask sensitive fields | Worksheet, range, scope (selection/sheet/file), rule (automatic/name/phone/ID card/bank card/e-mail) | Stars out what must not leave the office: 张三 → 张\*, 13800008888 → 138\*\*\*\*8888, 110101199001011234 → 1101\*\*\*\*\*\*\*\*\*\*1234, a bank card keeps its last four, zhao@qq.com → z\*\*\*@qq.com; values are written as text so nothing turns into 1.38E+10; formulas and merged blocks are skipped |
| Fill blank cells | Worksheet, range, method, constant | Fill down, fill up, or one constant; whole-column picks are clipped to the used range |
| Clean text | Worksheet, range, space/break/invisible toggles | Text cells only; handles full-width and non-breaking spaces |
| Split one column into several | Worksheet, column, header rows, split style (delimiter/fixed width/key=value), delimiter, widths, output, result sheet | Splits one column into new columns on the right, one row per part on a new sheet, or one column per key; leading-zero codes stay text |
| Tiered calculation | Worksheet, value column, header rows, tier range, result column, method (progressive/flat), decimals | Runs a 下限/上限/费率 tier table over a column for commission, progressive tax or freight; unsorted tiers are reported instead of mis-calculated |
| Distance / freight matrix | Worksheet, point range, output (distance/freight), unit (km/mile), base fee, price per unit, decimals, matrix sheet | Builds an N×N Haversine distance matrix from name/latitude/longitude, or a freight matrix with base fee + unit price; symmetric with a zero diagonal |
| Monte Carlo | Worksheet, item range, trials, distribution (triangular/uniform), seed, decimals, result sheet | Samples each item between minimum/most-likely/maximum thousands of times and reports P10/P50/P90, mean, standard deviation and a 10-bin histogram; the same seed reproduces the run |
| Reconcile two sheets | A/B Excel files (drag them into the boxes), optional worksheet names, key columns, value columns, header rows, scope | Runs without an open workbook; opens both files and lists only-A, only-B, and value differences, optionally including matches; the result is saved beside the A file as 对账结果.xlsx and left open |
| Subtotal by group | Source file, group columns, value column, function, header rows, result file name | Sum/average/count/min/max, one row per group, saved beside the source in the source's style |
| Move columns into another table | A/B Excel files (drag them into the boxes), optional worksheet names, columns to move from A, target columns in B, header rows, format option, write target (a new 移动结果 file by default, or into B directly) | Runs without an open workbook; copies A's chosen columns row by row into B's target columns and leaves A read-only; keeps A's formatting or B's own; by default B is copied first and the data goes into a 移动结果 file beside it, leaving B untouched, or B itself is written (saved when it was closed); the result (B or the new file) opens, saved, and is brought to the front for a preview; settings can be imported and exported |
| Batch-convert file formats | Source folder, source type, target format, output folder | Runs without an open workbook; saves xls/xlsx/xlsm as xlsx, xlsm, xls, or csv into a separate folder; duplicates get `_2`, `_3`; no Excel preview afterwards |
| Folder pipeline | Folder, output folder, four step toggles, report name | Runs without an open workbook; deletes blank rows, cleans text, drops blank sheets, recalculates, saves copies, and writes the report as its own `.xlsx` file |
| Tidy worksheets | Excel file (defaults to the open workbook, drop-friendly), action (sort/hide/show/delete), name prefix | Sorts sheets by name or hides/deletes them by prefix; always keeps one visible sheet; saves automatically when the file was closed |
| Fix text numbers & dates | Worksheet, range | Converts numeric/date text to real values; leading-zero codes are skipped |
| Delete/insert rows by condition | Worksheet, column, comparison, value, header rows, action, count | Deletes matching rows or inserts blank rows above them |
| Worksheet index | Index sheet name | One clickable hyperlink per visible sheet; rebuilds without duplicates |
| Pay slips | Payroll sheet, header rows, target sheet | Repeats the header and a blank row for each record; values only |

Safety: no `MsgBox`, `Shell`, external programs, or file deletion in any template. Screen updating, alerts, and events are restored on both the success and failure paths. Before insertion the code is checked for `Option Explicit`, balanced blocks, dangerous APIs, unrestored Excel state, and hard-coded paths. Replacing an existing module exports a `.bas` backup first.

Insertion requires a `.xlsm / .xlsb / .xls` workbook; “Trust access to the VBA project object model” is turned on automatically on the first run (see above). Only that one value is written — macro security (`VBAWarnings`) and every other Excel setting stay exactly as they were.

**Run now** saves the workbook, snapshots the saved file as an undo point, then inserts the macro, runs it, and removes the temporary module again inside the same file; **Undo run** closes the workbook, restores the snapshot and reopens it. A failed run keeps the undo point too, and unsaved workbooks cannot be run. **An .xlsx workbook is no longer a dead end**: Run now inserts the module into the open file, runs it, removes the module and saves the results back into that same .xlsx, so no extra .xlsm copy appears. Only **Insert module** still needs a real .xlsm to keep the macro around.

### Bundled examples (v1.30.0 — all 43 formulas + 32 macros)

Every formula wizard and macro setup screen ends with an **Example ▾** button: **Preview example** opens the shipped `.xlsx`, **Download example** saves a copy wherever you want it.

- Each case is a complete, calculable scenario (school / accounting / business / production), not a fragment: yellow input cells, **output cells called out in bold navy on a light-blue fill with a thick blue border** (an orange accent bar sits under the output-column header), grey reference data and purple explanation, so editing an input recalculates the answer.
- All 43 formula cards now ship a case: sums and counts, conditional totals (SUMIF/COUNTIF/SUMIFS/COUNTIFS/AVERAGEIF/SUBTOTAL), lookups (VLOOKUP/XLOOKUP/MULTILOOKUP/INDEX+MATCH/COUNTUNIQUE), text clean-up (LEFT/MID/RIGHT/CONCAT/TEXT/TRIM/LEN/UPPER/LOWER/PROPER/CLEAN/VALUE), dates (DATE/TODAY/NOW/YEAR/MONTH/DAY/FIND) and rounding or logic (ROUND/ROUNDUP/ROUNDDOWN/IF/IFS/AND/OR/NOT).
- All 32 macros now ship a case with the same three sheets: **案例数据** (the raw table before the run, yellow cells editable), **结果预览** (a static snapshot of the result to compare against) and **怎么用** (each parameter, what to type, and why it is set that way); the cross-sheet search case adds a second data sheet (选课记录). Scenarios cover a school (merging monthly test sheets, renaming class tabs, de-duplicating course sign-ups, tidying a sheet list, looking one student ID up across sheets), accounting (bank reconciliation, exporting statements to PDF, merging a folder of monthly reports, payslips, a clickable index, fixing text-numbers), business (splitting by region, replacing part numbers inside one range, cleaning customer names, splitting workbooks per salesperson, tiered commission, subtotal by group) and production (dropping blank log rows, unmerging shop-floor cells, a four-warehouse freight matrix, Monte Carlo cost P90) and general use (data scrambling, field masking). **When the output lands in a new sheet, its tab is highlighted blue**, while the three tabs read orange (input) / blue (output) / purple (guide) at a glance.
- The palette uses blue / orange / yellow / purple / grey only — **no green anywhere**. The workbooks are generated by `tools/build_examples.py` and ship in `mkr/examples/files`.
- Examples are teaching material only; nothing is ever written into your workbook automatically.

### Beginner error coverage (P0 → P1 → P2)

| Priority | Symptom | Cause | Available one-click repair |
|----------|---------|-------|----------------------------|
| P0 | Lookups fail, conditional counts miss values, aggregates ignore numeric text, IF/TEXT bare text errors, missing `)` | Match/range mistakes, number-versus-text storage, missing ASCII quotes, unclosed function calls | Position-specific argument repairs, exact-match/range fixes, verified SUMPRODUCT/AGGREGATE, targeted quote and parenthesis completion |
| P1 | Number/text keys disagree, edge spaces break lookups, Chinese/full-width punctuation breaks formula syntax, CONCAT separators are unquoted, CLEAN/VALUE meet NBSP | Different value shapes, hidden spaces, full-width formula characters, separators parsed as syntax, Unicode 160 outside CLEAN/VALUE handling | Live-value-confirmed `VALUE` / `&""` / `TRIM`, punctuation normalization that preserves literals, symbol-only separator quoting, and confirmed NBSP removal/conversion |
| P2 | New functions return `#NAME?` in old Excel, FIND case behavior surprises users, SUBTOTAL handles hidden rows incorrectly | Version compatibility, FIND versus SEARCH semantics, wrong function number | Verified XLOOKUP→INDEX+MATCH, IFS→nested IF, confirmed FIND→SEARCH, exact SUBTOTAL first-argument replacement |

Actionable repairs always precede informational cards. Ambiguous intent produces guidance rather than a guessed edit;
generic IFERROR always remains last.

### UI

- **Frameless floating window** — draggable, always-on-top, minimize / close
- **Home screen** — keyword search → VBA macro cards (default), with a switch to the formula cards
- **Wizard screen** — step-by-step parameter input with live hints, warnings, and a
  "pick from Excel" button: switch to any worksheet, then click or drag-select
  once and it is filled in automatically (sheet-qualified, e.g. `Sheet2!B:D`)
- **Preview screen** — live formula preview, one-click write to active Excel cell,
  clipboard copy, auto-diagnosis with **apply-fix** buttons
- **EN / ZH language toggle** in the title bar; persists across sessions

---

## Architecture

```
┌─────────────────────────────────────────────────────────────────┐
│                          entry.py                               │
└──────────────────────────┬──────────────────────────────────────┘
                           ▼
                  ┌─────────────────┐
                  │  mkr / app.py   │  launch()
                  └────────┬────────┘
                           ▼
┌──────────────────────────────────────────────────────────────────┐
│                         mkr / gui.py                            │
│  ┌─────────┐  ┌─────────┐  ┌─────────┐                        │
│  │ Home    │  │ Wizard  │  │ Preview │   QStackedWidget         │
│  └────┬────┘  └────┬────┘  └────┬────┘                        │
└───────┼────────────┼────────────┼───────────────────────────────┘
        │            │            │
        ▼            ▼            ▼
┌──────────────────────────────────────┐   ┌──────────────────────┐
│ mkr / intent.py  keyword → formula   │──▶│ mkr / formulas /     │
│                                      │   │ base.py + vlookup, ... │
│                                      │   │ @register() decorator │
└──────────────────────────────────────┘   └───────────┬──────────┘
                                                       │
                                                       ▼
                                     ┌─────────────────────────────┐
                                     │ mkr / excel_bridge.py        │
                                     │ pywin32 · Excel.Application  │
                                     │ connect / get_active_cell /  │
                                     │ set_formula / get_cell_error │
                                     └──────────────┬──────────────┘
                                                    ▼
                                               Microsoft Excel
```

Supporting modules:

| Module | Role |
|--------|------|
| `mkr/i18n.py` | All zh / en strings — single `tr(key, lang)` |
| `mkr/config.py` | Persistent config — language, window geometry, recent formulas, auto-connect flag. Portable when frozen (`<exe>/config.json`), falls back to `%APPDATA%\ClaraEasyExcel` |
| `mkr/vba/` | VBA template registry, code generation, and static validation; every template emits a `Clara_*` standard module |
| `mkr/vba_gui.py` | VBA setup and code-preview screens, sharing the existing theme and window stack |

---

## Quick start

### Environment

- **Windows** only (pywin32 + Excel COM)
- Python ≥ 3.11 (tested on 3.15)
- Microsoft Excel installed (2019 / 2021 / 365 tested)

### Install

```powershell
cd ClaraEasyExcel

# create a venv (recommended but optional)
python -m venv .venv
.\.venv\Scripts\activate

pip install -e .          # runtime deps: PySide6 + pywin32
pip install -e ".[dev]"   # + pytest + ruff
```

### Run from source

```powershell
# double-click run.bat, or:
pythonw entry.py          # no console window
# or:
python entry.py           # with console (useful for debugging)
```

### Build the installable EXE (recommended)

```powershell
pip install pyinstaller            # build machine only
python packaging\build.py          # one command: icon → PyInstaller → Inno Setup
```

Outputs:

| File | What it is |
|------|------------|
| `dist\installer\ClaraEasyExcel-<version>-setup.exe` | **the file users receive** (~35 MB, LZMA2 compressed) |
| `dist\ClaraEasyExcel\` | portable folder (~120 MB, run the EXE straight away) |

What the installer does:

- **Target machines**: Windows 10 1809+ / Windows 11 (x64 or ARM64) with Microsoft Office 2010+ / Microsoft 365.
- **Per-user by default**: installs to `%LOCALAPPDATA%\Programs\ClaraEasyExcel` — **no UAC prompt, no admin rights**. An "install for all users" choice in the wizard is the only path that touches Program Files (+UAC).
- Chinese wizard (English switchable), Start-menu entry + desktop shortcut, proper Apps & Features entry and uninstaller. Uninstall removes the program and the `config.json` it generated — never the user's workbooks.
- Silent install/uninstall works too: `...setup.exe /VERYSILENT /DIR="D:\Tools\ClaraEasyExcel"`.
- The installer touches no Excel security setting; "Trust access to the VBA project object model" is still handled by the app on the first **Run now**.

Under the hood: `packaging\ClaraEasyExcel.spec` (PyInstaller — one folder, no console, icon + version resource, all 75 example workbooks), `packaging\installer.iss` (Inno Setup 6), `packaging\build.py` (drives the whole chain, version taken from `mkr.__version__`). A missing `mkr\assets\clara.ico` is generated on the fly by `tools\make_icon.py`. Portable only: `python packaging\build.py --skip-setup`.

### Releasing an update (no server needed)

`mkr\updater.py` uses the public `yhuangjv-create/ClaraEasyExcel-releases` repository as its feed: it asks the "latest release" API for the tag, the installer asset and its SHA-256, compares versions and — only after the user clicks **Update now** — downloads over HTTPS, verifies the hash, then hands the file to a detached PowerShell that waits for the app to exit, installs silently (`/SILENT /NORESTART`) and reopens it. A release without a `SHA256:` line is never installed automatically, and an offline check is silently ignored.

```powershell
# Local fallback only — normal releases are published by GitHub Actions.
python tools\release.py --publish --notes "……"
```

**Normal releases are fully automatic.** Bump `__version__` in `mkr\__init__.py`, push to `main`, and `.github\workflows\release.yml` builds on a Windows runner and publishes `ClaraEasyExcel-<version>-setup.exe` (installer only — no portable folder) to `yhuangjv-create/ClaraEasyExcel-releases`. Pushing code without bumping the version never republishes: the workflow skips any version that already has a release, so ordinary commits stay harmless.

One-time setup: create a token that may write to the release repository and store it as the `RELEASES_TOKEN` secret of the source repository. The workflow then runs on its own — no commands to type, no server to keep.

### Standalone tool: 跨表查找.exe

跨表查找 ships as its own EXE: **any Windows 10 / 11 machine with Microsoft Office installed can double-click it** — no Python, no ClaraEasyExcel install needed.

Open Excel with the workbook you want to search → launch `跨表查找.exe` → type what to find → click 直接运行. The hits land in a new sheet (原表不动); 撤销运行 restores the pre-run file. The first run turns on "Trust access to the VBA project object model" automatically — no Excel options to visit.

- **使用的工作簿**: leave it empty to use the active Excel window, or **drag an Excel file onto the window** (onto the box or anywhere in the window). The run then switches to that workbook, so multiple open files can't confuse it; if Excel is not running yet it opens the file for you and waits until it is ready.
- **Excel window untouched**: when the result workbook is brought to the front, its previous size and maximised state are restored afterwards.

Build it from the repo root (`search_exe_launcher.py` is the entry point):

```powershell
pyinstaller --noconfirm --onefile --windowed --name "跨表查找" ^
  --collect-submodules win32com --hidden-import win32com.client ^
  --hidden-import pythoncom --hidden-import pywintypes ^
  search_exe_launcher.py
```

Headless self-check of the packed bundle:

```powershell
dist\跨表查找.exe --selftest
# report: %TEMP%\clara_search_selftest.json
```

### Dev checks

```powershell
ruff check .
pytest -v
```

---

## Roadmap

- **v2.0.1** — Natural-language macro running: "split into one workbook per value in
  column A" fills the existing templates' parameters and runs them
- **v2.1.0** — Optional LLM backend (local Ollama or an OpenAI-compatible endpoint) for
  the sentences the local rule engine cannot resolve; off by default, so the app keeps
  working offline

---

## License

- **Licence scope**: the source code, installers and bundled documentation are all
  commercially licensed, all rights reserved; apart from the right of use granted in
  [LICENSE](./LICENSE) you may not copy, modify, decompile or redistribute them.
- **Official installers**: commercial software on a try-before-you-buy basis — 5 free
  "Run now" actions per computer, then CNY 9.9 per computer unlocks lifetime VIP use
  with free upgrades. A licence is bound to one machine code; activation codes are
  signed by the author with an Ed25519 private key, and cracking or forging activation
  state violates the licence. See the "Commercial Licence Terms" section of [LICENSE](./LICENSE).

---

<a id="changelog"></a>
## Changelog

### Latest — v2.0.1 (2026-12-31)

- **The smart command now reads rows too**: `求第8行最大值` → `=MAX($B$8:$H$8)`, built
  from row 8's real used strip instead of only columns.
- Rows are named by `第8行` or `row 8`; the range is the real data extent (leading and
  trailing empty cells trimmed), and a whole-row reference is used only for an empty row.
- Also new: `本行求和` (aggregate the strip left of the cursor — a row total) and
  `A8:C8求和` (an explicit rectangle).
- Same safety lines as the column axis: when the cursor sits inside that row only the
  strip to its left is used, the formula never references its own cell, and an empty row
  under the cursor is never written to.

### v2.0.0 (2026-12-31)

- **The search box now executes, not just searches.** Leave the cursor in a cell, type
  a plain-language ask and press Enter: the formula is built from the sheet's real data
  and written straight into that cell.
  `给A列求和` → `=SUM($A$2:$A$87)`, `A列大于100的个数` → `=COUNTIF($A$2:$A$87,">100")`,
  `本列平均值` → `=AVERAGE($B$2:$B$40)`.
- What it understands: sum / average / count / non-empty count / max / min / median /
  product / standard deviation over a named column or an explicit range (`A2:A100`),
  text columns included; `A列`, `第3列`, `column C` all name the column; one condition
  per sentence — `大于 / 小于 / 等于 / 包含 / 不含` (or `>= <= != > < =`) — becomes
  `SUMIF` / `AVERAGEIF` / `COUNTIF`; "how many distinct values" produces the classic
  SUMPRODUCT + COUNTIF form.
- The range is not a guess: the column's real used extent is read from Excel first, a
  text header is skipped, and a whole-column reference is used only for an empty column.
- Two safety lines: nothing is written unless the sentence names a column (a bare
  `求和` still just lists formula cards), and a formula is never written where it would
  reference its own cell — when the cursor sits inside the aggregated column, only the
  block above it is used and the written formula shows exactly that. `Ctrl+Z` undoes it.
- After a write, a gold one-liner names the cell and the exact formula, and the matching
  cards stay listed, so one click opens the wizard when the guess was not what you meant.
- Fully offline and deterministic: no network, no API key, no model — the same sentence
  over the same data always yields the same formula. Natural-language macro running and
  an optional LLM fallback are the next milestones.

### v1.30.5 (2026-12-31)

- **Settings → Check for updates automatically** is now **off by default**: a fresh
  install no longer queries the release page on start-up; tick it in Settings or press
  **Check now**. Older configs that have no such key are treated as off as well.
- Users who already ticked it are unaffected (their `config.json` still says
  `auto_check_update: true`); they can turn it off in Settings the same way.

### v1.30.4 (2026-12-31)

- Fixed "the GitHub link in the update prompt never opens": it pointed at
  `https://github.com/<repo>/releases/latest`, which relies on a GitHub 302 redirect to
  the concrete tag page; accelerators, proxies and antivirus HTTPS scanning often swallow
  that redirect, so customers saw a blank page. It now points at the non-redirecting list
  page `https://github.com/yhuangjv-create/ClaraEasyExcel-releases/releases`, which also
  lets customers pick an older version themselves.
- If a customer's network cannot reach GitHub at all, the Baidu Netdisk link in the same
  prompt (code 9999) remains the fallback.

### v1.30.3 (2026-12-30)

- `LICENSE` rewritten as pure commercial terms: the MIT grant and the "source can be
  used, modified and redistributed freely" / "does not narrow the MIT grant" wording are
  gone, and two new clauses cover intellectual property and the warranty disclaimer.
- Clause structure: nature of the licence (5 trial runs per computer), price and scope
  (CNY 9.9 per computer, lifetime VIP), signed activation codes and anti-cracking,
  intellectual property (no copying, decompiling, renting, redistributing, or removing
  copyright notices), channels, disclaimer (as is, no warranty, no indirect damages),
  and changes. The Chinese text is authoritative, with an English summary.
- The installer's licence page reads this file directly, so the new terms ship with the
  setup program.
- All remaining MIT wording in the repo was cleaned up as well: the licence badges in
  both READMEs now say "commercial", the licence sections now state that the source,
  installers and docs are all commercially licensed, `pyproject.toml` declares
  `Proprietary`, and the installer/EXE copyright strings read
  `Copyright (c) 2026 yhuangjv-create. All rights reserved.`

### v1.30.2 (2026-12-30)

- The VIP window's payment steps now read exactly as the author wants: step 2 is
  "send the machine code above plus a screenshot of the payment (or the payment time)
  to chrisod@126.com", step 3 is "the author checks it and replies to your email with
  this PC's activation code".
- The address is a clickable gold link: one click copies `chrisod@126.com` to the
  clipboard, the label shows "Copied ✓" for a moment and a tooltip explains it, so the
  customer can paste it straight into a mail.
- Two tests pin the wording and the clickable link, so a future copy edit cannot drop
  the mailbox again.

### v1.30.1 (2026-12-30)

- **Fixed "the bar reaches 100 %, the window closes, nothing is installed"**: the
  download was never the problem — the install was. The update helper ran setup with
  `/SILENT`, but Inno still shows its "install for all users / only for me" dialog, and
  a hidden helper answers nothing: setup waits forever on an invisible box while the app
  has already quit. That is exactly the "100 % → window gone → nothing changed" report.
  - The helper now answers that question up front (`/CURRENTUSER`, or `/ALLUSERS` with a
    UAC prompt when the app sits in Program Files), so a silent install never stops at an
    unanswered dialog.
  - It also passes `/DIR=<current install folder>`: without it a silent upgrade of an
    "all users" installation quietly adds a second per-user copy and leaves the old
    version running, which looks like no update at all.
  - If the silent run still fails (antivirus, a declined UAC prompt, a non-zero exit
    code) the same helper opens the **visible install wizard** instead of giving up
    silently.
  - `update.log` now records the installer's exit code and the version actually installed,
    and setup itself runs with `/LOG=`, so "did it install, and where did it stop" is
    answerable.
  - The wizard's "Launch ClaraEasyExcel" box is no longer pre-ticked, so it cannot fight
    with the app the helper reopens.
- Also fixed: the mask-fields example `MASKFIELDS.xlsx` had no width for column D, so that
  column wrapped mid-value and failed the layout self-check; the workbook is regenerated.
- Note: machines still on 1.30.0 or older need one manual install of 1.30.1 (Baidu
  Netdisk or GitHub, then double-click); fully automatic in-app updating starts with
  1.30.1.

### v1.30.0 (2026-12-30)

- **New macro template "Mask sensitive fields" (`MASKFIELDS`)**: star out names, phone
  numbers, ID cards, bank cards and e-mails before a roster leaves the office. The
  parameter panel mirrors "Scramble data": worksheet / range / scope (selection, whole
  sheet, whole file) / masking rule.
  - Six rules: automatic (11-digit phone, 15/18-digit ID, 12–19-digit bank card, anything
    with an @ is an e-mail, everything else masked as a name), name (keep the first
    character: 张三 → 张\*, 欧阳修 → 欧\*\*), phone (keep 3 and 4: 138\*\*\*\*8888), ID card
    (keep 4 and 4: 1101\*\*\*\*\*\*\*\*\*\*1234), bank card (last four only:
    \*\*\*\*\*\*\*\*\*\*\*\*\*\*\*1234) and e-mail (first letter plus domain: z\*\*\*@qq.com).
  - Only non-empty cells change, formulas are skipped, a merged block is written at its
    top-left cell; masked values are written as text so a phone never turns into
    `1.38E+10`; column widths and other formats stay untouched; the same input always
    masks to the same output; "Undo run" restores the original.
  - Dedicated error codes 810–819; ships sample `MASKFIELDS.xlsx` (six columns, before
    and after); the example library is now 75 workbooks (43 formulas + 32 macros).
- **Fixed**: the pre-run static check now rejects a VBA keyword used as a variable name.
  The masking template's e-mail helper declared `Dim local As String`, and `local` is a
  VBA keyword, so the whole module failed to compile: "Run now" stopped in the VBE with
  "Expected: identifier". The variable is renamed, and such code is now blocked before
  the module is inserted. Example sheets for in-place templates (masking) no longer
  claim "the macro never touches this sheet"; they now say to keep a copy and use
  "Undo run".
- Also included: the "commercial terms" section added to `LICENSE` (see v1.29.3 below).

### v1.29.3 (2026-12-30)

- Rewrote `LICENSE`: the source stays MIT, with an added "commercial terms" section
  covering the official installers — 5 free "Run now" actions per computer, CNY 9.9
  per computer for lifetime VIP use with free upgrades, licences bound one-to-one to
  machine codes, activation codes signed with the author's private key, and cracking
  or forging them prohibited. The section states explicitly that it does not narrow
  the MIT grant for the source code.
- Both README licence sections and the licence badge now say "MIT + commercial terms"
  so the MIT badge alone cannot be mistaken for "the installer is free".

### v1.29.2 (2026-12-29)

- **Fixed “the bar hits 100% and everything vanishes”.** The one-click update used to save the installer into `%TEMP%` and run it through one very long `-Command`; if that was blocked (antivirus, policy, a space in the path) it failed silently — the window just disappeared and the file was nowhere to be found. Now:
  - the installer is kept in `%LOCALAPPDATA%\ClaraEasyExcel\update\`, that path is printed under the progress bar, and the window stays up for 2.5 s;
  - the install step is a generated `install-update.ps1` in the same folder (no command-line quoting): wait for this process → `/SILENT /CLOSEAPPLICATIONS` → reopen the app, with every step appended to `update.log`;
  - if the helper cannot even be started the dialog no longer pretends success: it shows the installer path and opens the folder so it can be double-clicked.
- Installers already downloaded by 1.29.1 and earlier live in `%TEMP%\ClaraEasyExcel-<version>-setup.exe` and can be run directly.

### v1.29.1 (2026-12-29)

- **Offline download links whenever an update fails.** Many customers cannot reach the update server without a GitHub accelerator. A failed check or a failed one-click update now lists the **Baidu Netdisk** installer link (`https://pan.baidu.com/s/1fY5zMaptp1pmiwxUpSfpmQ?pwd=9999`, code 9999) and the **GitHub release page** in the message itself (the text is selectable, so it can be copied), and Settings gains a “Baidu Netdisk” button that opens the folder in the browser.

### v1.29.0 (2026-12-29)

- **One entry point for every macro.** The parameter forms no longer carry a **Generate code** button and no longer jump to a code-preview page: fill in the options, press **Run now**, and the app generates the code, runs the static checks, inserts the `Clara_*` module and runs it, with the result reported as a single line on the form.
- **Run now** is now the only primary button, at the bottom-right of the form; **Undo run** stays bottom-left and appears after a run. The form's hint text matches the new flow.
- The trial follows the flow: one free run per click on **Run now** (still five in total); cancelling, a missing Excel connection or a failed code check never counts.

### v1.28.2 (2026-12-29)

- **A readable message when the certificate check fails.** A wrong PC clock, or a GitHub accelerator / antivirus intercepting HTTPS, makes TLS report `CERTIFICATE_VERIFY_FAILED`. Instead of the raw English exception the customer now reads “Cannot reach the update server: its certificate could not be verified — check the PC clock, or turn off any GitHub accelerator / antivirus HTTPS scanning and retry”, with the original error kept as details.
- **A way out when the check fails.** “Check now” in Settings grows an “Open download page” button so the installer can be fetched in a browser; a one-click update that fails at download time shows the same hint.

### v1.28.1 (2026-12-29)

- **The “check for updates automatically” tick in Settings now uses the app’s gold selection ring**: an 18px circle — hollow when off, gold outline on hover, gold fill with a pale-gold outline when on, exactly like the radio buttons elsewhere (the old 14px purple square was practically invisible on the purple card).

### v1.28.0 (2026-12-28)

- **The trial now counts actions, and 10 → 5.** Opening the app no longer costs anything: only a real use does — each click on **Run now** or **Generate code** counts as one (running straight from the form builds the preview internally but still counts once; a missing Excel, a failed code check or a cancelled confirmation costs nothing).
- **Everything locks at zero.** When the fifth run is spent, **Run now** / **Generate code** grey out, every feature entry point is refused and the VIP window opens; if the counter is already empty, the next launch is gated by the activation window. VIP machines never count.
- `mkr/license.py` swaps `register_launch()` (per launch) for `consume()` (per action); `ensure_licensed()` no longer counts at start-up and only gates an exhausted PC. New text key `vip_locked`; the trial hint now reads “N free runs (generate or run) left”.

### v1.27.0 (2026-12-25)

- **Now paid, but only once:** ¥9.9 per PC, lifetime. New `mkr/license.py` (machine code, trial counter, VIP codes) and `mkr/license_gui.py` (activation window with the machine code, both payment QR codes and the code box); the title bar gained a **VIP** button.
- **Ten free launches per PC**; from the 11th, the activation window must be satisfied before the main window opens. Once activated the PC stays VIP forever and upgrades are free.
- **One PC, one licence:** machine code = first 16 hex of SHA-256(MachineGuid + C: volume serial + CPU name); VIP code = **Ed25519 signature** over it — the app ships the public key only, verifies offline, invalid on any other machine.
- **Anti-tamper:** the private key lives only in `tools/vip_private_key.txt` (git-ignored), so a reversed EXE cannot mint codes; counter + VIP state live in the registry, `%APPDATA%` and `%LOCALAPPDATA%`, each HMAC-signed and bound to the machine code; the largest valid value wins, and when every copy fails to verify the trial is treated as used up (activation still works).
- Added `mkr/ed25519.py` (pure-Python RFC 8032, no new dependency); `mkr/license.py` now verifies only. The activation window accepts a pasted 103-char code or an imported `.lic` file.
- Added the author tool `tools\make_key.py` (issues codes + `.lic` files, `--genkey` rotates the key pair), shipped both QR images in the PyInstaller spec, and 19 tests in `tests/test_license.py` (RFC 8032 vectors, no-key-leak check).
- **A settings window and free self-updates.** The title bar gained **Settings**: one switch for **Check for updates automatically** (on by default) plus **Check now**, the current version and the manual updater. `mkr/updater.py` reads the public release repository, compares tags, downloads over HTTPS, enforces the published SHA-256 and installs with `/SILENT /NORESTART` through a detached shell that reopens the app — no server of ours is involved, and an offline check is silently ignored.
- `tools\release.py` packs, hashes and (with `gh`) publishes a release, always writing the `SHA256:` line the updater requires; `mkr/update_gui.py` holds the settings and update dialogs; `config.json` gained `auto_check_update` and `skipped_update_version` (a dismissed version is not offered twice).
- `ruff` clean, **717 tests pass** (25 in `tests/test_updater.py`: version maths, GitHub payload parsing, checksum enforcement).

### v1.26.7 (2026-12-24)

- **Ready to hand to end users**: new `packaging\` chain — `python packaging\build.py` produces `ClaraEasyExcel-<version>-setup.exe` (~35 MB) with the app icon, EXE version resource, all 74 example workbooks, a Chinese setup wizard, Start-menu/desktop shortcuts and a proper uninstaller.
- **Per-user install by default** (`%LOCALAPPDATA%\Programs\ClaraEasyExcel`, no UAC, no admin); the wizard also offers "install for all users". Silent deployment works: `setup.exe /VERYSILENT /DIR=...`. Uninstall removes the program and the `config.json` it created — never the user's workbooks.
- **Folder build, not one-file**: PySide6 ships ~200 MB of Qt DLLs, and a one-file EXE would unpack them on every start (3–5 s of nothing, plus temp cleanup on exit). The installer compresses the folder instead, so the installed app starts instantly.
- New app icon `mkr/assets/clara.ico` (generated by `tools\make_icon.py`: purple card, white C) used by the window, taskbar, shortcuts and setup wizard; EXE properties now show product/version/copyright.
- Requirements stated in the installer: Windows 10 1809+ / Windows 11 (x64 or ARM64) + Office 2010 or later; a missing Excel shows a warning but does not block setup.
- New `tests/test_packaging.py` guards the icon sizes, the spec's example/icon payload, the per-user + Win10 + Chinese-wizard settings, and that `pyproject.toml` and `mkr.__version__` never drift apart.
- `ruff` clean, **673 tests passing**.

### v1.26.6 (2026-12-24)

- **A new user no longer has to visit Excel's options before the first Run now**: the app writes “Trust access to the VBA project object model” itself (`HKCU\Software\Microsoft\Office\<version>\Excel\Security\AccessVBOM=1`, for every installed Office version) — no dialog, no admin rights.
- Two measured Excel behaviours set the order: the flag is **read only at start-up** (changing it in a running Excel has no effect), and a running Excel **writes its cached value back on Quit**. So the automatic path is fixed to “save the workbooks → close Excel → write the value → reopen the same workbooks, active one in front”; one time only, ~2.9 s end to end.
- The preview no longer opens with a manual checklist: when the value is on and only the restart is missing it says “Run now restarts Excel once”, and the button stays enabled. The manual **Open Trust Center settings** route appears only when a policy locks the value.
- **No work is ever dropped for that restart**: an untitled workbook with unsaved edits gets a “save it first” message instead of a silent close, and folder-level macros (batch merge, …) run in their own instance without touching the Excel the user already has open (verified: the user's data stayed untouched).
- Only that one value is written; `VBAWarnings` and every other macro-security setting keep their original values. New module `mkr/vbom.py` owns the registry access and accepts a fake registry, so tests never touch the machine.
- Verified on real Excel: with `AccessVBOM` cleared, **Run now** restarted Excel, ran the macro, wrote the correct result to disk, left no module in the `.xlsx`, and the registry ended at 1.
- `ruff` clean, **667 tests passing**.

### v1.26.5 (2026-12-24)

- **Fixed 「财务：钱数大写」 adding a stray 「整」 when only jiao are present**: `53.5` used to read 「伍拾叁元伍角整」 and now reads 「伍拾叁元伍角」; 「整」 is only appended for whole yuan, so `53` still reads 「伍拾叁元整」.
- Other wordings re-checked: `235.67 → 贰佰叁拾伍元陆角柒分`, `0.67 → 陆角柒分`, `0.5 → 伍角`, `-58.9 → 负伍拾捌元玖角`.
- The sample workbook `AMOUNTWORDS.xlsx`, the template tips and both READMEs are updated to match.
- `ruff` clean, **651 tests passing**.

### v1.26.4 (2026-12-23)

- **Fixed the runtime error `-2147220725 (8004020b)` (type mismatch) in 「财务：钱数大写」 when only one cell is picked**: a single cell returns a scalar from `.Value`, but the macro read it as a two-dimensional array.
- The single value is now wrapped into a 1×1 array before the loop, so one cell and a whole block take the same path; both “write below” and “replace” work on a single cell.
- Verified: picking `D11` (-58.9) in the sample writes 「负伍拾捌元玖角」 into `D12`; picking `D8` (235.67) writes 「贰佰叁拾伍元陆角柒分」 into `D9`; the ten-amount × two-mode sweep still passes.
- `ruff` clean, **651 tests passing**.

### v1.26.3 (2026-12-23)

- **Fixed the runtime error `-2147220705 (8004020f)` in 「加序号」 when the range sits in column A**: the old logic treated the pick as the data column and wrote one column to its left, so an A-column pick meant column 0 and the macro aborted.
- **The picked column is now the number column**: select `A8:A13` and the numbers go straight into A; the column on its right (the merged college column) decides the block height, so every block gets one number and the number block is merged just as tall.
- A wrong pick is stopped before anything is written: an entirely empty column on the right (a pick outside the data) or text already sitting in the picked column is reported, asking for the column just left of the data.
- Labels follow: 「数据区域（序号写在左边一列）」 → 「序号列区域（序号写在这一列）」, with `A2:A60` as the hint.
- **Sample rebuilt**: in `SERIALNUMBERS.xlsx` the college column is now really merged (B8:B10, B11:B12, B13), so a run yields A8:A10 = 一, A11:A12 = 二, A13 = 三.
- Verified on real Excel: `A8:A13` with Chinese numerals produces three merged number blocks matching the college blocks exactly, and no runtime error pops up.
- `ruff` clean, **651 tests passing**.

### v1.26.2 (2026-12-23)

- **New macro template 「数据随机模糊」** (`FuzzData`, the 31st macro): real data becomes plausible fakes that look nothing like the source.
  - Numbers are scrambled digit by digit, same length and same decimals: `9887 → 7632`, `52301 → 40128`, `1450.5 → 9200.8`.
  - People: two or three characters starting with a common surname get a new surname and given name (`张三 → 陈英`, `孙八 → 邓英`).
  - Institutions keep their suffix and swap the body for city + industry + type: `计算机学院 → 大连纺织商贸学院`, `山东农业大学 → 沈阳政法信息大学`, `杭州华信科技有限公司 → 太原嘉禾电子有限公司`, `北京协和医院 → 太原安泰医院`.
  - Other text is replaced character by character while digits and letters stay (`尾部3 → 网精3`); dates shift by a random one to 180 days.
  - **Scope** is radio dots: the selected range / the whole worksheet / the whole file. **Scrambling** is radio dots too: everything at random, or identical values mapped to the same fake through a `Scripting.Dictionary` cache.
  - Formula cells and the non-anchor cells of a merged block are skipped, and `ScreenUpdating`/`Events`/`Calculation` stay off while it runs.
- **New sample `FUZZDATA`**: a customer roster faked before it leaves the office. 74 samples now (43 formulas + 31 macros).
- Verified on real Excel: cell-by-cell replacement, identical-to-identical fakes, merged blocks written through the top-left only, dates shifted, formulas kept, and both sheets of a file scrambled in one run.
- `ruff` clean, **651 tests pass** (8 new: 3 template tests plus the 5 checks of the new `FUZZDATA` sample).

### v1.26.1 (2026-12-23)

- **New macro template 「财务：钱数大写」** (`AmountWords`, the 30th macro): pick the amount cells and they are spelled out the way bookkeeping writes them.
  - `235.67 → 贰佰叁拾伍元陆角柒分`, `1280 → 壹仟贰佰捌拾元整`, `0.67 → 陆角柒分`, `1010.05 → 壹仟零壹拾元零伍分`, `-58.9 → 负伍拾捌元玖角`.
  - **Where the words go** is a pair of radio dots: **in the cell below** (the number stays) or **inside the same cell** (it becomes text).
  - Amounts are read into memory before anything is written, so a wording written below is never mistaken for the next amount; non-numeric cells and the non-anchor cells of a merged block are skipped.
  - Three levels (亿/万/个) with 零 padding for gaps; supported up to a hundred billion, beyond that plain digits are returned.
- **New sample `AMOUNTWORDS`**: a reimbursement sheet with four amounts (one negative), showing each wording next to its number. 73 samples now (43 formulas + 30 macros).
- Verified on real Excel: 10 amounts × both modes, 20 results, all correct — including 0, 0.67, 2.30, 1010.05, 100001000, 100000000.11 and a negative.
- Note in the tips: with amounts stacked in one column, “below” would overwrite the next amount — use “replace” or pick a single amount cell there.
- `ruff` clean, **643 tests pass** (8 new: 3 template tests plus the 5 checks of the new `AMOUNTWORDS` sample).

### v1.26.0 (2026-12-23)

- **New macro template 「加序号（支持在普通或者合并单元格前）」** (`SerialNumbers`, the 29th macro): pick the data column to number and the numbers go into the column on its left.
  - **Style** is a set of radio dots: Arabic digits 1, 2, 3 ... / Chinese numerals 一, 二, 三 ... / upper-case letters A, B, C ... / lower-case letters a, b, c ...
  - **Start number** is yours to choose: fill 2 and the run begins at 2 (letters continue after Z as AA, AB; Chinese numerals cover 1 to 9999).
  - **Merged cells on the right are followed automatically**: a cell merged over three rows makes its number merged just as tall and centred, so one block keeps one number without drift or skipped numbers.
  - The numbers sit left of the selection, so **pick from column B onwards**; column A is filled in for you.
- **New sample `SERIALNUMBERS`**: a student roster whose college column is already merged; the macro numbers each block 一 / 二 / 三 and the result sheet explains the block-to-number pairing. 72 samples now (43 formulas + 29 macros).
- Verified on real Excel: `B2:B8` (with `B2:B4` and `B6:B7` merged) produced 一/二/三/四, C/D/E/F, a/b/c/d and 2/3/4/5 in the four styles, every time with the merge pattern matching the right-hand column; a long Chinese run 9→20 read 九、十、十一……二十 with no 「一十一」.
- `ruff` clean, **635 tests pass** (3 new: numbers land on the left and follow merged blocks, four styles as radio dots, the numeral/letter helpers).

### v1.25.69 (2026-12-23)

- **Corrected what 「合并空白单元格」 means**: it no longer hunts for runs of blanks on its own. Instead, **a filled cell absorbs the blanks right below it** (e.g. a quarter heading takes over the two empty rows under it). Blanks at the top of the range, with nothing above them, stay alone.
  - `合并相同单元格` — merge adjacent identical values only; blanks untouched (default).
  - `合并空白单元格` — only "filled cell + the blanks directly under it" becomes one cell; no text changes.
  - `以上两项都要` — merge identical values first, then swallow the blanks below that block.
- **The content choice is now radio dots**, one option per line with its wording visible; the alignment stays a dropdown because it has nine options.
- Verified on real Excel (column A: Q1 / blank / blank / Q2 / blank / sales / sales):

  | Content | Result |
  | --- | --- |
  | Identical cells | `A7:A8` (two "sales" rows merged), blanks untouched |
  | Blank cells | `A2:A4` (Q1 + 2 blanks), `A5:A6` (Q2 + 1 blank) |
  | Both | `A2:A4`, `A5:A6`, `A7:A8` |

- Rewritten as an anchor walk: scan down for a filled cell, extend over identical values and/or blanks depending on the mode, then jump `i` past that group — the old "empty key ends a run" rule is gone.
- The `MERGEDOWN` sample explains the new wording and was rebuilt.
- `ruff` clean, **627 tests pass** (1 new: the content argument renders as three radios with the identical-values option selected).

### v1.25.68 (2026-12-23)

- **Renamed**: 「自动向下合并相同单元格」 is now 「自动向下合并空白或者相同单元格」 (key stays `MergeDown`).
- **New argument 「合并内容」** with three choices:
  - `合并相同单元格` — merge runs of identical values only; blanks stay put (the previous behaviour, default).
  - `合并空白单元格` — merge runs of blank cells into one empty block; text is never touched.
  - `以上两项都要` — merge both identical values and runs of blanks.
- Implementation note: the run boundary now only depends on whether the key changes, so a run of blanks stays one segment (breaking on empty keys used to make blanks impossible to merge); the mode then decides whether that segment is merged, keeping the top-left value and formatting.
- Verified on real Excel (column A: sales / sales / blank / blank / tech / tech / blank):

  | Content | Result |
  | --- | --- |
  | Identical cells | `A2:A3` and `A6:A7`, blanks untouched |
  | Blank cells | `A4:A5` |
  | Both | `A2:A3`, `A4:A5`, `A6:A7` |

- The `MERGEDOWN` sample lists the new argument and explains the three modes; the workbook was rebuilt.
- `ruff` clean, **626 tests pass** (3 new: the three modes, blanks kept as one run, argument checks).

### v1.25.67 (2026-12-23)

- **New macro template 「自动向下合并相同单元格」** (`MergeDown`, the 28th macro): merges runs of identical adjacent cells downwards, column by column — the usual tidy-up for department, store or class columns.
  - Three arguments: **worksheet** (blank = the active sheet), **range** (pick it in Excel; blank = the used range) and **alignment** (top-left through bottom-right, nine positions, centred by default).
  - Rules: each column is judged on its own; only cells with identical content merge; blanks never merge (no giant empty blocks); the top-left value and formatting survive; a range that already contains merged cells is skipped untouched; protected worksheets raise an error instead of being forced.
  - Verified on real Excel (sales ×3 / tech ×2 / admin / blank / admin in column A): two blocks merged (`A2:A4`, `A5:A6`) with the chosen alignment, single cells and the blank left alone, and rerunning does not stack.
- **New sample `MERGEDOWN`**: a store rota where the store column collapses into three blocks. 71 samples now (43 formulas + 28 macros), so every macro ships a case again.
- The macro table above was refreshed to the current template names, and the **Run now** note now matches the behaviour since v1.25.59 (insert, run, remove the module and save back into the same `.xlsx`).
- `ruff` clean, **624 tests pass** (10 new: the nine-alignments matrix plus the merge rules and argument checks).

### v1.25.66 (2026-12-23)

- **Five templates were renamed as requested** (keys, arguments, generated module names and behaviour unchanged):
  - 「批量重命名工作表」→「批量重命名Sheet工作表」
  - 「跨表查找：把命中的整行连表头抄到新表」→「快速展示：跨Sheet工作表查找：命中多处整行（连表头）复制到新Sheet工作表」
  - 「导出当前工作簿为 PDF」→「导出PDF」
  - 「按多列组合去重」→「分析：行数据部分相同、部分不同，按规则去重复行」
  - 「取消合并并向下填充」→「取消合并单元格并向下单元格填充」
- The old names are gone from code and sample files (the changelog above keeps them as history); search matches the new keywords.
- `ruff` clean, **609 tests pass**.

### v1.25.65 (2026-12-23)

- **Renamed**: the macro template 「按一列拆分成多个工作表」 is now 「拆分Sheet工作表(按列内容)——变成：多Sheet工作表」 (key `SplitByColumn`). Arguments, the generated module name and the splitting rules are unchanged.
- Search finds it with 「拆分」, 「Sheet」 or 「按列」.
- `ruff` clean, **609 tests pass**.

### v1.25.64 (2026-12-23)

- **Samples now open read-only**: the 「Example」 button hands the workbook to Excel with ReadOnly on, so you can retype data to see what a macro does and closing never writes it back — the shipped samples stay exactly as built.
- **A sample left open writable earlier** is closed first (discarding unsaved edits) and reopened read-only, so it cannot be saved over by accident.
- **All sample files were restored** to the repository versions: leftovers from earlier macro runs (an extra 「目录」 sheet in `SHEETINDEX`, a 「工资条」 sheet in `PAYSLIPS`) and Excel's own resaves are gone, along with stale `~$` lock files.
- Three new tests (read-only open, shell fallback, writable copy replaced); `ruff` clean, **609 tests pass**.

### v1.25.63 (2026-12-23)

- **Renamed**: the macro template 「合并工作簿里的所有工作表」 is now 「合并所有Sheet工作表」 (key `MergeSheets`). Arguments, the generated module name and the merge rules are unchanged.
- Search finds it with 「合并」, 「Sheet」 or 「工作表」; the old name is gone from code and docs.
- `ruff` clean, **606 tests pass**.

### v1.25.62 (2026-12-23)

- **Renamed**: the macro template 「生成工作表目录超链接」 is now 「生成工作表Sheet目录超链接」 (key `SheetIndex`). Arguments, the generated module name and the behaviour are unchanged — only the label got clearer.
- Search still finds it with 「目录」, 「Sheet」 or 「超链接」.
- `ruff` clean, **606 tests pass**.

### v1.25.61 (2026-12-23)

- **The home screen now opens on VBA automation**: the 27 macro cards come first and the Formulas tab sits to their right, one click away.
- **The buttons swapped too**: VBA automation on the left, Formulas on the right, with the current page shown as a filled button.
- Search, the Recent block and the hide-recent setting behave exactly as before — only the default side changed.
- One new test (default mode plus button order); the affected cases now switch to the formula tab explicitly.
- `ruff` clean, **606 tests pass**.

### v1.25.60 (2026-12-22)

- **"Convert text numbers and dates" can now run in reverse**: a new 「Direction」 argument; pick 「Everything → text (reverse)」 and every number and date in the range is written as text.
- **Text is built from the real value first**: dates become `yyyy-mm-dd`, numbers keep their numeric spelling, then each cell is switched to the text format and written back — so `00123` stays `00123`, `2024-01-05` stays `2024-01-05`, and nothing turns into a serial number like `45296`.
- **Formulas are left alone**: a formula cell only gets the text format, its calculation is untouched.
- **Blank cells are skipped**; the status bar reports "N sheet(s), M cell(s) turned into text".
- Measured: `1234 / 45.6 / 2024-01-05 / 00123 / ABC` (with a formula in the next cell) end up as `'1234' / '45.6' / '2024-01-05' / '00123' / 'ABC'`, all text-formatted, and `=A1*2` survives.
- The `FIXTEXTNUMBERS` sample now lists the 「Direction」 argument.
- `ruff` clean, **605 tests pass**.

### v1.25.59 (2026-12-22)

- **Run now works inside your own file — no more stray copy**: for a `.xlsx`, the program used to save a macro-enabled `.xlsm` twin first and run there, which looked like a brand-new Excel file appearing out of nowhere. The macro now runs in the workbook you have open and the result is saved back into **that same file**.
- **How**: the module is inserted into the `.xlsx` just for the run, removed right afterwards, and the results are saved into the original file — so Excel never complains about "cannot save a VB project in a macro-free workbook" and no extra `.xlsm` is left behind.
- **`.xlsm` behaviour is unchanged**: the module stays in the file, so you can still press F5 in Excel to run it again later.
- **If the save fails** (read-only file, file in use) the result still sits in the open workbook, the message asks you to press `Ctrl+S`, and Undo keeps working.
- This covers every in-place macro ("Convert text numbers and dates", "Delete blank rows", …). Measured: after running on a text-number `.xlsx`, `1234`/`45.6`/`2024-01-05` became real numbers and a real date, `00123` kept its leading zero, and the folder gained no new file.
- `ruff` clean, **604 tests pass**.

### v1.25.58 (2026-12-22)

- **The Monte Carlo "Item table range" box now accepts a live selection**: no need to type `A7:D10`. Click the box, drag over the four-column item table in Excel, and the address fills itself; even without clicking the box first, a dragged region lands there.
- **Clearer hint**: the field now says "click this box, then drag over the item table in Excel", matching the tier-table and point-table boxes.
- **Fixed a BOM** that the previous release wrote into `pyproject.toml` / `README.md` / `mkr/__init__.py` (a BOM makes `pip` reject `pyproject.toml`).
- One new test (selection fills the item range box; a fresh selection replaces it).
- `ruff` clean, **605 tests pass**.

### v1.25.57 (2026-12-22)

- **Monte Carlo "Run now" also draws a histogram**: a column chart is added below the result table — ten bars matching the ten rows, "low-high" labels on the category axis, counts on the value axis, the trial count in the title, and no legend (a single series).
- **Same purple palette**: bars are deep purple, the P10 / P90 bins are light purple and the P50 (median) bin is gold, so the body of the distribution and the two tail ranges read at a glance.
- **One chart per run**: old chart objects on that sheet are removed first, so repeated runs never stack charts; a chart problem never aborts the simulation — the table is still written.
- `ruff` clean, **604 tests pass**.

### v1.25.56 (2026-12-22)

- **Fixed the Monte Carlo sample's preview numbers**: the P10/P50/P90/mean/SD shown there were placeholders and did not match what the macro really computes. They are now the measured values of that same sample (seed 20261216, 5000 draws): P10 213.1, P50 240.6, P90 272.1, mean 241.7, SD 22.4 (10k CNY) — consistent with the analytic mean 241.67 and SD 22.67.
- **Fixed the percentile wording**: P10 used to be labelled 悲观 and P90 乐观, the wrong way round for cost or duration. They now read P10 (偏低) and P90 (偏高，留余量).
- `ruff` clean, **604 tests pass**.

### v1.25.55 (2026-12-22)

**跨表查找 speed-up** (measured on a copy of a real `学生信息.xlsm`: 7.3 MB, 16 sheets, 8 hits from 7 sheets):

| Phase | Before | After |
| --- | --- | --- |
| Cell-by-cell scan | 2.30 s | — |
| One block read + in-memory compare | — | 0.84 s (whole macro incl. output) |
| Rewriting the VBA module on reruns | 0.36 s | 0 s (skipped when unchanged) |

- **The scan was the bottleneck, not the output**: the old loop asked `Cells(r, c).Value` for every single cell (tens of thousands of calls across 16 sheets); each sheet is now read **once into a memory array**, matching and blank-column detection happen in memory, and output still copies formats cell by cell (only for the handful of hit rows).
- **No recalculation in the middle**: calculation is switched to manual for the run and restored afterwards. Formula-heavy books used to recalculate the whole file whenever the old result sheet was deleted and the new one added — that is where the seconds went.
- **Faster reruns**: the module is left alone when the code has not changed.
- **Safer bounds**: `UsedRange` is used, with a fallback to the last cell that really holds something if stray formatting inflates it past two million cells.
- The tool's result line now shows the timing split (search / write module / backup / save).
- `ruff` clean, **604 tests pass**.

### v1.25.54 (2026-12-21)

- **The run no longer touches the Excel window**: its previous state (maximised / normal) and size are remembered and restored after the result workbook is raised; a minimised window only comes back at its own normal size.
- **New 使用的工作簿 box in the standalone tool**: empty means the active Excel window; **drag an Excel file onto the window** (the box or anywhere) to pick it, and the run switches to that workbook first, so several open files can't be mixed up.
- **More reliable Excel detection**: connection is retried; when a file is given and Excel is not running yet, the tool opens it for you and waits until it is ready.
- Four new tests (window state kept, normal size restored, dropped file recognised, missing file reported).
- `ruff` clean, **604 tests pass**.

### v1.25.53 (2026-12-21)

- **跨表查找 now ships as a standalone `跨表查找.exe`** (single file, ~61 MB): any Windows 10 / 11 machine with Microsoft Office can double-click it — no Python, no ClaraEasyExcel install.
- The window is deliberately minimal: search text, match mode, optional column, sheets to skip, header rows, header rows to copy and the result sheet name, with 退出 / 直接运行 at the bottom and 撤销运行 once a run happened; the top line shows the Excel workbook it is connected to.
- It reuses the main app's pipeline: `.xlsx` is copied to `.xlsm` before running, a backup is taken, and the result sheet is written and brought to front.
- Adds a `--selftest` headless check (template, COM bridge, Qt window inside the frozen bundle) plus three unit tests.
- `ruff` clean, **600 tests pass**.

### v1.25.52 (2026-12-21)

- 直接运行 on the 跨表查找 setup form **keeps you on the form** instead of jumping to the code screen; the outcome (elapsed time, or the failure reason) appears as one line above the buttons and in the status bar.
- 撤销运行 from the form behaves the same: you stay put and its result lands in that line.
- New test pins both the staying put and the returned message.
- `ruff` clean, **597 tests pass**.

### v1.25.51 (2026-12-21)

- The 跨表查找 setup form gets a second button row: the first row stays 取消 / 实例 / 生成代码, while **撤销运行 moves to the bottom-left and 直接运行 to the bottom-right** of the new row.
- When undo is not available the slot stays empty, so 直接运行 keeps its place at the bottom-right instead of jumping around.
- `ruff` clean, **596 tests pass**.

### v1.25.50 (2026-12-21)

- The 跨表查找 **setup form now carries its own 直接运行 and 撤销运行** buttons: a filled-in form runs straight away (validate, generate, run) without visiting the last page first, and lands on the result screen as before.
- 撤销运行 only shows when a direct run really happened and a backup exists — always in sync with the last screen; an invalid form (e.g. empty search text) stays put and says why.
- New test covers the two buttons, their visibility rule and the empty-keyword guard.
- `ruff` clean, **596 tests pass**.

### v1.25.49 (2026-12-21)

- The 跨表查找 setup form is now laid out in **two columns**: left holds search content, match mode and the optional column; right holds sheets to skip, header rows, header rows to copy and the result sheet name — all visible without scrolling.
- Still at most two columns across, per the v1.25.40 rule, so a narrow window never squeezes the form.
- New test asserts the two-column row and the label order on both sides.
- `ruff` clean, **595 tests pass**.

### v1.25.48 (2026-12-21)

- The sheet-name band in the search result (e.g. `Sheet1`, `明细`) now uses a **blue fill** (`RGB(31,78,121)`, white bold text), so it reads clearly apart from the purple header row and the gold hit cells.
- Verified: row 4 of the result is filled `#1F4E79`, white bold text, spanning exactly the kept columns.
- `ruff` clean, **594 tests pass**.

### v1.25.47 (2026-12-21)

- **Blank cells of a matched row are really gone now**: the macro first learns which columns hold anything in the matching rows, then keeps only those columns — a column that stays empty (e.g. the whole 备注 column, or a `=TEXTJOIN(...)` formula returning empty text) disappears together with its header, and the remaining columns shift left while still lining up.
- Stray blank cells inside a row are not copied either; blank rows and all-blank headers leave no trace.
- The sheet band and the title band follow the number of columns actually kept.
- **Replaces the withdrawn v1.25.46**, which only skipped the fill and still left the empty cells in place.
- Verified on a copy of the user's live `明细.xlsm`: searching `2023301174` hits 2 sheets; the 明细 row now has 29 filled cells with the 备注 and 全部验证结果 columns gone (`$A$1:$AC$10`).
- `ruff` clean, **594 tests pass**; the `SEARCHROWS` sample was rebuilt.

### v1.25.45 (2026-12-21)

- **Search-across-sheets output now matches the source format cell for cell**: every result cell carries the source's number format, date format, text (IDs like `00123` stay text), horizontal/vertical alignment, indent, wrap and font name/size/bold/italic — not just the value.
- Formatting is applied before the value is written, so `00123` is no longer coerced into the number `123` and dates keep their display instead of turning into serials.
- The macro's own decoration stays: block bands, dark header row, alternating light fill, gold hit cells, borders and frozen panes (hit cells still bold); only the content format comes from the source.
- The reconcile result (`对账结果.xlsx`) uses the same style-then-value order, so text keys keep their leading zeros there too.
- Verified in real Excel: source with text `00123`, date `2024年3月4日`, `1,234.50`, an indented wrapped note → 5 result columns, 0 mismatches; reconcile keeps `00123 / 00456 / 00789` as text and money as `#,##0.00`.
- `ruff` clean, **594 tests pass** (the reconcile and search assertions now cover the new write order).

### v1.25.44 (2026-12-19)

- **The search column box no longer fills itself from a selection**: most searches cover every column, so picking a column in Excel leaves this box untouched (blank means all columns); type a letter only to narrow it. Other column pickers (value, result, group columns) behave as before.
- The field hint now reads 留空＝每一列都找; templates gained a `no_pick` flag to opt a parameter out of Excel auto-fill, reusable for similar optional filters.
- `ruff` clean, **594 tests pass** (one added: selecting A5:A9 leaves the box empty).

### v1.25.43 (2026-12-19)

- **New macro: search across sheets** — type a value such as a student ID, and it scans every worksheet in the workbook, then copies each matching row plus its header into a new sheet. Blocks are grouped by source sheet, the sheet name heads each block, matched cells are painted gold, and the title says how many rows came from how many sheets.
  - Parameters: search text, match mode (contains / exact), search column (blank scans all columns), sheets to skip (comma separated), header rows, header rows to copy (keeps banners out), result sheet name.
  - Sources are read-only; an old result sheet is deleted and rebuilt so reruns never pile up. With no hits the new sheet says so and suggests what to check.
  - New bundled example `SEARCHROWS`: records and course picks on two sheets; searching 2023001 yields 3 rows in two blocks, each with its header.
- Verified in real Excel: `3 row(s) from 2 sheet(s) copied to 查找结果`, styling and frozen panes correct, no green; no-hit path returns `No match`.
- Examples 69 → **70** (43 formulas + 27 macros). `ruff` clean, **593 tests pass**.

### v1.25.42 (2026-12-19)

- **Freight matrix diagonal now charges the base fee**: a point to itself had a distance of 0, which incorrectly priced the trip at 0. The diagonal now holds the base fee (50 in the sample) while the distance matrix stays 0. The bundled sample text says so too.
- Verified in Excel: four warehouses, base 50, 1.2 per km → diagonal 50.0, off-diagonal 1505.6 / 1330.4 / 2042.0 unchanged; distance matrix diagonal still 0.0.
- `ruff` clean, **587 tests pass**, all 69 samples rebuilt.

### v1.25.41 (2026-12-18)

- **The point table range can be dragged in Excel**: in 坐标距离/运费矩阵, click the 点位表区域 box, drag over the point table, release — the address (e.g. `A2:C11`) is filled in.
- Like the tier range it also sits in the auto-fill queue, so a plain drag lands there too. Hint text updated. `ruff` clean, **587 tests pass**.

### v1.25.40 (2026-12-18)

- **Forms cap at two columns; extra columns wrap to the next row**: 坐标距离/运费矩阵 declared four columns and stretched the form sideways. Now at most two sit side by side and columns 3–4 drop to the row below, so nothing needs a wider window — vertical scrolling is enough.
- Two-column forms (move columns, two-sheet reconcile) keep their layout. `ruff` clean, **586 tests pass**.

### v1.25.39 (2026-12-18)

- **Two-option choices stack one per line, with a big gold dot**: 计算方式 now puts each option on its own row; the idle dot is 18px and the picked one becomes a solid gold disc with a pale gold ring, and its label turns bold — the current choice is obvious at a glance. The other two-option parameters (formatting, write mode) behave the same.
- Colours follow the current theme (purple with gold accents), no green. `ruff` clean, **585 tests pass**.

### v1.25.38 (2026-12-18)

- **Two-option choices are now side-by-side radios, not dropdowns**: 计算方式 (progressive / flat), formatting and write-mode style parameters show both options in the form, one click to switch.
- Choices with three or more options and multi-select fields are unchanged; config import/export and value collection behave the same. `ruff` clean, **585 tests pass**.

### v1.25.37 (2026-12-18)

- **The result column can be pointed at in Excel too**: click the box, then click any cell (or drag a whole column, C15:C18) — the column letter (`C`) is filled in automatically.
- It also joined the auto-fill queue: without clicking the box, a plain Excel selection lands on the next untouched column box.
- The hint text now spells out both ways to pick. `ruff` clean, **584 tests pass**.

### v1.25.36 (2026-12-18)

- **The tier table range can be picked straight from Excel**: click the box, drag over the tier table (header row included is fine), release — the address (e.g. `G2:I5`) is filled in for you, no typing.
- Fixed the matching mis-route: selections made in another worksheet used to fall into the "read the first cell's value" branch, putting text like 下限 into the box; it now behaves like every other area box and stores the address.
- The tier range also joined the auto-fill queue, so a plain drag in Excel lands there even without clicking the box first. `ruff` clean, **584 tests pass**.

### v1.25.35 (2026-12-18)

- **The new file is previewed the moment an `.xlsx` run finishes**: the run produces an `.xlsm` copy, but the results only lived in memory and the window stayed behind the app, so the file had to be found by hand. Whenever a new file is produced, the program now raises that workbook's window (restoring it from minimised or hidden), activates the workbook, and shows the copy's full path in the message.
- Only runs that produced a new file steal focus; running inside your own `.xlsm` leaves the window alone. `ruff` clean, **583 tests pass**.

### v1.25.34 (2026-12-18)

- **Fixed the "nothing is written at all" regression from v1.25.33**: that build skipped every row the tier table occupied. When the tier table sits beside the data (data in A1:E5, tiers in G1:I5 — same rows, different columns) the data rows were skipped with it, so the copy matched the source exactly. Protection now applies only when the **columns also overlap** (the read/write columns intersect the tier range), so a side-by-side tier table no longer hides the data.
- **The converted copy is saved with its results**: after an `.xlsx` is converted and the macro runs, the `.xlsm` copy is saved immediately. Previously only memory changed, so the `.xlsm` on disk looked identical to the source `.xlsx` and "had no results" when opened.
- Both layouts verified: tier table above the data (bundled example, header rows 14 or 1) and beside it (G2:I5, header rows 1) both give 960 / 4540 / 13000 / 32500 with the rates 0.03/0.08/0.15/0.20 untouched. `ruff` clean, **582 tests pass**.

### v1.25.33 (2026-12-18)

- **The tiered-calculation example now runs correctly with the parameters it prints**: its "header rows" value was 1, so the macro started on row 2, read the tier table's upper bounds (50000/100000/200000/999999999) as sales figures and wrote results back into the rate column — the tier table was destroyed and the answers could not match. It is now 14 (rows 1–14 hold titles, the tier table and the data header), so only rows 15–18 are calculated; rates 0.03/0.08/0.15/0.20 survive and the results are 960 / 4540 / 13000 / 32500.
- **Header rows for tiered calculation now accept 0–50** (every other macro stays at 0–10): the tier table usually sits above the data, so a ten-row ceiling could not even be filled in. Only this one template was widened.
- **A second safety net: the rows occupied by the tier table are always skipped.** The macro reads the tier range's row span first and never scans or writes inside it, so even "header rows = 1" leaves the tier table intact (tested: 960 / 4540 / 13000 / 32500 with the rates untouched). Nothing is skipped when the tier table lives on another sheet.
- **Wrong reference numbers in that example are fixed**: the preview listed 12900 / 28900 with differences 9600 / 23100, but "each band pays its own rate" gives **13000 / 32500** with differences **9500 / 19500**; the preview now matches the SUMPRODUCT formulas on the data sheet.
- **Run now works on `.xlsx` workbooks**: previously the button was greyed out for the bundled examples (`.xlsx`) with "save it as .xlsm first". It now saves an `.xlsm` copy beside the original, runs there and reports the copy path; the original file is untouched. Only when the copy cannot be written (file locked, read-only folder) does it ask you to save as `.xlsm`.
- **Insert module** still requires a real `.xlsm / .xlsb / .xls`, unchanged. Verified with `ruff` and **582 tests**.

### v1.25.31 (2026-12-16)

- **Output is highlighted everywhere**: in all 69 examples, every formula or macro output cell now wears a callout style — light-blue fill, bold navy text and a thick blue border — with an orange accent bar under the output-column header and a "▸" marker on the output table caption, so the answer is impossible to miss.
- **When output lands in a new sheet, that sheet tab is highlighted too**: the 26 macro cases colour their 结果预览 tab blue, while the three tabs read orange (input 案例数据) / blue (output 结果预览) / purple (guide 怎么用); the 43 formula cases also mark their sheet tab blue.
- Fixed one gap: in the CLEANTEXT case, the "char count before/after" columns were formula outputs but were not flagged as output columns; an independent audit now confirms all 482 formula cells carry the output style, with zero misses, zero out-of-range references and still zero green.
- New regression tests assert cell-by-cell that every formula cell is output-styled and that every result-preview tab is blue. Ruff and **578 tests** pass.

### v1.25.30 (2026-12-16)

- **No text is clipped in the examples any more**: every row of all 69 workbooks is sized from its content and every prose cell wraps — the scene line (row 2, previously a fixed 18 pt and unwrapped), the intro (row 3, previously fixed 34 pt), table captions, headers, data rows, the "why it works" block, the pre-run notes, the parameter table and the explanation column are all folded to as many lines as they need.
- Line counts are estimated with CJK glyphs counting as two character widths, then multiplied by the font size, so rows err on the tall side; column widths are applied before any text is written, so the estimate matches what Excel paints; formula cells are measured by their displayed result, not by the formula text.
- Legend labels adapt: in a narrow column "输入区（可改）" renders as "输入区" so it stays on one line.
- `tools/build_examples.py` gained `_fit_row` and friends, and a regression test now checks cell by cell that wrapping is on and the row height is sufficient. Ruff and **483 tests** pass.

### v1.25.29 (2026-12-16)

- **Every one of the 26 macros now ships a worked case**: the **Example ▾** button on the macro setup screen is available for all of them, and each workbook has the same three sheets — `案例数据` (raw data before the run, yellow cells editable), `结果预览` (a snapshot of the result to check cell by cell) and `怎么用` (each parameter, what to type, and why, down to the column letter).
- Scenarios are real work: a school (merging three monthly test sheets, renaming ten class tabs, de-duplicating course sign-ups, sorting and hiding sheets), accounting (bank-versus-book reconciliation, exporting three statements to PDF, merging twelve monthly report files, payslips, a clickable index, fixing text-numbers), business (splitting a master sheet by region, replacing part numbers inside one range only, cleaning CRM customer names, one workbook per salesperson, progressive versus whole-amount commission, subtotal by region and category) and production (dropping blank shop-floor rows, unmerging and filling workshop cells, a four-warehouse freight matrix, Monte Carlo P90 for a project cost).
- Every case also says what goes wrong when a parameter is set incorrectly — tiers not sorted ascending silently mis-compute, full-width and half-width separators will not split, degree-minute-second coordinates throw the distance matrix off.
- The registry, the GUI buttons and the tests all scale with the new cases: `mkr/examples` now registers 69 examples while button visibility still follows the registry. Ruff and **414 tests** pass.

### v1.25.28 (2026-12-16)

- **All 43 formula cards now ship a case**: every wizard has an example workbook you can open, edit and recalculate, covering sums and counts, conditional totals, lookups, text clean-up, dates and rounding/logic.
- The scenarios are real work, not toy data: a school (marks, attendance, sign-ups, phone-length checks), accounting (expense claims, vouchers, period-end and aging), business (price list, order-code splitting, e-mail clean-up, quote discounts) and production (cycle time, device temperature, carton counts, factory inspection).
- Every case keeps the same colour zones — yellow input, blue results, grey reference data, purple "why it works" — and recalculates as you type. **Still no green.**
- Several cases deliberately keep the broken version next to the fixed one (text amounts, names with stray spaces, nested IFs, hard-coded month-end days) so the difference is visible.
- `tools/build_examples.py` rebuilds all 43 files; Ruff and **362 tests** pass.

### Latest — v1.25.27 (2026-12-16)

- **New bundled example library**: the formula wizard and the macro setup screen gained an **Example ▾** button with **Preview example** (opens the workbook) and **Download example** (save-as). The button is hidden for features that do not ship an example.
- First eight cases: SUM (school score totals), AVERAGE (production cycle time), IF (pass/fail), VLOOKUP (product code to name and price), SUMIF (account totals), COUNTIF (attendance counts), LEFT/MID/RIGHT (split year and region out of an order code) and IFERROR (supplier not on file).
- Every case is a full, calculable sheet: yellow input zone, blue result zone, grey reference data, purple explanation block, plus four "why it works" notes that recalculate when an input changes.
- The palette uses blue / orange / yellow / purple / grey only — **no green anywhere**. `tools/build_examples.py` rebuilds all files; `mkr/examples` provides the registry, preview and save-as helpers.
- New tests: registry versus disk, colour audit that rejects green, every workbook contains formulas, save-as (suffix and overwrite), preview handed to the shell, and the button appears only when an example exists. Ruff and **292 tests** pass.

### Latest — v1.25.26 (2026-12-14)

- **New macro "Monte Carlo simulation"**: fill name / minimum / most likely / maximum per item, sample thousands of times, and read the P10 (pessimistic), P50 (median), P90 (optimistic), mean, standard deviation and minimum of the total.
- Two distributions: triangular (a clear most-likely value, good for duration and cost) and uniform (range only); three identical numbers mean a fixed item; swapped minimum/maximum are corrected automatically.
- Results land on a new sheet: metrics on the left, a 10-bin histogram (lower, upper, count, share) and the source items on the right; the bin counts always add up to the trial count.
- Trials: 100–200,000 (10,000 by default, about 0.1 s in testing); seed 0 varies each run, a positive seed reproduces the exact numbers.
- A temporary sheet is used for the percentiles and deleted immediately; the failure path also removes the temp sheet and any half-written result sheet.
- Verified in real Excel: the three-item estimate (10/12/20, 30/40/70, 5/6/9) over 10,000 trials gives P10 56.50, P50 66.11, P90 80.08, mean 67.25, sd 8.87, histogram 10,000; the same seed reproduces it exactly; uniform mode gives mean 71.87 and sd 12.00 (analytic 11.96). Ruff and 262 tests pass.

### v1.25.25 (2026-12-14)

- **New guided formula "Conditional / distinct counting"**: ① conditional counting with `COUNTIF` / `COUNTIFS` and up to two conditions; ② distinct counting for "how many different values".
- Criteria are typed as plain text (`华东`, `*苹果*`, `>100`) and quoted for you; wildcards `*apple*` (contains), `apple*` (starts), `*apple` (ends) and `?` all work, as do comparisons such as `>100` and `<=50`.
- Two distinct engines: **modern** `IFERROR(COUNTA(UNIQUE(FILTER(...))), 0)` and **legacy** `ROUND(SUMPRODUCT((col<>"")*(COUNTIFS(col,col,cond…)>0)/COUNTIFS(col,col&"")), 0)`, which also supports wildcards and comparisons at the cost of speed.
- The preview flags a condition column without a criterion, uneven range heights, and "no conditions counts non-empty cells"; diagnostics cover `#VALUE!`, `#NAME?` and `#DIV/0!`.
- Verified in real Excel: `COUNTIF`/`COUNTIFS` return 3 and 3; both distinct engines return 2; `*华*` returns 3 distinct; `苹果*` returns 1; `>100` returns 2 and the legacy form rounds to a whole number instead of 1.9999. Ruff and 261 tests pass.

### v1.25.24 (2026-12-14)

- **New macro "Distance / freight matrix"**: an N×N matrix from a name / latitude / longitude table — names on the first row and column, a zero diagonal, and a symmetric grid.
- Distances use the Haversine formula (mean radius 6371 km) in kilometres or miles; freight mode writes base fee + price per unit × distance into every cell.
- A blank name becomes `点位1`, `点位2`…; rows with non-numeric coordinates are skipped; fewer than two usable points raises a clear error instead of an empty matrix.
- Decimals 0–3 use Excel's ROUND; the block gets a number format, bold headers and tuned column widths; the target sheet is created or cleared.
- Verified in real Excel: Shanghai–Beijing 1067.3 km, Shanghai–Guangzhou 1211.9 km, Beijing–Guangzhou 1888.6 km; freight mode (base 12, 2.5/mile) gives 1669.99 for Shanghai–Beijing. Ruff and 260 tests pass.

### v1.25.23 (2026-12-14)

- **New guided formula "Multi-condition / reverse lookup wizard"**: both conditions must match, and the return column may sit to the left of the key column (impossible with VLOOKUP). Leave the second condition empty for a classic single-condition lookup.
- Two engines: **XLOOKUP (365/2021)** builds `XLOOKUP(A2&B2, $D:$D&$E:$E, $F:$F, "未找到")`; **INDEX+MATCH / LOOKUP (any version)** uses `IFERROR(INDEX(...MATCH...))` for one condition and automatically switches two conditions to `IFERROR(LOOKUP(2,1/(($D:$D=A2)*($E:$E=B2)), $F:$F), "未找到")`, which needs no Ctrl+Shift+Enter in Excel 2019 and earlier.
- The preview page flags a half-filled second condition (value without column or the reverse), unequal range heights, and confirms when a reverse lookup is written correctly.
- Diagnostics cover `#N/A` (check each condition, text vs number, invisible spaces), `#VALUE!` (uneven condition ranges) and `#NAME?` (no XLOOKUP — switch engine).
- Verified in real Excel: the two-condition lookup returns 李四, a miss returns 未找到, XLOOKUP and the legacy LOOKUP engine agree, and the reverse lookup returns 甲部 from column B while keying on column D. Ruff and 259 tests pass.

### v1.25.22 (2026-12-14)

- **New macro "Tiered calculation"**: applies a 下限 / 上限 / 费率 tier table to a whole column; a blank upper bound means no limit.
- Two methods: **progressive** (each band's rate applies only to the amount inside that band — progressive tax, tiered power bills) and **flat** (the whole amount takes the rate of the band it falls into — tiered commission).
- The tier table may live on any sheet (sheet-qualified ranges such as `档位!A2:C6` work); header rows are skipped automatically; tiers that are out of order raise a clear message instead of a wrong result.
- Results go to the chosen result column, leaving the data column untouched; blanks and non-numbers are skipped; flat mode leaves the cell blank when no band matches; rounding uses 0–6 decimals.
- Verified in real Excel: progressive 50000→11000, 5000→500, 20000→3000; flat 50000→15000, 20000→4000, non-numeric rows stay empty. Ruff and 257 tests pass.

### v1.25.21 (2026-12-14)

- **New macro "Split one column into several columns or rows"**: splits one column by a delimiter (`/`, `;`…), by fixed widths (`3,4,2`), or by key=value pairs (`颜色:红;尺寸:L`).
- Three outputs: **new columns on the right** (headers become `列名_1`, `_2`…), **one row per part on a new sheet** (other columns follow the row), or **one column per key** (every key seen becomes a column).
- Only the chosen column is read; rows may produce different numbers of parts and extra cells stay empty; leading-zero codes such as `01` stay text instead of turning into numbers.
- The target sheet is created when missing and cleared when it exists; the result sheet is brought to the front when the run finishes.
- Verified in real Excel: delimiter, fixed width, one-row-per-part and key=value all produce the expected headers and values, and `BJ01SH` split 2/2/3 keeps `01` as text. Ruff and 256 tests pass.

### v1.25.20 (2026-12-14)

- **"Write to" now defaults to creating a new file**: the field opens on "Create a new file 移动结果", so Run now copies B and writes into that copy without touching B, then previews it in front. Pick "Write into the B file directly" only when B itself should change.
- The list order follows: the new file is first and direct writing second, and the hint now leads with the new-file behaviour. Settings import/export still carry the choice; an older file that says `direct_b` restores correctly.
- Ruff and 255 tests pass (default value, list order, and export/import are covered).

### v1.25.19 (2026-12-14)

- **Fixed the missing preview on the second run of "Move columns into another table"**: after the first preview, a minimized, backgrounded, or hidden Excel window meant the new file was opened where it could not be seen — no preview — while opening the file from Explorer asked for read-only editing.
- A finished run now makes Excel visible, restores it from minimized, activates the result workbook's window and brings Excel to the front, all after screen updating is switched back on so the window really repaints. Direct writing previews B; creating a file previews 移动结果 (移动结果_2 on the second run).
- The result window itself stays fully editable, not read-only; only opening the same file from Explorer while that preview is still open asks for read-only — close the preview first.
- Verified against real Excel: two runs inside a hidden Excel instance — Excel becomes visible with 移动结果 in front after the first, and after hiding it again the second run still shows 移动结果_2 in front with correct data and a non-read-only workbook. Ruff and 255 tests pass.

### v1.25.18 (2026-12-14)

- **"Move columns into another table" now previews its result right after Run now**: the result workbook is saved and brought to the front — table B when writing directly, the new 移动结果 file when one is created.
- The result is already saved, so closing the window does not ask to save again; table A is still opened read-only and closed right away, leaving no extra workbook behind.
- When the files are already open in Excel, the B sheet (or its copy) is brought to the front all the same, so the written cells can be checked immediately.
- Verified against real Excel: after a direct run B is in front and saved with A closed; after creating a new file 移动结果 is in front while B is unchanged in memory and on disk. Ruff and 255 tests pass.

### v1.25.17 (2026-12-14)

- **"Move columns into another table" has a new "Write to" option**: pick **Write into the B file directly** (the default, unchanged behaviour) or **Create a new file "move result"**.
- Creating a new file first copies B as a whole into 移动结果 beside it (keeping B's own extension and workbook format), then writes A's data into that copy and saves it. The B file itself is never touched, and repeated runs produce 移动结果_2, 移动结果_3 instead of overwriting.
- The option is independent of the formatting choice: the new file can keep A's formatting or B's own, and settings import/export carries the choice along.
- Verified against real Excel: the new file appears beside B, B is byte-identical on disk, the copy holds A's data with the copied font, yellow fill and `#,##0.00`, and no extra workbook is left open; direct writing still updates B and keeps B's own formatting. Ruff and 255 tests pass.

### v1.25.16 (2026-12-14)

- **New macro template "Move one or more columns into another table"**: table A is the source and table B the destination, laid out like "Reconcile two sheets" — A file, worksheet, columns to move, and header rows on the left; B file, worksheet, target columns, and header rows on the right.
- Columns can be a single column (`A`), a list (`A,C`), or a range (`B:D`), with commas, semicolons, or spaces in either width. A and B must name the same number of columns; values are copied row by row and headers stay untouched.
- "Move" is a copy: A is opened read-only and never changed; B is saved and closed when it was closed, and only changed in memory when you already have it open.
- Formatting is either **Keep table A's formatting** (font, fill, alignment, number format, and borders are copied to B) or **Keep table B's formatting** (values only, B's own style stays).
- The form now has **Import settings / Export settings**: the export is a small JSON file with the template name, version, and every field; importing refills paths, worksheets, columns, header rows, and the format option, and a damaged file warns instead of clearing the form.
- Verified against real Excel: keeping A's formatting also copies its font, yellow fill, and `#,##0.00`; keeping B's formatting leaves B untouched; a B file already open in Excel changes only in memory with nothing written to disk and no stray Excel window. Ruff and 255 tests pass.

### v1.25.15 (2026-12-14)

- **"Tidy worksheets" now has a file box**: it defaults to the frontmost open workbook, accepts a file dragged in (a dropped path sticks even as the frontmost workbook changes), and still takes a typed path.
- The run no longer depends on the open workbook: a closed file is opened, tidied, saved, and closed (no Excel window left behind); a file already open is only changed in memory and you decide whether to save.
- A missing, non-Excel, or empty path is reported before any code is generated.
- Verified against real Excel: closed file sorted to A/B/C on disk, prefix hide/delete work, Excel closes automatically; an open file changes only in memory and the file on disk is untouched. Ruff and 253 tests pass.

### v1.25.14 (2026-12-14)

- **"Subtotal by one or more columns" now keeps the source styling.** Font, size, bold/italic, font color, fill, alignment, wrap, number format, and borders are copied from the corresponding source cells; column widths and the header row height match the source too.
- Header cells take the look of the source header row; each group row takes the look of the row where that group first appeared, and the total cell keeps the value column's format (`#,##0.00`, right alignment, font color).
- Verified against real Excel: font (微软雅黑 14 bold, dark blue), yellow fill, thin borders, number format, widths 20/12/16, header height 30 all match. Ruff and 252 tests pass.

### v1.25.13 (2026-12-14)

- **"Convert to" now offers .xlsm** in batch conversion: xls / xlsx / xlsm files can be saved as macro-enabled `.xlsm` (Excel format 52); the existing xlsx, xls, and csv options are unchanged.
- Files whose extension already matches the target are skipped.
- Verified against real Excel: xlsx → `.xlsm` keeps the content and Excel closes afterwards. Ruff and 252 tests pass.

### v1.25.12 (2026-12-14)

- **"Batch-convert file formats" no longer leaves Excel open.** If Excel was started just for this run, it is closed when the conversion finishes (or fails); an Excel you already had open is reused and never closed.
- The converted files stay in the output folder — open them when you need them. The template tips now say no preview window appears.
- Verified against real Excel: correct output, the temporary instance closed, the user's instance kept open. Ruff and 252 tests pass.

### v1.25.11 (2026-12-14)

- **"Subtotal by one or more columns" no longer needs saving as .xlsm first.** A "Source Excel file" field was added (auto-filled with the frontmost open workbook; blank asks you to pick one), and Run now just works.
- The result becomes a new `.xlsx` beside the source file (default name 汇总结果, duplicates get `_2`) and opens automatically as the preview; the source file is left untouched.
- If the source is already open in Excel, its in-memory content (including unsaved rows) is used and the file stays open.
- Verified against real Excel: group totals, unchanged source MD5, unsaved row included. Ruff and 248 tests pass.

### v1.25.10 (2026-12-14)

- **The "Reconcile two sheets" form is now two columns side by side.** Left: A file, A worksheet, A key column, A value column, A header rows. Right: the same five fields for B. "Output scope" and "Result sheet name" stay full width below.
- Header rows are now set separately for A and B, so the two files may differ (still 0–10 each).
- The small hint line under each field is a hover tooltip inside the narrow columns, keeping them compact. Ruff and 248 tests pass.

### v1.25.9 (2026-12-14)

- **"Recent" no longer takes entries out of the full lists.** All formulas and all VBA templates always keep every entry; the recent block is an extra shortcut on top. Seeing the same feature once at the top and again in the catalogue is intended.
- Inside the recent block each feature still appears at most once (case and aliases included). Ruff and 245 tests pass.

### v1.25.8 (2026-12-14)

- **"Recent" now works like a File → Recent files menu.** A "Manage" button next to the heading opens a menu with a checkable "Don't show recent items" (hides the block only, the history is kept and the choice is remembered), "Recent items settings" for the number of entries (1–50), and "Clear recent items" (disabled when empty).
- Right-click a recent card to "Remove from recent" — that single entry only.
- Up to 50 entries are kept; the home screen shows as many as the setting says (6 by default). Ruff and 244 tests pass.

### v1.25.7 (2026-12-14)

- **No more duplicates under "Recent".** A feature now appears at most once there. The same macro used to be stored twice, once under the registry key (`MERGEFOLDERWORKBOOKS`) and once under the class name (`MergeFolderWorkbooks`); entries are now de-duplicated by the feature itself (case and aliases included) and old configs are tidied on load. Ruff and 240 tests pass.

### v1.25.6 (2026-12-14)

- **The "Recent" section shows titles only.** Cards in the recent block keep a single headline line (formula name / macro name) and drop the small example or level·description line, so the list stays compact; the full catalogue below is unchanged. Ruff and 237 tests pass.

### v1.25.5 (2026-12-11)

- **Reopen exactly where you stopped.** The app remembers the last feature screen (formula wizard or VBA setup), every parameter you had filled in and the step you were on; the next launch restores them. If you closed it on the home screen, it opens on home again. Window geometry, theme and language were already remembered.
- **New "Recent" section on the home screen.** Formulas and VBA macros you used are listed first, newest to oldest (max 6, no duplicates, retired features skipped), followed by the full catalogue — one click takes you back to that feature. Ruff and 236 tests pass.

### v1.25.4 (2026-12-11)

- **The reconciliation result keeps the source look.** Status, key, A-value and B-value cells no longer fall back to default formatting: each cell copies its source cell's font (name, size, bold, italic, underline, colour), fill, alignment, wrap, number format and borders, and the header row is bold. A-values take A's cell style, B-values take B's, and only-in-B rows take B's style for the key too.

### v1.25.3 (2026-12-11)

- **A blank "A/B worksheet" name now reads the sheet the file currently shows**, instead of the first worksheet: whichever sheet the A file was left on is the one used, and the same for B. Only when the file's current view is not a worksheet (a chart sheet, say) does it fall back to the first worksheet. Hints and docs updated to match.

### v1.25.2 (2026-12-11)

- **Fixed: 对账结果.xlsx was not landing in A's folder.** Paths dragged from Explorer arrive as `C:/…` with forward slashes, while the VBA split on backslashes, failed to find the folder and fell back to Excel's current directory — so the result went to Documents. Both Python and VBA now normalise the separators, and the result is always written to A's folder.
- **The saved location is verified right away.** After writing, the workbook's real path is compared with the target path; a mismatch raises an error naming the actual path, so a run can no longer "open the result but not drop it next to A" silently.

### v1.25.1 (2026-12-11)

- **"Reconcile two sheets" now takes two Excel files.** A/B no longer come from sheets of the currently open workbook — with two workbooks open there is no telling which one is A and which is B. Each of A and B is now a file path; the macro opens both files read-only, the worksheet name is optional (first worksheet by default), and the result is saved beside the A file as 对账结果.xlsx and left open (duplicates get `_2`).
- **The A/B file boxes accept drag and drop.** Drag an Excel file from Explorer into the A or B file box and its path is filled in; both the box placeholder and the hint below say so, and dropping a non-Excel file leaves the current path untouched.
- **Removed the "Stroke order + numbered" naming style.** The naming-style drop-down for "Split into separate workbooks" now offers three options: Custom prefix, Pinyin order + numbered, and Split-column order + numbered. That option actually routed through Excel's locale-aware sort, so its file names were identical to pinyin order and it could never produce a true stroke order — it is retired to avoid misleading results. A saved configuration still holding that value is rejected by validation with a prompt to choose again. Ruff and 229 tests pass.

### v1.25.0 (2026-12-10)

- **"Split into separate workbooks" gains four file-naming styles** (drop-down chooser):
  1. **Custom prefix** — the existing behavior (`拆分_甲组.xlsx`).
  2. **Pinyin order + numbered** — Excel sorts the group values by locale-aware ascending order (pinyin on a Chinese Office), then prepends an N-digit number: `01_甲组.xlsx`, `02_丙组.xlsx`, `03_乙组.xlsx`.
  3. **Stroke order + numbered** — (removed in v1.25.1)
  4. **Split-column order + numbered** — numbers groups in the order their values first appear in the split column.
- New **Number of digits** arg (1–9): `2 → 01,02`; `3 → 001,002`; `1 → 1,2,3`.
- New **Leading text** arg: in Custom mode it is the file prefix; in numbered modes it is an optional text before the number (e.g. `批次_001_甲组.xlsx`). Leaving it blank drops the redundant underscore cleanly.
- Ruff and **228 tests** pass; verified on real Excel with six combinations (custom / all three numbered styles × 2 / digits 1–3 / leading text blank or filled) — every case produced the expected file names and the source workbook on disk was untouched.

### v1.24.2 (2026-12-10)

- Renamed the macro "按一列拆分成多个独立工作簿" to **"拆分EXCEL（按某列内容）"** for a clearer, shorter display name. The internal registry name is unchanged, so saved settings and behavior are unaffected. Ruff and **228 tests** pass.

### v1.24.1 (2026-12-10)

- **The "Source Excel file" box auto-fills the frontmost open workbook.** When one or more Excel windows are open, the box is filled with the file in front, and it follows the window you bring to the front — so you no longer have to type or browse. Anything you type by hand (or clear) is left alone. With no Excel open the box stays blank and Run now asks you to pick a file. Applies to every macro with a source-file box (split into separate workbooks, export PDF).
- Ruff and **228 tests** pass; verified in real Excel: with a workbook open and an unsaved edit added, the box showed that file's path and a standalone split read the live in-memory content (the unsaved row was included), while the file on disk was left unchanged.

### v1.24.0 (2026-12-10)

- **"Split a sheet into separate workbooks" now runs with no workbook open.** Type the source Excel file (leave it blank to pick one) and press Run now: the new files are written into the source file's own folder, or another output folder if given. A source file already open in Excel is read as-is and stays open, and the source file itself is never modified.
- **The other file-producing macros follow the same rule.** Export PDF takes an optional source file and otherwise uses the open workbook; batch format conversion and the folder pipeline also run without any workbook open, and the pipeline report is saved as its own `.xlsx` report file in the output folder instead of being written into the current workbook.
- Ruff and **225 tests** pass; verified in real Excel with no Excel running: a three-row source split into 拆分_甲.xlsx / 拆分_乙.xlsx in its own folder with values, bold header, fill and column widths copied and the source unchanged; PDF export, xlsx→csv conversion and the folder pipeline (copy + 处理报告.xlsx) also produced their files through the production standalone path.

### v1.23.0 (2026-12-10)

- **Other files now keep their own look; only the cell size follows the first file.** The first file is still copied as the base of the result, so its data and styling stay exactly as they were; every appended file is now pasted with its own fonts, colours, fills, borders and number formats, while row heights and column widths (including the new source column) are taken from the first file.
- Ruff and **224 tests** pass; verified in real Excel: three files with different fonts (宋体 / 微软雅黑 / 楷体), colours, dashed borders, fills and date/amount formats merged with each file's look intact, all rows at the first file's row height and all columns at its widths; the real two-file `新建文件夹` copy still merged 10,447 rows identically, and sources were untouched.

### v1.22.1 (2026-12-10)

- **The "Worksheet name or number" box now defaults to the current sheet.** Leave it blank and every file's current sheet (the one it opens on) is merged; type a name or number only when you want a specific sheet (1 = first sheet).
- Ruff and **224 tests** pass; verified in real Excel: two files whose active sheet was not the first sheet merged exactly that sheet when the box was blank, the named sheet still merged when typed, and the real two-file `新建文件夹` copy still merged 10,447 rows with identical styling and untouched sources.

### v1.22.0 (2026-12-10)

- **Merged output now looks exactly like the first file.** The macro starts from a copy of the first file's worksheet, so fonts, number formats, borders, fills, merged cells, column widths, row heights and print setup all come from it; the first file's rows are kept as-is, and every appended row is restyled with the first file's data-row formats and row heights. The optional source-file column copies the look and width of the last data column.
- **Values are still copied only**, so source files are not modified and already-open files stay open.
- Ruff and **224 tests** pass; verified in real Excel through the production path: a three-file set with a merged title, custom fonts/fills/borders, date & amount formats, 33px rows and custom widths came out fully identical to the first file, and the real two-file `新建文件夹` copy merged 10,447 rows with widths, row heights, header font and number formats identical to its first file.

### v1.21.1 (2026-12-10)

- **"Merge every Excel file in a folder" now runs with no workbook open at all.** The Run button used to require a saved macro-enabled workbook in Excel (or asked you to save as `.xlsm`); folder-level macros now run from a scratch workbook of their own: they reuse an open Excel, start one when none is running, close the scratch workbook afterwards, and never write into — or leave a module inside — the file you are editing. The merged result is all that stays behind.
- **Source files that are already open are merged without being closed.** The macro detects open workbooks, reads their current content (including unsaved edits), and no longer opens/closes them.
- Ruff and **224 tests** pass; verified in real Excel through the production path: with no Excel running, a copy of the two-file `新建文件夹` produced `合并结果_timestamp.xlsx` (10,447 rows, correct source column, sources unchanged); re-tested with one source `.xlsx` open — it stayed open with no module left behind.

### v1.21.0 (2026-12-09)

- **"Merge every Excel file in a folder" now writes the merged workbook into that folder.** It no longer uses the workbook you have open and needs no setup: the macro creates its own workbook, opens every `.xlsx / .xlsm / .xlsb / .xls` in the folder read-only, merges one sheet, and saves `Summary_timestamp.xlsx` next to the sources. `~$` lock files and previously merged results are skipped, so running it twice never merges old output; when nothing can be merged it reports an error and closes the temporary workbook.
- Ruff and **221 tests** pass; verified in real Excel (four files in different formats, two consecutive runs, source checksums unchanged, host workbook untouched).

### v1.20.4 (2026-12-09)

- **The apostrophe is now really removed.** Excel keeps it as a hidden quote-prefix flag that survives value writes; the macro now snapshots the cell look (font, borders, fill, alignment), resets the cell formats to drop the flag, restores the look, and writes the value as plain text. Verified on `国开行转账明细` copies: B4 and B8 lose the prefix while staying Text format with unchanged values and formatting.
- Ruff and **221 tests** pass.

### v1.20.3 (2026-12-09)

- **The apostrophe clean-up keeps the original text format again.** Cells are no longer converted to numbers or given a custom format; `'00123` becomes text `00123`, keeping leading zeros. Curly/full-width apostrophes and surrounding spaces are still handled.
- Ruff and **221 tests** pass; verified on a copy of `国开行转账明细` (B4 stays Text format, value `0020260929548200`).

### v1.20.2 (2026-12-09)

- **Long zero-padded IDs now convert too.** The 15-digit limit counted leading zeros, so numbers like `0020260929548200` stayed text with the apostrophe marker; it now counts significant digits, so this cell becomes `20260929548200` while still displaying `0020260929548200`.
- Ruff and **221 tests** pass; verified on a copy of a real workbook (B4 of `国开行转账明细`).

### v1.20.1 (2026-12-09)

- **“Strip the leading apostrophe” now visibly works.** Plain numbers become real numbers padded back to their original width (`'00123` shows `00123`), so the apostrophe marker is truly gone; IDs longer than 15 digits stay text. Curly/full-width apostrophes and surrounding spaces are handled too.
- Ruff and **221 tests** pass; verified against real Excel.

### v1.20.0 (2026-12-09)

- **New clean-up option: “remove all spaces”.** Deletes every space inside the cell, including middle spaces and full-width spaces (`" 1 2 3 "` → `123`); it overrides trimming when ticked.
- Ruff and **221 tests** pass; verified against real Excel (including formulas and the apostrophe path).

### v1.19.3 (2026-12-09)

- **Fast clicks on tick rows now always register.** A quick second click arrives as a double-click event, which was ignored before; press and double-click both toggle now. Also removed a stale popup-close guard so one click outside reliably closes the list.
- Ruff and **221 tests** pass.

### v1.19.2 (2026-12-09)

- **Tick boxes respond anywhere in the row.** Previously clicks on the box itself were ignored by Qt's item view and only the left edge worked; the tick row now handles the click itself, so the whole row toggles.
- Ruff and **221 tests** pass.

### v1.19.1 (2026-12-09)

- **Apostrophe clean-up now keeps the text:** `'00123` → `00123`, stored as text with leading zeros intact (no more conversion to the number 123).
- Ruff and **220 tests** pass, verified against real Excel.

### v1.19.0 (2026-12-09)

- **Clean text: one tick-list dropdown with every option explained.** The three old yes/no fields are replaced by a checkable list (all rows visible, can tick several): trim/collapse spaces; line breaks and tabs → spaces; ASCII control characters U+0000–U+001F; zero-width space U+200B and BOM U+FEFF; soft hyphen U+00AD; and **strip the leading apostrophe from text numbers** (00123 → 123, with a warning that leading zeros are lost).
- Clean text no longer flattens formulas in the selected range — formula cells are written back as formulas.
- Ruff and **220 tests** pass, plus real-Excel verification of each option.

### v1.18.7 (2026-12-09)

- **Every area box now follows your Excel selection, including when another box has focus.** Previously the page-opening focus (usually 工作表名称) swallowed the first drag-select, leaving 处理区域 empty — that is fixed. Area boxes fill in form order (e.g. 对账: A 键列 → B 键列 → A 值列 → B 值列); a single-cell click still fills the focused value box.
- Reconcile's key/value column boxes also accept Excel picks (column letters).
- Ruff and **219 tests** pass.

### v1.18.6 (2026-12-09)

- **Dropdown popups always open fully expanded.** The popup is measured and enlarged after opening so every option is visible at once — no scrollbar for short lists such as Fill method (3 rows). If space below is tight it flips upwards instead of shrinking.
- Ruff and **217 tests** pass.

### v1.18.5 (2026-12-09)

- **Dropdown popups now show every row and lost their white edges.** Each row reports its real padded height, so short lists (e.g. Fill method, 3 options) are no longer clipped; the native popup frame is painted with the popup's own colour, removing the white bands at the top and bottom.
- Ruff and **217 tests** pass.

### v1.18.4 (2026-12-09)

- **Area boxes now detect your Excel selection automatically.** On any macro page (e.g. Fill blanks → Range), just drag-select the region in Excel — the box fills itself; no need to click the box first. Works for range, column and multi-column boxes; a new selection refreshes the box, while text you typed yourself is never overwritten.
- Ruff and **217 tests** pass.

### v1.18.3 (2026-12-08)

- **Fixed combo dropdowns clipping their own items.** Popup lists now auto-expand to the widest label and cap at 10 rows max, so every option is fully visible — no more text being cut off.
- Ruff and **216 tests** pass.

### v1.18.2 (2026-12-08)

- **Fill blanks now copies the neighbour's formula.** When the cell above (fill down) or below (fill up) holds a formula, the blank gets that formula with relative references adjusted — not a frozen value. Constants are still copied as values, and formulas already inside the range are never flattened.
- Blank cells outside the used range at the tail of the selection are now filled too.
- Ruff and **216 tests** pass; verified in real Excel 16.

### v1.18.1 (2026-12-07)

- **Fixed the disappearing dropdown arrow.** Custom combo sub-control rules in v1.18.0 hid the native arrow; they are gone now, so “Keep which row” and every other dropdown shows its arrow again.
- The home prompt now wraps instead of being clipped, and disabled buttons got a more readable muted palette.
- Ruff and **216 tests** pass.

### v1.18.0 (2026-12-07)

- **Premium visual refresh.** Rounded 16px shell with a soft gradient and drop shadow, layered cards with a subtle sheen and accent hover borders, gradient primary buttons, ghost buttons that light up on hover, hover/focus rings on inputs, slimmer scrollbars, and themed combo popups, menus, tooltips and message boxes. Cards use a pointer cursor. Works in both dark and light themes.
- Ruff and **216 tests** pass.

### v1.17.22 (2026-12-07)

- **The source sheet follows Excel automatically.** While the VBA setup page is open, the app keeps polling the active workbook and worksheet, so switching workbooks, worksheets, or returning to Excel updates the “Source worksheet” hint in real time without clicking the field.
- Ruff and **216 tests** pass.

### v1.17.21 (2026-12-07)

- **The Nth-occurrence number now looks and behaves editable.** In the keep dropdown the digit is drawn as a small blue token; picking the item highlights the number, typing replaces it, and ↑/↓ changes it (1–9999). Default is 2.
- Ruff and **216 tests** pass.

### v1.17.20 (2026-12-07)

- **Dedupe: edit N directly in the keep choice.** The separate “Nth occurrence” box is gone. Select “Keep the Nth occurrence” and edit the number right in the list item (e.g. “Keep occurrence 3”); the choice is parsed when the macro is generated.
- Restored the per-field hint text under every argument (lost in v1.17.19).
- Ruff and **216 tests** pass.

### v1.17.19 (2026-12-07)

- **Dedupe now supports keeping the Nth occurrence.** “Which row to keep” gains “Keep the Nth occurrence”, with an editable N box (1–9999) that is enabled only for that choice. Groups appearing fewer than N times are dropped; a blank N falls back to 1.
- Verified in real Excel 16 (N=1, N=2, and N larger than every group).
- Ruff and **216 tests** pass.

### v1.17.18 (2026-12-07)

- **The source-sheet box now shows the live worksheet.** For every macro with a source-sheet field (dedupe, split, text cleanup, fill blanks, pay slips, reconcile, …), leaving the box blank displays a grey “Active sheet: Sheet2 (workbook: xxx.xlsm)” placeholder, refreshed when the panel opens or the box gets focus. Selecting a cell in Excel fills the real sheet name; a blank box still means “active sheet at run time”.
- Picking a cell in Reconcile now fills the A/B sheet boxes with the worksheet name instead of a cell value.
- Ruff and **215 tests** pass.

### v1.17.17 (2026-12-07)

- **Fixed: generated sheets keep the source cell formats.** Dedupe, split-by-column, split-to-workbooks, merge, and pay-slip outputs now copy the used range and paste values with their original number formats, then the cell formats, column widths, and row heights. ID-number and other text columns stay text (`@`) instead of turning into scientific numbers.
- Verified on real Excel 16 with a 5,223-row workbook: 460 unique J/K pairs kept in first-occurrence order, and every checked cell's number format, value type, font, fill, border, and row height matched the source. The source sheet was untouched.
- Ruff and **214 tests** pass.

### v1.17.16 (2026-12-07)

- **Fixed: picking key columns now fills multi-column boxes.** Selecting a whole column (`J:J`) or a multi-column range (`B:D`, `J5:K40`) in Excel now writes `J` or `B,C,D` into “Key columns”. Previously it fell back to reading the first cell's value, so a column pick showed nothing useful.
- Single-column pickers still return just the first letter; row-only selections are ignored.
- Added picker regression tests for `J:J`, `B:D`, and `J5:K40`; Ruff and **214 tests** pass.

### v1.17.15 (2026-12-07)

- **Fixed: the bottom status line now follows language switches.** Status messages are no longer stored as fixed strings — the window remembers how to render the current one, so toggling 中文/English redraws it in the new language instead of leaving stale Chinese.
- Applies to the connection state, theme/copy/write confirmations, and the VBA insert/run/undo messages.
- Added a regression test that switches languages and asserts the status text changes; Ruff and **214 tests** pass.

### v1.17.14 (2026-12-07)

- **New: pay slips.** Expands a payroll sheet into one slip per record — header rows are repeated above each record and followed by a blank spacer row, written to a new sheet while the source stays untouched.
- Multi-row headers are supported, entirely blank rows are skipped, and reruns clear the target sheet first so output never piles up.
- **Verified on real Excel 16**: three records produced three header/record/blank blocks with correct values, a blank source row was skipped, and a rerun still ended at nine rows; Ruff and **213 tests** pass.

### v1.17.13 (2026-12-07)

- **New: clickable worksheet index.** Rebuilds an index sheet that lists every visible worksheet with a hyperlink to A1; a missing index sheet is created in front, and an existing one is cleared first.
- The index never links to itself, hidden sheets are skipped, and apostrophes in sheet names are escaped so links keep working.
- **Verified on real Excel 16**: two visible sheets linked correctly, a hidden sheet was skipped, reruns kept two links, and `Bob's` produced `'Bob''s'!A1`; Ruff and **212 tests** pass.

### v1.17.12 (2026-12-07)

- **New: delete or insert rows by a condition.** Matches one column with equals, not-equals, greater, less, contains, blank, or not-blank, then deletes those rows or inserts blank rows above them.
- Rows are scanned bottom-up, so earlier deletions and insertions never shift rows still waiting to be checked; header rows are skipped.
- **Verified on real Excel 16**: two 作废 rows were deleted, then two blank rows appeared above each amount greater than 35; Ruff and **211 tests** pass.

### v1.17.11 (2026-12-07)

- **New: fix text numbers and dates.** Converts numeric and date text into real values so SUM, filters, and sorting work; leading-zero codes such as `00123` are skipped.
- Only constant text cells are touched; the chosen range is intersected after `SpecialCells`, so a one-cell selection never spills into its neighbours.
- **Verified on real Excel 16**: numbers, dates (`-`, `/`, 年), and leading-zero codes behaved correctly, and a `B2`-only run left `C2` untouched; Ruff and **210 tests** pass.

### v1.17.10 (2026-12-07)

- **New: tidy worksheets.** Sorts every sheet by name (A→Z or Z→A), or hides, shows, and deletes sheets by a name prefix, while always keeping at least one visible worksheet.
- Deletion walks backwards by index and re-checks the visible count, so Excel never rejects the operation.
- **Verified on real Excel 16**: ascending/descending sort, hide/show by prefix, prefix deletion, and deleting every matching sheet left exactly one sheet; Ruff and **209 tests** pass.

### v1.17.9 (2026-12-07)

- **New: folder pipeline.** Runs blank-row removal, text cleaning, blank-sheet removal, and recalculation on every workbook in a folder, then saves copies to a separate output folder; each step can be switched off.
- Files are opened read-only with macros force-disabled for the run, macro workbooks keep their format, and a report sheet records what changed in each file.
- **Verified on real Excel 16**: a two-sheet `.xlsx` lost its blank row and blank sheet with text cleaned, a `.xls` kept its format, and both originals were unchanged; Ruff and **208 tests** pass.

### v1.17.8 (2026-12-07)

- **New: batch-convert file formats.** Point at a folder and convert every xls/xlsx/xlsm file to xlsx, xls, or csv in a separate output folder; the originals are never modified.
- File names are collected before processing, so duplicate-name checks can't interrupt the folder scan; duplicates get `_2`, `_3`, and csv output saves the active sheet only.
- **Verified on real Excel 16**: two `.xls` files became `.xlsx` with intact values; Ruff and **207 tests** pass.

### v1.17.7 (2026-12-07)

- **New: subtotal by one or more columns.** Sum, average, count, min, or max with one output row per group; the original header is reused as the result column name.
- Multi-level grouping (e.g. `A,B`) works; text and blanks in the value column are ignored, while count includes every row.
- **Verified on real Excel 16**: four groups produced correct sum and count results, including a text amount being ignored; Ruff and **206 tests** pass.

### v1.17.6 (2026-12-07)

- **New: reconcile two sheets by a key column.** Lists rows only in A, only in B, and rows with different values; optionally output every matched row too.
- Numbers compare numerically (`100` equals `100.00`), text compares as written, empty keys are skipped, and results go to a new sheet.
- **Verified on real Excel 16**: with 4 rows in A and 3 in B, it found 1 value difference, 2 A-only rows, and 1 B-only row; Ruff and **205 tests** pass.

### v1.17.5 (2026-12-07)

- **New: clean text.** Trim and collapse spaces, turn line breaks/tabs into spaces, and drop invisible control characters — text cells only, so numbers and dates are untouched.
- Recognizes full-width (U+3000) and non-breaking (U+00A0) spaces, which is useful for text exported from websites and ERP systems.
- **Verified on real Excel 16**: six samples (padding, line break, full-width/NBSP, control char, number, tab) all cleaned correctly; Ruff and **204 tests** pass.

### v1.17.4 (2026-12-07)

- **New: fill blank cells.** Fill down from the row above, fill up from the row below, or fill every blank with one constant (numeric constants are stored as numbers).
- Only blank cells change. Whole-column and whole-row picks are intersected with the used range, while explicit ranges are handled as selected so blanks at the end are not skipped.
- **Verified on real Excel 16**: both a constant `0` fill and a fill-down produced the expected values; Ruff and **203 tests** pass.

### v1.17.3 (2026-12-07)

- **New: unmerge and fill down.** The macro remembers each merged area's top-left value, unmerges the range, then fills every former area with that value — handy for reports exported with merged headers.
- Only the chosen range is processed and it is intersected with the used range, so selecting a whole column stays fast.
- **Verified on real Excel 16**: two merged areas unmerged and all four rows filled correctly; Ruff and **202 tests** pass.

### v1.17.2 (2026-12-07)

- **New: de-duplicate rows by multiple columns.** Choose one or several key columns (e.g. `A,C`) and keep either the first or the last occurrence; the result goes to a new sheet and the source stays untouched.
- Header rows are configurable; a blank key list compares whole rows; dates are normalized before comparison.
- **Verified on real Excel 16**: de-duplicating by customer + product kept the correct first and last rows; Ruff and **201 tests** pass.

### v1.17.1 (2026-12-07)

- **New: split a sheet into separate workbooks.** Each distinct value in the chosen column becomes its own `.xlsx`; header rows, file-name prefix, and output folder are configurable.
- File names and sheet names are cleaned of illegal characters; existing files are never overwritten (a `_2` / `_3` suffix is added). An unsaved workbook prompts you to save first.
- **Verified on real Excel 16**: splitting by a customer column produced `拆分_甲.xlsx` and `拆分_乙.xlsx` with the right header and rows; Ruff and **200 tests** pass.

### v1.17.0 (2026-12-07)

- **New: merge every workbook in a folder.** Pick a folder, a sheet name or number, and the header-row count; the macro copies that sheet from each file into the current workbook and can append a source-file column.
- Source files open read-only, so the originals are never modified. `~$` temp files and the host workbook itself are skipped; on failure screen updating, alerts, and events are restored and any opened source is closed.
- **Verified on real Excel 16**: two workbooks (four data rows) merged with the correct header, row order, and source column; Ruff and **199 tests** pass.

### v1.16.1 (2026-12-04)

- **Whole-column / whole-row ranges are now accepted.** The "限定区域" field rejected addresses the Excel picker itself produces, such as `J:J`. Validation now accepts `A1`, `A1:D200`, `J:J`, `A:C`, `3:9` and `$J:$J`; the hint text mentions `J:J`.
- The generated macro was already valid for these (`ws.Range("J:J").Replace …`), so only validation was too strict.
- **Verified on real Excel 16**: running Replace-in-range with `J:J` completed and left the data intact; Ruff and **198 tests** pass.

### v1.16.0 (2026-12-04)

- **Pick values straight from Excel in the VBA setup form.** Click into a text box (e.g. 限定区域 / 查找内容) and then click a cell or drag a range in Excel — the box fills itself: range boxes get the selection address (`B2:D6`, whole columns as `J:J`), column boxes get the column letter, sheet boxes get the sheet name, and other text boxes (find / replace / prefix …) get the clicked cell's value.
- **Only while Excel is in front**, so typing in Clara is never overwritten; the picker arms on focus and stops when the setup page is hidden.
- **Verified against real Excel 16**: picking `B2:D6` filled the range box; clicking J5 filled the find box with `公共卫生学院`. Ruff and **198 tests** pass (1 new picker case).

### v1.15.8 (2026-12-04)

- **Fixed "Split a worksheet by column" failing with an opaque runtime error.** The generated macro used `src.Worksheet`, which a `Worksheet` object does not have, so VBA hit a compile error and Excel only returned `(-2147352567, '发生意外。', …)`. It now reads the column through `src.Range(...)`.
- **Sheet-name conflicts are retried instead of aborting the whole run.** Excel treats full-width and half-width forms (e.g. `第一附属医院（临床医学院）` vs `第一附属医院(临床医学院)`) as the same name even though name lookup cannot find the variant, so renaming raised "此名称已被使用". Names are now applied with a retry that appends `_2`, `_3`, … and always stays within 31 characters; stray apostrophes and control characters are cleaned too.
- **Verified on real Excel 16** against the user's workbook: splitting Sheet2 by column J now completes, turning 3 worksheets into 161 (158 split sheets) and covering all 5,223 data rows; Ruff and **197 tests** pass (1 new regression case).

### v1.15.7 (2026-12-04)

- **Fixed the narrow-window button regression.** v1.15.6 wrapped each button's *text*, which turned the bottom bar into tall columns of single characters and let them cover the description above. The bar now uses a flow layout: every label stays on one line and the buttons themselves move to a second row when the window is narrow.
- Verified offscreen at 300/340/430/700 px: two rows at 300–430 px (bar 44 px tall, no overlap with the code view), one row at 700 px; resizing back and forth stays stable.
- Ruff and **196 tests** pass (1 reflow-layout case).

### v1.15.6 (2026-12-04)

- **Bottom buttons no longer clip their labels.** Intermediate release that wrapped the label text itself; superseded by v1.15.7, which wraps the buttons onto new rows instead.
- Ruff and **196 tests** pass (1 new wrapping-layout case).

### v1.15.5 (2026-12-04)

- **“Trial run (copy)” is now “Run now”, with an “Undo run” button.** Running saves the workbook and snapshots the saved file first, then inserts and executes the macro in the live workbook; **Undo run** closes the workbook, restores the snapshot and reopens it. Failed runs keep the undo point, so a half-applied change can still be reverted.
- **Safety details.** Undo asks for confirmation (unsaved post-run edits are discarded); if Excel was closed, the file is restored on disk with a prompt to reopen. Undo snapshots live in the system temp folder and are deleted after a successful undo.
- **Verified on real Excel** with a sample containing one blank row: run shrank 6 rows to 5 and inserted the module; undo restored 6 rows and removed the module, leaving the user's workbook untouched. Ruff and **195 tests** pass.

### v1.15.4 (2026-12-04)

- **Fixed the “cannot run macro” failure in Trial Run (copy).** In an automation instance, Excel 16 wrongly reports a freshly inserted standard module as unavailable when `Application.Run("Clara_...")` is called without the module prefix; invoking `Clara_XXX.Clara_XXX` resolves reliably, so the trial works again.
- **Verified on real Excel.** Trial-running “Delete blank rows” on a copy of the real workbook now succeeds and leaves the original untouched; a 6-row sample with one blank row correctly shrinks to 5 rows. Ruff and **195 tests** pass (1 new regression test for the macro call name).

### v1.15.3 (2026-12-04)

- **Guided Save As for `.xlsx` workbooks.** When the live workbook cannot store macros, the preview now offers **Save as .xlsm** plus steps ①–③: it opens Excel's own Save As dialog pre-filled with `<workbook>.xlsm` and the “Excel Macro-Enabled Workbook (*.xlsm)” type, so the user only picks a folder and confirms. If the dialog cannot be opened, the manual File → Save As instructions remain.
- **Opens the dialog, never saves for you.** The folder and confirmation stay in Excel; pressing Recheck afterwards lifts the insertion block, with a unified “Ready” message. The dialog runs on a worker thread with RPC retries and an instance-HWND check, so a second Excel window is never driven by mistake.
- **Verified on real Excel 16.0:** the window is titled “另存为”, defaults to `工作簿3.xlsm` with the macro-enabled type, and closing it leaves the original workbook untouched; Ruff and **194 tests** pass (1 extended `.xlsm` guidance case).

### v1.15.2 (2026-12-04)

- **Guided VBOM setup.** The preview now offers **Open Trust Center settings** and **Recheck**: it brings up Excel's Trust Center (`Tools → Macro → Security…`, falling back to `Tools → Options…`) and shows steps ①–③; ticking the box is enough — no regeneration, just Recheck.
- **No UI freeze.** Opening the dialog runs on a worker thread with RPC retries for busy Excel; pressing Recheck while the dialog is still open shows a hint instead of losing the guidance, and a missing Excel connection is reported clearly.
- **Verified on real Excel 16.0:** the command opens a window titled “信任中心”; Ruff and **194 tests** pass (1 new guided-VBOM flow case).

### v1.15.1 (2026-12-04)

- **Unified search across formulas and VBA.** A keyword queries both catalogs from either mode and results are ranked together; macro cards carry a `VBA` badge, and clicking a result opens the matching wizard or macro setup page. The empty state still follows the mode button.
- **Intent-first ranking.** Exact name/title matches outrank name/title substrings, which outrank description matches; ASCII keywords match whole words, so `sum` no longer pulls in "summary".
- Verified with Ruff and **193 automated tests** (2 new cross-mode search cases).

### v1.15.0 (2026-12-04)

- **VBA template engine with a home-screen mode switch.** Formulas and VBA automation now share the same flow: parameter form → code preview → static checks → module insertion. Modules use the `Clara_` prefix, and replacing one exports a `.bas` backup first.
- **Six simple-level macros.** Merge worksheets, split by column, rename sheets, delete blank rows, range find & replace, and export PDF. None use `MsgBox`, `Shell`, external programs, or file deletion, and screen updating, alerts, and events are restored on both success and failure paths.
- **Pre-insertion checks.** `Option Explicit`, Sub/If/For/With/Do/Select pairing, dangerous APIs, unrestored Excel state, and hard-coded paths are checked; blocking findings disable insertion with a clear reason.
- **Copy-based trial run.** A saved workbook is duplicated into a temp folder, promoted to `.xlsm` when needed, run in a private Excel instance, then closed and deleted. The open workbook is never touched. When VBOM trust is off or the file cannot store macros, insertion is disabled while code copying remains available.
- Verified with Ruff and **191 automated tests**, including 16 new VBA cases (template generation/static checks, bridge guards, GUI flows), plus 3 real-Excel checks confirming state detection and graceful degradation when VBOM trust is off. On this build machine the Trust Center setting "Trust access to the VBA project object model" is off, so real macro execution must be confirmed through the UI's **Trial run (copy)** after enabling that setting.

### v1.14.0 (2026-12-04)

- **P1 now repairs unquoted symbol-only CONCAT separators before writing.** CONCAT and CONCATENATE quote arguments such as `-` and `|` as literal text. Plain words that may be defined names, references, ranges, quoted values, and expressions are left unchanged. The scalar-only old-Excel compatibility conversion remains available as a separate card.
- **P1 NBSP cleanup now covers CLEAN and VALUE as well as TRIM.** After reading the live cell, CLEAN explicitly removes Unicode 160 without altering ordinary spaces or source data. VALUE is offered only when the cleaned text is strictly numeric, then uses `TRIM(SUBSTITUTE(..., UNICHAR(160), " "))`; nonnumeric NBSP text receives no guessed conversion.
- Verified with Ruff, **175 automated tests**, and **6 real-Excel checks** covering CONCAT, CONCATENATE, CLEAN, VALUE, TRIM, and the nonnumeric VALUE guard. Every repaired formula was written and calculated in an isolated workbook, which was closed without saving. Real fixes still precede hints, and generic IFERROR remains last.

### v1.13.0 (2026-12-04)

- **Added the complete official worksheet-function catalog.** Microsoft's 517 function rows expand to 524 distinct names, including the paired `*B` spellings and the corrected `BETA.INV` label. Every official name resolves through the registry: 41 existing bespoke cards and aliases are retained, while 477 generic entries provide raw-argument wizards for the remaining functions. The default home still renders only the original 41 guided cards.
- **Search now covers the full catalog.** Exact function names rank first, followed by intent hits and popularity-ranked substring matches; unranked specialist functions remain alphabetical. Generic cards clearly identify themselves as official-catalog entries and do not invent descriptions, argument signatures, or version support. Raw arguments and quoted commas are preserved, and zero-argument functions build valid forms such as `PI()`.
- **Formula writes now preserve dynamic arrays.** Current Excel uses `Range.Formula2`, with `Range.Formula` retained as the old-version fallback. This fixes `SEQUENCE` and `FILTER` producing only their first result through the old write path. Existing Text-to-General preflight, recalculation, `HasFormula` verification, and format rollback remain active.
- Verified with Ruff, **168 automated tests**, and **15 real-Excel checks** covering ABS, MEDIAN, TEXTJOIN, SUBSTITUTE, IFNA, EOMONTH, NETWORKDAYS, PI, TRUE, FINDB, TEXTBEFORE, BETA.INV, SEQUENCE spilling, FILTER spilling, and a Text-formatted target. The isolated workbook was closed without saving.

### v1.12.0 (2026-12-04)

- **Added 26 high-frequency guided formulas, bringing the registry to 41.** New coverage includes aggregates, IF/AND/OR/NOT, rounding, TEXT, common text cleanup/conversion, and DATE/YEAR/MONTH/DAY. Aliases are case-insensitive, exact intent matches outrank substring matches, and home cards use a documented editorial common-use ranking rather than invented global usage statistics.
- **P0 checks now detect numeric text before aggregate writes.** After reading the live range and confirming every nonblank value is numeric or convertible, SUM/AVERAGE/COUNT use verified SUMPRODUCT repairs and MAX/MIN use AGGREGATE. Blanks stay excluded, including all-negative ranges. NBSP-containing aggregate ranges produce an explicit warning but no unreliable repair button.
- **Other beginner repairs are executable and conservative.** IF and TEXT quote only the intended bare-text arguments; ROUND/DATE-family functions convert confirmed numeric arguments; TRIM and scalar numeric conversion use `UNICHAR(160)` for real Unicode NBSP; missing function-call closing parentheses are completed only when unambiguous. Standard Excel errors now have bilingual explanations, while the generic IFERROR fallback remains last.
- Verified with ruff, **163 automated tests**, and **16 real-Excel write/calculation checks plus 5 NBSP aggregate guard checks**, covering positive and all-negative numeric-text ranges, IF, TEXT, ROUND, TRIM, missing parentheses, and a text-formatted `Sheet2!A1` target. Temporary workbooks were closed without saving.

### v1.11.1 (2026-12-04)

- **Every formula write now preflights the target cell.** If `NumberFormat` is Text (`@`), the bridge first applies General using Excel's own localized format name (`G/通用格式` in Chinese Excel), then writes the formula. This prevents cases such as `Sheet2!A1` displaying the formula text instead of calculating; non-text numeric formats are preserved.
- **Writes are recalculated and verified with `HasFormula`.** Protected or otherwise unwritable targets return an error instead of a false success message. When Text format is repaired, the status bar explicitly reports the conversion and successful calculation.
- Verified with ruff, **108 automated tests**, and **4 checks in real Chinese Excel**: literal-formula reproduction, Text-to-General calculation, numeric-format preservation, and protected-target rejection. The temporary workbook was closed without saving.

### v1.11.0 (2026-12-04)

- **P2 adds semantics-preserving compatibility fixes for older Excel.** Simple single-column exact XLOOKUP converts to INDEX+MATCH. An explicit not-found value is preserved with `ISNA`, handling only `#N/A`; blank placeholders, non-exact matches, custom search directions, and multi-column returns are never guessed. IFS expands to nested IF, with `NA()` preserving the original `#N/A` when there is no `TRUE` catch-all.
- **FIND/SEARCH and LEFT/RIGHT/MID now repair arguments by position.** Bare search/extraction text is quoted, start positions below 1 become 1, and quoted numeric position arguments are normalized. FIND changes to SEARCH only after live cell values confirm a case-insensitive match. Negative lengths produce an explicit warning, never a guessed character count.
- **SUBTOTAL's `+100` fix now replaces exactly the first argument.** Invalid function numbers are flagged before writing, but the aggregation is never guessed. Real fixes remain ahead of the generic IFERROR wrapper, which stays last.
- Verified with ruff, **103 automated tests**, and **15 P2 checks calculated in a real isolated Excel workbook** (closed without saving).

### v1.10.0 (2026-12-04)

- **P1 extends live value-shape repairs across the lookup family.** XLOOKUP and INDEX+MATCH now proactively repair number/text mismatches (`&""` / `VALUE`) and stray lookup-value spaces (`TRIM`) after confirming an exact-match miss. Nested argument-path rebuilding changes MATCH's lookup value without touching INDEX's return range.
- **Shared Chinese/full-width punctuation normalization fixes commas, brackets, colons, comparison operators, and quotes outside string literals.** Literal punctuation is preserved. IFERROR fallback text is quoted proactively, and scalar-only CONCAT formulas can be converted to CONCATENATE for older Excel; ranged CONCAT is never converted unsafely.
- **The generic IFERROR wrapper remains the final suggestion.** Verified with ruff, **92 automated tests**, and **9 representative P1 fixes calculated in a real isolated Excel workbook** (closed without saving).

### v1.9.0 (2026-12-04)

- **P0 pre-write detection now produces executable fixes instead of generic advice.** VLOOKUP adds `FALSE` when the fourth argument is missing, detects invalid return indexes, and uses live Excel values to repair number/text mismatches (`&""` / `VALUE`) and stray lookup-value spaces (`TRIM`). A worksheet-column number is converted automatically only when the current index is necessarily out of range and the conversion is unique; ambiguous target columns are left for the user to confirm.
- **The other high-frequency formula errors are covered.** SUMIF / SUMIFS / COUNTIF / COUNTIFS / AVERAGEIF quote bare text and comparison criteria by exact argument position and check range heights (including SUMIFS' sum range). XLOOKUP repairs return-array heights, quotes if-not-found text, and wraps wildcard lookups; INDEX+MATCH supplies MATCH's exact-match `0`; IFS quotes every bare result in one fix and can append a `TRUE` catch-all.
- **A universal range-anchoring fix fully applies `$` to relative or partially locked ranges without touching quoted text.** One-click replacements rebuild only the intended argument, never a matching substring in a function name. The generic IFERROR fallback remains the final card.
- Verified with ruff, **85 automated tests**, and **10 representative fixes calculated in a real isolated Excel workbook** (closed without saving).

### v1.8.1 (2026-12-04)

- **The generic "wrap with IFERROR (blank on error)" card is now always the last option, for every formula.** It only masks the error instead of fixing the formula, so it sorts after all real one-click fixes. Ordering is handled centrally when the preview renders (`_order_suggestion_cards`): actionable fixes first, info notes next, IFERROR fallback last.

### v1.8.0 (2026-12-03)

- **VLOOKUP one-click fix now actually works when the lookup column is wrong.** Two stacked bugs blocked it before: ① `"*"&Sheet2!B2&"*"` was misread as a quoted literal, producing garbage candidate-search strings; ② `diagnose()` took no bridge, so post-write #N/A errors never triggered the live workbook scan. Wildcards are now parsed first, diagnose accepts a bridge, and the real formula `VLOOKUP("*"&Sheet2!B2&"*", A:H, 3, FALSE)` correctly rewrites to `VLOOKUP("*"&Sheet2!B2&"*", $B:$H, 2, FALSE)` — verified to return "李璇" in Excel.
- **All 15 formula classes now share the same `diagnose(formula, error, *, bridge=None, **args)` signature**, so future lookup-family improvements and any formula that benefits from live bridge checks can tap into it without signature churn.
- **Double-wrapping `"*"&...&"*"` fixed**: existing wildcard lookups no longer get wrapped again.

### v1.7.6 (2026-12-03)

- **Moved the "one-click apply" button to the left of each card.** When the window is narrow the button used to get hidden behind the scrollbar. It now sits on the left with empty space on the right.

### v1.7.5 (2026-12-03)

- **Fixed frequent window-drag failures on the final (preview) step.** Most of that screen is covered by the formula preview box, the one-click fix boxes and the diagnostics scroll area; those widgets swallowed the press (selectable text / scroll area), so the event never reached the window. Window dragging is now handled by an app-level filter: pressing anywhere that is not a real control — buttons, inputs, combos, lists, scrollbars — moves the window. The two formula boxes are no longer mouse-selectable, so a press starts a drag instead of a text selection. Button clicks, list selection and scrollbar dragging are unchanged.

### v1.7.4 (2026-12-03)

- **Edge resize bands widened from 6px to 14px, matching the corners.** The frame child covered the narrow ring outside the rounded panel, so the pointer had to sit within a few pixels of the border before the ↔ / ↕ cursor appeared. All four edges are now easy to grab, with the cursor hint area enlarged to match.

### v1.7.3 (2026-12-03)

- **All four corners are now draggable for resizing.** Two bugs stacked: ① the frame child widget covered the thin 6px edge ring, so the rounded corners were nearly impossible to hit; ② corner zones were reported as `"lt"/"rb"` while the cursor map expected `"tl"/"br"`, so the diagonal cursor never appeared. Corners now use a forgiving 14px hit area, canonical `tl/tr/bl/br` names, and an app-level filter that catches corner presses on child widgets and starts a resize instead of moving the window.

### v1.7.2 (2026-12-03)

- **Removed the square resize handle in the bottom-right corner, restoring the rounded panel edge.** The global `QWidget` style painted it as a solid block right on top of the rounded corner. Resizing does not need it — dragging any edge or corner still works, and the corner now shows its original curve.

### v1.7.1 (2026-12-03)

- **Fixed the resize/drag cursor sticking after leaving a window border.** The resize cursor was only set on the window itself, and child widgets covering the panel never received move events, so the double-arrow cursor stayed visible inside the UI. The whole widget tree now enables mouse tracking and an app-level filter updates the cursor from the pointer position: resize cursor on the border, normal arrow as soon as the pointer enters the panel. Widgets created later (list cards, refreshed texts) are tracked automatically.

### v1.7.0 (2026-12-03)

- **One-click fixes now cover every formula.** The VLOOKUP v1.6.3 probing logic is extracted into a shared `probe` module and reused everywhere:
  - **XLOOKUP / INDEX+MATCH** — if the lookup value is missing from the lookup column, Excel is scanned for the column that actually contains it; the fix rewrites the lookup array (keeping the return array and row extents) instead of leaving you with #N/A.
  - **SUMIF / SUMIFS / COUNTIF / COUNTIFS / AVERAGEIF** — plain-text criteria are checked against the criteria range. Missing text produces two fixes: point the range at the column that does contain it, or switch to a `*contains*` wildcard.
  - **FIND** — offers the case-insensitive `SEARCH` equivalent.
  - **LEFT/RIGHT/MID** — flags an invalid MID start position and fixes it to 1.
  - **SUBTOTAL** — offers the `+100` variant that also skips manually hidden rows.
  - **All formulas** get a cross-file warning and a one-click `IFERROR(…, "")` wrapper when not already guarded.
- Shared helpers: address parsing/rebuilding (prefix + column + row extents), live value resolution, column scanning and candidate ranking by workbook/sheet.

### v1.6.5 (2026-12-03)

- **The whole panel is now resizable.** Drag any edge or corner, or use the new handle in the bottom-right corner. Minimum size stays 300×360 so the layout never collapses. A 5px transparent ring around the rounded panel gives the window its own hit area, and the cursor changes to ↔ / ↕ / ⤡ over each border. Window size is still remembered on close.

### v1.6.4 (2026-12-03)

- **Added a "Back" button to the preview step**, placed between "Copy formula" and "Write to …". It returns to the wizard with every field still filled in, so a wrong pick can be corrected without redoing the whole flow.

### v1.6.3 (2026-12-03)

- **Fixed the probe returning `None` on every call.** `_with_protection` returns the wrapped function's raw value on success (a list here), but `read_range_values` / `find_lookup_candidates` / `list_open_workbooks` still called `.get("ok")` on it — raising `AttributeError`, which the callers swallowed and turned into `None`. Result: VLOOKUP never confirmed a missing value, so no Apply-fix card was ever emitted. All three now check `isinstance(out, dict)` before touching `.get`.
- **Candidate ranking.** When the lookup value is found in several workbooks, the fix now prefers the column inside the **same workbook + sheet as the original table**, falling back to a fully-qualified reference only when it genuinely lives elsewhere. Previously it took whichever workbook Excel happened to list first.
- **Card ordering.** Cards that carry a one-click fix are now sorted to the top, so an info-only note can no longer push the actionable card below the fold.
- Verified against a live workbook: `VLOOKUP(Sheet2!B2, '[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I, 3, FALSE)` → probe reads `20260929548200`, finds it in column B, and emits `…!$B:$I, 4, FALSE` with an 一键套用 button.

### v1.6.2 (2026-12-02)

- **Fixed the real reason no "Apply fix" button ever appeared.** Two bugs stacked up:
  1. `ExcelComBridge.get_cell_value` / `read_range_values` read through `ActiveSheet.Range(address)`, which cannot resolve workbook-qualified addresses like `'[Book.xlsx]Sheet2'!D10` — it throws. Every proactive check therefore silently returned `None`, so VLOOKUP only ever produced structure-only hints (cross-file note, etc.) with no fix attached. Both methods now go through a new `_resolve_range()` that tries `Application.Range` first (understands `A1`, `Sheet2!A1` and `'[Book]Sheet2'!A1`) before falling back to the active sheet.
  2. `_first_col_ref` duplicated the sheet prefix (`Sheet2!$G$1:Sheet2!$G$3000`) and doubled the `$` (`$$G$3000`) — an invalid A1 address. It now emits `Sheet2!$G$1:$G$3000` correctly.
- **`find_lookup_candidates` no longer excludes the original workbook/sheet.** The lookup value's home column is usually on the *same* sheet as the broken table (e.g. range starts at `G` but the key actually lives in `E`). Only the original broken column is skipped — and since a column with no match can never be a candidate, nothing useful is filtered out. Scan depth raised to 3,000 rows / 120 column reads.
- **One-click fixes are no longer discarded on Write.** `_write_to_excel` used to rebuild the formula from the wizard args, which silently overwrote any applied fix with the original broken formula. It now writes the preview body as-is once a fix has been applied, and `set_formula` resets the applied state.
- Applying a fix also stops re-running pre-write hints against the *old* wizard args (they would resurrect the stale "not found" cards); post-write errors are still checked.

### v1.6.1 (2026-12-02)

- **Formula suggestions now appear on the Preview page (final step), BEFORE you click Write.**  This is the key behaviour change: v1.6.0 only showed fix cards after Excel had already returned an error — users had to click Write first, then read what went wrong.  v1.6.1 adds a new FormulaBase hook, `suggest(body, **args)`, that produces pre-write hints based purely on the formula's own shape (no Excel round-trip).  `render_diagnostics` now merges pre-check hints (💡 amber cards with **Hint** badge) from `suggest()` and post-write errors (🚨 red cards with **Error** badge) from `diagnose()` into the same scrollable list.
- VLOOKUP is the first formula that ships real pre-check logic:
  - approximate-match (TRUE / 1) warning — first column MUST be sorted; offers an instant fix switching to FALSE
  - return column index = 1 — pointing back at the lookup column itself; reminds the user they may want a different column
  - cross-file lookup table (contains `[...]`) — prompts to keep the source file open
- Cards keep their "Apply fix" button, which re-runs both suggest() and diagnose() so the body you landed on is re-checked — one click, then the cards update themselves.
- New i18n keys: `diag_precheck`, `diag_section_pre`, `diag_section_post`, `diag_precheck_prompt`, `diag_fix_prompt`, `preview_ready`.
- Old `set_diagnostics` is gone; the three call sites (_show_preview, refresh_texts, _write_to_excel) now go through `render_diagnostics(wizard_args)` so the Preview page always reflects the latest state.

### v1.6.0 (2026-12-02)

- **Formula fixes are now clickable cards with plain-English walkthroughs.**
  When Excel returns an error, the preview page shows one card per possible
  fix — each card names the cause, explains *why* it's wrong, then gives a
  💡 plain-language plan of what the fixed formula actually does
  (e.g. “Use A2 to search the first column of $D:$D, return column 3; wrap
  with IFERROR to show blank on miss”).  Every card also shows the exact
  replacement formula in monospaced Consolas and has its own **Apply fix**
  button — click once and the preview updates.  Users can read through all
  options and pick the one that makes most sense.
- `Suggestion` dataclass gains `zh_plan` / `en_plan` fields for the
  walkthrough.  VLOOKUP's diagnose now parses the live formula body and
  produces three actionable plans for `#N/A` (wildcard fuzzy match, IFERROR
  fallback, spelling check) plus `#REF!` / `#VALUE!` plans that reference
  the actual table size / column index from the current formula.
- PreviewScreen: replaced the single `diag_text` / `diag_fix_btn` pair with
  a scrollable card list, one card per suggestion.  Language toggle
  re-renders all cards so users can switch between 中文 and English plans
  mid-preview.  After writing, `set_diagnostics` re-checks the cell error
  and shows fixes if the post-write state is still bad.

### v1.5.0 (2026-12-02)

- **10 new formula families added — 15 total now.**  XLOOKUP (modern
  VLOOKUP replacement with built-in fallback), INDEX+MATCH (flexible
  two-way lookup, works on any Excel), SUMIFS / COUNTIFS (multi-condition
  AND logic), AVERAGEIF (conditional average), IFS (multi-branch, Excel
  2016+), LEFT / RIGHT / MID (substring extractors, switchable),
  FIND / SEARCH (locate one text inside another), SUBTOTAL
  (summary that skips hidden rows — essential for filtered lists),
  NOW / TODAY (current time or date, auto-refresh).
- Each new formula ships with full metadata (syntax, example, bilingual
  tips, error-aware diagnose) and intent keywords so the home-screen
  search and natural-language intent detection cover them too.
- `tests/test_formulas.py` updated from 5 to ≥ 15 registered formulas;
  lint-clean with ruff.

### v1.4.4 (2026-12-02)

- **Selecting in Excel alone is enough — on any step.**  Every cell/range
  step now quietly watches Excel's selection (400 ms).  If you click a cell
  or drag a range in Excel without pressing “Pick cell” / “Pick range”, the
  reference appears in the step's input box automatically.  Nothing happens
  while you are typing a reference by hand, and pressing the pick buttons
  still works exactly as before.

### v1.4.3 (2026-12-01)

- **Step 1 starts pre-filled with the cell Excel already has selected.**  If
  you are sitting on the target cell when you open a formula wizard, that
  reference appears in step 1 and you can go straight to Next.  Clicking
  “Pick cell” re-picks and overrides the pre-filled value as before.

### v1.4.2 (2026-12-01)

- **The output cell picked in step 1 pins both the workbook and the sheet.**
  With several files open, switching Excel windows between step 1 and the
  final write could send the formula to whatever workbook was active at
  write time.  The wizard now remembers the workbook (name + folder) of the
  picked output cell, re-resolves that exact workbook among the open ones,
  and writes there.  If the file has been closed meanwhile it says
  “workbook not open” instead of silently writing into another file.
  Cross-file references are also qualified against that pinned workbook, so
  `[Book.xlsx]Sheet2!$B:$D` prefixes stay correct.

### v1.4.1 (2026-12-01)

- **With several Excels open, the app now always binds to the front-most
  one.**  The binding used to stay on whichever instance it attached to
  first.  Now the focused Excel wins; when focus is on another app (our own
  always-on-top sidecar included) the topmost Excel in Z-order is used, and
  minimised Excel windows are ignored.  The status bar re-checks every two
  seconds, so “Excel connected · Book.xlsx” always names the file actually
  in front — no more writes into a file you cannot see.

### v1.4.0 (2026-12-01)

- **Every formula now starts by choosing the output cell.**  Step 1 of every
  wizard is “① Output cell”: pick the cell in Excel where the formula should
  go (Excel's own flow — click the target first, then build the formula).
  The write button then says “Write to Sheet1!R2” and writes exactly there;
  leaving step 1 empty keeps the old behaviour (write to the active cell).
  All formula arguments moved up one step number (VLOOKUP is now 5 steps,
  SUMIF 4, COUNTIF / IFERROR 3, CONCAT 2).

### v1.3.19 (2026-12-01)

- **README examples now use neutral file names.**  Changelog entries and
  usage examples referred to a real user file; they now use the generic
  `Sales.xlsx` / `Sales - Copy.xlsx` placeholders.

### v1.3.18 (2026-12-01)

- **Picked references now carry the workbook name when they come from
  another file.**  Picking `Sheet1!B2` in Sales.xlsx and `Sheet2!B:D`
  in Sales - Copy.xlsx used to produce
  `VLOOKUP(Sheet1!B2, Sheet2!$B:$D, …)` — Excel then looked for `Sheet2`
  inside the host workbook, so the formula could never reach the other file.
  The pick snapshot now records the source workbook (and folder), and the
  formula is rebuilt at preview / write time with a
  `'[Sales - Copy.xlsx]Sheet2'!$B:$D` prefix for any reference that
  lives outside the workbook being written.  Worksheet-switch detection in
  pick mode also compares workbook + sheet now, so two files that both have
  a “Sheet1” no longer confuse the rebase logic.  Hand-edited args are left
  untouched.

### v1.3.17 (2026-11-30)

- **Wizard step body now scrolls when the window is too small.**  The tips
  section and hint labels at the bottom of each wizard step were getting
  compressed out of view because the bottom button row claimed all the
  remaining space.  The step body (title → tips) now lives inside a
  `QScrollArea` while the button row stays pinned to the bottom, so on a
  compact window the user can scroll the tips into view.

### v1.3.16 (2026-11-30)

- **Home formula cards now open with a single click.**  The card list used
  `itemDoubleClicked`, so users had to double-tap to launch the wizard.
  Switched to `itemClicked` — one tap opens the formula wizard.

### v1.3.15 (2026-11-30)

- **Wizard last step button now says "Next →" instead of "Write to active
  cell".**  The Wizard's final step button used the Preview page's label
  even though clicking it jumped to the Preview page (which has its own
  write button).  Every Wizard step now consistently shows "Next →" as
  the next-step button.

### v1.3.14 (2026-11-30)

- **Picking a range that matches the baseline now auto-confirms.**  v1.3.13
  added `_pick_saw_change` to the confirm guard so a sheet-tab click could not
  leak through — but the flip side was that if the user entered pick mode
  *already on* their target range (or landed on the rebase address after a
  sheet switch and clicked it), `sig == base["ref"]` forever and
  `_pick_saw_change` was never set, so the poll waited the full 30 s timeout
  instead of auto-confirming on click release.  The confirm condition is now
  simply `sig != base["ref"] or click_done`, backed by a new `_pick_ignore_up`
  flag that suppresses exactly one down→up when the tab click's press
  crossed a rebase boundary.  New regressions cover (a) entering pick mode
  already on the target range, (b) switching sheets then clicking the auto-
  selected cell, and (c) the original tab-click-must-not-confirm case.

### v1.3.13 (2026-11-30)

- **Clicking a sheet tab no longer auto-confirms `A1`.**  The live pick poll had
  a two-part bug: (1) rebasing on a worksheet switch reset `_pick_click_done`
  but not `_pick_pressed`, so the down→up from clicking the tab itself leaked
  into the new sheet's poll window; (2) the confirm condition `sig !=
  base["ref"] or _pick_click_done` treated every down→up as a pick, including
  the tab click — which is why `Sheet2!A1` (Excel's auto-selected cell on the
  new sheet) was filled in and the window popped back up.  Rebasing now also
  clears `_pick_pressed` and `_pick_saw_change`, and the confirm condition
  requires the address to genuinely diverge from the baseline (`sig !=
  base["ref"]`).  A re-pick of the *same* address after moving elsewhere first
  still works via `_pick_click_done and _pick_saw_change`.  New regression
  `tests/test_pick_flow.py::test_switch_sheet_then_drag_BD_confirms_only_BD`
  simulates the exact user scenario on Sales.xlsx step 2.

### v1.3.12 (2026-11-30)

- **The app no longer opens Excel by itself.**  `connect()` used to retry for
  8 s and then `Dispatch` a new visible Excel with a blank workbook when no
  window was found — so on a cold start the helper could pop up an empty
  workbook just before the user's own Excel appeared.  Starting the sidecar now
  only *attaches* to Excel that is already running; if none is found the status
  line reads “Excel not running — please open Excel first”, and the window
  quietly retries attaching every 4 s (respecting `auto_connect`).
- The retry loop is down from 8 × 1 s to 3 × 0.2 s, so a cold start no longer
  freezes the UI for seconds.
- `_we_started_it` / the `Quit()` branch in `co_uninit()` are gone: the app
  never owns an Excel instance, so it never closes one.
- New test `tests/test_bridge_no_spawn.py` asserts `Dispatch` is never called.

### v1.3.11 (2026-11-27)

- **No more green in the status gradient.**  The cool end was an icy cyan
  (`#8BE9FD`), whose green channel dominates once it blends into white or into
  the purple surface.  The ramp is now gold `#FFD479` → white → periwinkle
  `#9DB8FF`, i.e. blue-forward at every step; the light-theme ramp ends in
  `#1D4ED8` instead of teal.  The test asserts the cool stop leans blue
  (B > G), so a green cast cannot creep back in.

### v1.3.10 (2026-11-27)

- **The status line is now painted with a three-stop gradient** instead of one
  flat colour: warm gold → white → ice blue across the text, which makes it
  stand out from the purple surface while the breathing pulse keeps running.
  A `QLabel` can only draw a solid `color`, so `StatusLabel.paintEvent` draws
  the text with a gradient pen; the gradient spans the glyphs, not the empty
  space to their right.  On a light theme the stops switch to deep amber →
  near-black → teal so contrast stays intact.

### v1.3.9 (2026-11-27)

- **The bottom-left status line now “breathes”** instead of sitting still: a
  slow opacity pulse (1.0 → 0.45 → 1.0 over 2.6 s with an InOutSine curve) makes
  the live status feel alive without the harshness of an on/off blink.
  Implemented with `QGraphicsOpacityEffect` + `QPropertyAnimation`, since a
  `QLabel` has no opacity property.  New test `tests/test_status_pulse.py`.

### v1.3.8 (2026-11-27)

- **Title bar now reads just `ClaraEasyExcel`.**  The “— Excel 智能助手 vX.Y.Z”
  suffix was cut off in the compact window anyway, so the em-dash and
  everything after it were removed.

### v1.3.7 (2026-11-27)

- **Fixed: the card headline was clipped at the top and the two lines looked
  pressed together.**  The list row style still carried `padding: 6px`, so the
  card widget received a rect 12 px shorter (and narrower) than the height the
  code had reserved — Qt then squeezed the labels below their minimum and cut
  the top of the bold text.  The item padding is gone, and rows are now sized
  from `max(heightForWidth, minimumSizeHint) + 4`.
- Headline font is back to 12 px (v1.3.5 had bumped it to 13 px).
- New regression test `test_card_text_is_never_squeezed` renders the home
  screen at 320×420 and asserts no card or label is smaller than its minimum.

### v1.3.6 (2026-11-27)

- **Fixed the cramped line spacing inside a formula card**: the bold headline
  and the example below it were glued together.  Row spacing is now 5 px plus
  3 px padding under the headline, so the two lines read as separate items.

### v1.3.5 (2026-11-27)

- **Formula cards no longer carry a description paragraph.**  Each card is now
  just the headline — formula name plus its one-line summary, e.g.
  `VLOOKUP 条件查找` — followed by the example formula.  The freed height goes
  to that headline row and to even spacing between rows, so all five formulas
  fit on the home screen without a blank block underneath.
- `tests/test_home_cards.py` now pins the card to exactly two text lines.

### v1.3.4 (2026-11-27)

- **The window is ~24 % narrower and ~30 % shorter: 320×420 instead of
  420×600**, with tighter padding throughout so far less of the spreadsheet is
  covered.
  - Reduced margins and spacing on all three screens, title bar, formula cards
    and the list rows; button / input / preview-box padding and the font scale
    were trimmed one step.
  - Cards are now fitted to the viewport width (they used to be as wide as
    their longest example formula, which produced a horizontal scrollbar in
    the compact window and cut off text); long examples wrap instead.
  - A saved window size identical to the old 420×600 default is treated as
    “never resized” and opens at the new compact size; a size the user picked
    by hand is kept.
  - Minimum size is now 300×360.

### v1.3.3 (2026-11-27)

- **Fixed: hovering a formula card lit up one text line at a time.**  The card
  stylesheet used a bare `QWidget` selector, which also matched every `QLabel`
  inside it — each line painted its own rounded background and had its own
  `:hover`, so sweeping the mouse down a 3-line description highlighted the
  line under the cursor instead of the card.
- The rules are now scoped to `QWidget#formulaCard`, the labels are explicitly
  transparent and mouse-transparent: the **whole card** highlights as one block
  and the pointer never “sticks” on a line.
- Card examples now follow the UI language (English mode used to show the
  Chinese example).  Regression test in `tests/test_home_cards.py`.

### v1.3.2 (2026-11-27)

- **Fixed: the button left of “Next” was blank.**  `btn_prev` was created and
  wired to the back handler, but `_refresh_static_texts()` never set its label,
  so the wizard showed an empty ghost button beside “Next”.  It now always
  reads **Back / 上一步**, including after a language switch.
- Regression test added in `tests/test_wizard_flow.py`.

### v1.3.1 (2026-11-27)

- **Fixed: you can now pick a range on any worksheet, and drag as long as you
  like.** Reported on Sales.xlsx, step 2 (框选区域, target B:D on
  Sheet2) — the Sheet2 tab itself was captured as the pick, and a long drag was
  cut off at a single column.
  - **Worksheet switches are navigation, not a pick.** Clicking another sheet
    tab changes the selection to that sheet's active cell, which the old
    address-only comparison treated as “the user chose this”.  The poll now
    re-baselines on a sheet change and never confirms it.
  - **Nothing is captured while the left mouse button is held.** A B→D
    header drag pauses on `B:B` long enough for a poll; confirming there froze
    the range at one column, and popping the window back to the front also
    aborted the drag.  The button state is read with `GetAsyncKeyState`, so a
    drag is captured only after you release the mouse.
  - **Picked references now carry the worksheet name** (`Sheet2!B:D`), so the
    generated formula points at the right sheet: `VLOOKUP(A2, Sheet2!$B:$D, 3,
    FALSE)`.  Whole-column / whole-row selections are simplified from
    `B1:D1048576` / `A3:XFD3` to `B:D` / `3:3`.
  - Regression tests in `tests/test_pick_flow.py`.

### v1.3.0 (2026-11-27)

- **Picking a cell now confirms with a single selection in Excel.** Clicking
  “Pick cell / Pick range” minimises the sidecar so Excel is fully in front;
  click or drag-select the target once and the address is filled in
  automatically (~400 ms) while the window pops back by itself — no more
  switching back to the software to click “confirm”.
- Poll interval dropped from 500 ms to 200 ms, and a selection must be stable
  for two consecutive polls: a single click captures instantly, while a
  drag-select is captured only after the drag ends (never halfway through).
- Every cell / range picker in the wizard shares this one-click-to-confirm
  behaviour.
- If no new selection is detected within 20 s the window restores itself and
  stays in pick mode, so “Read selected cell” remains available as a manual
  fallback (e.g. to pick the cell that was already active when pick mode
  started).

### v1.2.3 (2026-11-27)

- **Fixed: the wizard jumped several steps at once** (e.g. after filling
  VLOOKUP steps 1-4, going back home and reopening, one “Next” click jumped
  from step 1 to step 4).
  Root cause: `_render_step()` called a bare `btn_next.disconnect()`, which in
  PySide6 raises `TypeError` (“not enough arguments”) and disconnects
  **nothing** — so every rendered step added one more `clicked` connection and
  a single click fired `_on_next` several times.
- `btn_next` is now wired through a tracked slot (`_connect_next`), so it
  always has exactly one handler.  Added a regression test
  (`tests/test_wizard_flow.py`) asserting one click = one step and that
  reopening the wizard starts at step 1.

### v1.2.2 (2026-11-27)

- **Fixed: “says it wrote to A1, but nothing appears in my file”.**
  Root cause: when Excel is opened from Explorer / the Start menu it usually
  is **not** in the COM ROT, so the old code silently started a second, blank
  Excel and wrote there (its ActiveCell is always A1).  Worse, leftovers of
  those hidden instances stayed registered and hijacked every later write.
- The bridge now **binds to the visible Excel window you are working in**:
  it enumerates `XLMAIN` windows and asks MSAA for the native object behind
  the sheet window (`OBJID_NATIVEOM`), preferring the foreground window and
  windows with a real workbook file.
- It **never starts a second Excel** while any Excel window exists, and a
  ROT instance is trusted only if its window is one you can actually see.
- The status bar now shows the bound workbook name
  (e.g. `已连接 · Sales.xlsx`), and a successful write reads
  `✓ 已写入 — R2 · Sales.xlsx`, so it is obvious **where** it went.

### v1.2.1 (2026-11-27)

- **Default colour**: the window now starts on the **deep purple** preset
  (`#5C2D91`) instead of the Windows accent colour.
- The theme menu gained a first entry **“Deep purple (default)”**, so the
  default is one click away after switching to another colour.
- Following the Windows accent and custom colours still work exactly as in
  v1.2.0.

### v1.2.0 (2026-11-27)

- **New: theme button** in the title bar (“Theme”).
  - **Follow Windows accent** (default) — reads the Windows 10/11 accent
    colour from `HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\Accent`
    (`AccentColorMenu`), so the sidecar matches your system theme.
  - **Custom colour…** — opens a colour picker; the whole palette is then
    derived from that single colour.
  - Every other colour (cards, inputs, preview box, borders, buttons, hover,
    warning) is **auto-derived** from the base.  Text colour follows WCAG AA:
    light text is used only when white reaches **4.5:1** on the base,
    otherwise dark ink on light cards.
  - The choice is persisted in `config.json` (`"theme": "auto"` or
    `"#RRGGBB"`).

### v1.1.2 (2026-11-27)

- **UI theme**: window background is now **deep purple** (`#5C2D91`), with
  deeper purple cards/inputs (`#4E2578` / `#3A1A5C`), lavender borders and
  near-white text — back to a dark surface theme, tuned to the new hue.
- Still **no green anywhere** (verified by an offscreen render + per-pixel
  scan).

### v1.1.1 (2026-11-27)

- **UI theme**: the window background is now Windows 11's built-in
  **deep orange-yellow** accent (`#F7630C`).  Cards, inputs, the formula
  preview box and ghost-button borders were re-tuned to warm cream surfaces
  with dark-ink text, and the frame edge uses a light cream line — the
  interface stays readable on a bright warm base.
- Still **no green anywhere** (verified by an offscreen render + per-pixel
  scan).

### v1.1.0 (2026-11-27)

- **UI theme**: the whole interface now uses Windows 11's built-in **“Iris”**
  accent (`#8764B8`) as its base colour; cards, inputs and the formula
  preview box use deeper iris shades so the hierarchy stays readable.
- **No green anywhere**: every green element is gone — the `✅` emoji in
  status/button labels was replaced with the text glyph `✓`, which inherits
  the theme colour.  Verified by rendering the window offscreen and scanning
  every pixel: **0 green pixels**.
- Palette tokens in `gui.py` were regrouped into one Iris scale
  (`_BG` / `_BG_CARD` / `_BG_DEEP` / `_BORDER` / `_ACCENT`), so future theme
  tweaks stay a one-block edit.

### v1.0.9 (2026-11-27)

- **Fixed**: "Pick cell" (选单元格) in the VLOOKUP wizard could not select a cell and froze the app
  - **Root cause 1 — modal dialog deadlock**: the button opened a **modal
    `QMessageBox`** on an always-on-top, frameless window.  The nested Qt
    event loop blocked the main window, covered Excel so no cell could be
    clicked, and on dismissal fired a COM read while that loop was still
    unwinding — the UI thread deadlocked against Excel.
  - **Root cause 2 — the window vanished**: the window used `Qt.Tool`, which
    gets **no taskbar button**.  Any `showMinimized()` (pick mode or the
    title-bar “—”) hid the app with no way to restore it.
  - **Fix — live, non-blocking pick (no dialogs, no minimise)**:
    1. Clicking "Pick cell" enters pick mode; a `QTimer` polls Excel's
       selection every **500 ms** through a silent COM read
       (`read_selection_address` — skips the ScreenUpdating/EnableEvents
       toggling so Excel does not flicker while you drag).
    2. As soon as you click another cell — stable across two polls, so
       drag-selecting a range is not captured mid-drag — the address is
       filled in automatically.
    3. The button turns into **“✓ Read selected cell”** as a manual
       fallback; after ~30 s with no change a hint asks you to click it.
    4. No `QMessageBox` anywhere in the pick flow and the window is never
       hidden, so nothing can deadlock or disappear.
  - **Also fixed**: `Qt.Tool` removed from the window flags, so the window
    now has a taskbar button and the title-bar minimise button is no longer
    a one-way trip.

### v1.0.8 (2026-11-26)

- **Fixed**: CONCAT / CONCATENATE both appeared as separate cards on the home screen
  - **Root cause**: `concatenate.py` stacked two `@register` decorators — one for
    `"CONCAT"`, one for `"CONCATENATE"` — and `register()` blindly wrote both into
    the `_REGISTRY` dict.  `all_formula_names()` then returned both keys, which the
    GUI rendered as two CONCAT cards.
  - **Fix** (minimal, 3 changes):
    1. `base.py` registry split into `_REGISTRY` (canonical names only) +
       `_ALIASES` (`alias → canonical`).  New `_INSTANCE_TO_NAME` reverse map
       lets `register()` detect when two decorators hit the same class and
       automatically demote subsequent ones to aliases.
    2. `get_formula(name)` now does a 2-step lookup: canonical first, then
       alias → same formula instance resolves whether you type CONCAT or
       CONCATENATE in the intent search.
    3. Decorator order swapped in `concatenate.py` so **CONCAT** (modern
       Excel 2019+ name, recommended) becomes the canonical card and
       **CONCATENATE** is stored as an alias.
  - **Verified**: `all_formula_names()` returns exactly 5 items (no dupes);
    `get_formula("CONCAT") is get_formula("CONCATENATE")` → True.

### v1.0.7 (2026-11-26)

- **Fixed**: click "Write to active cell" → always wrote to A1 (user's real cell untouched)
  - **Real root cause** (found by step-by-step COM trace of a real open Excel):
    * The user's Excel window (started from Start menu) does **NOT** register
      itself in the COM Running Object Table — not even after waiting 20s.
      Only a `win32com.client.Dispatch("Excel.Application")` instance
      registers.  So our connect() Phase-1 retries GetActiveObject × 15 would
      always fail — the user's Excel simply isn't findable via GetActiveObject.
    * v1.0.6 then fell through to Dispatch **with `Visible=False`**, which
      silently spawned a background Excel that DOES register in ROT.  After
      that, GetActiveObject **always** returned the Dispatch instance.  Every
      subsequent _rebind() → GetActiveObject call was also returning our
      hidden Dispatch proxy, whose ActiveCell is always A1 (fresh workbook).
      So we were writing into an invisible Excel; the user's real Excel
      stayed empty.  That's why every click reported "A1".
  - **Fix**:
    1. **NEVER Dispatch Visible=False** — if we must Dispatch, start it
       Visible=True so the user sees it and knows we created it.
    2. **connect() now has 3 deterministic phases**:
       * Phase 1 — retry GetActiveObject up to **15×1s** (user's Excel might
         take a long time to register).
       * Phase 2 — if still nothing, Dispatch Visible=True, mark
         `_we_started_it = True` (sticky — stays True forever).
       * Phase 3 — retry GetActiveObject once more after Dispatch registered.
         Now GetActiveObject WILL succeed because Dispatch is in ROT; we
         swap to that proxy but KEEP `_we_started_it = True`.
    3. **_rebind() no longer resets `_we_started_it`** — it's a sticky flag
       set ONCE at connect time.  _rebind only swaps the proxy if it can;
       otherwise keeps what we have.
  - **Verified**: live trace — connect() binds correctly to user's Excel
    (Visible=True, Caption='工作簿1 - Excel'), writes CONCAT formula to the
    active cell, reads back Value/Formula correctly.  co_uninit does NOT quit
    user's Excel (`_we_started_it=False`).

### v1.0.6 (2026-11-26)

- **Fixed**: "Write to active cell" writes into a hidden Excel, not the user's visible one
  - **Root cause traced with a live COM trace**: when `GetActiveObject` fails
    (COM ROT registration lags 1-3s after Excel starts — even when the process
    is alive), our `connect()` silently fell through to `Dispatch`, which
    spawns a **brand-new hidden Excel instance**.  The proxy stayed bound to
    that invisible instance forever after.  Every subsequent write landed in
    the Dispatch instance; the user's visible Excel stayed empty.  They saw
    "does nothing" — we were writing, just into the wrong Excel.
  - **Fix — `_rebind()` before EVERY COM call**: every `get_active_cell`,
    `set_formula`, `get_cell_error`, `set_value`, etc. now starts by calling
    `_rebind()`, which force-runs `win32com.client.GetActiveObject` **right
    before the operation** and swaps the proxy.  This guarantees we always
    write into whichever Excel window the user is currently looking at —
    regardless of what happened at `connect()` time.
  - **Extra safeguards**:
    1. `connect()` retries `GetActiveObject` **6 times × 1 second** before
       falling through to `Dispatch` — gives COM registration plenty of lag
       time.
    2. The Dispatch fallback now starts Excel `Visible=False` (background
       only) and sets `_we_started_it=True` so we **close only our own**
       instance at shutdown — the user's Excel stays open.
    3. `co_uninit()` only calls `Quit()` when `_we_started_it=True` —
       absolutely never closes a user-opened Excel.
  - **Verified**: live E2E trace with a real Excel already open — write to
    active cell A1, read back `Value=2.0`, `Formula==1+1`.  `_rebind()`
    always returns the correct instance.

### v1.0.5 (2026-11-26)

- **Fixed**: clicking "Write to active cell" does **nothing visible** (formula never appears in Excel)
  - **Three stacked root causes**, all found with a step-by-step COM bridge trace:
  - **1. `Dispatch` starts Excel with no workbook** — `win32com.client.Dispatch("Excel.Application")` creates a fresh Excel process but does NOT open a workbook, so `ActiveWorkbook`, `ActiveSheet`, and `ActiveCell` are all `None`. Any call that touches them returns `NoneType has no attribute X`.  Fix: after Dispatch we now call `Workbooks.Add()`, and we also re-check after GetActiveObject in case the user closed all workbooks.
  - **2. `.Address(False, False)` is obsolete** — on current Excel (365) dynamic-dispatch proxies, `.Address` is a **string property** that returns `"$A$1"` directly — it's no longer callable.  `Address(False, False)` triggers `TypeError: 'str' object is not callable`.  Fix: new `_a1(range)` helper computes A1-style address deterministically from `Row` + `Column` (never depends on COM method signatures that change between Excel versions).
  - **3. `_XL_ERROR_CODES` table was completely wrong** — the integer error codes returned by `Range.Value` on this Excel don't match what the handwritten table assumed.  All 7 error codes (#DIV/0!, #N/A, #NAME?, #NULL!, #NUM!, #REF!, #VALUE!) were re-mapped by live COM tests on Excel 365, and the table now reflects the actual codes we get back.
  - **What we tried first** and rejected:
    - QThread + `QMetaObject.invokeMethod` with QueuedConnection — the thread's STA COM proxy became invalid as soon as `CoInitialize` was called twice (COM apartment + QThread event-loop incompatibility).  We simplified back to **single-threaded on the GUI thread**.  Every COM call takes under 50 ms (confirmed by trace); `DisplayAlerts=False / ScreenUpdating=False / EnableEvents=False` already shields us from Excel-side blocking, so the GUI no longer freezes either.
  - **What we actually delivered**: `excel_bridge.py` is back to a straightforward sync wrapper on the GUI thread — just `co_init()` once at app start, all calls protected by `_with_protection()`, `co_uninit()` once at shutdown.  No more signal chains, `_pending_*` state machines, or QThread management.

### v1.0.4 (2026-11-26)

- **Fixed**: clicking "Write to active cell" froze the entire app
  - **Root cause**: every Excel COM call (`get_active_cell`, `set_formula`,
    `get_cell_error`, …) was being executed synchronously on the **PySide6 GUI
    thread**.  COM proxy calls wait on Excel's main thread; if Excel was busy
    (background recalculation, an open `DisplayAlerts` dialog, a VBA macro
    still running, or just sluggish formula calculation), the call blocked the
    GUI event loop and the window looked dead.
  - **Fix**: rewrote `excel_bridge.py` as `ExcelBridgeThread(QThread)`:
    1. All `win32com` COM proxies are now created and **only ever touched
       inside a dedicated QThread**.  `pythoncom.CoInitialize()` lives there
       too.  GUI threads can't touch COM — period.
    2. GUI requests go through `QMetaObject.invokeMethod(..., QueuedConnection)`
       to the worker thread's slots.  Answers come back via Qt `Signal`s.
    3. `ScreenUpdating=False`, `EnableEvents=False`, `DisplayAlerts=False`
       wrap every Excel write so background Excel work can't block the call.
  - **GUI changes**: `_write_to_excel`, `_show_preview` and Wizard's "pick
    cell from Excel" are all async signal chains now.  No more `bridge.xxx()`
    returning a dict that the GUI uses synchronously — every call that touches
    Excel goes through `request_xxx()` + a matching slot.
  - **Verified**: 14/14 tests green, 0 ruff warnings, module import OK.

### v1.0.3 (2026-11-26)

- Eliminated the CMD **black console window** when launching `run.bat`
  - **Root cause**: double-clicking any `.bat` necessarily spawns a CMD console; using `pythonw.exe` inside the bat only hides Python's console, not CMD's.
  - **Fix**: split the launcher into two files:
    1. `run.bat` — only detects which Python to use, then calls `start "" wscript run.vbs "python_path"` and **immediately** `exit /b 0`. The CMD window closes in 1~2 frames.
    2. `run.vbs` — uses `WScript.Shell.Run pythonCmd, 0, False`. The second argument `0` means "hidden window"; this is the official Windows way to launch a GUI app with zero flash.
  - **Tested**: `pythonw.exe` launches correctly, no lingering `cmd.exe` process, no visible black window.
  - This also means `run.vbs` can be double-clicked directly as an alternative entry point (falls back to `pythonw.exe` on PATH if no argument).

### v1.0.2 (2026-11-26)

- Fixed `run.bat` failing on Windows CMD with "'M' is not recognized"
  - **Root cause**: the .bat file was written with Unix LF-only line endings
    — Windows CMD requires CRLF (`\r\n`). Every multi-line `if ( ... )` block
    and `REM` comment got mangled into garbage commands, and `REM =====`
    degenerated into the `M` the user saw on screen.
  - **Fix**: rewrote `run.bat` using only simple, single-line `if / goto`
    branches (no multi-line blocks) and forcibly re-saved as **ASCII + CRLF**
    with no BOM. Verified: 43 CR + 43 LF pairs, every line ends with `0D 0A`.
- Quick test — run.bat now launches `pythonw.exe` directly, no errors on console.

### v1.0.1 (2026-11-26)

- Added `run.bat` one-click launcher (auto-detects venv / pythonw fallback)
- Split bilingual README into two stand-alone files: `README.md` (English) + `README_CN.md` (中文)
- Each README now has a top-bar language switch link and a direct anchor to the changelog
- Bumped version to **1.0.1** (`mkr/__init__.py` + `pyproject.toml` — gui title updates automatically)

### v1.0.0 (2026-11-26) — first MVP

- 5 core formulas implemented: VLOOKUP, SUMIF, COUNTIF, IFERROR, CONCAT (with CONCATENATE alias)
- Each formula ships with intent keyword detection, 1~4 step parameter wizard, auto-absolute `$` anchoring, syntax definition, usage tips, and per-error-type diagnostics
- PySide6 floating sidecar window: frameless, draggable, always-on-top, blue-only palette
- Three-screen flow: Home → Wizard → Preview
- COM bridge (`mkr/excel_bridge.py`) — connect / disconnect / is_connected / get_active_cell / set_formula / get_cell_error
- EN / ZH language toggle with session persistence; language, window geometry, recent formulas persisted to `config.json` (portable on EXE, fallback to `%APPDATA%`)
- 14 unit tests for intent detection and formula build pipeline; ruff enforced
