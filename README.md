# Trace & Color: an Excel add-in

Trace **precedents and dependents** in very large workbooks, and **color-code a whole model in one click** using the standard financial-modeling convention.

| Color | Meaning |
|---|---|
| 🔵 **Blue** on light yellow 🟨 | Hard-coded inputs: typed numbers, and "fake formulas" like `=1000` or `=12*1.05` |
| ⚫ **Black** | Formulas that only use the same sheet |
| 🟢 **Green** | Formulas linking to **other sheets** |
| 🔴 **Red** | Formulas linking to **other workbooks** |

**Only numbers are colored.** Text, dates, times, TRUE/FALSE, blanks, and formulas that *return* text or dates (like `="FY"&A1` or `=EOMONTH(…)` timeline headers) keep whatever font color they already have. Input cells also get a light yellow background (`#FFFFCC`, the classic input yellow), so they stand out. You can change any color or switch the background off in the task pane. You can also click **match selected cell** to copy the fill from a cell your model already uses for inputs. The add-in remembers your choice.

<img src="docs/taskpane.png" width="320" alt="Trace pane">

---

## Install: one line, Mac or Windows

Quit Excel first, paste the line for your computer, press Enter, then open Excel → **Home → Add-ins** → click **Trace & Color** (first time only).
Run the same line again whenever new buttons are added. It replaces the old copy.

### Mac
Open **Terminal** (⌘Space, type *Terminal*) and paste:
```bash
mkdir -p ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef && rm -f ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/manifest.xml && curl -fsSL https://raw.githubusercontent.com/serra-verdaguer/excel-trace-color/main/manifest.xml -o ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/excel-trace-color.xml && echo "Installed. Open Excel."
```

### Windows
Open **PowerShell** (Start menu, type *PowerShell*; no admin needed) and paste:
```powershell
$d="$env:LOCALAPPDATA\TraceColor"; $k="HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"; New-Item -ItemType Directory -Force $d | Out-Null; Invoke-WebRequest -UseBasicParsing https://raw.githubusercontent.com/serra-verdaguer/excel-trace-color/main/manifest.xml -OutFile "$d\manifest.xml"; if (!(Test-Path $k)) { New-Item $k -Force | Out-Null }; Set-ItemProperty $k -Name "226f2a76-31d8-4adc-95c6-053ff2729ee0" -Value "$d\manifest.xml"; "Installed. Open Excel."
```
In Excel it's listed under **Home → Add-ins → More Add-ins → My Add-ins → Developer Add-ins**. If Windows makes you re-add it after every restart, use the shared-folder route below, which stays permanently.

**Remove it:** on Mac, delete `excel-trace-color.xml` from the `wef` folder above. On Windows, run
`Remove-ItemProperty "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer" -Name "226f2a76-31d8-4adc-95c6-053ff2729ee0"`.

## Other ways to install (company laptops, nothing to run)

The add-in is a single settings file, [`manifest.xml`](https://github.com/serra-verdaguer/excel-trace-color/blob/main/manifest.xml). There's no program, macro or script to execute. Pick one route:

### A. Team network drive: stays on the ribbon, no admin rights
1. Download [`manifest.xml`](https://github.com/serra-verdaguer/excel-trace-color/blob/main/manifest.xml) (↓ *Download raw file*) and put it in a folder on a shared network drive, e.g. `S:\Finance\Tools\TraceColor`.
2. Find the folder's network path (starting with `\\`). In File Explorer → *This PC*, the drive shows as e.g. *Finance (\\server01\data) (S:)*, so the folder is `\\server01\data\Finance\Tools\TraceColor`.
3. Excel → `File` → `Options` → `Trust Center` → `Trust Center Settings` → **`Trusted Add-in Catalogs`**. Paste the path in *Catalog Url* → **Add catalog** → tick **Show in Menu** → OK.
4. Restart Excel → `Home` → `Add-ins` → `More Add-ins` → **`SHARED FOLDER`** → *Trace & Color* → **Add**.

Teammates only need steps 3 and 4.

### B. Quick try: Upload My Add-in
Download `manifest.xml` → Excel → `Home` → `Add-ins` → `More Add-ins` → `My Add-ins` → **`Upload My Add-in`**. Excel may forget an add-in uploaded this way after a restart.

### C. Whole company: IT deploys it (zero clicks per person)
An IT admin uploads `manifest.xml` once in **Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps**. The tab then appears for everyone automatically.

*For IT:* this is a standard Office web add-in (JavaScript, no VBA, .exe or COM). It asks only for the **ReadWriteDocument** permission (the open workbook) and sends no data anywhere.

Updates are automatic. The add-in's code is served from GitHub Pages, so everyone gets the new version the next time Excel starts.

## Use

### Ribbon: Trace & Color tab

| Button | What it does | Shortcut |
|---|---|---|
| **Precedents** | Cells the selected cell reads from (one level) | `Ctrl+Alt+Shift+P` |
| **All Precedents** | Everything upstream, all levels | |
| **Dependents** | Cells that use the selected cell (one level) | `Ctrl+Alt+Shift+D` |
| **All Dependents** | Everything downstream, all levels | |
| **Trace Pane** | Opens the pane | `Ctrl+Alt+Shift+T` |
| **Color Code** | Colors the **selection** if more than one cell is selected, otherwise the **whole sheet** | `Ctrl+Alt+Shift+C` |
| **Color Workbook** | Colors every sheet | |

On Mac the shortcuts use `⌘ ⌥ ⇧` instead of `Ctrl Alt Shift`.

### Trace pane

<img src="docs/taskpane.png" width="300" alt="Trace pane">

Select a cell and press **Precedents** (or **Dependents**). The pane opens with the keyboard ready:

- **YOUR CELL** stays pinned at the top: address, value and formula.
- Its precedents are listed below **in formula order**. Each one that is itself a formula has a **▸** and opens *underneath* it, like a folder, so you always see how you got there.
- **One green row = where Excel is.** Moving the highlight selects that cell in Excel.
- A green **sheet pill** (e.g. `Page 2`) marks every reference on a different sheet. **ƒ** marks a formula, and a yellow number (e.g. `2025`) marks a typed-in number inside a formula.
- The box at the bottom explains the highlighted cell: the path from your cell (`Model!D10 ← K47 ← Page 2!D5`), its colored formula, and notes such as *"Pulls data from sheet Page 2"* or *"Typed-in value (an input)"*.

| Key | Action |
|---|---|
| `↓` `↑` | Next / previous cell. Excel follows |
| `→` or `Enter` | Open that formula's precedents, or step into them if already open |
| `←` | One step back toward your cell |
| `Home` | Your cell |
| `Esc` | Back to your cell, close the pane, normal Excel again |

From the spreadsheet itself, hold `Ctrl+Alt` with the arrows (Mac: `⌘⌥`). Clicking a cell in Excel highlights it if it's in the tree, or starts a new trace from it.

**All Precedents / All Dependents** open the same tree level by level (up to 6 levels, 60 formulas; `→` opens anything deeper). Each level stays indented under the cell it feeds. Whole-column references such as lookup tables (`'2022'!A:B`) show as *whole columns* and aren't opened automatically.

**Big models:** the list only draws the rows on screen, and values are fetched as you scroll. A cell with 5,000 precedents opens in well under a second.

## Number formats (one click, built for PE models)

The **Numbers** group (on the Trace & Color tab and on Home) formats the selection in one click. **Click the same button again for the next variant**, so you never open *Format Cells → Custom*.

| Button | 1st click | Clicking again | Shortcut (Mac: ⌘⌥⇧) |
|---|---|---|---|
| **Number** | `1,234` · `(1,234)` · `–` | `1,234.0` → `1,234.00` | `Ctrl+Alt+Shift+1` |
| **Percent** | `12.34%` · `(12.34%)` | `12.3%` → `12%` | `Ctrl+Alt+Shift+2` |
| **Multiple** | `8.50x` | `8.5x` | `Ctrl+Alt+Shift+3` |
| **Currency ▾** | `€1,234` · `(€1,234)` | `€1,234.00` | `Ctrl+Alt+Shift+4` |
| ↳ Thousands (k) | `€1,235k` (value unchanged) | 1 decimal | |
| ↳ Millions (m) | `€1.2m` (value unchanged) | 2 → 0 decimals | |
| ↳ Use € / $ / £ | switches the currency and applies it | | |
| **Year A/E** | `2025` (no thousands separator) | `2025A` → `2025E` → `FY2025` | `Ctrl+Alt+Shift+5` |

- Negatives are in brackets, zeros show as `–`, and positives get padding so they line up with bracketed negatives.
- Works on any selection, from one cell to whole columns or several areas at once. Each area is formatted in a single step.
- Year headers that are real dates get `yyyy`, `yyyy"A"`… so they show the year instead of a date serial.
- In the task pane under **Number formats**: pick the currency (€, $, £, CHF, SEK, NOK, DKK), put the symbol after the number (`1.234 €`), or switch off zeros as `–`.
- Excel shows the formats with your own separators (`1.234,5` in Spain, `1,234.5` in the UK/US).

## Built for huge workbooks

- **Tracing uses Excel's own dependency engine** (`getDirectPrecedents`, `getPrecedents`, `getDirectDependents`, `getDependents`). Results come back as *rectangles*, so `=SUM(A1:A1000000)` returns one row, not a million. Lists render 200 rows at a time, with a *Show more* button.
- **Color coding skips what doesn't matter.** Excel's `SpecialCells` finds the numeric constants and formulas on its side, so labels and empty space are never read. Only those areas are read, in chunks of about 40k cells, to get the formula, result type and number format.
- **One check per distinct formula.** A formula copied down 1M rows is the same R1C1 string, so it is checked once and then served from a cache. Number formats (for spotting dates) are cached the same way.
- **Rectangle compression.** Cells of the same color merge into the fewest possible rectangles before painting, so a 1M-row column becomes one format call.
- **Adaptive chunking.** If Excel refuses a payload as too large, the chunk size halves and the add-in retries automatically. Calculation and screen updating are suspended while it paints.
- If `SpecialCells` isn't available, or the sheet is extremely fragmented, the add-in falls back to a full chunked scan.

## Requirements and limits
- Excel for **Microsoft 365** (Windows or Mac), or **Excel on the web**. Excel 2016/2019 perpetual versions don't support the APIs this uses.
  - *All Precedents* needs ExcelApi 1.14, and *All Dependents* needs 1.15. The pane tells you if your build is too old.
- Excel's API doesn't follow references **into other workbooks** when tracing. Those cells are still colored red by Color Code.
- Office add-ins can't undo their changes with **Ctrl+Z**. Save before running *Color Workbook* on a model you care about.
- Font color only. Fills, borders and number formats are never touched.

## Develop

```bash
npm test                 # unit tests + a 200k-row simulated sheet
node scripts/set-base-url.js https://<you>.github.io/<your-fork>   # repoint manifest after forking
```

Hosting: GitHub Pages serves the repo root (*Settings → Pages → Deploy from branch → `main` / root*). There is no build step: the add-in is plain HTML/JS in [`addin/`](addin/).

| File | Purpose |
|---|---|
| `manifest.xml` | Ribbon tab, buttons and URLs |
| `addin/lib/core.js` | Pure logic: formula classification, rectangle compression, chunk planning (unit-tested) |
| `addin/lib/colorcode.js` | Color-coding pipeline |
| `addin/lib/trace.js` | Precedent/dependent tracing and navigation |
| `addin/app.js` | Task pane UI, ribbon commands and keyboard shortcuts (shared runtime) |

MIT licensed.
