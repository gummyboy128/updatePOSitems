# OSPOS Item Update

Updates item prices in OSPOS from supplier Excel price lists. For each item in the
spreadsheet it finds the matching item in OSPOS and updates its price, category and
supplier. If the item doesn't exist, it creates it. It runs in a real browser window,
so you can watch what it does.

## Running it

### With the exe (no setup)

`POSitemupdate.exe` has Python, every library and the Chromium browser inside it, so it
runs on any Windows PC with nothing installed. Put it in its own folder and
double-click it. A "Starting up, please wait…" screen shows for about 15 seconds
while it unpacks, then the window opens.

The exe isn't stored in this repository, because it's too big for GitHub. Get it from
whoever shares it, or build it yourself (see [Building the exe](#building-the-exe)).

### With Python

Needs Python 3.9 or newer. Setup, once:

```cmd
pip install -r requirements.txt
playwright install chromium
```

Then:

```cmd
cd /d "path\to\updatePOSitems"
python POSitemupdate_Playwright.py
```

### The window

When the app starts, this window opens:

| Field | What it does |
|---|---|
| **Login URL** | The OSPOS login page. Pick a saved one, or choose **Custom...** to type another. Custom URLs are remembered. |
| **Username / Password** | Your OSPOS login. Tick **Remember password** to keep it for next time (see [Settings file](#settings-file)). |
| **Supplier** | **Auto-detect from file name** picks the supplier from each file's name (see [Suppliers](#suppliers)). Choosing a supplier applies it to **every** selected file. You can also type a name, but it must match the supplier name in OSPOS exactly. |
| **Preview only** | Logs in and checks every item, but **saves nothing**. Writes a preview report of what would change. |
| **Excel files to process** | Every Excel file in the folder, all selected to start. Click to select or deselect. **Change folder...** picks another folder. |
| **Start Update** | Asks you to confirm, then runs. In preview mode there's no confirmation. |
| **Stop** | Stops after the item it's working on. A report is still written for the work done so far. |

The log shows progress as it runs: errors in red, warnings in orange. A popup tells you
when it's finished.

> **Tip:** Run with **Preview only** first, check the preview report, then run it for real.

## Excel file format

Each worksheet is one **category**: the worksheet name becomes the item's category in OSPOS.

| Row / column | Contents |
|---|---|
| Row 3 | Headers |
| Column C | Barcode (header must contain "barcode"). Several barcodes for one item go in one cell separated by `/`, e.g. `8881234 / 8885678` |
| Column E | Item name (header must contain "brand") |
| Column G | Price (header must contain "price") |
| Column H | Unit price (header must contain "unit price") |
| From row 4 | One item per row, until an empty name or a row named `Total` |

Worksheets without the barcode and brand headers are skipped.

**Before anything is changed**, each file is checked: Price must equal Unit Price on
every row. If any row differs, the whole file is skipped and the rows are listed in the
log. Check those prices with the supplier, fix the file and run again.

These positions can be changed in `Config` at the top of the script (`COL_*`, `HEADER_ROW`,
`DATA_START_ROW`).

## How items are matched

For each row in the spreadsheet:

1. **Search OSPOS by name.** Only results with **exactly** the same name (ignoring
   capitals and extra spaces) or one of the row's barcodes are updated. Searching
   "Apple" will not touch "Apple Juice".
2. **Search by each barcode** not already found. If OSPOS has that exact barcode under
   another name, the item is renamed to the spreadsheet name and updated. If the barcode
   isn't in OSPOS, a new item is created with it.
3. If the row has **no barcode** and the name isn't found, a new item is created without one.

An item is updated when its **name, category, supplier or price** differs from the
spreadsheet. The price is set as both the cost price and the retail price.

## Suppliers

With **Auto-detect**, the supplier comes from the file name:

| File name contains | Supplier |
|---|---|
| `hw` | Heartwarmers |
| `fruits_xs` | SKC Trading |
| `ugroup` | U-Group Holdings |
| `legacy` | Legacy Food |
| anything else | Sheng Siong |

To add one, edit `SUPPLIER_MAP` in the script. The supplier name must match OSPOS
exactly. Matching ignores capitals. The first entry that matches wins, so `hw` would also
match a file called `shwarma.xlsx`.

## What it creates

| Output | Where | Contents |
|---|---|---|
| Log | `YYYY_MM_DD_HHMMSS_results.txt` in the folder you ran it from (for the exe, the folder the exe is in) | Everything shown in the log window. A new file each time you click **Start Update**. |
| Preview log | `YYYY_MM_DD_HHMMSS_preview_results.txt` | Same, for a **Preview only** run. |
| Report | `reports\<file>_<time>_detailed_report.xlsx` | Every change made, with old and new values: Summary, All Changes, and one tab per change type. |
| Preview report | `reports\<file>_<time>_preview_report.xlsx` | Same layout, listing what **would** change. |
| Screenshots | `screenshots\` | Taken when something fails, to help find out why. |

If a file has no changes, no report is written for it.

## Settings file

The window saves its settings in `ospos_settings.json` next to the script (or next to
the exe): the last URL, custom URLs, username, supplier, folder and preview setting. If
**Remember password** is ticked, the password is saved there too, **as plain text**. The
file is in `.gitignore`, so it isn't uploaded to GitHub. Don't tick **Remember password**
on a shared computer.

## Troubleshooting

| Problem | What to check |
|---|---|
| "Login failed" | Username, password and URL. Can you open the URL in a normal browser? There's a screenshot in `screenshots\`. |
| "Price validation failed" | Price and Unit Price differ on the rows listed in the log. Fix the Excel file. |
| A file isn't in the list | It must be `.xlsx`, not open in Excel, and in the folder shown. Click **Refresh**. |
| Supplier error when creating items | The supplier name must exist in OSPOS exactly as written. |
| Every item shows a name or supplier change in the preview | Your OSPOS item table has different columns. Adjust `TD_NAME` / `TD_SUPPLIER` (and the other `TD_*` values) in `Config`. |
| "Search results could not be detected directly" | Harmless. The script couldn't detect OSPOS search results directly, so it now waits 2 seconds per search instead. This is slower but works the same. If your OSPOS search URL differs, set `SEARCH_URL_PART` in `Config`. |
| The exe takes a while to open | Normal. It unpacks Python and the browser each time it starts, which takes about 15 seconds. |
| The exe closes or never opens | Antivirus software sometimes blocks exes it doesn't know. Allow `POSitemupdate.exe`, or run the Python version. |
| Google Chrome was updated | Nothing to do. The app uses its own Chromium, not Google Chrome. |

## Other settings (`Config` in the script)

| Setting | Default | Meaning |
|---|---|---|
| `LOGIN_URL_OPTIONS` | 3 URLs | URLs always shown in the dropdown |
| `HEADLESS` | `False` | `True` hides the browser window |
| `DEFAULT_TIMEOUT` | `10000` | How long (ms) to wait for page elements |
| `DEFAULT_SUPPLIER` | `Sheng Siong` | Supplier when auto-detect finds no match |

## Building the exe

Needs the Python setup above, plus PyInstaller (`pip install pyinstaller`). Then run:

```cmd
build_exe.bat
```

It makes `dist\POSitemupdate.exe` (about 260 MB). The build takes a few minutes. Close
the app first: the build can't replace the exe while it's running.

`build_exe.bat` packs in the Chromium version that the installed Playwright uses. To
update the browser, update Playwright and rebuild:

```cmd
pip install -U playwright
playwright install chromium
build_exe.bat
```

The start-up screen is `splash.png`. Replace it with another image to change it.

The `dist\` folder is in `.gitignore`, because GitHub doesn't accept files over 100 MB.
To give someone the exe, attach it to a GitHub Release or put it on a shared drive.
Don't send the `ospos_settings.json` from your `dist\` folder with it: it has your login.
