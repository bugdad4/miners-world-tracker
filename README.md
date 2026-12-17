# Miners World Inventory & Craft Tracker

[![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/bugdad4/miners-world-tracker/blob/main/Miners_World_Tracker.ipynb)

A cross-platform Python script (**iPad / Browser, Windows, and macOS**) that pulls any [Miners World](https://jeremystudios.com/) player's live inventory, recipes, gauntlets, and missing Index blocks from `jeremystudios.com` and builds a formatted, interactive **Excel workbook** (`<username>_tracker.xlsx`).

---

## Easiest Way: iPad, iPhone, or Any Browser (No Install)

Tap the **Open in Colab** button above (free Google account):
1. Enter your Roblox **username**, **User ID**, or `jeremystudios.com/player/...` URL in the **`player`** box.
2. *(Optional)* Check **`upload_existing_tracker`** to upload your previous `.xlsx` so your `Owned = Yes` checkmarks are kept.
3. Tap **`▷ Run all`** in the top toolbar (or the small **`▶`** circle next to `player`), and tap **Run anyway** if Google prompts you. Your `<username>_tracker.xlsx` downloads straight to your iPad **Files** app (opens in Excel for iPad, Apple Numbers, or Google Sheets).

*(Prefer running natively on iPad? Install the free **a-Shell** app from the App Store and run `pip install openpyxl certifi`, then `curl -O https://raw.githubusercontent.com/bugdad4/miners-world-tracker/main/scrape_inventory.py`, then `python scrape_inventory.py YourUsername`.)*

---

## What's Inside the Excel Workbook

All 6 data tabs are formatted as **native Excel Tables** with built-in sort & filter dropdowns and live formulas that update automatically when you check off crafts:

1. **Dashboard** — live summary of your progress across **Accessories** (ores), **Gauntlets** (rarity points), **Index Completion**, remaining ores needed, and sellable overage counts.
2. **Craft Checklist** — all Accessory levels with an editable yellow **Owned** (`Yes` / `No`) dropdown, live **Ores Met**, **Status** (`Owned`, `Ready to Craft`, `Need Ores`), completion %, ore counts (in game denominations), and boosts.
3. **Craft Recipes** — every ore required for every Accessory level, how many you currently have in inventory, how many more you need, and which **Layer (Depth)** to mine it at.
4. **Shopping List** — total ores still needed across all **unowned** Accessories, grouped by ore and sorted by Layer & Depth. Marking a craft `Yes` on **Craft Checklist** automatically subtracts its ores here.
5. **Gauntlets** — all Gauntlet levels on their own tab with an editable **Owned** (`Yes` / `No`) dropdown, boosts, exact **Rarity Points** (`Common` through `Nil`), and a live bottom row totaling points still needed for unowned gauntlets.
6. **Inventory** — your full live inventory (pre-sorted by true total cash value), featuring:
   - Game denominations (`M`, `B`, `T`, `Qd`, `Qn`, ..., `QdDe`, `QnDe`, `SxDe`, `SpDe`, `OcDe`, `NoDe`, up to `UCe`)
   - Live **Needed for Unowned Crafts**, **Safe to Sell / Trade** (overage), **Tradeable Cash Value**, and **Trade Status** (`All Excess`, `Has Excess`, `Keep for Crafts`)
   - True numeric sort columns: **Cash Value (Numeric)**, **Total Value (Numeric)**, **Tradeable Value (Numeric)**, **Rarity Rank**, and **Layer Depth** so you can sort/filter accurately in Excel
7. **Not Found Yet** — every Index block you have never found yet, with Rarity, Layer (Depth), Cash Value, Health, and whether any unowned craft needs it.

### Refreshing Without Losing Checkmarks
Whenever you re-run the script on the same `.xlsx` file, it refreshes your live inventory from `jeremystudios.com` while **automatically preserving every craft you marked as `Owned = Yes`** on both **Craft Checklist** and **Gauntlets**.

---

## Setup

You only need **Python 3.10+** (works on both Windows and macOS).

### Windows (PowerShell or Command Prompt)

1. Install Python from [python.org/downloads](https://www.python.org/downloads/) *(check **"Add python.exe to PATH"** during install)*.
2. Download or clone this repo, open **PowerShell** in the folder, and install the two dependencies:

```powershell
git clone https://github.com/bugdad4/miners-world-tracker.git
cd miners-world-tracker
python -m pip install -r requirements.txt
```

3. Run it with your Roblox username, user ID, or `jeremystudios.com/player/...` URL:

```powershell
python scrape_inventory.py YourUsername --open
```

### macOS (Terminal)

1. Install Python 3 from [python.org/downloads](https://www.python.org/downloads/) (or Homebrew: `brew install python`).
2. Open **Terminal**, clone this repo, and install dependencies:

```bash
git clone https://github.com/bugdad4/miners-world-tracker.git
cd miners-world-tracker
python3 -m pip install -r requirements.txt
```

3. Run it with your Roblox username, user ID, or `jeremystudios.com/player/...` URL:

```bash
python3 scrape_inventory.py YourUsername --open
```

---

## Command Options

*(Use `python` on Windows or `python3` on macOS.)*

```bash
# By username, Roblox user ID, or full player URL
python scrape_inventory.py YourUsername
python scrape_inventory.py 123456789
python scrape_inventory.py https://jeremystudios.com/player/123456789

# Automatically open the Excel file when finished
python scrape_inventory.py YourUsername --open

# Also include a 'Found' tab with every block ever found
python scrape_inventory.py YourUsername --found

# Save to a custom filename or export plain CSV inventory only
python scrape_inventory.py YourUsername -o my_tracker.xlsx
python scrape_inventory.py YourUsername -o inventory.csv
```

> **Tip:** Close the spreadsheet in Excel before re-running the script to refresh your inventory so Excel doesn't lock the file (especially on Windows).

---

## Troubleshooting

- **`CERTIFICATE_VERIFY_FAILED` (macOS):** Run `python3 -m pip install certifi`, or double-click `Install Certificates.command` in `/Applications/Python 3.x`.
- **`PermissionError` when saving `.xlsx` (Windows):** Close the `.xlsx` file in Excel first, then re-run the command.
- **No `openpyxl` installed:** If `openpyxl` isn't installed, the script falls back to saving a plain `.csv` inventory file until you run `python -m pip install -r requirements.txt`.
