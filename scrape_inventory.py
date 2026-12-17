#!/usr/bin/env python3
"""Build or refresh a Miners World inventory & craft tracker Excel workbook.

Calls the same JSON endpoints used by https://jeremystudios.com/player/<id>:
    /mw/api/player?user=<id or username>   -> player's live inventory & found totals
    /mw/static/data.json                   -> blocks, rarities, layers, accessories & gauntlets

By default, creates/updates `<username>_tracker.xlsx` with 7 linked sheets:
    Dashboard        - overall progress across Accessories, Gauntlets & Index (live Excel formulas)
    Craft Checklist  - all Accessory levels with an Owned (Yes/No) dropdown & live ore status
    Craft Recipes    - every required ore per Accessory, what you have, and how many more you need
    Shopping List    - total ores still needed across all unowned Accessories, by ore & layer
    Gauntlets        - all Gauntlet levels with Owned (Yes/No) dropdown & Rarity Points required
    Inventory        - full live inventory with sell/trade overage, game denominations & numeric sort columns
    Not Found Yet    - every Index block you have never found yet, with layer/depth & craft priority

Re-running the script on an existing tracker workbook refreshes your live inventory while
preserving all crafts you have marked as Owned = Yes (on both Craft Checklist and Gauntlets).

Usage:
    python scrape_inventory.py <player_id_or_username>
    python scrape_inventory.py https://jeremystudios.com/player/<player_id>
    python scrape_inventory.py <username> --open             # open Excel automatically when done
    python scrape_inventory.py <username> --found            # also include Found sheet
    python scrape_inventory.py <username> -o my_tracker.xlsx
    python scrape_inventory.py <username> -o inventory.csv   # plain CSV inventory only
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
import ssl
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path

BASE_URL = "https://jeremystudios.com"
HEADERS = {"User-Agent": "Mozilla/5.0 (inventory-export script)", "Accept": "application/json"}
INVENTORY_COLUMNS = [
    "Block ID", "Name", "Rarity", "Layer", "Amount",
    "Cash Value (each)", "Total Cash Value", "Health", "Total Ever Found",
]

# Exact game suffixes from Miners World (ReplicatedStorage.Modules.Short)
GAME_SUFFIXES = (
    "M", "B", "T", "Qd", "Qn", "Sx", "Sp", "Oc", "No", "De",
    "UDe", "DDe", "TDe", "QdDe", "QnDe", "SxDe", "SpDe", "OcDe", "NoDe", "Vt",
    "UVt", "DVt", "TVt", "QdVt", "QnVt", "SxVt", "SpVt", "OcVt", "NoVt", "Tg",
    "UTg", "DTg", "TTg", "QdTg", "QnTg", "SxTg", "SpTg", "OcTg", "NoTg", "qg",
    "Uqg", "Dqg", "Tqg", "Qdqg", "Qnqg", "Sxqg", "Spqg", "Ocqg", "Noqg", "Qg",
    "UQg", "DQg", "TQg", "QdQg", "QnQg", "SxQg", "SpQg", "OcQg", "NoQg", "sg",
    "Usg", "Dsg", "Tsg", "Qdsg", "Qnsg", "Sxsg", "Spsg", "Ocsg", "Nosg", "Sg",
    "USg", "DSg", "TSg", "QdSg", "QnSg", "SxSg", "SpSg", "OcSg", "NoSg", "Og",
    "UOg", "DOg", "TOg", "QdOg", "QnOg", "SxOg", "SpOg", "OcOg", "NoOg", "Ng",
    "UNg", "DNg", "TNg", "QdNg", "QnNg", "SxNg", "SpNg", "OcNg", "NoNg", "Ce", "UCe",
)


def game_short(num) -> str:
    """Format a number using Miners World's exact denominations (commas < 1M, then M..UCe)."""
    if num is None or num == "":
        return ""
    val = float(num)
    if math.isnan(val):
        return ""
    sign = "-" if val < 0 else ""
    val = abs(val)
    if math.isinf(val):
        return sign + "Infinity"
    if val < 1_000_000:
        return sign + f"{int(round(val)):,}"
    digits = int(math.floor(math.log10(val)))
    scaled = round(val / (10 ** (digits - 3))) / (10 ** (3 - digits % 3))
    if scaled >= 1000:
        scaled /= 1000
        digits += 3
    idx = (digits // 3) - 2
    suffix = GAME_SUFFIXES[idx] if 0 <= idx < len(GAME_SUFFIXES) else ""
    rounded = round(scaled, 3)
    num_str = str(int(rounded)) if rounded == int(rounded) else f"{rounded:.3f}".rstrip("0").rstrip(".")
    return f"{sign}{num_str} {suffix}".strip()


def excel_short_formula(expr: str) -> str:
    """Live Excel formula that formats a dynamic numeric expression into Miners World denominations."""
    n_suf = len(GAME_SUFFIXES)
    return (
        f'=IF(({expr})<=0,"0",'
        f'IF(({expr})<1000000,TEXT(({expr}),"#,##0"),'
        f'ROUND(({expr})/10^(INT(LOG10(({expr}))/3)*3),2)'
        f'&" "&INDEX(_Suffixes!$A$1:$A${n_suf},INT(LOG10(({expr}))/3)-1)))'
    )


def ssl_context() -> ssl.SSLContext:
    # python.org's macOS Python doesn't use the system certificates; certifi fixes that if installed
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        return ssl.create_default_context()


def get_json(path: str) -> dict:
    request = urllib.request.Request(BASE_URL + path, headers=HEADERS)
    try:
        with urllib.request.urlopen(request, timeout=30, context=ssl_context()) as response:
            return json.load(response)
    except urllib.error.HTTPError as err:
        try:
            message = json.load(err).get("error")
        except Exception:
            message = None
        raise SystemExit(f"Request failed ({err.code}) for {path}: {message or err.reason}")
    except urllib.error.URLError as err:
        hint = ""
        if "CERTIFICATE_VERIFY_FAILED" in str(err.reason):
            hint = ("\nFix: run  python -m pip install certifi  (macOS: python3 -m pip install certifi, "
                    "or double-click 'Install Certificates.command' in /Applications/Python 3.x) and try again.")
        raise SystemExit(f"Couldn't reach {BASE_URL}: {err.reason}{hint}")


def player_query(text: str) -> str:
    """Accept a player id, a username, or a full /player/ URL."""
    match = re.search(r"/player/([^/?#]+)", text)
    return urllib.parse.unquote(match.group(1)) if match else text.strip()


def fetch_game_data() -> dict:
    return get_json("/mw/static/data.json")


def build_lookup(data: dict):
    blocks = {b["id"]: b for b in data["blocks"]}
    rarities = {int(k): v["name"] for k, v in data["rarities"].items()}
    layers_by_base = {layer["base"]: layer for layer in data["layers"]}

    def layer_name(base) -> str:
        if not base:
            return "Special"
        if base in layers_by_base:
            return layers_by_base[base]["name"]
        return f"{blocks[base]['n']} (Highway)" if base in blocks else "?"

    def layer_with_depth(base) -> str:
        if not base:
            return "Special"
        layer = layers_by_base.get(base)
        if layer:
            depth = layer.get("depth")
            return f"{layer['name']} ({depth:,})" if depth is not None else layer["name"]
        return f"{blocks[base]['n']} (Highway)" if base in blocks else "?"

    def layer_sort_key(base) -> tuple[int, float, str]:
        layer = layers_by_base.get(base)
        if layer:
            depth = layer.get("depth")
            return (0, -(depth if depth is not None else 10**9), layer["name"])
        if base:
            return (1, 0, layer_name(base))
        return (2, 0, "Special")

    def layer_depth_num(base):
        if not base:
            return ""
        layer = layers_by_base.get(base)
        if layer:
            depth = layer.get("depth")
            return depth if depth is not None else 4500  # Fractal sits at the very top
        return ""

    return blocks, rarities, layer_name, layer_with_depth, layer_sort_key, layer_depth_num


def format_boosts(boosts: list, boostdisplay: dict) -> str:
    if not boosts:
        return ""
    parts = []
    for entry in boosts:
        if not entry or len(entry) < 2:
            continue
        key, value = entry[0], entry[1]
        if not isinstance(value, (int, float)):
            parts.append(f"{key}: {value}")
            continue
        display = boostdisplay.get(key)
        if not display:
            display = ["+%", 0] if abs(value) < 2 else ["+", 2]
        kind, decimals = display[0], display[1] or 0

        def fmt(v: float) -> str:
            rounded = round(v, max(decimals, 0))
            return str(int(rounded)) if rounded == int(rounded) else f"{rounded:.{decimals}f}".rstrip("0").rstrip(".")

        if kind == "+%":
            val_str = f"+{fmt(value * 100)}%"
        elif kind == "%":
            val_str = f"{fmt(value * 100)}%"
        elif kind == "+":
            val_str = f"+{fmt(value)}"
        else:
            val_str = fmt(value)

        label = re.sub(r"([a-z])([A-Z])", r"\1 \2", key).replace("TNT", "TNT ").strip()
        label = re.sub(r"\s+", " ", label)
        parts.append(f"{val_str} {label}")
    return ", ".join(parts)


def build_inventory_rows(items, found_totals, blocks, rarities, layer_name, layer_depth_num):
    rows = []
    for block_id, amount in items:
        b = blocks.get(block_id, {})
        cash = b.get("c")
        rarity_num = b.get("r", 0)
        total_cash = cash * amount if cash is not None else None
        rows.append({
            "Block ID": block_id,
            "Name": b.get("n", f"Unknown block {block_id}"),
            "Rarity": "" if b.get("hid") else rarities.get(rarity_num, str(rarity_num)),
            "Layer": layer_name(b.get("l")),
            "Amount": amount,
            "Cash Value (each)": cash if cash is not None else "",
            "Total Cash Value": total_cash if total_cash is not None else "",
            "Health": b.get("hp", ""),
            "Total Ever Found": found_totals.get(block_id, ""),
            "_rarity": rarity_num,
            "_depth": layer_depth_num(b.get("l")),
            "_total_cash": total_cash if total_cash is not None else -1,
        })
    # Default sort: highest total cash value first, then rarest, then biggest stack
    rows.sort(key=lambda r: (-r["_total_cash"], -r["_rarity"], -r["Amount"], r["Name"]))
    return rows


def build_craft_data(data: dict, blocks: dict, rarities: dict, layer_with_depth, layer_sort_key):
    """Return (accessory_rows, recipe_rows, shopping_ores, gauntlet_rows, gauntlet_rarity_ids).

    Accessories use block/ore recipes ([block_id, amount]).
    Gauntlets use rarity point recipes ([rarity_id, amount]) and go on their own tab.
    """
    boostdisplay = data.get("boostdisplay", {})
    accessory_rows = []
    recipe_rows = []
    ore_ids_seen = set()

    for item in data.get("accessories", []):
        levels = item.get("levels", [])
        line_name = item.get("name") or (levels[0].get("name") if levels else None) or f"Accessory {item['id']}"
        for level_num, lv in enumerate(levels, 1):
            lv_name = lv.get("name") or line_name
            craft_key = f"{lv_name} (Lv {level_num})" if len(levels) > 1 else lv_name
            accessory_rows.append({
                "craft": craft_key,
                "line": line_name,
                "level": level_num,
                "boosts": format_boosts(lv.get("boosts", []), boostdisplay),
            })
            for block_id, required in lv.get("recipe", []):
                b = blocks.get(block_id, {})
                ore_ids_seen.add(block_id)
                recipe_rows.append({
                    "craft": craft_key,
                    "level": level_num,
                    "block_id": block_id,
                    "name": b.get("n", f"Unknown block {block_id}"),
                    "rarity": "" if b.get("hid") else rarities.get(b.get("r", 0), str(b.get("r", ""))),
                    "layer": layer_with_depth(b.get("l")),
                    "required": required,
                })

    shopping_ores = []
    for block_id in ore_ids_seen:
        b = blocks.get(block_id, {})
        shopping_ores.append({
            "block_id": block_id,
            "name": b.get("n", f"Unknown block {block_id}"),
            "rarity": "" if b.get("hid") else rarities.get(b.get("r", 0), str(b.get("r", ""))),
            "layer": layer_with_depth(b.get("l")),
            "_sort": (layer_sort_key(b.get("l")), -b.get("r", 0), b.get("n", "")),
        })
    shopping_ores.sort(key=lambda o: o["_sort"])

    gauntlet_rows = []
    gauntlet_rarity_ids = set()
    for item in data.get("gauntlets", []):
        levels = item.get("levels", [])
        line_name = item.get("name") or (levels[0].get("name") if levels else None) or f"Gauntlet {item['id']}"
        for level_num, lv in enumerate(levels, 1):
            lv_name = lv.get("name") or line_name
            craft_key = f"{lv_name} (Lv {level_num})" if len(levels) > 1 else lv_name
            points_by_rarity = {}
            summary_parts = []
            for rarity_id, amount in lv.get("recipe", []):
                gauntlet_rarity_ids.add(rarity_id)
                points_by_rarity[rarity_id] = amount
                r_name = rarities.get(rarity_id, f"Rarity {rarity_id}")
                summary_parts.append(f"{amount:,} {r_name}")
            gauntlet_rows.append({
                "craft": craft_key,
                "line": line_name,
                "level": level_num,
                "points_summary": ", ".join(summary_parts),
                "points": points_by_rarity,
                "boosts": format_boosts(lv.get("boosts", []), boostdisplay),
            })

    return accessory_rows, recipe_rows, shopping_ores, gauntlet_rows, sorted(gauntlet_rarity_ids)


def build_missing_rows(data: dict, found_totals: dict, rarities: dict, layer_with_depth, layer_sort_key):
    """Return (missing_rows, total_index_blocks) for Index blocks the player has never found."""
    index_blocks = [b for b in data.get("blocks", []) if b.get("ix")]
    missing = []
    for b in index_blocks:
        if b["id"] in found_totals:
            continue
        missing.append({
            "block_id": b["id"],
            "name": b.get("n", f"Unknown block {b['id']}"),
            "rarity": "" if b.get("hid") else rarities.get(b.get("r", 0), str(b.get("r", ""))),
            "layer": layer_with_depth(b.get("l")),
            "cash": b.get("c"),
            "health": b.get("hp", ""),
            "_sort": (-b.get("r", 0), layer_sort_key(b.get("l")), b.get("n", "")),
        })
    missing.sort(key=lambda r: r["_sort"])
    return missing, len(index_blocks)


def load_existing_owned(path: Path) -> dict[str, str]:
    """Read Owned = Yes checkmarks from an existing tracker workbook (Craft Checklist & Gauntlets)."""
    if not path.exists() or path.suffix.lower() != ".xlsx":
        return {}
    try:
        from openpyxl import load_workbook
    except ImportError:
        return {}
    try:
        wb = load_workbook(path, read_only=True, data_only=False)
    except Exception:
        return {}
    try:
        owned = {}
        for sheet_name, key_col in (("Craft Checklist", "Craft"), ("Gauntlets", "Gauntlet")):
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            first_row = next(ws.iter_rows(min_row=1, max_row=1), None)
            if not first_row:
                continue
            headers = [cell.value for cell in first_row]
            if key_col not in headers or "Owned" not in headers:
                continue
            k_idx = headers.index(key_col)
            o_idx = headers.index("Owned")
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or len(row) <= max(k_idx, o_idx):
                    continue
                craft_key = row[k_idx]
                val = row[o_idx]
                if not craft_key or str(craft_key).startswith("Total "):
                    continue
                if isinstance(val, str) and val.strip().lower() in ("yes", "y", "true", "x", "1", "✓"):
                    owned[str(craft_key)] = "Yes"
                elif val is True:
                    owned[str(craft_key)] = "Yes"
        return owned
    finally:
        wb.close()


def write_csv(path: Path, rows) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=INVENTORY_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def has_openpyxl() -> bool:
    try:
        import openpyxl  # noqa: F401
        return True
    except ImportError:
        return False


def write_tracker_xlsx(
    path: Path,
    user: dict,
    inventory_rows: list[dict],
    found_rows: list[dict] | None,
    accessory_rows: list[dict],
    recipe_rows: list[dict],
    shopping_ores: list[dict],
    gauntlet_rows: list[dict],
    gauntlet_rarity_ids: list[int],
    missing_rows: list[dict],
    total_index_blocks: int,
    rarities: dict[int, str],
    owned_map: dict[str, str],
) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.formatting.rule import CellIsRule
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.datavalidation import DataValidation
        from openpyxl.worksheet.table import Table, TableStyleInfo
    except ImportError:
        raise SystemExit(
            "Excel output needs openpyxl. Install it with:  pip3 install openpyxl\n"
            "(or use a .csv output filename instead)"
        )

    wb = Workbook()
    wb.remove(wb.active)

    # Shared styles
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    section_fill = PatternFill("solid", fgColor="D9E1F2")
    section_font = Font(bold=True, color="1F4E78", size=11)
    title_font = Font(bold=True, color="1F4E78", size=16)
    bold_font = Font(bold=True)
    editable_fill = PatternFill("solid", fgColor="FFF9DB")  # soft yellow for user-editable Owned column

    green_fill = PatternFill("solid", fgColor="D8F3DC")
    green_font = Font(color="1B4332", bold=True)
    blue_fill = PatternFill("solid", fgColor="CFE2FF")
    blue_font = Font(color="084298", bold=True)
    amber_fill = PatternFill("solid", fgColor="FFF3CD")
    amber_font = Font(color="664D03")
    thin_border = Border(bottom=Side(style="thin", color="D9D9D9"))
    top_border = Border(top=Side(style="medium", color="1F4E78"))

    inv_end = max(2, len(inventory_rows) + 1)
    acc_end = max(2, len(accessory_rows) + 1)
    rec_end = max(2, len(recipe_rows) + 1)
    shop_end = max(2, len(shopping_ores) + 1)
    gaunt_end = max(2, len(gauntlet_rows) + 1)
    miss_end = max(2, len(missing_rows) + 1)

    def style_table_header(ws, table_name: str | None = None, table_ref: str | None = None):
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22
        ws.freeze_panes = "A2"
        ref = table_ref or ws.dimensions
        if table_name and ws.max_row >= 2:
            tbl = Table(displayName=table_name, ref=ref)
            tbl.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium9",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            ws.add_table(tbl)
        else:
            ws.auto_filter.ref = ref

    def autofit(ws, max_widths: dict[int, int] | None = None, min_widths: dict[int, int] | None = None):
        max_widths = max_widths or {}
        min_widths = min_widths or {}
        for col in ws.columns:
            col_idx = col[0].column
            col_letter = get_column_letter(col_idx)
            best = 0
            for c in col:
                val = c.value
                if val is None:
                    continue
                text = str(val)
                if text.startswith("="):
                    continue
                best = max(best, len(text))
            lo = min_widths.get(col_idx, 10)
            hi = max_widths.get(col_idx, 38)
            ws.column_dimensions[col_letter].width = min(max(best + 3, lo), hi)

    def add_status_formatting(ws, cell_range: str, rules: list[tuple[str, PatternFill, Font]]):
        for label, fill, font in rules:
            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(operator="equal", formula=[f'"{label}"'], fill=fill, font=font),
            )

    # ------------------------------------------------------------------ 1. Dashboard
    ws_dash = wb.create_sheet("Dashboard")
    ws_dash.views.sheetView[0].showGridLines = True
    ws_dash["A1"] = "Miners World Craft & Inventory Tracker"
    ws_dash["A1"].font = title_font

    display_name = user.get("displayName") or user.get("name") or "Unknown"
    username = user.get("name") or ""
    player_label = f"{display_name} (@{username})" if username and username != display_name else display_name

    info_rows = [
        ("Player", player_label),
        ("User ID", user.get("id", "")),
        ("Last Updated", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Unique Blocks in Inventory", f"=COUNTA(Inventory!A2:A{inv_end})"),
        ("Total Blocks in Inventory", excel_short_formula(f"SUM(Inventory!E2:E{inv_end})")),
    ]
    for idx, (label, val) in enumerate(info_rows, start=3):
        ws_dash.cell(idx, 1, label).font = bold_font
        c = ws_dash.cell(idx, 2, val)
        if idx == 6:
            c.number_format = "#,##0"
        elif idx == 7:
            c.alignment = Alignment(horizontal="right")

    # Index Progress block (beside Player Info)
    index_stats = [
        ("Index Blocks Found", f"={total_index_blocks}-F4", "#,##0"),
        ("Not Found Yet", f"=COUNTA('Not Found Yet'!A2:A{miss_end})", "#,##0"),
        ("Index Completion", f"=IF({total_index_blocks}=0,0,F3/{total_index_blocks})", "0.0%"),
        ("Unfound Needed for Crafts", f'=COUNTIF(\'Not Found Yet\'!H2:H{miss_end},"Needed for Craft")', "#,##0"),
    ]
    for idx, (label, formula, num_fmt) in enumerate(index_stats, start=3):
        ws_dash.cell(idx, 4, label).font = bold_font
        c = ws_dash.cell(idx, 6, formula)
        c.number_format = num_fmt

    # Craft Progress Table
    ws_dash["A9"] = "Craft Progress Summary"
    ws_dash["A9"].font = section_font
    for col_i in range(1, 8):
        ws_dash.cell(9, col_i).fill = section_fill

    prog_headers = ["Category", "Total Crafts", "Owned", "Remaining", "Ready to Craft", "Need Ores", "Completion %"]
    for col_i, h in enumerate(prog_headers, 1):
        c = ws_dash.cell(10, col_i, h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center")

    # Row 11: Accessories (from Craft Checklist)
    ws_dash.cell(11, 1, "Accessories (Ores)")
    ws_dash.cell(11, 2, f"=COUNTA('Craft Checklist'!A2:A{acc_end})")
    ws_dash.cell(11, 3, f'=COUNTIF(\'Craft Checklist\'!D2:D{acc_end},"Yes")')
    ws_dash.cell(11, 4, "=B11-C11")
    ws_dash.cell(11, 5, f'=COUNTIF(\'Craft Checklist\'!F2:F{acc_end},"Ready to Craft")')
    ws_dash.cell(11, 6, f'=COUNTIF(\'Craft Checklist\'!F2:F{acc_end},"Need Ores")')
    ws_dash.cell(11, 7, "=IF(B11=0,0,C11/B11)")

    # Row 12: Gauntlets (from Gauntlets tab — uses Rarity Points, not ores)
    ws_dash.cell(12, 1, "Gauntlets (Rarity Points)")
    ws_dash.cell(12, 2, f"=COUNTA(Gauntlets!A2:A{gaunt_end})")
    ws_dash.cell(12, 3, f'=COUNTIF(Gauntlets!D2:D{gaunt_end},"Yes")')
    ws_dash.cell(12, 4, "=B12-C12")
    ws_dash.cell(12, 5, "—").alignment = Alignment(horizontal="center")
    ws_dash.cell(12, 6, "—").alignment = Alignment(horizontal="center")
    ws_dash.cell(12, 7, "=IF(B12=0,0,C12/B12)")

    # Row 13: All Crafts
    ws_dash.cell(13, 1, "All Crafts").font = bold_font
    ws_dash.cell(13, 2, "=SUM(B11:B12)")
    ws_dash.cell(13, 3, "=SUM(C11:C12)")
    ws_dash.cell(13, 4, "=SUM(D11:D12)")
    ws_dash.cell(13, 5, "=E11")
    ws_dash.cell(13, 6, "=F11")
    ws_dash.cell(13, 7, "=IF(B13=0,0,C13/B13)")

    for r in (11, 12, 13):
        for col_i in range(2, 7):
            cell = ws_dash.cell(r, col_i)
            if cell.value != "—":
                cell.number_format = "#,##0"
            if r == 13:
                cell.font = bold_font
        pct_cell = ws_dash.cell(r, 7)
        pct_cell.number_format = "0.0%"
        if r == 13:
            pct_cell.font = bold_font

    # Shopping List & Trade Overage Summary
    ws_dash["A15"] = "Remaining Ores & Trade Overage Summary"
    ws_dash["A15"].font = section_font
    for col_i in range(1, 8):
        ws_dash.cell(15, col_i).fill = section_fill

    ws_dash["A16"] = "Unique Ores Still Needed"
    ws_dash["A16"].font = bold_font
    ws_dash["B16"] = f'=COUNTIF(\'Shopping List\'!I2:I{shop_end},"Need More")'
    ws_dash["B16"].number_format = "#,##0"

    ws_dash["A17"] = "Total Ore Units Still Needed"
    ws_dash["A17"].font = bold_font
    ws_dash["B17"] = excel_short_formula(f"SUM('Shopping List'!G2:G{shop_end})")
    ws_dash["B17"].alignment = Alignment(horizontal="right")

    ws_dash["D16"] = "Ores with Sell/Trade Overage"
    ws_dash["D16"].font = bold_font
    ws_dash["F16"] = f'=COUNTIF(Inventory!K2:K{inv_end},">0")'
    ws_dash["F16"].number_format = "#,##0"

    ws_dash["D17"] = "Ores to Keep for Crafts"
    ws_dash["D17"].font = bold_font
    ws_dash["F17"] = f'=COUNTIF(Inventory!M2:M{inv_end},"Keep for Crafts")'
    ws_dash["F17"].number_format = "#,##0"

    # Quick Guide
    ws_dash["A19"] = "How to Use This Workbook"
    ws_dash["A19"].font = section_font
    for col_i in range(1, 8):
        ws_dash.cell(19, col_i).fill = section_fill

    guide_lines = [
        "1. Open 'Craft Checklist' (Accessories) and set the yellow Owned column to 'Yes' for crafts you own.",
        "2. Open 'Gauntlets' to track Gauntlet upgrades and the Rarity Points (Common -> Nil) still needed.",
        "3. Open 'Craft Recipes' and filter by any Accessory to see every ore it needs and how many more you need.",
        "4. Open 'Shopping List' to see total ores still needed across all unowned Accessories, sorted by layer & depth.",
        "5. Re-run scrape_inventory.py anytime to refresh your live inventory — your Owned checkmarks are kept automatically.",
    ]
    for idx, line in enumerate(guide_lines, start=20):
        ws_dash.cell(idx, 1, line)

    ws_dash.column_dimensions["A"].width = 32
    ws_dash.column_dimensions["B"].width = 22
    for col_letter in ("C", "D", "E", "F", "G"):
        ws_dash.column_dimensions[col_letter].width = 16

    # ------------------------------------------------------------------ 2. Craft Checklist (Accessories only)
    ws_check = wb.create_sheet("Craft Checklist")
    check_headers = [
        "Craft", "Craft Line", "Level", "Owned",
        "Ores Met", "Status", "Progress %", "Total Ores Required", "Total Ores Still Needed", "Boosts",
    ]
    ws_check.append(check_headers)
    for r_idx, c in enumerate(accessory_rows, start=2):
        owned_val = owned_map.get(c["craft"], "No")
        ws_check.append([
            c["craft"],
            c["line"],
            c["level"],
            owned_val,
            f'=IF(D{r_idx}="Yes","Owned",COUNTIFS(\'Craft Recipes\'!$A$2:$A${rec_end},A{r_idx},\'Craft Recipes\'!$J$2:$J${rec_end},0)&" / "&COUNTIF(\'Craft Recipes\'!$A$2:$A${rec_end},A{r_idx}))',
            f'=IF(D{r_idx}="Yes","Owned",IF(COUNTIFS(\'Craft Recipes\'!$A$2:$A${rec_end},A{r_idx},\'Craft Recipes\'!$J$2:$J${rec_end},">0")=0,"Ready to Craft","Need Ores"))',
            f'=IF(D{r_idx}="Yes",1,IFERROR(COUNTIFS(\'Craft Recipes\'!$A$2:$A${rec_end},A{r_idx},\'Craft Recipes\'!$J$2:$J${rec_end},0)/COUNTIF(\'Craft Recipes\'!$A$2:$A${rec_end},A{r_idx}),1))',
            excel_short_formula(f"SUMIF('Craft Recipes'!$A$2:$A${rec_end},A{r_idx},'Craft Recipes'!$H$2:$H${rec_end})"),
            f'=IF(D{r_idx}="Yes","0",{excel_short_formula(f"SUMIF(\'Craft Recipes\'!$A$2:$A${rec_end},A{r_idx},\'Craft Recipes\'!$J$2:$J${rec_end})")[1:]})',
            c["boosts"],
        ])
        owned_cell = ws_check.cell(r_idx, 4)
        owned_cell.fill = editable_fill
        owned_cell.alignment = Alignment(horizontal="center")
        ws_check.cell(r_idx, 3).alignment = Alignment(horizontal="center")
        ws_check.cell(r_idx, 5).alignment = Alignment(horizontal="center")
        ws_check.cell(r_idx, 6).alignment = Alignment(horizontal="center")
        ws_check.cell(r_idx, 7).number_format = "0%"
        ws_check.cell(r_idx, 8).alignment = Alignment(horizontal="right")
        ws_check.cell(r_idx, 9).alignment = Alignment(horizontal="right")
        for col_i in range(1, 11):
            ws_check.cell(r_idx, col_i).border = thin_border

    dv_acc = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
    ws_check.add_data_validation(dv_acc)
    dv_acc.add(f"D2:D{acc_end}")

    add_status_formatting(ws_check, f"F2:F{acc_end}", [
        ("Owned", green_fill, green_font),
        ("Ready to Craft", blue_fill, blue_font),
        ("Need Ores", amber_fill, amber_font),
    ])
    add_status_formatting(ws_check, f"D2:D{acc_end}", [
        ("Yes", green_fill, green_font),
    ])
    style_table_header(ws_check, table_name="CraftChecklistTbl")
    autofit(
        ws_check,
        min_widths={1: 28, 4: 10, 5: 12, 6: 16, 7: 13, 8: 20, 9: 22, 10: 28},
        max_widths={10: 48},
    )

    # ------------------------------------------------------------------ 3. Craft Recipes (Accessories only)
    ws_rec = wb.create_sheet("Craft Recipes")
    rec_headers = [
        "Craft", "Level", "Craft Owned?", "Block ID",
        "Ore / Block", "Rarity", "Layer (Depth)", "Required", "In Inventory", "Still Needed", "Status",
    ]
    ws_rec.append(rec_headers)
    for r_idx, rec in enumerate(recipe_rows, start=2):
        ws_rec.append([
            rec["craft"],
            rec["level"],
            f"=INDEX('Craft Checklist'!$D$2:$D${acc_end},MATCH(A{r_idx},'Craft Checklist'!$A$2:$A${acc_end},0))",
            rec["block_id"],
            rec["name"],
            rec["rarity"],
            rec["layer"],
            rec["required"],
            f"=IFERROR(INDEX(Inventory!$E$2:$E${inv_end},MATCH(D{r_idx},Inventory!$A$2:$A${inv_end},0)),0)",
            f'=IF(C{r_idx}="Yes",0,MAX(0,H{r_idx}-I{r_idx}))',
            f'=IF(C{r_idx}="Yes","Owned",IF(J{r_idx}=0,"Have Enough","Need More"))',
        ])
        ws_rec.cell(r_idx, 2).alignment = Alignment(horizontal="center")
        ws_rec.cell(r_idx, 3).alignment = Alignment(horizontal="center")
        ws_rec.cell(r_idx, 8).number_format = "#,##0"
        ws_rec.cell(r_idx, 9).number_format = "#,##0"
        ws_rec.cell(r_idx, 10).number_format = "#,##0"
        ws_rec.cell(r_idx, 11).alignment = Alignment(horizontal="center")

    add_status_formatting(ws_rec, f"K2:K{rec_end}", [
        ("Owned", green_fill, green_font),
        ("Have Enough", blue_fill, blue_font),
        ("Need More", amber_fill, amber_font),
    ])
    style_table_header(ws_rec, table_name="CraftRecipesTbl")
    autofit(ws_rec, min_widths={1: 28, 3: 14, 5: 22, 7: 22, 8: 15, 9: 15, 10: 15, 11: 14})

    # ------------------------------------------------------------------ 4. Shopping List (Accessories only)
    ws_shop = wb.create_sheet("Shopping List")
    shop_headers = [
        "Block ID", "Ore / Block", "Rarity", "Layer (Depth)",
        "Total Required (Unowned)", "In Inventory", "Still Needed", "Unowned Crafts Using", "Status",
    ]
    ws_shop.append(shop_headers)
    for r_idx, ore in enumerate(shopping_ores, start=2):
        ws_shop.append([
            ore["block_id"],
            ore["name"],
            ore["rarity"],
            ore["layer"],
            f'=SUMIFS(\'Craft Recipes\'!$H$2:$H${rec_end},\'Craft Recipes\'!$D$2:$D${rec_end},A{r_idx},\'Craft Recipes\'!$C$2:$C${rec_end},"<>Yes")',
            f"=IFERROR(INDEX(Inventory!$E$2:$E${inv_end},MATCH(A{r_idx},Inventory!$A$2:$A${inv_end},0)),0)",
            f"=MAX(0,E{r_idx}-F{r_idx})",
            f'=COUNTIFS(\'Craft Recipes\'!$D$2:$D${rec_end},A{r_idx},\'Craft Recipes\'!$C$2:$C${rec_end},"<>Yes")',
            f'=IF(E{r_idx}=0,"All Done",IF(G{r_idx}=0,"Have Enough","Need More"))',
        ])
        for col_i in (5, 6, 7, 8):
            ws_shop.cell(r_idx, col_i).number_format = "#,##0"
        ws_shop.cell(r_idx, 9).alignment = Alignment(horizontal="center")

    add_status_formatting(ws_shop, f"I2:I{shop_end}", [
        ("All Done", green_fill, green_font),
        ("Have Enough", blue_fill, blue_font),
        ("Need More", amber_fill, amber_font),
    ])
    style_table_header(ws_shop, table_name="ShoppingListTbl")
    autofit(ws_shop, min_widths={2: 22, 4: 22, 5: 24, 6: 16, 7: 16, 8: 20, 9: 14})

    # ------------------------------------------------------------------ 5. Gauntlets (Rarity Points)
    ws_gaunt = wb.create_sheet("Gauntlets")
    rarity_cols = [f"{rarities.get(rid, f'Rarity {rid}')} Pts" for rid in gauntlet_rarity_ids]
    gaunt_headers = ["Gauntlet", "Gauntlet Line", "Level", "Owned", "Points Required", "Boosts"] + rarity_cols
    ws_gaunt.append(gaunt_headers)

    for r_idx, g in enumerate(gauntlet_rows, start=2):
        owned_val = owned_map.get(g["craft"], "No")
        point_cells = [g["points"].get(rid, "") for rid in gauntlet_rarity_ids]
        ws_gaunt.append([
            g["craft"],
            g["line"],
            g["level"],
            owned_val,
            g["points_summary"],
            g["boosts"],
        ] + point_cells)
        owned_cell = ws_gaunt.cell(r_idx, 4)
        owned_cell.fill = editable_fill
        owned_cell.alignment = Alignment(horizontal="center")
        ws_gaunt.cell(r_idx, 3).alignment = Alignment(horizontal="center")
        for col_i in range(7, 7 + len(gauntlet_rarity_ids)):
            ws_gaunt.cell(r_idx, col_i).number_format = "#,##0"
        for col_i in range(1, 7 + len(gauntlet_rarity_ids)):
            ws_gaunt.cell(r_idx, col_i).border = thin_border

    # Blank separator row, then live totals for all unowned Gauntlets
    total_row = gaunt_end + 2
    ws_gaunt.cell(total_row, 1, "Total Points Still Needed (Unowned)").font = bold_font
    for col_i in range(1, 7 + len(gauntlet_rarity_ids)):
        c = ws_gaunt.cell(total_row, col_i)
        c.fill = section_fill
        c.border = top_border
    for offset in range(len(gauntlet_rarity_ids)):
        col_i = 7 + offset
        col_letter = get_column_letter(col_i)
        c = ws_gaunt.cell(total_row, col_i, f'=SUMIF($D$2:$D${gaunt_end},"<>Yes",{col_letter}2:{col_letter}{gaunt_end})')
        c.font = bold_font
        c.number_format = "#,##0"

    dv_gaunt = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
    ws_gaunt.add_data_validation(dv_gaunt)
    dv_gaunt.add(f"D2:D{gaunt_end}")
    add_status_formatting(ws_gaunt, f"D2:D{gaunt_end}", [
        ("Yes", green_fill, green_font),
    ])

    last_gaunt_col = get_column_letter(6 + len(gauntlet_rarity_ids))
    style_table_header(ws_gaunt, table_name="GauntletsTbl", table_ref=f"A1:{last_gaunt_col}{gaunt_end}")
    autofit(
        ws_gaunt,
        min_widths={1: 26, 2: 18, 4: 10, 5: 34, 6: 26},
        max_widths={5: 44, 6: 44},
    )

    # ------------------------------------------------------------------ 6. Inventory (& optional Found)
    def add_inventory_sheet(title: str, rows: list[dict], include_trade_cols: bool = False):
        ws = wb.create_sheet(title)
        headers = list(INVENTORY_COLUMNS)
        if include_trade_cols:
            headers += [
                "Needed for Unowned Crafts",
                "Safe to Sell / Trade",
                "Tradeable Cash Value",
                "Trade Status",
                "Cash Value (Numeric)",
                "Total Value (Numeric)",
                "Tradeable Value (Numeric)",
                "Rarity Rank",
                "Layer Depth",
            ]
        ws.append(headers)
        for r_idx, r in enumerate(rows, start=2):
            cash_each = r["Cash Value (each)"]
            total_cash = r["Total Cash Value"]
            has_cash = isinstance(cash_each, (int, float)) and cash_each > 0
            row_vals = [
                r["Block ID"],
                r["Name"],
                r["Rarity"],
                r["Layer"],
                r["Amount"],  # kept numeric so live formulas can do exact math
                game_short(cash_each),
                game_short(total_cash),
                game_short(r["Health"]),
                game_short(r["Total Ever Found"]),
            ]
            if include_trade_cols:
                trade_val_formula = (
                    f'=IF(P{r_idx}="","",{excel_short_formula(f"P{r_idx}")[1:]})'
                    if has_cash else ""
                )
                row_vals += [
                    f'=SUMIFS(\'Craft Recipes\'!$H$2:$H${rec_end},\'Craft Recipes\'!$D$2:$D${rec_end},A{r_idx},\'Craft Recipes\'!$C$2:$C${rec_end},"<>Yes")',
                    f"=MAX(0,E{r_idx}-J{r_idx})",
                    trade_val_formula,
                    f'=IF(J{r_idx}=0,"All Excess",IF(K{r_idx}>0,"Has Excess","Keep for Crafts"))',
                    cash_each if has_cash else "",
                    total_cash if has_cash else "",
                    f'=IF(N{r_idx}="","",K{r_idx}*N{r_idx})' if has_cash else "",
                    r.get("_rarity", 0),
                    r.get("_depth", ""),
                ]
            ws.append(row_vals)
        tbl_name = f"{title.replace(' ', '')}Tbl"
        style_table_header(ws, table_name=tbl_name)
        min_w = {6: 16, 7: 16, 8: 14, 9: 16}
        if include_trade_cols:
            min_w.update({10: 24, 11: 20, 12: 20, 13: 16, 14: 20, 15: 20, 16: 24, 17: 13, 18: 13})
        autofit(ws, min_widths=min_w)
        last_row = max(2, len(rows) + 1)
        for r_idx in range(2, last_row + 1):
            ws.cell(r_idx, 5).number_format = "#,##0"
            for col_i in (6, 7, 8, 9):
                ws.cell(r_idx, col_i).alignment = Alignment(horizontal="right")
            if include_trade_cols:
                ws.cell(r_idx, 10).number_format = "#,##0"
                ws.cell(r_idx, 11).number_format = "#,##0"
                ws.cell(r_idx, 12).alignment = Alignment(horizontal="right")
                ws.cell(r_idx, 13).alignment = Alignment(horizontal="center")
                for col_i in (14, 15, 16):
                    ws.cell(r_idx, col_i).number_format = "0.00E+00"
                ws.cell(r_idx, 17).alignment = Alignment(horizontal="center")
                ws.cell(r_idx, 18).number_format = "#,##0"
        if include_trade_cols:
            add_status_formatting(ws, f"M2:M{last_row}", [
                ("All Excess", green_fill, green_font),
                ("Has Excess", blue_fill, blue_font),
                ("Keep for Crafts", amber_fill, amber_font),
            ])

    add_inventory_sheet("Inventory", inventory_rows, include_trade_cols=True)
    if found_rows is not None:
        add_inventory_sheet("Found", found_rows, include_trade_cols=False)

    # ------------------------------------------------------------------ 7. Not Found Yet (Missing Index Blocks)
    ws_miss = wb.create_sheet("Not Found Yet")
    miss_headers = [
        "Block ID", "Name", "Rarity", "Layer (Depth)",
        "Cash Value", "Health", "Needed for Unowned Crafts", "Craft Priority",
    ]
    ws_miss.append(miss_headers)
    for r_idx, m in enumerate(missing_rows, start=2):
        ws_miss.append([
            m["block_id"],
            m["name"],
            m["rarity"],
            m["layer"],
            game_short(m["cash"]),
            game_short(m["health"]),
            f'=SUMIFS(\'Craft Recipes\'!$H$2:$H${rec_end},\'Craft Recipes\'!$D$2:$D${rec_end},A{r_idx},\'Craft Recipes\'!$C$2:$C${rec_end},"<>Yes")',
            f'=IF(G{r_idx}>0,"Needed for Craft","Index Only")',
        ])
        ws_miss.cell(r_idx, 5).alignment = Alignment(horizontal="right")
        ws_miss.cell(r_idx, 6).alignment = Alignment(horizontal="right")
        ws_miss.cell(r_idx, 7).number_format = "#,##0"
        ws_miss.cell(r_idx, 8).alignment = Alignment(horizontal="center")

    add_status_formatting(ws_miss, f"H2:H{miss_end}", [
        ("Needed for Craft", amber_fill, amber_font),
    ])
    style_table_header(ws_miss, table_name="NotFoundYetTbl")
    autofit(ws_miss, min_widths={2: 24, 4: 22, 5: 14, 6: 14, 7: 24, 8: 18})

    # Hidden lookup table of Miners World suffixes used by live Excel formatting formulas
    ws_suf = wb.create_sheet("_Suffixes")
    for s in GAME_SUFFIXES:
        ws_suf.append([s])
    ws_suf.sheet_state = "hidden"

    wb.save(path)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Build or refresh a Miners World inventory & craft tracker Excel workbook."
    )
    parser.add_argument("player", help="Player id, username, or jeremystudios.com/player/... URL")
    parser.add_argument(
        "-o", "--output",
        help="Output file (.xlsx or .csv). Default: <name>_tracker.xlsx",
    )
    parser.add_argument(
        "--found", action="store_true",
        help="Also include a 'Found' sheet (or extra CSV) with every block the player has ever found",
    )
    parser.add_argument(
        "--open", action="store_true",
        help="Open the generated spreadsheet automatically when finished (Windows, macOS, Linux)",
    )
    args = parser.parse_args()

    query = player_query(args.player)
    print(f"Fetching player '{query}'...")
    player = get_json("/mw/api/player?user=" + urllib.parse.quote(query))
    user = player.get("user", {})
    if not player.get("played"):
        raise SystemExit(f"{user.get('name', query)} has no Miners World data.")

    print("Fetching block & craft data...")
    game_data = fetch_game_data()
    blocks, rarities, layer_name, layer_with_depth, layer_sort_key, layer_depth_num = build_lookup(game_data)

    found_totals = {block_id: amount for block_id, amount in player.get("found", [])}
    inventory_rows = build_inventory_rows(player.get("inventory", []), found_totals, blocks, rarities, layer_name, layer_depth_num)
    found_rows = (
        build_inventory_rows(player.get("found", []), found_totals, blocks, rarities, layer_name, layer_depth_num)
        if args.found else None
    )

    name = re.sub(r'[<>:"/\\|?*]', "_", user.get("name") or query)
    output = Path(args.output or f"{name}_tracker.xlsx")
    if output.suffix.lower() == ".xlsx" and not args.output and not has_openpyxl():
        print("openpyxl isn't installed, so saving inventory as CSV instead (run: python -m pip install openpyxl).")
        output = output.with_suffix(".csv")

    if output.suffix.lower() == ".xlsx":
        owned_map = load_existing_owned(output)
        if owned_map:
            print(f"Preserving {len(owned_map)} owned craft(s) from existing {output.name}...")
        accessory_rows, recipe_rows, shopping_ores, gauntlet_rows, gauntlet_rarity_ids = build_craft_data(
            game_data, blocks, rarities, layer_with_depth, layer_sort_key
        )
        missing_rows, total_index_blocks = build_missing_rows(
            game_data, found_totals, rarities, layer_with_depth, layer_sort_key
        )
        write_tracker_xlsx(
            output,
            user,
            inventory_rows,
            found_rows,
            accessory_rows,
            recipe_rows,
            shopping_ores,
            gauntlet_rows,
            gauntlet_rarity_ids,
            missing_rows,
            total_index_blocks,
            rarities,
            owned_map,
        )
        written = [output]
        print(f"Built tracker: {len(accessory_rows)} accessory levels ({len(recipe_rows)} recipe rows, "
              f"{len(shopping_ores)} unique ores), {len(gauntlet_rows)} gauntlet levels, "
              f"{len(missing_rows)}/{total_index_blocks} Index blocks not found yet")
    else:
        write_csv(output, inventory_rows)
        written = [output]
        if found_rows is not None:
            found_path = output.with_name(output.stem + "_found" + output.suffix)
            write_csv(found_path, found_rows)
            written.append(found_path)

    total_items = sum(r["Amount"] for r in inventory_rows)
    print(f"{user.get('displayName') or name} (#{user.get('id')}): "
          f"{len(inventory_rows)} unique blocks, {total_items:,} total in inventory")
    for path in written:
        print(f"Saved -> {path.resolve()}")

    if args.open and written:
        target = written[0].resolve()
        try:
            if sys.platform.startswith("win"):
                os.startfile(target)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(target)])
            else:
                subprocess.Popen(["xdg-open", str(target)])
        except Exception as err:
            print(f"Could not auto-open {target}: {err}")


if __name__ == "__main__":
    main()
