#!/usr/bin/env python3
"""Instagram Analytics: Instagram follower analytics from your own data export.

Usage:
    pip install openpyxl
    python instagram_analytics.py "path/to/instagram-export-folder"

Each run reads followers_*.json and following.json, compares them with your
last saved snapshot, appends a new snapshot to instagram_analytics_history.json and
writes instagram_analytics_report_<date>.xlsx.
"""
import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

FONT = "Arial"
HEAD_FILL = PatternFill("solid", fgColor="1B2147")


def read_names(path):
    """Return {username: unix_timestamp} from one Instagram export file."""
    data = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(data, dict):  # following.json wraps its list in a key
        data = next((v for v in data.values() if isinstance(v, list)), [])
    out = {}
    for item in data:
        sd = (item.get("string_list_data") or [{}])[0]
        name = item.get("title") or sd.get("value") or sd.get("href", "").rstrip("/").split("/")[-1]
        if name:
            out.setdefault(name.lower(), sd.get("timestamp", 0))
    return out


def collect(folder, prefix):
    files = sorted(p for p in folder.rglob("*.json") if p.name.lower().startswith(prefix))
    merged = {}
    for f in files:
        merged.update(read_names(f))
    return merged, files


def fmt_date(ts):
    return datetime.fromtimestamp(ts, timezone.utc).strftime("%Y-%m-%d") if ts else ""


def add_sheet(wb, title, names, stamps=None, date_label="Date"):
    ws = wb.create_sheet(title)
    ws.append(["Username", "Profile link", date_label])
    for n in sorted(names, key=lambda x: -(stamps or {}).get(x, 0) if stamps else 0):
        ws.append([n, f"https://www.instagram.com/{n}/", fmt_date((stamps or {}).get(n, 0))])
    for c in ws[1]:
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=FONT)
        row[1].hyperlink = row[1].value
        row[1].font = Font(name=FONT, color="0563C1", underline="single")
    ws.freeze_panes = "A2"
    for col, w in zip("ABC", (30, 44, 16)):
        ws.column_dimensions[col].width = w
    return ws


def build_report(out_path, fo, fg, cur, history):
    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"
    rows = [
        ("Instagram Analytics", None),
        ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")),
        (None, None),
        ("Followers", len(fo)),
        ("Following", len(fg)),
        ("Mutuals", len(cur["mutual"])),
        ("Not following back", len(cur["notback"])),
        ("Followers you don't follow", len(cur["fans"])),
        ("Lost followers", len(cur["lost"]) if cur["has_prev"] else "needs a second snapshot"),
        ("New followers", len(cur["gained"]) if cur["has_prev"] else "needs a second snapshot"),
        ("Follow-back rate", len(cur["mutual"]) / len(fg) if fg else 0),
    ]
    for r in rows:
        ws.append(list(r))
    ws["A1"].font = Font(name=FONT, size=16, bold=True)
    for row in ws.iter_rows(min_row=2):
        row[0].font = Font(name=FONT, bold=True)
        row[1].font = Font(name=FONT)
        row[1].alignment = Alignment(horizontal="left")
    ws["B11"].number_format = "0.0%"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 26

    add_sheet(wb, "Not following back", cur["notback"], fg, "You followed them")
    add_sheet(wb, "Fans", cur["fans"], fo, "They followed you")
    add_sheet(wb, "Mutuals", cur["mutual"], fo, "They followed you")
    add_sheet(wb, "Lost followers", cur["lost"])
    add_sheet(wb, "New followers", cur["gained"], fo, "They followed you")

    hs = wb.create_sheet("History")
    hs.append(["Snapshot", "Followers", "Following", "Mutuals", "Not following back", "Lost", "New"])
    prev = None
    for snap in history:
        f, g = set(snap["followers"]), set(snap["following"])
        hs.append([
            snap["date"][:10], len(f), len(g), len(f & g), len(g - f),
            len(prev - f) if prev is not None else None,
            len(f - prev) if prev is not None else None,
        ])
        prev = f
    for c in hs[1]:
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
    for row in hs.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=FONT)
    for col in "ABCDEFG":
        hs.column_dimensions[col].width = 18
    if len(history) >= 2:
        ch = LineChart()
        ch.title = "Followers and following over time"
        ch.roundedCorners = False
        ch.height, ch.width = 8, 18
        ch.add_data(Reference(hs, min_col=2, max_col=3, min_row=1, max_row=len(history) + 1), titles_from_data=True)
        ch.set_categories(Reference(hs, min_col=1, min_row=2, max_row=len(history) + 1))
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.legend.overlay = False
        hs.add_chart(ch, "I2")
    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser(description="Instagram follower analytics from your data export.")
    ap.add_argument("folder", nargs="?", default=".", help="folder containing followers_*.json and following.json")
    ap.add_argument("--data", default="instagram_analytics_history.json", help="snapshot history file")
    args = ap.parse_args()

    folder = Path(args.folder)
    fo, fo_files = collect(folder, "followers")
    fg, fg_files = collect(folder, "following")
    if not fo_files or not fg_files:
        sys.exit("Could not find followers_*.json and following.json. Request your Instagram data as JSON.")

    hist_path = Path(args.data)
    history = json.loads(hist_path.read_text()) if hist_path.exists() else []
    prev = history[-1] if history else None
    fs, gs = set(fo), set(fg)

    cur = {
        "notback": sorted(gs - fs),
        "fans": sorted(fs - gs),
        "mutual": sorted(fs & gs),
        "lost": sorted(set(prev["followers"]) - fs) if prev else [],
        "gained": sorted(fs - set(prev["followers"])) if prev else [],
        "has_prev": bool(prev),
    }

    snap = {"date": datetime.now().isoformat(timespec="seconds"), "followers": sorted(fs), "following": sorted(gs)}
    if not prev or prev["followers"] != snap["followers"] or prev["following"] != snap["following"]:
        history.append(snap)
        hist_path.write_text(json.dumps(history))

    out = Path(f"instagram_analytics_report_{datetime.now():%Y-%m-%d}.xlsx")
    build_report(out, fo, fg, cur, history)

    print("\nInstagram Analytics")
    print(f"  Followers            {len(fo):>7,}")
    print(f"  Following            {len(fg):>7,}")
    print(f"  Not following back   {len(cur['notback']):>7,}")
    print(f"  Lost followers       {len(cur['lost']) if prev else 'n/a':>7}")
    print(f"\nReport: {out}\nHistory: {hist_path} ({len(history)} snapshot(s))")


if __name__ == "__main__":
    main()
