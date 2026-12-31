#!/usr/bin/env python3
"""
ME Check-in Consolidator
------------------------
Place multiple "MTD ME's Attendance Report" files in a folder. This script
reads them and creates an Excel workbook:

    One row per ME code | details (Circle, Region, ...) | check-in time by date

The check-in time is matched to the date in the report's "To Date" column.

Use:
    python checkin_consolidate.py                       # use the script folder
    python checkin_consolidate.py "D:\\Reports"         # choose an input folder
    python checkin_consolidate.py "D:\\Reports" -o "D:\\Output"

Requirements:
    pip install pandas openpyxl

Output directory priority:
    1. -o / --output
    2. ATTENDANCE_OUTPUT_DIR environment variable
    3. OUTPUT_DIRECTORY below
"""

import argparse
import datetime as dt
import os
import sys
from pathlib import Path
from typing import Dict, Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# Settings
# ----------------------------------------------------------------------------
# Set your output folder path here.
OUTPUT_DIRECTORY = Path(r"E:\GP\Report\Attendance Merge\Report")
DEFAULT_OUTPUT_DIR = Path(os.environ.get("ATTENDANCE_OUTPUT_DIR", OUTPUT_DIRECTORY))
DEFAULT_USER_CHANGE_DIR = Path(__file__).resolve().parents[2] / "User Change Report" / "Report"
OUTPUT_NAME = "ME_Checkin_Summary.xlsx"
LATE_AFTER = dt.time(9, 0, 0)          # Check-ins after 9:00 AM are late
NOT_CHECKED_TEXT = "Absent (Not Checked In)"
USER_CHANGED_COL = "User Changed Count"
USER_CHANGE_COUNT_SOURCE_COL = "Number Of Users Changed"
DETAIL_COLS = [                        # Details shown beside the ME code
    "Circle", "Region", "Cluster Name", "Territory",
    "House", "DH Code", "Agency", USER_CHANGED_COL,
]
KEY_COL = "ME Code"
TIME_COL = "Checkin Time"

# Vacant-day buckets based on the longest consecutive absence streak.
# Only the matching bucket is marked Yes; all other buckets are marked No.
# (header, inclusive minimum, exclusive maximum; None means no upper limit)
VD_BUCKETS = [
    ("AB<3",     1, 3),      # 1-2 days
    ("VD<=3-5",  3, 5),      # 3-4 days
    ("VD<=5-7",  5, 7),      # 5-6 days
    ("VD<=7-10", 7, 10),     # 7-9 days
    ("VD>=10+",  10, None),  # 10 days or more
]
TO_DATE_COL = "To Date"
FONT = "Arial"

# ----------------------------------------------------------------------------
# Read files
# ----------------------------------------------------------------------------

def read_one(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path, dtype=str)
    else:
        df = pd.read_excel(path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    needed = [KEY_COL, TIME_COL, TO_DATE_COL]
    missing = [c for c in needed if c not in df.columns]
    if missing:
        raise ValueError(f"column missing: {missing}")
    for c in df.columns:
        df[c] = df[c].astype(str).str.strip().replace({"nan": ""})
    df["_to_date"] = pd.to_datetime(df[TO_DATE_COL], errors="coerce").dt.date
    df["_src_mtime"] = path.stat().st_mtime
    return df


def load_folder(folder: Path, out_path: Path) -> pd.DataFrame:
    out_resolved = out_path.resolve()
    files = sorted(
        p for p in folder.iterdir()
        if p.is_file()
        and p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv")
        and not p.name.startswith("~$")
        and p.resolve() != out_resolved
        and not (
            p.parent.resolve() == out_resolved.parent
            and p.suffix.lower() == out_resolved.suffix.lower()
            and p.stem.startswith(f"{out_resolved.stem}_MTD_")
        )
    )
    if not files:
        sys.exit(f"No Excel or CSV files found in folder: {folder}")

    frames = []
    for f in files:
        try:
            df = read_one(f)
        except Exception as e:  # noqa: BLE001
            print(f"  [SKIP] {f.name}: {e}")
            continue
        dates = sorted({d for d in df["_to_date"].dropna()})
        print(f"  [OK]   {f.name}  |  To Date: "
              f"{', '.join(d.isoformat() for d in dates) or '??'}  ({len(df)} rows)")
        frames.append(df)

    if not frames:
        sys.exit("No input files could be read.")
    all_df = pd.concat(frames, ignore_index=True)
    all_df = all_df.dropna(subset=["_to_date"])
    all_df = all_df[all_df[KEY_COL] != ""]

    # If multiple files have the same To Date, keep the newest file.
    all_df = all_df.sort_values("_src_mtime")
    all_df = all_df.drop_duplicates(subset=[KEY_COL, "_to_date"], keep="last")
    return all_df


def load_existing_history(output_dir: Path) -> pd.DataFrame:
    """Read cumulative date columns from existing MTD summary workbooks."""
    candidates = sorted(
        (
            p for p in output_dir.iterdir()
            if p.is_file()
            and p.suffix.lower() in (".xlsx", ".xlsm")
            and not p.name.startswith("~$")
            and "_MTD_" in p.stem
        ),
        key=lambda p: p.stat().st_mtime,
    )

    frames = []
    for path in candidates:
        try:
            df = pd.read_excel(path, sheet_name="Check-in Summary", dtype=str)
        except Exception as e:
            print(f"  [SKIP] Existing workbook {path.name}: {e}")
            continue

        df.columns = [str(c).strip() for c in df.columns]
        if KEY_COL not in df.columns:
            continue

        date_columns = []
        for col in df.columns:
            if isinstance(col, (dt.datetime, pd.Timestamp)):
                date_columns.append((col, pd.Timestamp(col).date()))
            elif isinstance(col, dt.date):
                date_columns.append((col, col))
            else:
                parsed = pd.to_datetime(col, errors="coerce")
                if not pd.isna(parsed):
                    date_columns.append((col, parsed.date()))

        detail_cols = [c for c in DETAIL_COLS if c in df.columns]
        rows = []
        for _, record in df.iterrows():
            me = "" if pd.isna(record.get(KEY_COL)) else str(record[KEY_COL]).strip()
            if not me:
                continue
            detail = {c: record[c] for c in detail_cols if c in record}
            for col, date_value in date_columns:
                raw = record[col]
                if pd.isna(raw) or str(raw).strip() == "":
                    continue
                rows.append({
                    KEY_COL: me,
                    TIME_COL: str(raw).strip(),
                    "_to_date": date_value,
                    "_src_mtime": path.stat().st_mtime,
                    **detail,
                })

        if rows:
            frames.append(pd.DataFrame(rows))

    if not frames:
        return pd.DataFrame()

    history = pd.concat(frames, ignore_index=True)
    history = history.drop_duplicates(
        subset=[KEY_COL, "_to_date"],
        keep="last",
    )
    return history


def attendance_period(date_value):
    """Return (start, end) for the 25th-to-24th attendance period."""
    if not isinstance(date_value, dt.date):
        date_value = pd.Timestamp(date_value).date()
    if date_value.day >= 25:
        start = date_value.replace(day=25)
        if date_value.month == 12:
            end = dt.date(date_value.year + 1, 1, 24)
        else:
            end = dt.date(date_value.year, date_value.month + 1, 24)
    else:
        if date_value.month == 1:
            start = dt.date(date_value.year - 1, 12, 25)
        else:
            start = dt.date(date_value.year, date_value.month - 1, 25)
        end = date_value.replace(day=24)
    return start, end


def period_key(date_value):
    return attendance_period(date_value)[0]


def load_user_changed_counts(
    folder: Path,
    start_date: dt.date,
    as_of_date: dt.date,
) -> Optional[Dict[str, int]]:
    """Load counts from the latest matching MTD user-change report."""
    if not folder.is_dir():
        print(f"  [WARN] User-change report folder not found: {folder}")
        return None

    candidates = []
    for path in folder.iterdir():
        if (
            not path.is_file()
            or path.suffix.lower() not in (".xlsx", ".xlsm", ".xls")
            or path.name.startswith("~$")
        ):
            continue
        try:
            df = pd.read_excel(path, sheet_name="ME", dtype=str)
        except Exception as e:  # noqa: BLE001
            print(f"  [SKIP] User-change report {path.name}: {e}")
            continue

        df.columns = [" ".join(str(c).split()) for c in df.columns]
        required = [KEY_COL, USER_CHANGE_COUNT_SOURCE_COL]
        missing = [col for col in required if col not in df.columns]
        if missing:
            print(f"  [SKIP] User-change report {path.name}: column missing: {missing}")
            continue

        report_dates = []
        for col in df.columns:
            parsed = pd.to_datetime(col, errors="coerce")
            if pd.isna(parsed):
                continue
            report_date = parsed.date()
            if period_key(report_date) == start_date:
                report_dates.append(report_date)
        if report_dates and max(report_dates) <= as_of_date:
            candidates.append((max(report_dates), path.stat().st_mtime, path, df))

    if not candidates:
        print(
            f"  [WARN] No user-change report found for "
            f"{start_date:%Y-%m-%d} through {as_of_date:%Y-%m-%d}; "
            "existing counts are unchanged."
        )
        return None

    report_date, _, path, df = max(candidates, key=lambda item: (item[0], item[1]))
    counts = {}
    for _, record in df.iterrows():
        me = "" if pd.isna(record[KEY_COL]) else str(record[KEY_COL]).strip()
        if not me:
            continue
        raw_count = record[USER_CHANGE_COUNT_SOURCE_COL]
        count = pd.to_numeric(raw_count, errors="coerce")
        if pd.isna(count):
            if pd.isna(raw_count) or str(raw_count).strip() == "":
                count = 0
            else:
                raise ValueError(
                    f"Invalid {USER_CHANGE_COUNT_SOURCE_COL} for {me} "
                    f"in {path.name}: {raw_count!r}"
                )
        if count < 0 or int(count) != count:
            raise ValueError(
                f"Invalid {USER_CHANGE_COUNT_SOURCE_COL} for {me} "
                f"in {path.name}: {raw_count!r}"
            )
        if me in counts:
            raise ValueError(f"Duplicate ME Code {me!r} in {path.name}")
        counts[me] = int(count)

    print(f"  [USER CHANGE] Using {path.name} through {report_date:%Y-%m-%d}")
    return counts


def parse_time(value):
    """Convert text or Excel time values to datetime.time.

    'Absent (Not Checked In)', blank, and invalid values -> None.
    """
    if value is None or pd.isna(value):
        return None
    if isinstance(value, dt.time):
        return value
    if isinstance(value, dt.datetime):
        return value.time()
    if isinstance(value, pd.Timestamp):
        return value.time()

    text = str(value).strip()
    if not text or text.lower().startswith("not"):
        return None

    try:
        numeric = float(text)
        if 0 <= numeric < 1:
            total_seconds = round(numeric * 24 * 60 * 60)
            hours, remainder = divmod(total_seconds, 60 * 60)
            minutes, seconds = divmod(remainder, 60)
            return dt.time(hours % 24, minutes, seconds)
    except (TypeError, ValueError):
        pass

    for fmt in ("%I:%M:%S %p", "%I:%M %p", "%H:%M:%S", "%H:%M"):
        try:
            return dt.datetime.strptime(text, fmt).time()
        except ValueError:
            pass
    return None


def is_friday(date_value):
    return date_value.weekday() == 4


def vacant_streaks(me, dates, lookup):
    """Return consecutive absence streaks for one ME.

    Fridays and dates without a report are skipped without breaking a streak.
    """
    runs, cur = [], 0
    for d in dates:
        if is_friday(d):
            continue
        raw = lookup.get((me, d))
        if raw is None:
            continue
        if parse_time(raw) is None:
            cur += 1
        else:
            if cur:
                runs.append(cur)
            cur = 0
    if cur:
        runs.append(cur)
    return runs

# ----------------------------------------------------------------------------
# Build workbook
# ----------------------------------------------------------------------------

def build_workbook(all_df: pd.DataFrame, out_path: Path):
    dates = sorted(all_df["_to_date"].unique())
    detail_cols = [c for c in DETAIL_COLS if c in all_df.columns]

    # Get each ME's details from its latest report row.
    latest = (all_df.sort_values("_to_date")
              .drop_duplicates(KEY_COL, keep="last")
              .set_index(KEY_COL))
    # (To Date, ME) -> time text
    lookup = {(r[KEY_COL], r["_to_date"]): r[TIME_COL] for _, r in all_df.iterrows()}

    me_list = sorted(latest.index, key=lambda x: str(x).strip().casefold())

    wb = Workbook()
    ws = wb.active
    ws.title = "Check-in Summary"

    hdr_fill = PatternFill("solid", fgColor="1F3864")
    hdr_font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    friday_hdr_fill = PatternFill("solid", fgColor="F4B6B6")
    friday_hdr_font = Font(name=FONT, bold=True, color="9C0006", size=10)
    base_font = Font(name=FONT, size=10)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    late_fill = PatternFill("solid", fgColor="FFE699")      # After 9:00 AM
    absent_fill = PatternFill("solid", fgColor="F4B6B6")    # check-in kore nai
    center = Alignment(horizontal="center", vertical="center")

    # ---- headers
    headers = [KEY_COL] + detail_cols
    first_date_col = len(headers) + 1
    for d in dates:
        headers.append(d)  # date object, formatted below
    summary_heads = ["Days Checked In", "Days Late (after 9 AM)",
                     "Absent Days (Not Checked In)"]
    headers += summary_heads
    headers += ["Vacant Days (4+)"]
    headers += [b[0] for b in VD_BUCKETS]

    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=ci, value=h)
        if isinstance(h, dt.date) and is_friday(h):
            c.font, c.fill, c.border = friday_hdr_font, friday_hdr_fill, border
        else:
            c.font, c.fill, c.border = hdr_font, hdr_fill, border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if isinstance(h, dt.date):
            c.number_format = "DD-MMM-YY"
    ws.row_dimensions[1].height = 32

    last_date_col = first_date_col + len(dates) - 1
    s1, s2, s3 = (last_date_col + 1, last_date_col + 2, last_date_col + 3)
    s4 = s3 + 1                       # Vacant Days (4+)
    s_last = s4 + len(VD_BUCKETS)     # last VD bucket column

    # ---- rows
    for ri, me in enumerate(me_list, start=2):
        ws.cell(row=ri, column=1, value=me)
        for j, col in enumerate(detail_cols, start=2):
            value = latest.loc[me, col]
            if col == USER_CHANGED_COL:
                count = pd.to_numeric(value, errors="coerce")
                value = None if pd.isna(count) else int(count)
            ws.cell(row=ri, column=j, value=value)

        absence_streak = 0
        for k, d in enumerate(dates):
            col = first_date_col + k
            cell = ws.cell(row=ri, column=col)
            raw = lookup.get((me, d))
            if raw is None:
                cell.value = None                      # No report row for this ME and date
            else:
                t = parse_time(raw)
                if t is None:
                    cell.value = NOT_CHECKED_TEXT
                    if not is_friday(d):
                        absence_streak += 1
                        cell.fill = absent_fill
                else:
                    if not is_friday(d) and absence_streak >= 4:
                        cell.value = f"New User Assigned - {t.strftime('%I:%M:%S %p')}"
                    else:
                        cell.value = t
                        cell.number_format = "hh:mm:ss AM/PM"
                    if not is_friday(d):
                        absence_streak = 0
                    if t > LATE_AFTER:
                        cell.fill = late_fill
            cell.alignment = center
        me_times = []
        not_checked = 0
        for d in dates:
            if is_friday(d):
                continue
            raw = lookup.get((me, d))
            if raw is None:
                continue
            t = parse_time(raw)
            if t is None:
                not_checked += 1
            else:
                me_times.append(t)
        ws.cell(row=ri, column=s1, value=len(me_times))
        ws.cell(row=ri, column=s2,
                value=sum(1 for t in me_times if t > LATE_AFTER))
        runs = vacant_streaks(me, dates, lookup)
        ws.cell(row=ri, column=s3, value=not_checked)
        ws.cell(row=ri, column=s4,
                value=sum(run for run in runs if run >= 4))

        # ---- Absent/vacant-day buckets (only one bucket can be Yes)
        longest = max(runs) if runs else 0
        for bi, (_, lo, hi) in enumerate(VD_BUCKETS):
            in_slab = longest >= lo and (hi is None or longest < hi)
            ws.cell(row=ri, column=s4 + 1 + bi,
                    value="Yes" if in_slab else "No")

        for ci in range(1, s_last + 1):
            c = ws.cell(row=ri, column=ci)
            c.font = base_font
            c.border = border
            if ci >= s1:
                c.alignment = center

    last_row = len(me_list) + 1

    # ---- widths / freeze / filter
    widths = {1: 11}
    for j, col in enumerate(detail_cols, start=2):
        widths[j] = {"Circle": 14, "Region": 20, "Cluster Name": 28,
                     "Territory": 26, "House": 34, "DH Code": 13,
                     "Agency": 10, USER_CHANGED_COL: 20}.get(col, 16)
    for ci in range(1, s_last + 1):
        ws.column_dimensions[get_column_letter(ci)].width = widths.get(
            ci, 16 if first_date_col <= ci <= last_date_col else 15)
    ws.auto_filter.ref = f"A1:{get_column_letter(s_last)}{last_row}"

    # ---- legend
    lg = last_row + 2
    ws.cell(row=lg, column=1, value="Legend:").font = Font(name=FONT, bold=True, size=10)
    a = ws.cell(row=lg + 1, column=1, value="Late")
    a.fill = late_fill
    ws.cell(row=lg + 1, column=2, value="Check-in after 9:00 AM").font = base_font
    b = ws.cell(row=lg + 2, column=1, value="Absent")
    b.fill = absent_fill
    ws.cell(row=lg + 2, column=2, value="Absent (Not Checked In)").font = base_font
    ws.cell(row=lg + 3, column=2,
            value="Blank cell = no report row was available for this ME on that date").font = base_font
    ws.cell(row=lg + 4, column=2,
            value="AB/VD columns show the longest consecutive absence streak. Only one bucket is Yes; Fridays and dates without reports are skipped.").font = base_font
    ws.cell(row=lg + 5, column=2,
            value="Fridays are excluded from absence counts and streaks.").font = base_font
    for r in (lg + 1, lg + 2):
        ws.cell(row=r, column=1).font = base_font

    # ---- Daily summary sheet
    ds = wb.create_sheet("Daily Summary")
    heads = ["Date", "Total ME in Report", "Checked In", "Late (after 9 AM)",
             "Absent (Not Checked In)"]
    for ci, h in enumerate(heads, start=1):
        c = ds.cell(row=1, column=ci, value=h)
        c.font, c.fill, c.border = hdr_font, hdr_fill, border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ds.row_dimensions[1].height = 30
    for k, d in enumerate(dates):
        r = k + 2
        ds.cell(row=r, column=1, value=d).number_format = "DD-MMM-YYYY"
        checked = 0
        late = 0
        not_checked = 0
        in_report = 0
        for me in me_list:
            raw = lookup.get((me, d))
            if raw is None:
                continue
            in_report += 1
            t = parse_time(raw)
            if t is None:
                if not is_friday(d):
                    not_checked += 1
            else:
                checked += 1
                if t > LATE_AFTER:
                    late += 1
        ds.cell(row=r, column=3, value=checked)
        ds.cell(row=r, column=4, value=late)
        ds.cell(row=r, column=5, value=not_checked)
        ds.cell(row=r, column=2, value=in_report)
        for ci in range(1, 6):
            c = ds.cell(row=r, column=ci)
            c.font, c.border = base_font, border
            c.alignment = center
    for ci, w in enumerate([14, 18, 14, 18, 16], start=1):
        ds.column_dimensions[get_column_letter(ci)].width = w

    wb.save(out_path)
    return len(me_list), len(dates)


def main():
    ap = argparse.ArgumentParser(description="ME check-in consolidator")
    ap.add_argument("folder", nargs="?", default=None,
                    help="Folder containing the report files (default: script folder)")
    ap.add_argument(
        "-o", "--output", type=Path, default=DEFAULT_OUTPUT_DIR,
        help=f"Output parent folder (default: {DEFAULT_OUTPUT_DIR})",
    )
    ap.add_argument(
        "--user-change-folder", type=Path, default=DEFAULT_USER_CHANGE_DIR,
        help=f"Folder containing MTD user-change reports (default: {DEFAULT_USER_CHANGE_DIR})",
    )
    args = ap.parse_args()

    if args.folder:
        folder = Path(args.folder).expanduser().resolve()
    else:
        folder = Path(__file__).resolve().parent
    if not folder.is_dir():
        sys.exit(f"Input folder does not exist: {folder}")

    print(f"Input folder: {folder}\nReading report files...")
    output_dir = args.output.expanduser().resolve()
    requested_out_path = output_dir / OUTPUT_NAME
    requested_out_path.parent.mkdir(parents=True, exist_ok=True)
    all_df = load_folder(folder, requested_out_path)
    history_df = load_existing_history(output_dir)
    input_df = all_df
    input_period_keys = sorted({
        period_key(date_value) for date_value in input_df["_to_date"].dropna()
    })
    if not input_period_keys:
        sys.exit("No valid dates were found in the reports.")

    for start_date in input_period_keys:
        end_date = attendance_period(start_date)[1]
        period_df = input_df[
            input_df["_to_date"].map(period_key).eq(start_date)
        ].copy()

        if not history_df.empty:
            history_period_df = history_df[
                history_df["_to_date"].map(period_key).eq(start_date)
            ].copy()
            if not history_period_df.empty:
                print(f"  [MERGE] Preserving previous dates for "
                      f"{start_date:%Y-%m-%d}_to_{end_date:%Y-%m-%d}")
                period_df = pd.concat(
                    [history_period_df, period_df],
                    ignore_index=True,
                )
                period_df = period_df.drop_duplicates(
                    subset=[KEY_COL, "_to_date"],
                    keep="last",
                )

        as_of_date = max(period_df["_to_date"].dropna())
        user_counts = load_user_changed_counts(
            args.user_change_folder.expanduser().resolve(),
            start_date,
            as_of_date,
        )
        if user_counts is not None:
            period_df[USER_CHANGED_COL] = (
                period_df[KEY_COL].astype(str).str.strip().map(user_counts)
                .fillna(0).astype(int)
            )

        out_path = requested_out_path.with_name(
            f"{requested_out_path.stem}_MTD_"
            f"{start_date:%Y-%m-%d}_to_{end_date:%Y-%m-%d}"
            f"{requested_out_path.suffix}"
        )
        n_me, n_days = build_workbook(period_df, out_path)
        print(f"\nComplete: {n_me} MEs across {n_days} dates")
        print(f"Saved workbook: {out_path}")


if __name__ == "__main__":
    main()
