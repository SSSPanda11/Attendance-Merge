# ME Check-in Consolidator

`checkin_consolidate.py` combines daily "MTD ME's Attendance Report" Excel or CSV files into one cumulative workbook. It creates a date-by-date check-in summary for each ME, daily totals, late-check-in counts, and vacant-day buckets.

## Requirements

- Python 3
- `pandas`
- `openpyxl`

Install the Python packages:

```powershell
py -m pip install pandas openpyxl
```

## Input Files

Place attendance reports in a folder and run the script. Supported file types are:

- `.xlsx`
- `.xlsm`
- `.xls`
- `.csv`

Each report must contain these columns:

| Column | Purpose |
|---|---|
| `ME Code` | Unique ME identifier |
| `Checkin Time` | Check-in time or `Absent (Not Checked In)` |
| `To Date` | Date represented by the report |

Optional detail columns are included when present:

- `Circle`
- `Region`
- `Cluster Name`
- `Territory`
- `House`
- `DH Code`
- `Agency`
- `User Changed Count`

`User Changed Count` is filled from the `ME` sheet in the date-wise MTD user-change reports. The script selects the latest report whose last date column is in the same attendance period and is not later than the latest attendance date. ME codes missing from that selected report receive `0`. If no matching report is available, the script prints a warning and leaves existing counts unchanged.

## Usage

Run from the script folder to use that folder as the input folder:

```powershell
py checkin_consolidate.py
```

Specify an input folder:

```powershell
py checkin_consolidate.py "E:\GP\Report\Attendance Merge\Reports"
```

Specify both an input folder and an output folder:

```powershell
py checkin_consolidate.py "E:\GP\Report\Attendance Merge\Reports" -o "E:\GP\Report\Attendance Merge\Report"
```

Specify a different folder for the date-wise user-change reports:

```powershell
py checkin_consolidate.py "E:\GP\Report\Attendance Merge\Reports" -o "E:\GP\Report\Attendance Merge\Report" --user-change-folder "E:\GP\Report\User Change Report\Report"
```

The user-change folder defaults to `E:\GP\Report\User Change Report\Report`.

Short option form:

```powershell
py checkin_consolidate.py "E:\GP\Report\Attendance Merge\Reports" --output "E:\GP\Report\Attendance Merge\Report"
```

Run `py checkin_consolidate.py --help` to view command-line help.

## Output

By default, the workbook is saved to:

```text
E:\GP\Report\Attendance Merge\Report
```

The output folder can be changed in this order:

1. Pass `-o` or `--output`.
2. Set `ATTENDANCE_OUTPUT_DIR`.
3. Change `OUTPUT_DIRECTORY` near the top of `checkin_consolidate.py`.

PowerShell environment variable example:

```powershell
$env:ATTENDANCE_OUTPUT_DIR = "E:\GP\Report\Attendance Merge\Report"
py checkin_consolidate.py
```

The generated filename includes the date range:

```text
ME_Checkin_Summary_MTD_YYYY-MM-DD_to_YYYY-MM-DD.xlsx
```

For example:

```text
ME_Checkin_Summary_MTD_2026-11-25_to_2026-12-10.xlsx
```

## Workbook Sheets

### Check-in Summary

The main sheet contains one row per ME and one column per report date. ME codes are sorted alphabetically (A-Z), case-insensitively.

Summary columns include:

- Days Checked In
- Days Late (after 9 AM)
- Absent Days (Not Checked In)
- Vacant Days (4+)
- `AB<3`
- `VD<=3-5`
- `VD<=5-7`
- `VD<=7-10`
- `VD>=10+`

Cell values indicate:

- A check-in time for the ME on that date
- `Absent (Not Checked In)` when no valid check-in time was reported
- A blank cell when no report row existed for that ME and date
- `New User Assigned - <check-in time>` after 4 or more consecutive absence days when the ME checks in again

Check-ins after 9:00 AM are highlighted as late. `LATE_AFTER` can be changed near the top of the script.

Fridays are excluded from absence totals and vacant-day streak calculations. Dates without a report row are also skipped. A valid check-in resets the absence streak.

Absence buckets are based on the longest consecutive absence streak:

- `AB<3`: 1-2 absence days
- `VD<=3-5`: 3-4 absence days
- `VD<=5-7`: 5-6 absence days
- `VD<=7-10`: 7-9 absence days
- `VD>=10+`: 10 or more absence days

If an ME has 4 or more consecutive absence days, those days contribute to `Vacant Days (4+)`. If the ME checks in on the next non-Friday report date, the streak resets and the check-in date is marked `New User Assigned` with the check-in time.

### Daily Summary

The second sheet contains a row for every date with:

- Total ME in Report
- Checked In
- Late (after 9 AM)
- Absent (Not Checked In)

## Historical Data

Existing workbooks whose names contain `_MTD_` are read from the selected output folder and merged with the current reports. The script extracts values from their `Check-in Summary` sheet.

When more than one source has the same ME code and date:

1. Input files are sorted by modification time.
2. The newest file is used for that ME/date pair.
3. Existing history is retained unless the latest reports replace a value.

The script excludes the requested output workbook and generated `_MTD_` workbooks from being treated as new input files.
