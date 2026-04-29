import random
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

def generate_metrics():
    LO = 510
    BR = -15 + random.randint(-7, 0)
    LU = -45 + random.randint(-5, 0)
    WU = -5 + random.randint(-20, 0)
    OF = LU + BR + WU
    OQ = LO + OF
    for _ in range(1000):
        CA = random.randint(10, 30)
        TT = sum(random.randint(2, 15) for _ in range(CA))
        if TT < OQ:
            break
    else:
        CA = random.randint(5, 10)
        TT = min(sum(random.randint(2, 8) for _ in range(CA)), OQ - 1)
    return {
        "LO": LO, "BR": BR, "LU": LU, "WU": WU,
        "OF": OF, "OQ": OQ, "CA": CA, "TT": TT
    }

def get_all_dates(start: date, end: date):
    """Return every calendar date from start to end inclusive."""
    days = []
    current = start
    while current <= end:
        days.append(current)
        current += timedelta(days=1)
    return days

def print_metrics(agent_label, day_date, m):
    print(f"\n  Agent: {agent_label}  |  {day_date.strftime('%m/%d/%Y')}")
    print("  " + "-" * 50)
    print(f"  {'LO (Logged In)':<20} {m['LO']} min")
    print(f"  {'BR (Break)':<20} {abs(m['BR'])} min")
    print(f"  {'LU (Lunch)':<20} {abs(m['LU'])} min")
    print(f"  {'WU (Wrapup)':<20} {abs(m['WU'])} min")
    print(f"  {'OF (Off Queue)':<20} {abs(m['OF'])} min")
    print(f"  {'OQ (On Queue)':<20} {m['OQ']} min")
    print(f"  {'CA (Calls)':<20} {m['CA']} calls")
    print(f"  {'TT (Talk Time)':<20} {m['TT']} min")

def export_to_excel(all_agent_data, filename="call_center_export.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Agent Metrics"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", start_color="1F4E79")
    alt_fill = PatternFill("solid", start_color="D6E4F0")
    weekend_fill = PatternFill("solid", start_color="D9D9D9")

    headers = ["Agent", "Date", "LO (min)", "BR (min)", "LU (min)",
               "WU (min)", "OF (min)", "OQ (min)", "Calls", "Talk Time (min)"]

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[1].height = 22

    row = 2
    for agent_rows in all_agent_data:
        fill_toggle = False
        for entry in agent_rows:
            is_weekend = entry.get("weekend", False)
            if is_weekend:
                values = [entry["agent"], entry["date"], "", "", "", "", "", "", "", ""]
            else:
                values = [
                    entry["agent"], entry["date"],
                    entry["LO"], abs(entry["BR"]), abs(entry["LU"]),
                    abs(entry["WU"]), abs(entry["OF"]),
                    entry["OQ"], entry["CA"], entry["TT"]
                ]
            for col, val in enumerate(values, 1):
                cell = ws.cell(row=row, column=col, value=val)
                cell.border = border
                cell.alignment = center
                if is_weekend:
                    cell.font = Font(name="Arial", size=10, italic=True, color="888888")
                    cell.fill = weekend_fill
                else:
                    cell.font = Font(name="Arial", size=10)
                    if fill_toggle:
                        cell.fill = alt_fill
            if not is_weekend:
                fill_toggle = not fill_toggle
            row += 1
        row += 1

    col_widths = [18, 14, 10, 10, 10, 10, 10, 10, 8, 16]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"

    path = os.path.join("/home/dom/Documents", filename)
    wb.save(path)
    return path

if __name__ == "__main__":
    start = date(2025, 12, 1)
    end   = date(2025, 12, 15)
    all_dates = get_all_dates(start, end)
    all_agent_data = []

    while True:
        agent_label = input("\nEnter Agent name/ID (e.g. John Smith): ").strip()

        print(f"\n{'='*55}")
        print(f"  {agent_label}  |  Schedule: Monday - Friday")
        print(f"{'='*55}")

        agent_rows = []
        for day_date in all_dates:
            if day_date.weekday() < 5:
                m = generate_metrics()
                print_metrics(agent_label, day_date, m)
                agent_rows.append({
                    "agent": agent_label,
                    "date": day_date.strftime("%m/%d/%Y"),
                    **m
                })
            else:
                print(f"\n  Agent: {agent_label}  |  {day_date.strftime('%m/%d/%Y')}  |  (Weekend)")
                agent_rows.append({
                    "agent": agent_label,
                    "date": day_date.strftime("%m/%d/%Y"),
                    "weekend": True
                })

        all_agent_data.append(agent_rows)
        print(f"\n{'='*55}\n")

        again = input("Run another agent? (y/n): ").strip().lower()
        if again != 'y':
            export = input("Export to Excel? (y/n): ").strip().lower()
            if export == 'y':
                filename = input("Filename (no extension, press Enter for default): ").strip()
                filename = (filename or "call_center_export") + ".xlsx"
                path = export_to_excel(all_agent_data, filename)
                print(f"\nExported to: {path}")
            print("Done.")
            break