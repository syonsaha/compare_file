import argparse
import csv
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PINK = PatternFill(start_color="FFFFC0CB", end_color="FFFFC0CB", fill_type="solid")
HEADER_FILL = PatternFill(start_color="FFD9D9D9", end_color="FFD9D9D9", fill_type="solid")
SPACER_FILL = PatternFill(start_color="FF404040", end_color="FF404040", fill_type="solid")
HEADER_FONT = Font(name="Arial", bold=True, size=11)
BODY_FONT = Font(name="Arial", size=10)
CENTER = Alignment(horizontal="center", vertical="center")


def normalize_color(color):
    """Normalize an openpyxl Color to an 8-char ARGB hex string, or None."""
    if color is None:
        return None
    t = getattr(color, "type", None)
    if t == "rgb":
        rgb = color.rgb
        if isinstance(rgb, str):
            return rgb.upper()
        return None
    if t == "theme":
        return f"THEME:{color.theme}:{color.tint or 0:.4f}"
    if t == "indexed":
        return f"IDX:{color.indexed}"
    return None


def _norm(value, default=None):
    return default if value is None else value


def font_signature(font):
    return (
        _norm(font.name, "Calibri"),
        _norm(font.size, 11),
        bool(font.bold),
        bool(font.italic),
        _norm(font.underline, "none"),
        bool(font.strike),
        normalize_color(font.color),
    )


def fill_signature(fill):
    if fill is None:
        return None
    return (
        getattr(fill, "patternType", None),
        normalize_color(getattr(fill, "fgColor", None)),
        normalize_color(getattr(fill, "bgColor", None)),
    )


def load_csv_workbook(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    with open(path, newline="", encoding="utf-8") as csvfile:
        reader = csv.reader(csvfile)
        for row_idx, row in enumerate(reader, start=1):
            for col_idx, value in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)
    return wb


def border_signature(border):
    sides = ("left", "right", "top", "bottom")
    return tuple(
        (
            getattr(getattr(border, side), "style", None),
            normalize_color(getattr(getattr(border, side), "color", None)),
        )
        for side in sides
    )


def alignment_signature(alignment):
    return (
        alignment.horizontal,
        alignment.vertical,
        alignment.wrap_text,
        alignment.text_rotation,
        alignment.indent,
    )


def comment_text(cell):
    return cell.comment.text if cell.comment else None


def hyperlink_target(cell):
    return cell.hyperlink.target if cell.hyperlink else None


def is_numeric(value):
    try:
        float(value)
        return True
    except (ValueError, TypeError):
        return False


def diff_cell(c1, c2, merged1, merged2):
    changes = []
    v1, v2 = c1.value, c2.value
    if (v1 or "") != (v2 or "") and not (v1 in (None, "") and v2 in (None, "")):
        changes.append("value")
    elif v1 != v2:
        changes.append("value")

    f1 = font_signature(c1.font)
    f2 = font_signature(c2.font)
    if f1 != f2:
        names = [
            "font_name",
            "font_size",
            "bold",
            "italic",
            "underline",
            "strike",
            "font_color",
        ]
        for name, a, b in zip(names, f1, f2):
            if a != b:
                changes.append(name)

    if fill_signature(c1.fill) != fill_signature(c2.fill):
        changes.append("fill")
    if border_signature(c1.border) != border_signature(c2.border):
        changes.append("border")
    if alignment_signature(c1.alignment) != alignment_signature(c2.alignment):
        changes.append("alignment")
    if c1.number_format != c2.number_format:
        changes.append("number_format")
    if comment_text(c1) != comment_text(c2):
        changes.append("comment")
    if hyperlink_target(c1) != hyperlink_target(c2):
        changes.append("hyperlink")
    if merged1 != merged2:
        changes.append("merged")
    return changes


def merged_lookup(ws):
    out = {}
    for rng in ws.merged_cells.ranges:
        key = str(rng)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                out[(r, c)] = key
    return out


def cell_is_empty(cell):
    return cell is None or cell.value in (None, "")


def build_combined_sheet(ws_out, ws1, ws2, sheet_name):
    if ws1 is not None and ws2 is not None:
        max_row = max(ws1.max_row, ws2.max_row)
        max_col = max(ws1.max_column, ws2.max_column)
    elif ws1 is not None:
        max_row, max_col = ws1.max_row, ws1.max_column
    else:
        max_row, max_col = ws2.max_row, ws2.max_column

    max_row = max(max_row, 1)
    max_col = max(max_col, 1)

    merged1 = merged_lookup(ws1) if ws1 is not None else {}
    merged2 = merged_lookup(ws2) if ws2 is not None else {}

    spacer_col = max_col + 1
    right_start = max_col + 2
    status_col = right_start + max_col
    changes_col = status_col + 1

    ws_out.cell(row=1, column=1, value=f"FILE 1 — {sheet_name}")
    ws_out.cell(row=1, column=right_start, value=f"FILE 2 — {sheet_name}")
    ws_out.cell(row=1, column=status_col, value="Status")
    ws_out.cell(row=1, column=changes_col, value="Change Types")

    for col in (1, right_start, status_col, changes_col):
        cell = ws_out.cell(row=1, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER

    for c in range(1, max_col + 1):
        left_col = ws_out.cell(row=2, column=c, value=get_column_letter(c))
        right_col = ws_out.cell(row=2, column=right_start + c - 1, value=get_column_letter(c))
        left_col.font = HEADER_FONT
        left_col.fill = HEADER_FILL
        left_col.alignment = CENTER
        right_col.font = HEADER_FONT
        right_col.fill = HEADER_FILL
        right_col.alignment = CENTER

    for r in range(1, max_row + 3):
        ws_out.cell(row=r, column=spacer_col).fill = SPACER_FILL

    stats = {"compared": 0, "changed": 0, "only_1": 0, "only_2": 0, "value_diffs": 0, "numeric_diffs": 0, "diff_details": []}

    for r in range(1, max_row + 1):
        out_r = r + 2
        for c in range(1, max_col + 1):
            cell1 = ws1.cell(row=r, column=c) if ws1 is not None else None
            cell2 = ws2.cell(row=r, column=c) if ws2 is not None else None

            out_left = ws_out.cell(row=out_r, column=c, value=cell1.value if cell1 is not None else None)
            out_right = ws_out.cell(row=out_r, column=right_start + c - 1, value=cell2.value if cell2 is not None else None)
            out_left.font = BODY_FONT
            out_right.font = BODY_FONT

            empty1 = cell_is_empty(cell1)
            empty2 = cell_is_empty(cell2)
            if empty1 and empty2:
                continue

            stats["compared"] += 1

            if ws1 is None or empty1:
                status = "Only in File 2"
                stats["only_2"] += 1
                out_left.fill = PINK
                out_right.fill = PINK
            elif ws2 is None or empty2:
                status = "Only in File 1"
                stats["only_1"] += 1
                out_left.fill = PINK
                out_right.fill = PINK
            else:
                changes = diff_cell(cell1, cell2, merged1.get((r, c)), merged2.get((r, c)))
                if changes:
                    status = "Changed"
                    stats["changed"] += 1
                    out_left.fill = PINK
                    out_right.fill = PINK
                    ws_out.cell(row=out_r, column=changes_col, value=", ".join(sorted(set(changes)))).font = BODY_FONT
                    if "value" in changes:
                        stats["value_diffs"] += 1
                        if is_numeric(cell1.value) and is_numeric(cell2.value):
                            stats["numeric_diffs"] += 1
                    stats["diff_details"].append((f"{get_column_letter(c)}{r}", cell1.value, cell2.value, changes))
                else:
                    continue

            ws_out.cell(row=out_r, column=status_col, value=status).font = BODY_FONT

    for c in range(1, max_col + 1):
        ws_out.column_dimensions[get_column_letter(c)].width = 16
        ws_out.column_dimensions[get_column_letter(right_start + c - 1)].width = 16
    ws_out.column_dimensions[get_column_letter(spacer_col)].width = 2
    ws_out.column_dimensions[get_column_letter(status_col)].width = 16
    ws_out.column_dimensions[get_column_letter(changes_col)].width = 32
    ws_out.freeze_panes = ws_out.cell(row=3, column=1)
    return stats


def build_summary_sheet(ws, all_stats):
    headers = ["Sheet", "Cells Compared", "Changed", "Only in File 1", "Only in File 2", "Value Diff Type", "Status"]
    for idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER

    for row_idx, (name, stats) in enumerate(all_stats.items(), start=2):
        differ = stats["changed"] + stats["only_1"] + stats["only_2"]
        status = "Identical" if differ == 0 else f"{differ} differences"
        value_diff_type = "None"
        if stats["value_diffs"] > 0:
            if stats["numeric_diffs"] == stats["value_diffs"]:
                value_diff_type = "Numeric"
            else:
                value_diff_type = "Mixed"
        ws.cell(row=row_idx, column=1, value=name).font = BODY_FONT
        ws.cell(row=row_idx, column=2, value=stats["compared"]).font = BODY_FONT
        ws.cell(row=row_idx, column=3, value=stats["changed"]).font = BODY_FONT
        ws.cell(row=row_idx, column=4, value=stats["only_1"]).font = BODY_FONT
        ws.cell(row=row_idx, column=5, value=stats["only_2"]).font = BODY_FONT
        ws.cell(row=row_idx, column=6, value=value_diff_type).font = BODY_FONT
        ws.cell(row=row_idx, column=7, value=status).font = BODY_FONT
        if differ > 0:
            for col in range(1, 8):
                ws.cell(row=row_idx, column=col).fill = PINK

    ws.column_dimensions["A"].width = 28
    for col in "BCDEFG":
        ws.column_dimensions[col].width = 16
    ws.freeze_panes = "A2"


def build_details_sheet(ws, all_stats):
    headers = ["Sheet", "Cell", "File1 Value", "File2 Value", "Change Types"]
    for idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER

    row_idx = 2
    for name, stats in all_stats.items():
        for cell_ref, val1, val2, changes in stats["diff_details"]:
            ws.cell(row=row_idx, column=1, value=name).font = BODY_FONT
            ws.cell(row=row_idx, column=2, value=cell_ref).font = BODY_FONT
            ws.cell(row=row_idx, column=3, value=str(val1)).font = BODY_FONT
            ws.cell(row=row_idx, column=4, value=str(val2)).font = BODY_FONT
            ws.cell(row=row_idx, column=5, value=", ".join(sorted(set(changes)))).font = BODY_FONT
            row_idx += 1

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 32
    ws.freeze_panes = "A2"


def main():
    parser = argparse.ArgumentParser(description="Compare two .xlsx files and produce a side-by-side diff.")
    parser.add_argument("file1", help="Path to first .xlsx file")
    parser.add_argument("file2", help="Path to second .xlsx file")
    parser.add_argument("output", help="Path for diff output .xlsx")
    args = parser.parse_args()

    p1, p2, po = Path(args.file1), Path(args.file2), Path(args.output)
    for p in (p1, p2):
        if not p.exists():
            print(f"ERROR: file not found: {p}", file=sys.stderr)
            sys.exit(1)
        if p.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
            print(f"ERROR: only .xlsx / .xlsm / .csv supported, got: {p}", file=sys.stderr)
            sys.exit(1)

    try:
        wb1 = load_csv_workbook(p1) if p1.suffix.lower() == ".csv" else load_workbook(p1, data_only=False)
        wb2 = load_csv_workbook(p2) if p2.suffix.lower() == ".csv" else load_workbook(p2, data_only=False)
    except Exception as e:
        print(f"ERROR: failed to load workbooks: {e}", file=sys.stderr)
        sys.exit(1)

    wb_out = Workbook()
    wb_out.remove(wb_out.active)
    summary_ws = wb_out.create_sheet("_Diff_Summary")

    all_sheets = list(dict.fromkeys(list(wb1.sheetnames) + list(wb2.sheetnames)))
    all_stats = {}

    for name in all_sheets:
        ws1 = wb1[name] if name in wb1.sheetnames else None
        ws2 = wb2[name] if name in wb2.sheetnames else None
        out_name = name[:31]
        ws_out = wb_out.create_sheet(out_name)
        stats = build_combined_sheet(ws_out, ws1, ws2, name)
        all_stats[name] = stats
        differ = stats["changed"] + stats["only_1"] + stats["only_2"]
        print(
            f"Sheet '{name}': {stats['compared']} cells compared, "
            f"{differ} differences "
            f"(changed={stats['changed']}, only-in-1={stats['only_1']}, only-in-2={stats['only_2']})"
        )

    build_summary_sheet(summary_ws, all_stats)
    details_ws = wb_out.create_sheet("Difference_Details")
    build_details_sheet(details_ws, all_stats)
    wb_out.save(po)
    print(f"\nDiff written to: {po}")


if __name__ == "__main__":
    main()
