"""Extract East Asian immigration data from Table 2 of LPR_fy2022.xlsx."""

from pathlib import Path
import openpyxl
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


SOURCE_FILE = Path("LPR_fy2022.xlsx")
OUTPUT_FILE = Path("東亞移民.xlsx")

# Mapping of raw Table 2 labels (stripped) to clean display names
EAST_ASIA_COUNTRIES = {
    "China": "China",
    "Hong Kong": "Hong Kong",
    "Japan": "Japan",
    "Korea13": "Korea (North & South)",
    "Taiwan": "Taiwan",
}


def load_table2_east_asia(source_path: Path) -> tuple[list[str], pd.DataFrame]:
    """Read Table 2 and extract East Asian countries, East Asia total, and All Immigrants total."""
    wb = openpyxl.load_workbook(source_path, read_only=True, data_only=True)
    ws = wb["Table 2"]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # Row 6 (index 5) holds column headers: first cell is region/country label, rest are time periods
    raw_headers = rows[5]
    time_cols = [str(col) for col in raw_headers[1:] if col is not None]
    num_time_cols = len(time_cols)

    records = {}
    all_total = None

    for row in rows[6:]:
        label = row[0]
        if not isinstance(label, str):
            continue
        clean_label = label.strip()
        values = [int(v) if v is not None else 0 for v in row[1 : 1 + num_time_cols]]

        if clean_label == "Total" and all_total is None:
            all_total = values
        elif clean_label in EAST_ASIA_COUNTRIES:
            records[EAST_ASIA_COUNTRIES[clean_label]] = values

    if all_total is None:
        raise ValueError("Could not find 'Total' row in Table 2.")

    ordered_names = list(EAST_ASIA_COUNTRIES.values())
    df = pd.DataFrame([records[name] for name in ordered_names], index=ordered_names, columns=time_cols)

    # Append the two required summary rows
    df.loc["東亞移民總和"] = df.sum(axis=0)
    df.loc["全體移民總和"] = all_total
    df.index.name = "國家 / 類別"

    return time_cols, df


def export_to_excel(df: pd.DataFrame, output_path: Path) -> None:
    """Write the East Asian immigration table, chart, and notes to an Excel workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "東亞移民"

    # Write header row (X-axis: time periods)
    headers = [df.index.name] + list(df.columns)
    ws.append(headers)

    # Write data rows (Y-axis: countries + 2 summary rows)
    for idx_label, row_values in df.iterrows():
        ws.append([idx_label] + row_values.tolist())

    # Styling definitions
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11)
    ea_total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    all_total_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    bold_font = Font(name="Calibri", size=11, bold=True)
    thin_side = Side(border_style="thin", color="BFBFBF")
    top_thick_bottom_double = Border(
        top=Side(border_style="thin", color="808080"),
        bottom=Side(border_style="double", color="404040"),
        left=thin_side,
        right=thin_side,
    )
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    max_row = ws.max_row
    max_col = ws.max_column

    # Format header row
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border

    # Format data rows
    for row_idx in range(2, max_row + 1):
        is_ea_total = row_idx == max_row - 1
        is_all_total = row_idx == max_row
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = bold_font if (is_ea_total or is_all_total) else body_font
            cell.border = top_thick_bottom_double if is_all_total else cell_border

            if is_ea_total:
                cell.fill = ea_total_fill
            elif is_all_total:
                cell.fill = all_total_fill

            if col_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # Auto-fit column widths
    ws.column_dimensions["A"].width = 24
    for col_idx in range(2, max_col + 1):
        col_letter = get_column_letter(col_idx)
        header_len = len(str(ws.cell(row=1, column=col_idx).value))
        max_val_len = max(
            len(f"{ws.cell(row=r, column=col_idx).value:,}") for r in range(2, max_row + 1)
        )
        ws.column_dimensions[col_letter].width = max(header_len, max_val_len) + 3

    ws.freeze_panes = "B2"

    # Add a line chart below the table showing trends for each East Asian country
    chart = LineChart()
    chart.title = "1820–2022 東亞各國移民至美國人數趨勢"
    chart.style = 10
    chart.y_axis.title = "移民人數"
    chart.x_axis.title = "時間區間 / 年份"
    chart.width = 28
    chart.height = 13

    data_ref = Reference(ws, min_col=1, min_row=2, max_col=max_col, max_row=max_row - 2)
    cats_ref = Reference(ws, min_col=2, min_row=1, max_col=max_col)
    chart.add_data(data_ref, from_rows=True, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws.add_chart(chart, "A11")

    # Add a documentation sheet explaining scope and footnotes
    ws_notes = wb.create_sheet(title="資料說明")
    notes = [
        ["項目", "說明"],
        ["資料來源", "LPR_fy2022.xlsx — Table 2 (Office of Homeland Security Statistics)"],
        ["統計口徑", "最後居住國／地區 (Region and country of last residence)；1906 年前為原籍國，1906 年起為最後居住國。"],
        ["納入的東亞國家/地區", "China、Hong Kong、Japan、Korea (North & South)、Taiwan（原表 Asia 分類下共列出 13 個國家/地區與 Other Asia，其中屬於東亞者為此 5 項；蒙古與澳門未單獨列出）。"],
        ["Korea 說明", "對應原表 Korea13（註腳 13：包含北韓與南韓）。"],
        ["時間欄位說明", "1820–2019 年為每十年區間加總；2020、2021、2022 為單一財政年度人數。"],
        ["特殊年份註記", "原表指出 1976 財政年度涵蓋 15 個月（1975/07/01 至 1976/09/30），1832、1843、1850、1868 亦因會計年度調整而有月數差異。"],
    ]
    for r_idx, note_row in enumerate(notes, start=1):
        ws_notes.append(note_row)
        if r_idx == 1:
            for c_idx in range(1, 3):
                c = ws_notes.cell(row=1, column=c_idx)
                c.fill = header_fill
                c.font = header_font
    ws_notes.column_dimensions["A"].width = 24
    ws_notes.column_dimensions["B"].width = 95

    wb.save(output_path)


def main() -> None:
    _, df = load_table2_east_asia(SOURCE_FILE)
    export_to_excel(df, OUTPUT_FILE)
    print(f"Saved {OUTPUT_FILE} with shape {df.shape}")
    print(df.to_string())


if __name__ == "__main__":
    main()
