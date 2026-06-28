"""
Generate a "Comment Resolution Sheet" Excel file matching the
D3-PC-TE-IBD-CS-DCO-901 template format exactly.

Usage:
    from generate_comment_sheet import build_comment_sheet
    build_comment_sheet(
        comments=[
            {"sno": 1, "rev": 2, "comment": "documentataion cum printer room"},
            {"sno": 2, "rev": 2, "comment": "same comments, why duct require?"},
            ...
        ],
        project_title="POLYCARBONATE, OFFSITE AND UTILITIES D3 COMPLEX",
        drawing_title="ARCHITECTURAL GUIDE DRAWING-ADMIN,\nRECREATION AND OHC",
        doc_no="D3-PC-TE-IBD-CS-DCO-901",
        rev="Rev. 02",
        date="Date - 29-05-2026",
        output_path="output.xlsx",
    )
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BORDER_COLOR = "FF006FC0"
THIN = Side(style="thin", color=BORDER_COLOR)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FONT_NAME = "Times New Roman"
YELLOW = PatternFill("solid", fgColor="FFFFFF00")


def build_comment_sheet(
    comments,
    project_title,
    drawing_title,
    doc_no,
    rev,
    date,
    output_path,
    sheet_title="Comment Sheet",
):
    """
    comments: list of dicts, each with keys:
        sno (int), rev (int/str), comment (str),
        resolution (str, optional), status (str, optional)
    """
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title

    # Column widths
    widths = {"A": 6.33, "B": 6.5, "C": 44.66, "D": 35.0, "E": 9.66, "F": 23.16, "G": 2.83, "H": 9.33}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    # --- Header block ---
    ws.merge_cells("A1:C1")
    ws.merge_cells("A2:C3")
    ws.merge_cells("D1:F1")
    ws.merge_cells("D2:F2")

    ws["A2"] = project_title
    ws["A2"].font = Font(name=FONT_NAME, size=11, bold=True)
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["D2"] = drawing_title
    ws["D2"].font = Font(name=FONT_NAME, size=11, bold=True)
    ws["D2"].fill = YELLOW
    ws["D2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["D3"] = f"DCTL Doc No:{doc_no}"
    ws["D3"].font = Font(name=FONT_NAME, size=11, bold=True)
    ws["D3"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    ws["E3"] = rev
    ws["E3"].font = Font(name=FONT_NAME, size=11, bold=True)
    ws["E3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["F3"] = date
    ws["F3"].font = Font(name=FONT_NAME, size=11, bold=True)
    ws["F3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.merge_cells("A4:F4")
    ws["A4"] = "Comment Resolution Sheet"
    ws["A4"].font = Font(name=FONT_NAME, size=11)
    ws["A4"].alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)

    # Apply border to every cell in header block (rows 1-4, cols A-F)
    for r in range(1, 5):
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = BOX

    ws.row_dimensions[1].height = 42.0
    ws.row_dimensions[2].height = 33.0
    ws.row_dimensions[3].height = 33.0
    ws.row_dimensions[4].height = 15.75

    # --- Table header row 5 ---
    headers = ["S.No.", "Rev.", "Comment", "Comment Resolution", None, "Status"]
    ws.merge_cells("D5:E5")
    for c, text in enumerate(headers, start=1):
        if text is None:
            continue
        cell = ws.cell(row=5, column=c, value=text)
        cell.font = Font(name=FONT_NAME, size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BOX
    # border for the merged E5 part
    ws["E5"].border = BOX
    ws.row_dimensions[5].height = 30.0

    # --- Data rows ---
    start_row = 6
    for i, item in enumerate(comments):
        r = start_row + i
        ws.merge_cells(f"D{r}:E{r}")

        ws.cell(row=r, column=1, value=item.get("sno", i + 1))
        ws.cell(row=r, column=2, value=item.get("rev", rev))
        ws.cell(row=r, column=3, value=item.get("comment", ""))
        ws.cell(row=r, column=4, value=item.get("resolution", ""))
        ws.cell(row=r, column=6, value=item.get("status", ""))

        # Styling per column
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.cell(row=r, column=3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(row=r, column=4).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(row=r, column=6).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for c in range(1, 7):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name=FONT_NAME, size=11, color="FF000000")
            cell.border = BOX

        ws.row_dimensions[r].height = 30.0

    wb.save(output_path)
    return output_path


if __name__ == "__main__":
    # Quick self-test reproducing the original sample data
    sample_comments_text = """documentataion cum printer room
same comments, why duct require?
Admin store
2.0 mt wide passage
Management floor"""
    comments = [
        {"sno": i + 1, "rev": 2, "comment": line}
        for i, line in enumerate(sample_comments_text.splitlines())
    ]
    build_comment_sheet(
        comments=comments,
        project_title="POLYCARBONATE, OFFSITE AND UTILITIES D3 COMPLEX",
        drawing_title="ARCHITECTURAL GUIDE DRAWING-ADMIN,\nRECREATION AND OHC",
        doc_no="D3-PC-TE-IBD-CS-DCO-901",
        rev="Rev. 02",
        date="Date - 29-05-2026",
        output_path="/home/claude/test_output.xlsx",
    )
    print("OK")
