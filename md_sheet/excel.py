"""解析結果を xlsx に書き出す."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .parser import HEADERS

_THIN = Side(style="thin", color="D0D7E2")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEADER_FILL = PatternFill("solid", fgColor="2F5AA8")
_HEADER_FONT = Font(bold=True, color="FFFFFF", size=10)
_BODY_FONT = Font(size=10)

# 主要列の推奨幅(文字列幅)。それ以外はヘッダー長から概算する。
_WIDTHS = {
    "名前": 12, "性別": 6, "年齢": 7, "既往歴": 28, "自覚症状": 28,
    "内科診察": 14, "総合判定": 24, "担当医師": 12,
    "カルテＮo＊受診Ｎo": 20, "保険記号＊番号＊枝番": 22,
    "胸部Ｘ線": 12, "心電図": 16,
}


def write_xlsx(rows: list[dict[str, str]], out_path: str | Path,
               sheet_title: str = "健康診断結果") -> Path:
    out_path = Path(out_path)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title

    for col, h in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER

    for r, row in enumerate(rows, start=2):
        for c, h in enumerate(HEADERS, start=1):
            cell = ws.cell(row=r, column=c, value=row.get(h, ""))
            cell.font = _BODY_FONT
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    for c, h in enumerate(HEADERS, start=1):
        letter = get_column_letter(c)
        ws.column_dimensions[letter].width = _WIDTHS.get(h, max(8, min(16, len(h) + 2)))

    ws.row_dimensions[1].height = 34
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(len(rows) + 1, 2)}"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path
