"""健康診断結果一覧表 PDF のパーサ.

テンプレート前提:
- 1ページに最大10人分の列ブロック。各ブロックは
  [左端 … 中列左罫線 … 中列右罫線 … 値領域右罫線] で構成され、
  判定記号(A/B/C/D)は右罫線の外側に出る。
- 値領域右罫線は「次の罫線との間隔が大きい(>50pt)」線で識別できる。
- 各項目は Y 窓と列内オフセット(左/中/右/評価)で特定する。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf

# xlsx と同じ順序のヘッダー(50列)
HEADERS: list[str] = [
    "名前", "性別", "年齢", "既往歴", "自覚症状", "内科診察", "内科診察評価",
    "身長", "体重", "BMI", "腹囲", "身長体重評価",
    "視力_裸眼_右", "視力_裸眼_左", "視力_矯正_右", "視力_矯正_左", "視力評価",
    "聴力_1000Hz_右", "聴力_1000Hz_左", "聴力_4000Hz_右", "聴力_4000Hz_左", "聴力評価",
    "血圧_最高", "血圧_最低", "血圧評価",
    "血色素量", "血色素量評価", "赤血球数",
    "GOT", "GPT", "γ-GTP", "肝機能評価",
    "HDLコレステロール", "LDLコレステロール", "中性脂肪", "脂質評価",
    "血糖", "尿糖", "HbA1c", "血糖評価",
    "尿検査", "尿検査評価",
    "胸部X線評価", "心電図評価",
    "カルテＮo＊受診Ｎo", "保険記号＊番号＊枝番",
    "心電図", "担当医師", "総合判定", "胸部Ｘ線",
]

# (xlsx列名, スロット, y0, y1)
FIELDS: list[tuple[str, str, float, float]] = [
    ("既往歴", "left", 148, 175),
    ("自覚症状", "left", 195, 240),
    ("内科診察", "left", 243, 252),
    ("内科診察評価", "eval", 252, 262),
    ("身長", "left", 272, 282),
    ("体重", "right", 272, 282),
    ("BMI", "left", 282, 292),
    ("腹囲", "right", 282, 292),
    ("身長体重評価", "eval", 275, 285),
    ("視力_裸眼_右", "left", 291, 301),
    ("視力_裸眼_左", "right", 291, 301),
    ("視力評価", "eval", 296, 306),
    ("視力_矯正_右", "left", 301, 311),
    ("視力_矯正_左", "right", 301, 311),
    ("聴力_1000Hz_右", "left", 310, 320),
    ("聴力_1000Hz_左", "right", 310, 320),
    ("聴力_4000Hz_右", "left", 320, 330),
    ("聴力_4000Hz_左", "right", 320, 330),
    ("聴力評価", "eval", 320, 330),
    ("血圧_最高", "left", 339, 349),
    ("血圧_最低", "right", 339, 349),
    ("血圧評価", "eval", 339, 349),
    ("血色素量", "mid", 349, 359),
    ("血色素量評価", "eval", 359, 369),
    ("赤血球数", "mid", 359, 369),
    ("GOT", "mid", 378, 388),
    ("GPT", "mid", 388, 398),
    ("γ-GTP", "mid", 398, 408),
    ("肝機能評価", "eval", 430, 440),
    ("HDLコレステロール", "mid", 493, 503),
    ("LDLコレステロール", "mid", 503, 513),
    ("脂質評価", "eval", 503, 513),
    ("中性脂肪", "mid", 513, 523),
    ("血糖", "mid", 570, 580),
    ("尿糖", "mid", 580, 590),
    ("血糖評価", "eval", 580, 590),
    ("HbA1c", "mid", 590, 600),
    ("尿検査", "mid", 600, 610),
    ("尿検査評価", "eval", 613, 623),
    ("胸部Ｘ線", "left", 638, 648),
    ("胸部X線評価", "eval", 648, 658),
    ("心電図", "left", 667, 684),
    ("心電図評価", "eval", 677, 687),
    ("担当医師", "left", 744, 754),
    ("総合判定", "left", 754, 800),
    ("保険記号＊番号＊枝番", "mid", 128, 138),
    ("カルテＮo＊受診Ｎo", "mid", 138, 148),
]

SEX_AGE_Y = (118, 130)
SLOT_BOUNDS = [(38, "left"), (60, "mid"), (88, "right")]
_MULTI = {"既往歴", "自覚症状", "総合判定", "心電図", "胸部Ｘ線"}


@dataclass
class FileResult:
    path: str
    ok: bool = True
    people: int = 0
    pages: int = 0
    warnings: list[str] = field(default_factory=list)


@dataclass
class ParseResult:
    rows: list[dict[str, str]]
    files: list[FileResult]

    def to_dict(self) -> dict:
        return {
            "rows": self.rows,
            "files": [
                {
                    "path": f.path,
                    "ok": f.ok,
                    "people": f.people,
                    "pages": f.pages,
                    "warnings": f.warnings,
                }
                for f in self.files
            ],
        }


def _vertical_lines(page) -> list[float]:
    xs: list[float] = []
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                p1, p2 = it[1], it[2]
                if abs(p1.x - p2.x) < 0.6 and abs(p1.y - p2.y) > 20:
                    xs.append(p1.x)
            elif it[0] == "re":
                r = it[1]
                if r.width < 1.2 and r.height > 20:
                    xs.append(r.x0)
    xs.sort()
    out: list[float] = []
    for x in xs:
        if not out or x - out[-1] > 2.0:
            out.append(x)
    return [x for x in out if x > 120]


def _column_bounds(lines: list[float]) -> list[tuple[float, float]]:
    """各列ブロックの (左端, 値領域右罫線) を返す."""
    if len(lines) < 3:
        return []
    anchors = [
        i for i in range(len(lines))
        if i == len(lines) - 1 or lines[i + 1] - lines[i] > 50
    ]
    bounds: list[tuple[float, float]] = []
    for i in anchors:
        right = lines[i]
        mid_left = lines[i - 2] if i >= 2 else right - 88.6
        left = 2 * mid_left - right
        bounds.append((left, right))
    return bounds


def _slot(offset: float) -> str:
    for bound, name in SLOT_BOUNDS:
        if offset < bound:
            return name
    return "eval"


def _spans(page) -> list[tuple[float, float, float, float, str]]:
    out = []
    for b in page.get_text("dict")["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            txt = "".join(s["text"] for s in l["spans"]).strip()
            if not txt:
                continue
            x0, y0, x1, y1 = l["bbox"]
            out.append((x0, y0, x1, y1, txt))
    return out


def _clean(v: str) -> str:
    return re.sub(r"\s+", " ", v).strip()


def parse_pdf(path: str | Path) -> tuple[list[dict[str, str]], FileResult]:
    path = Path(path)
    res = FileResult(path=str(path))
    rows: list[dict[str, str]] = []
    try:
        # パス直指定は初回のみ極端に遅くなることがあるため、バイト列から開く
        data = path.read_bytes()
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception as exc:  # noqa: BLE001
        res.ok = False
        res.warnings.append(f"開けません: {exc}")
        return rows, res

    res.pages = len(doc)
    for pno, page in enumerate(doc):
        lines = _vertical_lines(page)
        bounds = _column_bounds(lines)
        if not bounds:
            res.warnings.append(f"p{pno + 1}: 列罫線を検出できません")
            continue
        spans = _spans(page)

        for k, (left, right) in enumerate(bounds):
            cells: dict[str, list[str]] = {}
            for x0, y0, x1, y1, txt in spans:
                cx = (x0 + x1) / 2
                if not (left - 1 <= cx <= right + 12):
                    continue
                offset = cx - left

                if SEX_AGE_Y[0] <= y0 <= SEX_AGE_Y[1]:
                    if txt in ("男", "女"):
                        cells.setdefault("性別", []).append(txt)
                    elif txt == "歳":
                        continue
                    elif re.fullmatch(r"\d+", txt):
                        cells.setdefault("年齢", []).append(txt)
                    continue

                slot = _slot(offset)
                for col, fslot, fy0, fy1 in FIELDS:
                    if fy0 <= y0 <= fy1 and fslot == slot:
                        cells.setdefault(col, []).append(txt)
                        break

            if not (cells.get("保険記号＊番号＊枝番") or cells.get("カルテＮo＊受診Ｎo")):
                continue  # 空列

            row = {h: "" for h in HEADERS}
            for col, vals in cells.items():
                if col in _MULTI:
                    row[col] = ", ".join(_clean(v) for v in vals)
                else:
                    row[col] = _clean(" ".join(vals))
            if row.get("年齢") and not row["年齢"].endswith("歳"):
                row["年齢"] += "歳"

            res.people += 1
            missing = [h for h in ("性別", "年齢", "血圧_最高", "担当医師") if not row[h]]
            if missing:
                res.warnings.append(
                    f"p{pno + 1} 列{k + 1}: 未取得 {', '.join(missing)}"
                )
            rows.append(row)
    return rows, res


def parse_folder(folder: str | Path) -> ParseResult:
    folder = Path(folder)
    result = ParseResult(rows=[], files=[])
    for p in sorted(folder.rglob("*.pdf")):
        rows, fres = parse_pdf(p)
        result.rows.extend(rows)
        result.files.append(fres)
    return result
