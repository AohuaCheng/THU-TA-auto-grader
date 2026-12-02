#!/usr/bin/env python3
"""Build MINC total grade workbook (Essay scores + course total template)."""

from __future__ import annotations

import argparse
import re
import shutil
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter as column_letter
from export_score_summary import COMBINED_OUTPUT_NAME
from paths import download_root, templates_dir
from roster_filter import DEFAULT_ROSTER, load_roster_ids, normalize_student_id

TOTAL_TEMPLATE_NAME = "MINC 2025 总成绩 样例.xlsx"
DEFAULT_OUTPUT_NAME = "Minc2026总成绩.xlsx"
SCORES_SOURCE_NAME = COMBINED_OUTPUT_NAME
COL_OVERALL = 16


def essay_scores_headers(essay_count: int) -> list[str]:
    headers = ["学号", "姓名"]
    for n in range(1, essay_count + 1):
        headers += [
            f"Essay {n} original",
            f"Essay {n} resubmission",
            f"Essay {n} final score",
        ]
    return headers


def load_roster_rows(roster_path: Path) -> list[tuple[str, str]]:
    import xlrd

    book = xlrd.open_workbook(str(roster_path))
    sheet = book.sheet_by_index(0)
    rows: list[tuple[str, str]] = []
    for r in range(1, sheet.nrows):
        sid = normalize_student_id(sheet.cell_value(r, 0))
        name = str(sheet.cell_value(r, 1)).strip()
        if sid:
            rows.append((sid, name))
    return rows


def read_overall_by_sheet(scores_xlsx: Path) -> dict[str, dict[str, float | None]]:
    """sheet_name -> {student_id: overall} for every 「Essay N」 sheet.

    If a sheet has a 「Curved」 column (row 2 metric header), that value wins,
    so the course total is built on the curve-calibrated scores.
    """
    wb = openpyxl.load_workbook(scores_xlsx, data_only=True)
    out: dict[str, dict[str, float | None]] = {}
    for sheet_name in wb.sheetnames:
        match = re.fullmatch(r"Essay\s*(\d+)", sheet_name.strip())
        if not match:
            continue
        ws = wb[sheet_name]
        score_col = _find_header_col(ws, "Curved") or COL_OVERALL
        mapping: dict[str, float | None] = {}
        for r in range(3, ws.max_row + 1):
            sid = normalize_student_id(ws.cell(r, 1).value)
            if not sid:
                continue
            val = ws.cell(r, score_col).value
            if isinstance(val, (int, float)):
                mapping[sid] = float(val)
            else:
                mapping[sid] = None
        out[sheet_name] = mapping
    return out


def _find_header_col(ws, header: str) -> int | None:
    needle = header.strip().lower()
    for row in (1, 2):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col).value
            if isinstance(cell, str) and cell.strip().lower() == needle:
                return col
    return None


def _final(original: float | None, resub: float | None) -> float | None:
    if resub is not None:
        return resub
    return original


def build_essay_scores_sheet(
    ws,
    roster: list[tuple[str, str]],
    scores: dict[str, dict[str, float | None]],
    essay_count: int = 3,
) -> None:
    for col, header in enumerate(essay_scores_headers(essay_count), start=1):
        ws.cell(row=1, column=col, value=header)

    for idx, (sid, name) in enumerate(roster, start=2):
        ws.cell(row=idx, column=1, value=sid)
        ws.cell(row=idx, column=2, value=name)
        col = 3
        for n in range(1, essay_count + 1):
            original = scores.get(f"Essay {n}", {}).get(sid)
            resub = None  # resubmission placeholder
            ws.cell(row=idx, column=col, value=original)
            ws.cell(row=idx, column=col + 1, value=resub)
            ws.cell(row=idx, column=col + 2, value=_final(original, resub))
            col += 3


def prepare_total_grade_sheet(ws, essay_count: int = 3) -> None:
    """Adapt the MINC 2025 template (6 essay columns) to the essays we actually graded."""
    # Template has D..I = Essay 1..6, J = Total. Keep D..(D+essay_count-1).
    extra = 6 - essay_count
    if extra > 0:
        ws.delete_cols(4 + essay_count, extra)
    essay_last_col = 3 + essay_count
    ws.cell(row=1, column=4, value="Essay (60%)")
    for merged in list(ws.merged_cells.ranges):
        if merged.min_row == 1 and merged.min_col == 4:
            ws.unmerge_cells(str(merged))
    ws.merge_cells(
        start_row=1, start_column=4, end_row=1, end_column=essay_last_col
    )
    headers = ["姓名", "学号", "Attendance (10%)"]
    headers += [f"Essay {n}" for n in range(1, essay_count + 1)]
    headers += [
        "Total",
        "Lecture Notes (5% Each)",
        "Presentation (10% Each)",
        "In Class Surveys (10%)",
        "Notes",
        "Final Score",
    ]
    for col, h in enumerate(headers, start=1):
        ws.cell(row=2, column=col, value=h)


def build_total_grade_sheet(
    ws,
    roster: list[tuple[str, str]],
    essay_finals: dict[str, list[float | None]],
    essay_count: int = 3,
) -> None:
    prepare_total_grade_sheet(ws, essay_count=essay_count)
    first = 4
    last = 3 + essay_count
    total_col = last + 1
    lecture_col = total_col + 1
    survey_col = total_col + 3  # Lecture Notes / Presentation / Surveys are contiguous
    final_col = total_col + 5
    for idx, (sid, name) in enumerate(roster, start=3):
        finals = essay_finals.get(sid, [None] * essay_count)
        ws.cell(row=idx, column=1, value=name)
        ws.cell(row=idx, column=2, value=sid)
        ws.cell(row=idx, column=3, value=None)  # attendance TBD
        for offset, score in enumerate(finals):
            ws.cell(row=idx, column=first + offset, value=score)
        ws.cell(
            row=idx,
            column=total_col,
            value=f"=AVERAGE({column_letter(first)}{idx}:{column_letter(last)}{idx})*0.6",
        )
        for col in (lecture_col, lecture_col + 1, survey_col):
            ws.cell(row=idx, column=col, value=None)
        ws.cell(row=idx, column=final_col, value=(
            f"=SUM({column_letter(lecture_col)}{idx}:{column_letter(survey_col)}{idx},"
            f"{column_letter(total_col)}{idx},C{idx})"
        ))


def export_total_grades(
    *,
    roster_path: Path,
    scores_xlsx: Path,
    output_path: Path,
    template_path: Path | None = None,
    exclude_ids: set[str] | None = None,
) -> Path:
    roster = load_roster_rows(roster_path)
    if exclude_ids:
        # 退课学生：名单里可能还留着，但总成绩不应再出现
        roster = [(sid, name) for sid, name in roster if sid not in exclude_ids]
    roster_ids = {sid for sid, _ in roster}
    if roster_ids != set(load_roster_ids(roster_path)):
        pass

    by_sheet = read_overall_by_sheet(scores_xlsx)
    essay_numbers = sorted(
        int(m.group(1))
        for m in (re.fullmatch(r"Essay\s*(\d+)", s.strip()) for s in by_sheet)
        if m
    )
    essay_count = max(essay_numbers) if essay_numbers else 2
    essay_finals: dict[str, list[float | None]] = {}
    for sid, _ in roster:
        essay_finals[sid] = [
            _final(by_sheet.get(f"Essay {n}", {}).get(sid), None)
            for n in range(1, essay_count + 1)
        ]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tpl = template_path or (templates_dir() / TOTAL_TEMPLATE_NAME)
    if tpl.exists():
        shutil.copy2(tpl, output_path)
        wb = openpyxl.load_workbook(output_path)
        old = wb.active.title
        ws_total = wb[old]
        ws_total.title = "总成绩"
    else:
        wb = openpyxl.Workbook()
        ws_total = wb.active
        ws_total.title = "总成绩"

    if "Essay scores" in wb.sheetnames:
        del wb["Essay scores"]
    ws_scores = wb.create_sheet("Essay scores", 0)
    build_essay_scores_sheet(ws_scores, roster, by_sheet, essay_count=essay_count)

    # Clear sample rows on total sheet then rebuild
    if ws_total.max_row > 2:
        ws_total.delete_rows(3, ws_total.max_row - 2)
    build_total_grade_sheet(
        ws_total, roster, essay_finals, essay_count=essay_count
    )

    wb.save(output_path)
    return output_path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成 MINC 总成绩汇总 xlsx")
    parser.add_argument("--roster", type=Path, default=DEFAULT_ROSTER)
    parser.add_argument(
        "--scores",
        type=Path,
        help=f"Essay 分数汇总（默认 downloads/{SCORES_SOURCE_NAME}）",
    )
    parser.add_argument("--output", type=Path, help=f"输出（默认 downloads/{DEFAULT_OUTPUT_NAME}）")
    parser.add_argument("--template", type=Path, help="总成绩模板 xlsx")
    parser.add_argument(
        "--exclude-ids",
        help="退课学生学号，逗号分隔（从两张表中剔除）",
    )
    args = parser.parse_args(argv)

    root = download_root()
    scores = args.scores or (root / SCORES_SOURCE_NAME)
    output = args.output or (root / DEFAULT_OUTPUT_NAME)
    if not args.roster.exists():
        raise SystemExit(f"找不到名单: {args.roster}")
    if not scores.exists():
        raise SystemExit(f"找不到: {scores}")

    path = export_total_grades(
        roster_path=args.roster,
        scores_xlsx=scores,
        output_path=output,
        template_path=args.template,
        exclude_ids={
            x.strip() for x in (args.exclude_ids or "").split(",") if x.strip()
        },
    )
    print(f"已生成: {path}")
    print("  - Sheet「Essay scores」: 各次 Essay 原始分（重交列留空，final=original）")
    print("  - Sheet「总成绩」: Essay1/2 + 公式（Attendance/Profile 需手工填写）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
