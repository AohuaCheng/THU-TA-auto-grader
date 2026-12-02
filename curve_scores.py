#!/usr/bin/env python3
"""Add a curved Overall column so topic options are comparable.

Students pick between options of differing difficulty, so raw Overall scores are
not directly comparable across options. Two options can be calibrated either by:

* ``--to-mean`` — shift the harder option so its mean matches the easier one
  (an additive per-student shift preserves within-option spread), or
* ``--delta``   — apply a fixed integer shift (simpler to explain to students).

The result goes into a new "Curved" column; the original Overall is preserved.
"""

from __future__ import annotations

import argparse
import statistics as st
from pathlib import Path

import openpyxl

from paths import download_root

DEFAULT_SCORE_XLSX = "Minc2026Essays分数汇总.xlsx"
COL_OVERALL = 16
COL_TOPIC = 3
COL_CURVED = 20
CURVED_HEADER = "Curved"
# 17=优秀作业, 18=字数, 19=备注 are taken, so 20 is the first free column.

def normalize_topic(raw) -> str:
    return str(raw or "").strip()


def ensure_curved_column(ws) -> int:
    """Return the Curved column index, creating one in a free column if needed.

    Metric headers in this sheet sit in row 2 (e.g. "Overall"), so the new
    header is written there too.
    """
    for row in (1, 2):
        for col in range(1, ws.max_column + 1):
            if ws.cell(row=row, column=col).value == CURVED_HEADER:
                return col
    col = COL_CURVED
    while any(ws.cell(row=row, column=col).value not in (None, "") for row in (1, 2)):
        col += 1
    ws.cell(row=2, column=col, value=CURVED_HEADER)
    return col


def read_topic_scores(ws) -> dict[str, list[float]]:
    """topic label -> list of Overall scores."""
    groups: dict[str, list[float]] = {}
    for r in range(3, ws.max_row + 1):
        if not ws.cell(row=r, column=1).value:
            continue
        topic = normalize_topic(ws.cell(row=r, column=COL_TOPIC).value)
        score = ws.cell(row=r, column=COL_OVERALL).value
        if topic and isinstance(score, (int, float)):
            groups.setdefault(topic, []).append(float(score))
    return groups


def compute_shifts(
    groups: dict[str, list[float]],
    *,
    reference: str,
    delta: float | None = None,
    to_mean: bool = False,
) -> dict[str, float]:
    """Per-topic additive shift; the reference topic always stays at 0."""
    if reference not in groups:
        raise ValueError(f"参考组「{reference}」不存在，可选: {sorted(groups)}")
    shifts = {topic: 0.0 for topic in groups}
    if delta is not None:
        for topic in groups:
            shifts[topic] = 0.0 if topic == reference else float(delta)
        return shifts
    if to_mean:
        target = st.mean(groups[reference])
        for topic, scores in groups.items():
            if topic != reference:
                shifts[topic] = round(target - st.mean(scores), 2)
    return shifts


def apply_curve(
    score_xlsx: Path,
    *,
    sheet: str,
    reference: str,
    delta: float | None = None,
    to_mean: bool = False,
    cap: float | None = None,
    dry_run: bool = False,
) -> dict[str, float]:
    wb = openpyxl.load_workbook(score_xlsx)
    if sheet not in wb.sheetnames:
        raise ValueError(f"工作簿无 sheet「{sheet}」，现有: {wb.sheetnames}")
    ws = wb[sheet]
    groups = read_topic_scores(ws)
    if not groups:
        raise ValueError(f"{sheet} 中没有可用的 Overall 分数")

    shifts = compute_shifts(groups, reference=reference, delta=delta, to_mean=to_mean)
    col = ensure_curved_column(ws)
    capped = 0

    for r in range(3, ws.max_row + 1):
        if not ws.cell(row=r, column=1).value:
            continue
        topic = normalize_topic(ws.cell(row=r, column=COL_TOPIC).value)
        score = ws.cell(row=r, column=COL_OVERALL).value
        if not isinstance(score, (int, float)):
            continue
        curved = float(score) + shifts.get(topic, 0.0)
        if cap is not None and curved > cap:
            curved = cap
            capped += 1
        ws.cell(row=r, column=col).value = (
            int(curved) if float(curved).is_integer() else round(curved, 2)
        )

    if not dry_run:
        wb.save(score_xlsx)

    print(f"{'[dry-run] ' if dry_run else ''}已写入 {sheet} 第 {col} 列「{CURVED_HEADER}」")
    for topic in sorted(groups):
        raw = groups[topic]
        shift = shifts.get(topic, 0.0)
        curved = [x + shift for x in raw]
        if cap is not None:
            curved = [min(x, cap) for x in curved]
        print(
            f"  {topic:12} n={len(raw):3} shift={shift:+.2f} "
            f"mean {st.mean(raw):6.2f} -> {st.mean(curved):6.2f} "
            f"(sd {st.stdev(raw):.2f})"
        )
    if capped:
        print(f"  注意: {capped} 人加分后超过上限 {cap:g}，已封顶")
    return shifts


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="为分数汇总表增加 Curved 列")
    parser.add_argument(
        "--scores", type=Path, help=f"汇总 xlsx（默认 downloads/{DEFAULT_SCORE_XLSX}）"
    )
    parser.add_argument("--sheet", help="工作表名（默认 Essay 3）")
    parser.add_argument(
        "--reference", help="基准选项（不加分）；默认取人数最多的一组"
    )
    parser.add_argument("--delta", type=float, help="给非基准组统一加多少分")
    parser.add_argument(
        "--to-mean", action="store_true", help="按均值差自动加分，使各组均值对齐"
    )
    parser.add_argument("--cap", type=float, help="分数上限（如 100），防止加分越界")
    parser.add_argument("--dry-run", action="store_true", help="只打印，不写文件")
    args = parser.parse_args(argv)

    path = args.scores or (download_root() / DEFAULT_SCORE_XLSX)
    sheet = args.sheet or "Essay 3"

    wb = openpyxl.load_workbook(path, data_only=True)
    if sheet not in wb.sheetnames:
        raise SystemExit(f"工作簿无 sheet「{sheet}」，现有: {wb.sheetnames}")
    groups = read_topic_scores(wb[sheet])
    reference = args.reference or max(groups, key=lambda k: len(groups[k]))

    apply_curve(
        path,
        sheet=sheet,
        reference=reference,
        delta=args.delta,
        to_mean=args.to_mean,
        cap=args.cap,
        dry_run=args.dry_run,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
