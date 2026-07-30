#!/usr/bin/env python3
"""生産計画リスクチェックツール。

新しい生産計画(Excel)をチェックし、config.json に設定した条件(CTR/基板の
リードタイム不足、テストCapa超過)に抵触する箇所を警告として出力する。

使い方:
    python3 check_plan_risks.py 新しい生産計画.xlsx
    python3 check_plan_risks.py 新しい生産計画.xlsx --as-of 2026-07 --config config.json

依存ライブラリなし(標準ライブラリのみ)。openpyxl/pandas は不要。
"""
from __future__ import annotations

import argparse
import datetime
import json
import re
import sys
from pathlib import Path

from xlsx_reader import Workbook, Sheet

MONTH_RE = re.compile(r"(\d{1,2})\s*月")
FY_RE = re.compile(r"FY\s*(\d{1,4})")


def parse_year_month(s: str) -> tuple[int, int]:
    y, m = s.split("-")
    return int(y), int(m)


def fy_to_calendar(fy_year: int, month: int) -> int:
    """日本の年度(4月始まり)における月から西暦年を求める。"""
    return fy_year if month >= 4 else fy_year + 1


def find_header(sheet: Sheet, marker: str):
    for (r, c), v in sheet.grid.items():
        if v == marker:
            return r, c
    return None, None


def collect_blocks(sheet: Sheet, label_row: int, ctr_col: int):
    """ラベル行(前回案/今回生販案/対前回差異 など)から列ブロックを抽出する。

    このテンプレートでは各ブロックの見出しは結合セルではなく、ブロック先頭
    列にのみ文字列が入っている(「センタリング(選択範囲)」書式のため)。
    そのため、見出しが入っている列を並べ、次の見出し列の手前までを
    そのブロックの範囲とみなす。
    """
    starts = []
    for c in range(ctr_col + 1, sheet.max_col + 1):
        v = sheet.get(label_row, c)
        if isinstance(v, str) and v.strip():
            starts.append((c, v.strip()))
    blocks = []
    for i, (col, label) in enumerate(starts):
        end = starts[i + 1][0] - 1 if i + 1 < len(starts) else sheet.max_col
        blocks.append({"start": col, "end": end, "label": label})
    return blocks


def classify_block(label: str):
    """ブロック見出しを 'new'(今回生販案) / 'diff'(対前回差異) / None(対象外) に分類する。"""
    if "今回" in label:
        return "new"
    if "差異" in label:
        return "diff"
    return None


def extract_plan_data(sheet: Sheet, header_row: int, ctr_col: int, blocks: list):
    """new_plan[(ctr, year, month)] = value, diff[(ctr, year, month)] = value を作る。

    戻り値の stats は、抽出結果が空になった際に「パースが壊れているのか」
    「本当にデータが無いのか」を切り分けるための診断情報。
    """
    new_plan: dict = {}
    diff: dict = {}
    stats = {
        "blocks_recognized": 0,
        "months_matched": set(),
        "ctr_rows_matched": set(),
    }

    month_row = header_row  # 月名("4月"等)は見出し行そのものに入っている

    for block in blocks:
        fy_match = FY_RE.search(block["label"])
        if not fy_match:
            continue
        fy_num = int(fy_match.group(1))
        fy_year = fy_num if fy_num > 100 else 2000 + fy_num

        kind = classify_block(block["label"])
        if kind is None:
            continue
        stats["blocks_recognized"] += 1

        for c in range(block["start"], block["end"] + 1):
            month_label = sheet.get(month_row, c)
            if not isinstance(month_label, str):
                continue
            m = MONTH_RE.search(month_label)
            if not m:
                continue
            month = int(m.group(1))
            year = fy_to_calendar(fy_year, month)
            stats["months_matched"].add((year, month))

            for r in range(header_row + 1, sheet.max_row + 1):
                ctr_name = sheet.get(r, ctr_col)
                if not isinstance(ctr_name, str) or not ctr_name.strip():
                    continue
                if "集計" in ctr_name or "総計" in ctr_name:
                    continue
                stats["ctr_rows_matched"].add(ctr_name.strip())
                value = sheet.get(r, c)
                key = (ctr_name.strip(), year, month)
                if kind == "new":
                    new_plan[key] = value
                if kind == "diff":
                    diff[key] = value

    return new_plan, diff, stats


def validate_extraction(blocks: list, new_plan: dict, diff: dict, stats: dict) -> list:
    """抽出結果を検証し、パース失敗が疑われる場合は問題点のリストを返す(空リスト=問題なし)。

    ブロック見出しの位置ずれやラベル文言の変更などでパースが壊れると、
    new_plan/diff が空のまま「リスク該当なし」と報告されてしまい、本当に
    リスクが無い場合と区別がつかなくなる。それを防ぐため、抽出の各段階で
    何かしら検出できているかを確認する。
    """
    problems = []

    if not blocks:
        problems.append(
            "見出し行(ブロックヘッダー)を1つも検出できませんでした。"
            "ヘッダー行の1つ上の行にブロック見出しがある、というテンプレート前提が"
            "崩れている可能性があります。"
        )
        return problems

    if stats["blocks_recognized"] == 0:
        sample_labels = ", ".join(repr(b["label"]) for b in blocks[:5])
        problems.append(
            "見出しは検出できましたが、'今回'または'差異'を含み、かつ'FYnn'表記を持つ"
            f"ブロックが1つもありませんでした(検出した見出し例: {sample_labels})。"
        )
        return problems

    if not stats["months_matched"]:
        problems.append(
            "対象ブロック内に月名(例: '4月')が入った列を1つも検出できませんでした。"
        )

    if not stats["ctr_rows_matched"]:
        problems.append(
            "CTR名の行を1つも検出できませんでした"
            "(すべて空欄、または'集計'/'総計'を含む行として除外された可能性があります)。"
        )

    if not new_plan and not diff:
        problems.append("今回生販案・対前回差異とも、データを1件も抽出できませんでした。")

    return problems


def lead_time_for(ctr: str, config: dict) -> tuple[int, str]:
    for override in config.get("lead_time_overrides", []):
        if ctr in override.get("ctrs", []):
            return override["months"], override.get("name", "override")
    return config["default_lead_time_months"], "CTR標準LT"


def check_lead_time_risks(diff: dict, as_of_year: int, as_of_month: int, config: dict):
    risks = []
    flag_decrease = config.get("flag_decrease_as_risk", True)
    as_of_idx = as_of_year * 12 + as_of_month
    for (ctr, year, month), value in diff.items():
        if value in (None, 0, 0.0):
            continue
        if value < 0 and not flag_decrease:
            continue
        lt_months, lt_name = lead_time_for(ctr, config)
        target_idx = year * 12 + month
        months_ahead = target_idx - as_of_idx
        if months_ahead < lt_months:
            risks.append({
                "type": "lead_time",
                "ctr": ctr,
                "year": year,
                "month": month,
                "diff": value,
                "direction": "増加" if value > 0 else "減少",
                "required_lt": lt_months,
                "lt_rule": lt_name,
                "months_ahead": months_ahead,
            })
    risks.sort(key=lambda r: (r["year"], r["month"], r["ctr"]))
    return risks


def resolve_capacity_limit(schedule: list, year: int, month: int):
    idx = year * 12 + month
    for entry in schedule:
        if "until" in entry:
            uy, um = parse_year_month(entry["until"])
            if idx <= uy * 12 + um:
                return entry["limit"]
        if "from" in entry:
            fy, fm = parse_year_month(entry["from"])
            if idx >= fy * 12 + fm:
                return entry["limit"]
    return None


def check_capacity_risks(new_plan: dict, config: dict):
    risks = []
    for rule in config.get("capacity_rules", []):
        ctrs = rule["ctrs"]
        months = sorted({(y, m) for (ctr, y, m) in new_plan.keys() if ctr in ctrs})
        for (year, month) in months:
            total = 0
            has_any = False
            for ctr in ctrs:
                v = new_plan.get((ctr, year, month))
                if v is not None:
                    total += v
                    has_any = True
            if not has_any:
                continue
            limit = resolve_capacity_limit(rule["schedule"], year, month)
            if limit is not None and total > limit:
                risks.append({
                    "type": "capacity",
                    "rule": rule["name"],
                    "ctrs": ctrs,
                    "year": year,
                    "month": month,
                    "total": total,
                    "limit": limit,
                    "over_by": total - limit,
                })
    risks.sort(key=lambda r: (r["year"], r["month"]))
    return risks


def format_report(lt_risks: list, cap_risks: list, as_of_year: int, as_of_month: int) -> str:
    lines = []
    lines.append(f"# 生産計画リスクチェック結果 (基準月: {as_of_year}年{as_of_month}月)")
    lines.append("")
    lines.append(f"- リードタイム不足リスク: {len(lt_risks)} 件")
    lines.append(f"- テストCapa超過リスク: {len(cap_risks)} 件")
    lines.append("")

    lines.append("## リードタイム不足")
    if not lt_risks:
        lines.append("該当なし")
    else:
        lines.append("| 対象月 | CTR | 前回案からの差異 | 方向 | 必要LT(月) | 適用ルール | 猶予(月) |")
        lines.append("|---|---|---|---|---|---|---|")
        for r in lt_risks:
            lines.append(
                f"| {r['year']}/{r['month']:02d} | {r['ctr']} | {r['diff']:+,.0f} | "
                f"{r['direction']} | {r['required_lt']} | {r['lt_rule']} | {r['months_ahead']} |"
            )
    lines.append("")

    lines.append("## テストCapa超過")
    if not cap_risks:
        lines.append("該当なし")
    else:
        lines.append("| 対象月 | ルール | 合計計画数量 | 上限 | 超過分 |")
        lines.append("|---|---|---|---|---|")
        for r in cap_risks:
            lines.append(
                f"| {r['year']}/{r['month']:02d} | {r['rule']} | {r['total']:,.0f} | "
                f"{r['limit']:,.0f} | {r['over_by']:+,.0f} |"
            )
    lines.append("")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("xlsx_path", help="チェック対象の生産計画Excelファイル")
    parser.add_argument(
        "--as-of", default=None,
        help="判定基準月 YYYY-MM (省略時は実行日の月)"
    )
    parser.add_argument(
        "--config", default=str(Path(__file__).parent / "config.json"),
        help="判定条件設定ファイル (既定: config.json)"
    )
    parser.add_argument(
        "--output", default=None,
        help="Markdownレポートの出力先 (既定: <入力ファイル名>_risk_report.md)"
    )
    args = parser.parse_args()

    with open(args.config, encoding="utf-8") as f:
        config = json.load(f)

    if args.as_of:
        as_of_year, as_of_month = parse_year_month(args.as_of)
    else:
        today = datetime.date.today()
        as_of_year, as_of_month = today.year, today.month

    wb = Workbook(args.xlsx_path)
    sheet = wb.find_sheet_with_cell_value(config["header_marker"])
    if sheet is None:
        print(
            f"エラー: ヘッダーマーカー '{config['header_marker']}' がどのシートにも"
            " 見つかりませんでした。config.json の header_marker を確認してください。",
            file=sys.stderr,
        )
        sys.exit(2)

    header_row, ctr_col = find_header(sheet, config["header_marker"])
    if header_row is None:
        print(
            f"エラー: ヘッダーマーカー '{config['header_marker']}' の行・列を"
            " 特定できませんでした。",
            file=sys.stderr,
        )
        sys.exit(2)

    blocks = collect_blocks(sheet, header_row - 1, ctr_col)
    new_plan, diff, stats = extract_plan_data(sheet, header_row, ctr_col, blocks)

    problems = validate_extraction(blocks, new_plan, diff, stats)
    if problems:
        print("エラー: 生産計画データの解析に失敗しました。以下を確認してください:", file=sys.stderr)
        for p in problems:
            print(f"  - {p}", file=sys.stderr)
        print(
            "(意図的に判定結果が0件になったのか、パースが壊れているのかを区別するため、"
            "解析に失敗した場合はレポートを出力せずエラー終了します)",
            file=sys.stderr,
        )
        sys.exit(2)

    lt_risks = check_lead_time_risks(diff, as_of_year, as_of_month, config)
    cap_risks = check_capacity_risks(new_plan, config)

    report = format_report(lt_risks, cap_risks, as_of_year, as_of_month)
    print(report)

    output_path = args.output
    if output_path is None:
        input_path = Path(args.xlsx_path)
        output_path = str(input_path.with_name(input_path.stem + "_risk_report.md"))
    Path(output_path).write_text(report, encoding="utf-8")
    print(f"\n(レポートを {output_path} に保存しました)", file=sys.stderr)

    sys.exit(1 if (lt_risks or cap_risks) else 0)


if __name__ == "__main__":
    main()
