from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date
from pathlib import Path

import openpyxl


ROOT = Path(__file__).resolve().parent
EXCEL_PATH = ROOT / "近视率.xlsx"
HTML_PATH = ROOT / "index.html"

EXPECTED_GENDERS = ("女", "男")
EXPECTED_MYOPIA_VALUES = ("是", "否", "")

RECORDS_PATTERN = re.compile(
    r'(<script type="application/json" id="records-data">)(.*?)(</script>)',
    re.S,
)
HISTORY_PATTERN = re.compile(
    r'(<script type="application/json" id="history-data">)(.*?)(</script>)',
    re.S,
)
UPDATED_PATTERN = re.compile(r'(<span id="dataUpdated">)([^<]*)(</span>)')


def sanitize_records(records: list[dict[str, object]]) -> list[dict[str, object]]:
    """仅保留匿名统计字段，防止误将姓名或座位号写入静态页面。"""
    return [
        {
            "gender": str(item["gender"]),
            "myopia": bool(item["myopia"]),
        }
        for item in records
    ]


def read_records(
    warnings: list[str],
    excel_path: Path = EXCEL_PATH,
) -> list[dict[str, object]]:
    workbook = openpyxl.load_workbook(excel_path, data_only=True)
    try:
        sheet = workbook.active
        header = [cell.value for cell in sheet[1]]
        columns = {
            str(name).strip(): index
            for index, name in enumerate(header)
            if name is not None and str(name).strip() != ""
        }

        missing = [name for name in ("性别", "近视") if name not in columns]
        if missing:
            raise ValueError(f"Excel 缺少必要列：{', '.join(missing)}")

        records: list[dict[str, object]] = []
        gender_index = columns["性别"]
        myopia_index = columns["近视"]

        for row_number, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            gender = row[gender_index] if gender_index < len(row) else None
            myopia_value = row[myopia_index] if myopia_index < len(row) else None
            myopia_text = str(myopia_value).strip() if myopia_value is not None else ""

            if gender is None or str(gender).strip() == "":
                if myopia_text != "":
                    warnings.append(
                        f"第 {row_number} 行性别为空，但近视列为“{myopia_text}”，已跳过该行。"
                    )
                continue

            gender_text = str(gender).strip()
            if gender_text not in EXPECTED_GENDERS:
                warnings.append(f"第 {row_number} 行性别为“{gender_text}”，将按独立分组统计。")

            if myopia_text not in EXPECTED_MYOPIA_VALUES:
                warnings.append(f"第 {row_number} 行近视列为“{myopia_text}”，已按未近视处理。")

            records.append({
                "gender": gender_text,
                "myopia": myopia_text == "是",
            })

        return sanitize_records(records)
    finally:
        workbook.close()


def extract_existing_state(
    html: str,
) -> tuple[list[dict[str, object]] | None, str | None, list[dict[str, object]]]:
    """解析页面中现有的 records、更新日期及历史快照列表。"""
    records_match = RECORDS_PATTERN.search(html)
    old_records: list[dict[str, object]] | None = None
    if records_match and records_match.group(2).strip():
        try:
            parsed = json.loads(records_match.group(2))
            if isinstance(parsed, list):
                old_records = sanitize_records(parsed)
        except json.JSONDecodeError:
            old_records = None

    updated_match = UPDATED_PATTERN.search(html)
    old_updated = updated_match.group(2).strip() if updated_match else None

    history_match = HISTORY_PATTERN.search(html)
    history: list[dict[str, object]] = []
    if history_match and history_match.group(2).strip():
        try:
            parsed_history = json.loads(history_match.group(2))
            if isinstance(parsed_history, list):
                history = parsed_history
        except json.JSONDecodeError:
            history = []

    return old_records, old_updated, history


def build_snapshot(records: list[dict[str, object]], snapshot_date: str) -> dict[str, object]:
    """生成用于历史趋势图的脱敏汇总节点。"""
    total = len(records)
    myopia = sum(1 for item in records if item["myopia"])
    female_items = [item for item in records if item["gender"] == "女"]
    male_items = [item for item in records if item["gender"] == "男"]
    return {
        "date": snapshot_date,
        "total": total,
        "myopia": myopia,
        "femaleTotal": len(female_items),
        "femaleMyopia": sum(1 for item in female_items if item["myopia"]),
        "maleTotal": len(male_items),
        "maleMyopia": sum(1 for item in male_items if item["myopia"]),
    }


def merge_history(
    history: list[dict[str, object]],
    snapshot: dict[str, object],
) -> list[dict[str, object]]:
    """合并当日汇总快照；同一天多次更新只保留最新一条。"""
    merged = [dict(item) for item in history]
    if merged and merged[-1].get("date") == snapshot["date"]:
        merged[-1] = snapshot
    else:
        merged.append(snapshot)
    return merged


def update_html(
    records: list[dict[str, object]],
    updated: str,
    html_path: Path = HTML_PATH,
    record_history: bool = True,
) -> None:
    html = html_path.read_text(encoding="utf-8")
    clean_records = sanitize_records(records)
    data = json.dumps(clean_records, ensure_ascii=False, separators=(",", ":"))

    _, _, existing_history = extract_existing_state(html)

    html, data_count = RECORDS_PATTERN.subn(
        lambda match: f"{match.group(1)}{data}{match.group(3)}",
        html,
        count=1,
    )
    if data_count != 1:
        raise ValueError('没有在 index.html 中找到 id="records-data" 的数据块')

    html, date_count = UPDATED_PATTERN.subn(
        lambda match: f"{match.group(1)}{updated}{match.group(3)}",
        html,
        count=1,
    )
    if date_count != 1:
        raise ValueError('没有在 index.html 中找到 id="dataUpdated" 的时间戳占位')

    if record_history and HISTORY_PATTERN.search(html):
        snapshot = build_snapshot(clean_records, updated)
        next_history = merge_history(existing_history, snapshot)
        history_json = json.dumps(next_history, ensure_ascii=False, separators=(",", ":"))
        html, _ = HISTORY_PATTERN.subn(
            lambda match: f"{match.group(1)}{history_json}{match.group(3)}",
            html,
            count=1,
        )

    html_path.write_text(html, encoding="utf-8")


def gender_summary(records: list[dict[str, object]]) -> str:
    order = {gender: index for index, gender in enumerate(EXPECTED_GENDERS)}
    genders = sorted(
        {str(item["gender"]) for item in records},
        key=lambda gender: (order.get(gender, len(order)), gender),
    )
    parts = []
    for gender in genders:
        items = [item for item in records if item["gender"] == gender]
        count = sum(1 for item in items if item["myopia"])
        rate = count / len(items) * 100
        parts.append(f"{gender} {count}/{len(items)}={rate:.1f}%")
    return "；".join(parts)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="从 Excel 更新班级近视率页面数据")
    parser.add_argument(
        "--allow-warnings",
        action="store_true",
        help="存在数据异常警告时仍写入 index.html（默认仅校验并拦截写入）",
    )
    parser.add_argument(
        "--touch-date",
        action="store_true",
        help="即使数据未发生变化，也强制更新页面数据日期为今天",
    )
    return parser.parse_args(argv)


def main(
    argv: list[str] | None = None,
    excel_path: Path = EXCEL_PATH,
    html_path: Path = HTML_PATH,
) -> int:
    args = parse_args(argv)
    warnings: list[str] = []
    records = read_records(warnings, excel_path=excel_path)
    if not records:
        print("错误：Excel 中没有有效记录，请检查「性别」列是否为空。", file=sys.stderr)
        return 1

    if warnings and not args.allow_warnings:
        print(
            f"发现 {len(warnings)} 条数据异常，已拦截写入 index.html（修正 Excel 后重跑，或加 --allow-warnings 强制写入）：",
            file=sys.stderr,
        )
        for message in warnings:
            print(f"  警告：{message}", file=sys.stderr)
        return 1

    html_text = html_path.read_text(encoding="utf-8")
    old_records, old_updated, _ = extract_existing_state(html_text)
    data_changed = old_records != records

    if data_changed or args.touch_date or not old_updated:
        updated = date.today().isoformat()
        update_html(records, updated, html_path=html_path, record_history=data_changed)
        action_text = "已更新 index.html"
    else:
        updated = old_updated
        action_text = "数据无变化，保留 index.html 原日期"

    total = len(records)
    myopia = sum(1 for item in records if item["myopia"])
    rate = myopia / total * 100 if total else 0
    print(f"{action_text}：{total} 人，{myopia} 人近视，近视率 {rate:.1f}%。数据日期 {updated}。")

    summary = gender_summary(records)
    if summary:
        print(f"性别分组：{summary}。")

    if warnings:
        print(f"存在 {len(warnings)} 条数据异常警告（已按 --allow-warnings 写入）：", file=sys.stderr)
        for message in warnings:
            print(f"  警告：{message}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
