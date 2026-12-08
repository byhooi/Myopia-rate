from __future__ import annotations

import json
import tempfile
import unittest
from datetime import date
from pathlib import Path

import openpyxl

import update_page_data as upd


SAMPLE_HTML = """<!doctype html>
<html lang="zh-CN">
<body>
  <span id="dataUpdated">2026-12-01</span>
  <script type="application/json" id="records-data">[{"gender":"女","myopia":true},{"gender":"男","myopia":false}]</script>
  <script type="application/json" id="history-data">[{"date":"2026-12-01","total":2,"myopia":1,"femaleTotal":1,"femaleMyopia":1,"maleTotal":1,"maleMyopia":0}]</script>
</body>
</html>
"""


def write_excel(path: Path, rows: list[list[object]]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()


class UpdatePageDataTest(unittest.TestCase):
    def test_read_records_ignores_personal_columns_and_skips_blank_gender(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = Path(tmp) / "data.xlsx"
            write_excel(
                excel_path,
                [
                    ["座位号", "姓名", "性别", "近视"],
                    [1, "张三", "男", ""],
                    [2, "李四", "女", "是"],
                    [3, "空行", "", ""],
                ],
            )
            warnings: list[str] = []
            records = upd.read_records(warnings, excel_path=excel_path)

            self.assertEqual(warnings, [])
            self.assertEqual(
                records,
                [
                    {"gender": "男", "myopia": False},
                    {"gender": "女", "myopia": True},
                ],
            )
            self.assertTrue(all(set(r.keys()) == {"gender", "myopia"} for r in records))

    def test_read_records_warns_when_gender_blank_but_myopia_present(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = Path(tmp) / "data.xlsx"
            write_excel(
                excel_path,
                [
                    ["性别", "近视"],
                    [None, "是"],
                    ["女", "否"],
                ],
            )
            warnings: list[str] = []
            records = upd.read_records(warnings, excel_path=excel_path)

            self.assertEqual(len(records), 1)
            self.assertEqual(len(warnings), 1)
            self.assertIn("性别为空", warnings[0])

    def test_read_records_raises_on_missing_columns(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = Path(tmp) / "data.xlsx"
            write_excel(excel_path, [["姓名", "性别"], ["张三", "男"]])
            with self.assertRaises(ValueError):
                upd.read_records([], excel_path=excel_path)

    def test_main_blocks_write_on_warnings_unless_allowed(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            excel_path = tmp_dir / "data.xlsx"
            html_path = tmp_dir / "index.html"
            html_path.write_text(SAMPLE_HTML, encoding="utf-8")
            write_excel(
                excel_path,
                [
                    ["性别", "近视"],
                    ["女", "待查"],
                ],
            )

            exit_code = upd.main([], excel_path=excel_path, html_path=html_path)
            self.assertEqual(exit_code, 1)
            # 拦截写入，HTML 应保持不变
            self.assertEqual(html_path.read_text(encoding="utf-8"), SAMPLE_HTML)

            # 允许警告写入时更新 HTML，但仍返回退出码 1
            exit_code_forced = upd.main(
                ["--allow-warnings"],
                excel_path=excel_path,
                html_path=html_path,
            )
            self.assertEqual(exit_code_forced, 1)
            updated_recs, _, _ = upd.extract_existing_state(html_path.read_text(encoding="utf-8"))
            self.assertEqual(updated_recs, [{"gender": "女", "myopia": False}])

    def test_main_keeps_date_when_unchanged_and_updates_history_on_change(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            excel_path = tmp_dir / "data.xlsx"
            html_path = tmp_dir / "index.html"
            html_path.write_text(SAMPLE_HTML, encoding="utf-8")

            # 数据与 SAMPLE_HTML 完全一致：不改日期
            write_excel(
                excel_path,
                [
                    ["性别", "近视"],
                    ["女", "是"],
                    ["男", ""],
                ],
            )
            self.assertEqual(upd.main([], excel_path=excel_path, html_path=html_path), 0)
            _, kept_date, history = upd.extract_existing_state(html_path.read_text(encoding="utf-8"))
            self.assertEqual(kept_date, "2026-12-01")
            self.assertEqual(len(history), 1)

            # --touch-date 强制更新日期，但不重复写入历史快照
            self.assertEqual(
                upd.main(["--touch-date"], excel_path=excel_path, html_path=html_path),
                0,
            )
            _, touched_date, history_after_touch = upd.extract_existing_state(
                html_path.read_text(encoding="utf-8")
            )
            self.assertEqual(touched_date, date.today().isoformat())
            self.assertEqual(len(history_after_touch), 1)

            # 数据变化：更新日期并追加/合并历史节点
            write_excel(
                excel_path,
                [
                    ["性别", "近视"],
                    ["女", "是"],
                    ["男", "是"],
                ],
            )
            self.assertEqual(upd.main([], excel_path=excel_path, html_path=html_path), 0)
            new_recs, new_date, new_history = upd.extract_existing_state(
                html_path.read_text(encoding="utf-8")
            )
            self.assertEqual(new_date, date.today().isoformat())
            self.assertEqual(new_recs, [{"gender": "女", "myopia": True}, {"gender": "男", "myopia": True}])
            self.assertEqual(len(new_history), 2)
            self.assertEqual(new_history[-1]["myopia"], 2)

    def test_gender_summary_orders_female_then_male(self) -> None:
        summary = upd.gender_summary([
            {"gender": "男", "myopia": False},
            {"gender": "女", "myopia": True},
            {"gender": "女", "myopia": False},
        ])
        self.assertEqual(summary, "女 1/2=50.0%；男 0/1=0.0%")

    def test_update_html_raises_when_anchor_missing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            html_path = Path(tmp) / "broken.html"
            html_path.write_text("<html><body></body></html>", encoding="utf-8")
            with self.assertRaises(ValueError):
                upd.update_html([], "2026-12-08", html_path=html_path)


if __name__ == "__main__":
    unittest.main()
