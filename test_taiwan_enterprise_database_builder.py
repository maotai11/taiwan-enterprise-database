import sqlite3
import tempfile
import unittest
from pathlib import Path

import pandas as pd

import taiwan_enterprise_database_builder as builder


class TaiwanEnterpriseBuilderTests(unittest.TestCase):
    def test_apply_column_mapping_renames_known_fields(self):
        df = pd.DataFrame(
            [
                {
                    "Business_Accounting_NO": "12345678",
                    "Company_Name": "測試公司",
                    "Responsible_Name": "王小明",
                }
            ]
        )

        renamed = builder.apply_column_mapping(df)

        self.assertIn("統一編號", renamed.columns)
        self.assertIn("企業名稱", renamed.columns)
        self.assertIn("負責人", renamed.columns)
        self.assertEqual(renamed.loc[0, "企業名稱"], "測試公司")

    def test_parse_industry_hierarchy_returns_three_levels(self):
        industry_map = {
            "F203010": "食品什貨、飲料零售業",
            "I301010": "資訊軟體服務業",
            "E801010": "室內裝潢業",
        }

        parsed = builder.parse_industry_hierarchy("F203010", industry_map)

        self.assertEqual(parsed["產業大類"], "F")
        self.assertEqual(parsed["產業中類"], "F203")
        self.assertEqual(parsed["產業細類"], "食品什貨、飲料零售業")

    def test_generate_sheet_names_splits_large_row_count(self):
        names = builder.generate_sheet_names("公司登記", builder.EXCEL_MAX_ROWS + 10)

        self.assertEqual(names, ["公司登記_1", "公司登記_2"])

    def test_build_search_clause_supports_all_filters(self):
        sql, params = builder.build_search_clause(
            city="臺北市",
            industry="資訊",
            min_capital=1000000,
            founded_year=2020,
        )

        self.assertIn("縣市 = ?", sql)
        self.assertIn("產業細類 LIKE ?", sql)
        self.assertIn("資本額 >= ?", sql)
        self.assertIn("substr(設立日期, 1, 4) = ?", sql)
        self.assertEqual(params, ["臺北市", "%資訊%", 1000000, "2020"])

    def test_search_clients_exports_excel(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            db_path = Path(tmp_dir) / "taiwan_enterprise.db"
            output_path = Path(tmp_dir) / "client_list.xlsx"
            conn = sqlite3.connect(db_path)
            conn.execute(
                """
                CREATE TABLE companies (
                    統一編號 TEXT,
                    企業名稱 TEXT,
                    縣市 TEXT,
                    產業細類 TEXT,
                    資本額 INTEGER,
                    設立日期 TEXT
                )
                """
            )
            conn.execute(
                """
                INSERT INTO companies VALUES
                ('12345678', '甲公司', '臺北市', '資訊軟體服務業', 5000000, '2020-01-05')
                """
            )
            conn.commit()
            conn.close()

            result = builder.search_clients(
                db_path=db_path,
                output_path=output_path,
                city="臺北市",
                industry="資訊",
                min_capital=1000000,
                founded_year=2020,
            )

            self.assertTrue(output_path.exists())
            self.assertEqual(len(result), 1)
            self.assertEqual(result.loc[0, "企業名稱"], "甲公司")


if __name__ == "__main__":
    unittest.main()
