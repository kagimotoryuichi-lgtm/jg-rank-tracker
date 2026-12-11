"""2026-12-11: Bing Webmaster Tools の API（GetQueryStats）の取り込みとダッシュボードの平均。"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "dashboard"))
import run  # noqa: E402
try:  # GitHub Actions には openpyxl が無い（ダッシュボードは手元で作る）。無ければダッシュボード側の確かめは飛ばす
    import build_excel_dashboard as dash  # noqa: E402
except ImportError:
    dash = None

ITEMS = [  # 文書の見本と同じ形（{"d": [...]} の中身）
    {"__type": "QueryStats:#Microsoft.Bing.Webmaster.Api", "AvgClickPosition": 2, "AvgImpressionPosition": 2,
     "Clicks": 1, "Date": "/Date(1765350000000-0700)/", "Impressions": 10, "Query": "ジャパングリーン　ハノイ"},
    {"AvgClickPosition": 0, "AvgImpressionPosition": 6, "Clicks": 0, "Date": "/Date(1765436400000-0700)/",
     "Impressions": 30, "Query": "ジャパングリーン ハノイ"},
    {"AvgClickPosition": 0, "AvgImpressionPosition": 40, "Clicks": 0, "Date": "/Date(1765436400000-0700)/",
     "Impressions": 5, "Query": "hanoi hospital"},
]


class WmtTest(unittest.TestCase):
    def test_date(self):
        self.assertEqual(run.wmt_date("/Date(1316156400000-0700)/"), "2011-09-16")
        self.assertEqual(run.wmt_date("/Date(1316156400000)/"), "2011-09-16")
        self.assertEqual(run.wmt_date(None), "")

    @unittest.skipIf(dash is None, "openpyxl が無い環境（GitHub Actions）")
    def test_merge_and_average(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "bing_wmt.csv"
            self.assertEqual(run.merge_wmt(ITEMS, path, "t1"), (3, 0))
            self.assertEqual(run.merge_wmt(ITEMS[1:2], path, "t2"), (0, 1))  # 同じ日・同じ語は置き換え
            got = dash.load_wmt(path, "2025-12-11")
            pos, imp = got[dash.norm_q("ジャパングリーン ハノイ")]  # 全角スペースも同じ語として合算
            self.assertEqual(imp, 40)
            self.assertAlmostEqual(pos, (2 * 10 + 6 * 30) / 40)
            self.assertEqual(got["hanoi hospital"], (40.0, 5))
            self.assertEqual(dash.load_wmt(path, "2026-03-01"), {})  # 期間外
            self.assertIsNone(dash.load_wmt(Path(d) / "none.csv", "2025-12-11"))

    def test_skip_without_key(self):
        logs = []
        with unittest.mock.patch.dict("os.environ", {"BING_WMT_KEY": ""}):
            self.assertIsNone(run.fetch_bing_wmt({}, logs.append))
        self.assertIn("未登録", logs[0])


import unittest.mock  # noqa: E402

if __name__ == "__main__":
    unittest.main()
