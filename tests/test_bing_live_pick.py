"""2026-12-11: Bing の取得方式の試しで、朝に取れなかった組だけを地点ごとに選ぶ。"""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import run  # noqa: E402

LOC_A = {"id": "A", "label": "a", "location_code": 1, "language_code": "ja"}
LOC_B = {"id": "B", "label": "b", "location_code": 2, "language_code": "en"}


def job(loc, kw):
    return {"engine": "bing", "profile": "edge-pc", "device": "desktop", "os": "windows", "locale": loc, "kw": kw, "group": "g"}


def row(date, loc, kw, status):
    return {"date": date, "engine": "bing", "browser_profile": "edge-pc", "locale": loc, "keyword": kw, "status": status}


class PickTest(unittest.TestCase):
    def test_latest_day_failed_only_mixed_kinds(self):
        jobs = [job(LOC_A, k) for k in ("a1", "a2", "a3", "a4")] + [job(LOC_B, "b1")]
        rows = [
            row("2026-12-10", "A", "a1", "error 40102 No Search Results."),  # 前の日は見ない
            row("2026-12-11", "A", "a1", "error 40102 No Search Results."),
            row("2026-12-11", "A", "a2", "error 40102 No Search Results."),
            row("2026-12-11", "A", "a3", run.MISMATCH),
            row("2026-12-11", "A", "a4", "error 40102 No Search Results."),
            row("2026-12-11", "A", "a4", "ok"),                                 # 後で取れた組は除く
            row("2026-12-11", "B", "b1", "ok"),
        ]
        day, picked = run.failed_bing_jobs(rows, jobs, per_locale=2)
        self.assertEqual(day, "2026-12-11")
        self.assertEqual([j["kw"] for j, _ in picked], ["a1", "a3"])


if __name__ == "__main__":
    unittest.main()
