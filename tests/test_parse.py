import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from tracker.parse import is_own, parse_dataforseo, parse_yahoo_jp  # noqa: E402
import run  # noqa: E402

FX = ROOT / "tests" / "fixtures"
BRANDS = ["japan green vietnam", "ジャパン・グリーン・ベトナム"]



def with_bing(cfg):
    """2026-12-12: Bing（edge-pc）は 2026-12-11 で計測をやめた（until）。Bing の処理そのもの（402・40102・不一致の送り直し）を
    確かめるテストでは、until を外した設定で動かす（テストの結果が今日の日付で変わらないように）。"""
    cfg = json.loads(json.dumps(cfg))
    for prof in cfg["profiles"].values():
        prof.pop("until", None)
    return cfg

class ParseTest(unittest.TestCase):
    def test_is_own(self):
        self.assertTrue(is_own("https://www.japangreen.vn/x/", "japangreen.vn"))
        self.assertTrue(is_own("japangreen.vn", "japangreen.vn"))
        self.assertFalse(is_own("https://notjapangreen.vn.example.com/", "japangreen.vn"))
        self.assertFalse(is_own("https://japangreen.vn.evil.com/", "japangreen.vn"))
        self.assertFalse(is_own("", "japangreen.vn"))

    def test_dataforseo(self):
        t = json.loads((FX / "dataforseo_task.json").read_text(encoding="utf-8"))
        p = parse_dataforseo(t, "japangreen.vn", BRANDS)
        self.assertEqual(p["rank"], 3)  # 広告・地図枠は数えず、organic の 3 番目
        self.assertEqual(p["url"], "https://www.japangreen.vn/outpatient-consultation/")
        self.assertEqual(p["local_rank"], 2)  # 地図枠は名前で一致
        self.assertTrue(p["has_local_pack"])
        self.assertEqual(p["top10"][:3], ["dym.asia", "www.vn.emb-japan.go.jp", "www.japangreen.vn"])

    def test_dataforseo_empty_and_error(self):
        p = parse_dataforseo({"status_code": 40000, "result": None}, "japangreen.vn", BRANDS)
        self.assertEqual(p["rank"], "")
        self.assertEqual(p["local_rank"], "")
        self.assertFalse(p["has_local_pack"])

    def test_yahoo(self):
        items = json.loads((FX / "apify_yahoo_jp.json").read_text(encoding="utf-8"))
        p = parse_yahoo_jp(items, "ジャパングリーンクリニック", "japangreen.vn")
        self.assertEqual(p["rank"], 1)
        q = parse_yahoo_jp(items, "ハノイ 病院", "japangreen.vn")
        self.assertEqual(q["rank"], "")
        self.assertEqual(q["top10"], ["dym.asia", "lotus-clinic.com"])
        r = parse_yahoo_jp(items, "存在しない語", "japangreen.vn")
        self.assertEqual(r["top10"], [])


class JobsTest(unittest.TestCase):
    def test_counts(self):
        cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
        jobs = run.build_jobs(cfg)
        by = {}
        for j in jobs:
            by[j["engine"]] = by.get(j["engine"], 0) + 1
        self.assertEqual(by, {"google": 104, "yahoo_jp": 17})  # google = PC 52 + iPhone 52（2026-11-12 Android は取りやめ・2026-12-12 から Bing なし）
        self.assertEqual(len({run.tag_of(j) for j in jobs}), len(jobs))  # tag が一意
        self.assertEqual(len(run.build_jobs(cfg, limit=2, yahoo=False)), 4 * 2 * 2)  # 4 地点 × 2 語 × 2 プロファイル（Chrome・iPhone）
        prof = {}
        for j in jobs:
            prof[j["profile"]] = prof.get(j["profile"], 0) + 1
        self.assertEqual(prof, {"chrome-pc": 52, "iphone": 52, "yahoo-pc": 17})
        # 2026-12-11（Bing の最後の日）までは edge-pc も測る
        last = run.build_jobs(cfg, day="2026-12-11")
        self.assertEqual(sum(1 for j in last if j["profile"] == "edge-pc"), 52)
        self.assertEqual(len(last), 173)
        self.assertFalse(any(j["os"] == "android" for j in jobs))  # 2026-11-12: Android は計測しない
        iphone = [j for j in jobs if j["profile"] == "iphone"][0]
        self.assertEqual((iphone["engine"], iphone["device"], iphone["os"]), ("google", "mobile", "ios"))


class SheetTestModeTest(unittest.TestCase):
    def test_writes_sample_rows_to_ranks_test(self):
        import argparse
        import os
        from unittest import mock
        cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
        args = argparse.Namespace(dry_run=True, limit=1, no_yahoo=False, sheet_test=True)
        env = {"SHEET_WEBAPP_URL": "https://example.invalid/exec", "SHEET_TOKEN": "dummy"}
        with mock.patch.dict(os.environ, env), mock.patch("tracker.sheets.append_rows") as ap, \
                mock.patch.object(run, "ROOT", ROOT):
            rows, errors = run.run(cfg, args, log=lambda *_: None)
        ap.assert_called_once()
        self.assertEqual(ap.call_args.kwargs["worksheet"], "ranks_test")
        self.assertEqual(len(rows), 2 * 4 + 1)  # chrome-pc・iphone × 4 地点 + Yahoo! JAPAN 1（2026-12-12 から Bing なし）
        self.assertEqual(set(rows[0]), set(run.HEADER))  # 新しい列も全部ある
        self.assertEqual({r["browser_profile"] for r in rows}, {"chrome-pc", "iphone", "yahoo-pc"})
        self.assertEqual(errors, [])
        self.assertTrue(all(r["status"] == "dry-run" for r in rows))


class AppsScriptClientTest(unittest.TestCase):
    def _fake(self, text):
        from unittest import mock
        res = mock.MagicMock()
        res.__enter__.return_value.read.return_value = text.encode("utf-8")
        res.__enter__.return_value.geturl.return_value = "https://script.googleusercontent.com/x"
        return mock.patch("urllib.request.urlopen", return_value=res)

    def test_posts_token_in_body_and_checks_ok(self):
        from tracker import sheets
        with self._fake('{"ok": true, "appended": 1, "sheet": "ranks_test"}') as uo:
            out = sheets.append_rows("https://example.invalid/exec", "tok", [{"date": "2026-11-05", "rank": 3}],
                                     worksheet="ranks_test")
        self.assertEqual(out["appended"], 1)
        req = uo.call_args.args[0]
        self.assertNotIn("tok", req.full_url)  # 合言葉は URL に載せない
        sent = json.loads(req.data.decode("utf-8"))
        self.assertEqual(sent["token"], "tok")
        self.assertEqual(sent["header"], sheets.HEADER)
        self.assertEqual(sent["rows"][0]["rank"], 3)
        self.assertEqual(sent["rows"][0]["url"], "")

    def test_raises_on_error_or_html(self):
        from tracker import sheets
        with self._fake('{"ok": false, "error": "bad token"}'):
            with self.assertRaises(sheets.SheetWriteError):
                sheets.append_rows("https://example.invalid/exec", "x", [])
        with self._fake("<html>sign in</html>"):
            with self.assertRaises(sheets.SheetWriteError):
                sheets.append_rows("https://example.invalid/exec", "x", [])


class RetryNoResultsTest(unittest.TestCase):
    def test_bing_40102_is_retried_until_ok(self):
        """Bing の 40102 は送り直し、2 回目で取れたら ok として記録する。"""
        import argparse
        import os
        from unittest import mock
        cfg = with_bing(json.loads((ROOT / "config.json").read_text(encoding="utf-8")))
        ok = json.loads((FX / "dataforseo_task.json").read_text(encoding="utf-8"))
        posted = []

        class FakeDFS:
            def __init__(self, *a):
                self.n = 0

            def post_tasks(self, eng, tasks, out=None, failed=None):
                out = [] if out is None else out
                for t in tasks:
                    self.n += 1
                    posted.append((eng, t["tag"]))
                    out.append((t["tag"], f"{eng}-{self.n}", 0.0018))
                return out

            def wait_all(self, ids, *a):
                # 最初に送った bing の 1 件目だけ 40102、ほかは成功
                return {tid: ({"status_code": 40102, "status_message": "No Search Results."}
                              if tid == first_bing[0] else ok) for tid in ids}

        first_bing = []
        orig_post = FakeDFS.post_tasks

        def post(self, eng, tasks, out=None, failed=None):
            out = orig_post(self, eng, tasks, out, failed)
            if eng == "bing" and not first_bing:
                first_bing.append(out[0][1])
            return out
        FakeDFS.post_tasks = post
        args = argparse.Namespace(dry_run=False, limit=1, no_yahoo=True, sheet_test=False)
        import tempfile
        with tempfile.TemporaryDirectory() as tmp, mock.patch("tracker.clients.DataForSEO", FakeDFS), \
                mock.patch.dict(os.environ, {"SHEET_WEBAPP_URL": ""}), mock.patch.object(run, "ROOT", Path(tmp)):
            rows, errors = run.run(cfg, args, log=lambda *_: None)
        self.assertEqual(errors, [])
        self.assertEqual(len(rows), 3 * 4)  # 3 プロファイル × 4 地点（2026-11-12 Android は取りやめ）
        self.assertEqual(sum(1 for e, _ in posted if e == "bing"), 4 + 1)  # 1 件だけ送り直し


class SecretSafetyTest(unittest.TestCase):
    """2026-11-05: 改行入りの APIFY_TOKEN でヘッダーが不正になり、例外文に鍵がそのまま入ってシートに書かれた。"""

    def test_env_strips_newline_and_redact_masks(self):
        import os
        from unittest import mock
        fake = "apify_api_" + "Ab12" * 8
        with mock.patch.dict(os.environ, {"APIFY_TOKEN": fake + "\n", "DFS_PASSWORD": "pw-secret-123"}):
            self.assertEqual(run.env("APIFY_TOKEN"), fake)
            msg = run.redact(f"Invalid header value b'Bearer {fake}\\n' / pw-secret-123")
        self.assertNotIn(fake, msg)
        self.assertNotIn("pw-secret-123", msg)
        self.assertNotIn("Ab12Ab12", run.redact("token apify_api_Ab12Ab12Ab12 leaked"))

    def test_yahoo_error_row_has_no_token(self):
        import argparse
        import os
        import tempfile
        from unittest import mock
        cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
        fake = "apify_api_" + "Zz98" * 8

        def boom(token, *a, **k):
            raise ValueError(f"Invalid header value b'Bearer {token}\\n'")
        args = argparse.Namespace(dry_run=False, limit=2, no_yahoo=False, sheet_test=False, only_yahoo=True)
        with tempfile.TemporaryDirectory() as tmp, mock.patch("tracker.clients.apify_yahoo_jp", boom), \
                mock.patch.dict(os.environ, {"APIFY_TOKEN": fake, "SHEET_WEBAPP_URL": ""}), \
                mock.patch.object(run, "ROOT", Path(tmp)):
            rows, errors = run.run(cfg, args, log=lambda *_: None)
        self.assertEqual(len(rows), 2)
        self.assertTrue(all(r["engine"] == "yahoo_jp" for r in rows))
        self.assertTrue(all(fake not in r["status"] for r in rows))


    def test_rows_recorded_counts_only_ok_rows_of_the_day(self):
        import tempfile
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "ranks.csv"
            lines = ["date,status", "2026-11-07,ok", "2026-11-07,error 40102", "2026-11-06,ok", "2026-11-07,ok"]
            p.write_text("\n".join(lines) + "\n", encoding="utf-8")
            self.assertEqual(run.rows_recorded("2026-11-07", p), 2)
            self.assertEqual(run.rows_recorded("2026-11-08", p), 0)
            self.assertEqual(run.rows_recorded("2026-11-07", Path(tmp) / "none.csv"), 0)




COMP = [{"id": "sakura", "domains": ["sakurahanoi.com"]}, {"id": "dym", "domains": ["jp-dymmedicalcenter.com.vn", "dym.asia"]}]


def _task(items):
    return {"status_code": 20000, "result": [{"items": items, "se_results_count": 1, "check_url": "x"}]}


class FeaturesTest(unittest.TestCase):
    """2026-11-12 追加: 競合の順位・AI 概要・強調スニペット・他の人はこちらも質問"""

    def test_competitors_best_rank(self):
        items = [{"type": "organic", "rank_group": 1, "url": "https://dym.asia/a"},
                 {"type": "organic", "rank_group": 2, "url": "https://www.japangreen.vn/"},
                 {"type": "organic", "rank_group": 4, "url": "https://jp-dymmedicalcenter.com.vn/b"}]
        p = parse_dataforseo(_task(items), "japangreen.vn", BRANDS, COMP, "google")
        self.assertEqual(p["rank"], 2)
        self.assertEqual(p["rank_dym"], 1)  # 2 つのドメインのうち上の方
        self.assertEqual(p["rank_sakura"], "")  # 圏外は空欄

    def test_boxes_without_ai_overview(self):
        """2026-11-12: AI 概要は取得しない（列も削除）。AI 概要が出ていても結果に入らない。"""
        items = [{"type": "ai_overview", "references": [{"url": "https://www.japangreen.vn/"}]},
                 {"type": "featured_snippet", "domain": "lotus-clinic.com", "url": "https://lotus-clinic.com/"},
                 {"type": "people_also_ask", "items": [{"type": "people_also_ask_element", "expanded_element": [
                     {"type": "people_also_ask_expanded_element", "url": "https://www.japangreen.vn/q/"}]}]},
                 {"type": "organic", "rank_group": 1, "url": "https://sakurahanoi.com/"}]
        p = parse_dataforseo(_task(items), "japangreen.vn", BRANDS, COMP, "google")
        self.assertNotIn("ai_overview", p)
        self.assertNotIn("ai_overview_own", p)
        self.assertEqual((p["featured_snippet_own"], p["paa_own"]), ("FALSE", "TRUE"))
        self.assertEqual(p["rank_sakura"], 1)

    def test_no_boxes_are_blank(self):
        items = [{"type": "organic", "rank_group": 1, "url": "https://www.japangreen.vn/"}]
        for eng in ("google", "bing"):
            p = parse_dataforseo(_task(items), "japangreen.vn", BRANDS, COMP, eng)
            self.assertEqual((p["featured_snippet_own"], p["paa_own"]), ("", ""))

    def test_yahoo_competitors(self):
        items = json.loads((FX / "apify_yahoo_jp.json").read_text(encoding="utf-8"))
        q = parse_yahoo_jp(items, "ハノイ 病院", "japangreen.vn", COMP)
        self.assertEqual(q["rank_dym"], 1)


class MigrateCsvTest(unittest.TestCase):
    def test_old_header_is_extended(self):
        import csv
        import tempfile
        from tracker.sheets import BASE_HEADER
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ranks.csv"
            with path.open("w", encoding="utf-8", newline="") as f:
                w = csv.writer(f)
                w.writerow(BASE_HEADER)
                w.writerow(["2026-11-11"] + ["x"] * (len(BASE_HEADER) - 1))
            self.assertTrue(run.migrate_csv(path))
            rows = list(csv.reader(path.open(encoding="utf-8", newline="")))
            self.assertEqual(rows[0], run.HEADER)
            self.assertEqual(len(rows[1]), len(run.HEADER))
            self.assertEqual(rows[1][0], "2026-11-11")
            self.assertFalse(run.migrate_csv(path))  # 2 回目は何もしない

    def test_ai_overview_columns_removed(self):
        """2026-11-12: AI 概要の列は CSV・シートから削除（鍵本さんの決定）。"""
        self.assertNotIn("ai_overview", run.HEADER)
        self.assertNotIn("ai_overview_own", run.HEADER)
        self.assertEqual(run.HEADER[17:19], ["featured_snippet_own", "paa_own"])


def _organic(*entries):
    """(url, title) の組から DataForSEO の task を作る（serp_check の試験用）。"""
    items = [{"type": "organic", "rank_group": n, "url": u, "domain": u.split("/")[2], "title": t}
             for n, (u, t) in enumerate(entries, 1)]
    return {"status_code": 20000, "result": [{"items": items, "se_results_count": 1, "check_url": "https://www.bing.com/search?q=x&cc=jp"}]}


GARBAGE = _organic(("https://www.r-project.org/", "R: The R Project for Statistical Computing"),
                   ("https://en.wikipedia.org/wiki/R_(programming_language)", "R (programming language) - Wikipedia"),
                   ("https://cran.r-project.org/", "The Comprehensive R Archive Network"))


class SerpCheckTest(unittest.TestCase):
    """2026-11-13: DataForSEO の Bing が別の検索語の結果ページを返す件の検出と送り直し。"""

    def setUp(self):
        self.cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
        self.terms = self.cfg["serp_check"]["terms"]

    def test_matches(self):
        from tracker.parse import serp_matches
        self.assertFalse(serp_matches(GARBAGE, self.terms))
        ok_title = _organic(("https://lotus-clinic.com/", "LOTUS CLINIC Hanoi | 日本語対応"))
        self.assertTrue(serp_matches(ok_title, self.terms))
        ok_url = _organic(("https://example.com/%E3%83%8F%E3%83%8E%E3%82%A4/", ""))  # URL の中の「ハノイ」（エンコード済み）
        self.assertTrue(serp_matches(ok_url, self.terms))
        ok_brand = _organic(("https://www.japan-green.com.sg/", "Japan Green Clinic"))
        self.assertTrue(serp_matches(ok_brand, self.terms))
        self.assertTrue(serp_matches({"status_code": 20000, "result": [{"items": []}]}, self.terms))  # 通常の結果が無ければ判定しない
        late = _organic(*[(f"https://x{i}.com/", "unrelated") for i in range(5)], ("https://www.japangreen.vn/", "Japan Green"))
        self.assertFalse(serp_matches(late, self.terms))  # 6 位以下は見ない

    def test_only_bing_is_checked(self):
        self.assertTrue(run.mismatched(GARBAGE, self.cfg, "bing"))
        self.assertFalse(run.mismatched(GARBAGE, self.cfg, "google"))
        st, parsed = run.dfs_row_parts(GARBAGE, self.cfg, "bing")
        self.assertEqual(st, run.MISMATCH)
        self.assertNotIn("rank", parsed)  # 順位は入れない（圏外に数えない）
        self.assertEqual(parsed["top10"][0], "www.r-project.org")
        self.assertEqual(run.dfs_row_parts(GARBAGE, self.cfg, "google")[0], "ok")

    def _run(self, answer):
        import argparse
        import os
        import tempfile
        from unittest import mock
        ok = json.loads((FX / "dataforseo_task.json").read_text(encoding="utf-8"))
        posted, calls = [], {"bing": 0}

        class FakeDFS:
            def __init__(self, *a):
                self.n = 0

            def post_tasks(self, eng, tasks, out=None, failed=None):
                out = [] if out is None else out
                for t in tasks:
                    self.n += 1
                    posted.append((eng, t["tag"]))
                    out.append((t["tag"], f"{eng}-{self.n}", 0.002))
                return out

            def wait_all(self, ids, *a):
                res = {}
                for tid, eng in ids.items():
                    if eng == "bing":
                        calls["bing"] += 1
                        res[tid] = answer(calls["bing"], ok)
                    else:
                        res[tid] = ok
                return res

        cfg = with_bing(self.cfg)
        cfg["poll"] = {"interval_sec": 0, "timeout_min": 1}
        args = argparse.Namespace(dry_run=False, limit=1, no_yahoo=True, sheet_test=False)
        with tempfile.TemporaryDirectory() as tmp, mock.patch("tracker.clients.DataForSEO", FakeDFS), \
                mock.patch.dict(os.environ, {"SHEET_WEBAPP_URL": ""}), mock.patch.object(run, "ROOT", Path(tmp)):
            rows, errors = run.run(cfg, args, log=lambda *_: None)
            ev = sorted((Path(tmp) / "data" / "evidence").glob("bing_failed_*.json"))
            self.evidence = json.loads(ev[0].read_text(encoding="utf-8")) if ev else []
        return rows, errors, posted

    def test_mismatch_is_resent_and_recovered(self):
        # Bing の 1 回目の 1 件目だけ不一致、送り直しで正しい結果
        rows, errors, posted = self._run(lambda n, ok: GARBAGE if n == 1 else ok)
        self.assertEqual(errors, [])
        self.assertEqual(sum(1 for e, _ in posted if e == "bing"), 4 + 1)  # 4 地点 + 送り直し 1
        self.assertTrue(all(r["status"] == "ok" for r in rows))

    def test_persistent_mismatch_is_not_counted_as_out_of_range(self):
        # Bing は何度送っても不一致 → config の回数まで送り直し、記録は error serp-mismatch（順位は空欄）
        rows, errors, posted = self._run(lambda n, ok: GARBAGE)
        bing = [r for r in rows if r["engine"] == "bing"]
        self.assertEqual(sum(1 for e, _ in posted if e == "bing"), 4 * (1 + self.cfg.get("retry_no_results", 2)))  # 初回 + 送り直し（config の回数）
        self.assertTrue(all(r["status"] == run.MISMATCH for r in bing))
        self.assertTrue(all(r["rank"] == "" for r in bing))
        self.assertEqual(len(errors), 4)
        self.assertTrue(all(r["status"] == "ok" for r in rows if r["engine"] == "google"))
        # 2026-11-26: 取れなかった Bing のタスクの資料（送り直し前のものも含む）
        n = 4 * (1 + self.cfg.get("retry_no_results", 2))
        self.assertEqual(len(self.evidence), n)
        e = self.evidence[0]
        self.assertEqual(e["kind"], "serp-mismatch")
        self.assertEqual(e["attempt"], 0)
        self.assertIn("keyword", e["task_post_payload"])
        self.assertEqual(e["task_get_advanced_response"]["status_code"], 20000)
        self.assertEqual({x["attempt"] for x in self.evidence}, set(range(1 + self.cfg.get("retry_no_results", 2))))

    def test_no_evidence_when_all_ok(self):
        rows, errors, posted = self._run(lambda n, ok: GARBAGE if n == 1 else ok)
        self.assertEqual(len(self.evidence), 1)  # 1 回目の不一致の 1 件だけ（送り直しで取れた）

    def test_result_keyword_compare(self):
        self.assertTrue(run.same_keyword("Japan Green  Vietnam clinic", "japan green vietnam clinic"))
        self.assertTrue(run.same_keyword("ハノイ+病院", "ハノイ 病院"))
        self.assertFalse(run.same_keyword("R programming", "Japan Green Vietnam Clinic"))
        self.assertEqual(run.result_keyword({"result": [{"keyword": "abc"}]}), "abc")
        self.assertIsNone(run.result_keyword({"status_code": 40102, "result": None}))


class PoisonDiagnoseTest(unittest.TestCase):
    """2026-11-26: resolve_poisoned_results の試し（記録はしない診断）"""

    def test_from_web_count(self):
        t = {"result": [{"items": [
            {"type": "organic", "checks": {"from_web": True}},
            {"type": "organic", "checks": ["from_web"]},
            {"type": "organic", "checks": {"from_web": False}},
            {"type": "organic"},
            {"type": "local_pack", "checks": ["from_web"]},
        ]}]}
        self.assertEqual(run.from_web_count(t), 2)
        self.assertEqual(run.from_web_count({}), 0)

    def test_resolve_poisoned_only_on_google(self):
        cfg = with_bing(json.loads((ROOT / "config.json").read_text(encoding="utf-8")))
        jobs = run.build_jobs(cfg, None, yahoo=False)
        g = [run.dfs_task(j, cfg) for j in jobs if j["engine"] == "google"]
        b = [run.dfs_task(j, cfg) for j in jobs if j["engine"] == "bing"]
        self.assertTrue(g and all(t.get("resolve_poisoned_results") is True for t in g))
        self.assertTrue(b and all("resolve_poisoned_results" not in t for t in b))
        off = dict(cfg, resolve_poisoned_results=False)
        self.assertTrue(all("resolve_poisoned_results" not in run.dfs_task(j, off) for j in jobs))

    def test_targets_google_brand_only(self):
        cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
        jobs = [j for j in run.build_jobs(cfg, None, yahoo=False) if j["engine"] == "google" and j["group"] == "brand"]
        self.assertEqual(len(jobs), 24)  # 指名語 12 組 × Chrome（PC）・Safari（iPhone）


class OnlyBetweenTest(unittest.TestCase):
    def test_window(self):
        import datetime as dt
        at = lambda h, m=0: dt.datetime(2026, 12, 2, h, m, tzinfo=run.ICT)
        self.assertTrue(run.in_window(at(9, 47), 8, 13))
        self.assertTrue(run.in_window(at(8, 0), 8, 13))
        self.assertFalse(run.in_window(at(13, 0), 8, 13))
        self.assertFalse(run.in_window(at(2, 56), 8, 13))  # 2026-12-02 の遅れた起動


class StricterSerpCheckTest(unittest.TestCase):
    """2026-12-04: 「ハノイ」だけの旅行の結果・法令サイトの結果が地名の判定をすり抜けていた件。"""

    def setUp(self):
        self.cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))

    def test_topic_terms(self):
        travel = _organic(("https://ja.wikipedia.org/wiki/%E3%83%8F%E3%83%8E%E3%82%A4", "ハノイ - Wikipedia"),
                          ("https://www.kkday.com/ja/", "ハノイ観光ツアー | KKday"),
                          ("https://vietvoice.jp/", "ハノイのおすすめ観光スポット"))
        self.assertTrue(run.mismatched(travel, self.cfg, "bing"))
        clinic = _organic(("https://sakurahanoi.com/", "さくらクリニック ハノイ"))
        self.assertFalse(run.mismatched(clinic, self.cfg, "bing"))
        brand = _organic(("https://www.instagram.com/japangreen/", "Japan Green Vietnam (@japangreen) Hanoi"))
        self.assertFalse(run.mismatched(brand, self.cfg, "bing"))
        vi = _organic(("https://example.vn/", "Phòng khám Nhật Bản tại Hà Nội"))
        self.assertFalse(run.mismatched(vi, self.cfg, "bing"))
        self.assertFalse(run.mismatched(travel, self.cfg, "google"))  # Google は見ない

    def test_duplicate_serps(self):
        def row(kw, rank="", rc="113000", top="ja.wikipedia.org vietvoice.jp www.kkday.com en.wikipedia.org www.travelwith.jp x.com",
                engine="bing", status="ok"):
            return {"date": "2026-12-04", "engine": engine, "browser_profile": "edge-pc", "device": "desktop", "os": "windows",
                    "locale": "JP-ja", "locale_label": "", "keyword": kw, "group": "general", "rank": rank, "url": "",
                    "local_rank": "", "has_local_pack": "FALSE", "top10": top, "results_count": rc, "status": status,
                    "check_url": "u", "rank_dym": "3"}
        rows = [row("ハノイ 日本人医師"), row("ハノイ クリニック"), row("ハノイ 病院", rc="6880", top="poste-vn.com dym.asia"),
                row("ハノイ 内視鏡", rank="5"), row("a", engine="google"), row("b", engine="google")]
        self.assertEqual(run.mark_duplicate_serps(rows, self.cfg), 2)
        self.assertEqual([r["status"] == run.MISMATCH for r in rows], [True, True, False, False, False, False])
        self.assertEqual(rows[0]["rank_dym"], "")  # 競合の順位も消す
        self.assertEqual(rows[0]["top10"].split()[0], "ja.wikipedia.org")  # 確かめ用に上位は残す


if __name__ == "__main__":
    unittest.main()
