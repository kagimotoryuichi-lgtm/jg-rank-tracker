"""検索順位の Excel ダッシュボードを作る。

使い方: python -X utf8 dashboard/build_excel_dashboard.py <ranks.csv または .tsv> <出力.xlsx> [日付 YYYY-MM-DD]
- 日付を省くと、データの最新日を使う
- 同じ日・同じ（ブラウザ・地点・検索語）が複数あるときは、取得できた（ok）最後の行を使う。無ければ最後の行
- 2026-11-07 にデザインを刷新: 日付と数字のカード・前日比・主な変化・グラフ 2 つ・色分け表（矢印つき）・地図の枠の表
"""
import csv
import datetime as dt
import json
import sys
from collections import Counter, OrderedDict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.worksheet.pagebreak import Break
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
CFG = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))

FONT = "Meiryo UI"
NAVY, GREEN = "2F4078", "249835"
CARD_BG = "F3F6FA"
CMP = "前日"  # 比べる日が前の暦日でないとき main で「前回」にする（2026-11-10）
UP, DOWN = "1E8E3E", "D0342C"
BANDS = [("1〜3 位", "2E9E5B", "FFFFFF"), ("4〜10 位", "9ED8B2", "1C4A2E"), ("11〜30 位", "FFE38F", "5C4700")]
OUT_BG, OUT_FG = "EEF0F3", "9AA0A8"
FAIL_BG, FAIL_FG = "F9D9C9", "A0441C"
MISS_BG, MISS_FG = "FCE8D6", "B35A12"
LINE_COLORS = {"chrome-pc": "2F4078", "edge-pc": "0F9D8A", "iphone": "7B61C9", "android": "C98A1E", "yahoo-pc": "E0533D"}

thin = Side(style="thin", color="D5D9E0")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

PROFILE_LABEL = {pid: p["label"] for pid, p in CFG["profiles"].items()}
LOCALE_LABEL = {l["id"]: l["label"] for l in CFG["locales"]}
YAHOO_NOTE_1105 = "・Yahoo! JAPAN は初回の全件計測で設定の不備（トークン）により失敗し、その後の確認で日本語 2 語だけ取得した。残りは「取得失敗」。翌日から全語を計測する。"
OUT, FAIL, NOTYET = "圏外", "取得失敗", "未計測"


def F(**kw):
    kw.setdefault("name", FONT)
    return Font(**kw)


def fill(c):
    return PatternFill("solid", fgColor=c)


H_FILL = fill(NAVY)


def load(path):
    text = Path(path).read_text(encoding="utf-8-sig")
    delim = "\t" if str(path).endswith(".tsv") else ","
    return list(csv.DictReader(text.splitlines(), delimiter=delim))


def pick_latest(rows, day):
    best = OrderedDict()
    for r in rows:
        if r["date"] != day:
            continue
        k = (r["browser_profile"], r["locale"], r["keyword"])
        if r["status"] == "ok" or k not in best or best[k]["status"] != "ok":
            best[k] = r
    return best


def style_header(ws, row, c1, c2):
    for c in range(c1, c2 + 1):
        x = ws.cell(row, c)
        x.fill, x.font, x.alignment, x.border = H_FILL, F(bold=True, color="FFFFFF", size=9), CENTER, BOX


def rank_of(r):
    """ok の行なら順位（int）か圏外（None）。ok でなければ False"""
    if not r or r["status"] != "ok":
        return False
    v = (r.get("rank") or "").strip()
    return int(float(v)) if v else None


WMT_DAYS = 28   # Bing Webmaster Tools の平均を取る日数（データは週ごとの更新で数日遅れるため長めに取る）
BING_WMT = None  # main() が data/bing_wmt.csv から入れる行の list（date, query, imp, clicks, pos）。ファイルが無ければ None


def norm_q(q):
    return " ".join(str(q or "").replace("　", " ").split()).lower()


def load_wmt_rows(path):
    """data/bing_wmt.csv → [{date, query, imp, clicks, pos}]。ファイルが無ければ None"""
    path = Path(path)
    if not path.exists():
        return None
    out = []
    with path.open(encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            try:
                imp, clk, pos = float(r["impressions"] or 0), float(r["clicks"] or 0), float(r["avg_impression_position"] or 0)
            except ValueError:
                continue
            if imp > 0 and pos > 0:
                out.append({"date": r["date"], "query": r["query"], "imp": imp, "clicks": clk, "pos": pos})
    return out


def wmt_window(rows, start, end):
    """期間内の検索語ごとの {正規化した語: [表示回数, クリック, 順位×表示回数, 表示用の語]}"""
    acc = {}
    for r in rows or []:
        if start <= r["date"] <= end:
            a = acc.setdefault(norm_q(r["query"]), [0.0, 0.0, 0.0, r["query"]])
            a[0] += r["imp"]
            a[1] += r["clicks"]
            a[2] += r["pos"] * r["imp"]
    return acc


def wmt_totals(acc):
    imp = sum(a[0] for a in acc.values())
    return {"imp": int(imp), "clicks": int(sum(a[1] for a in acc.values())),
            "pos": (sum(a[2] for a in acc.values()) / imp) if imp else None, "queries": len(acc)}


def load_wmt(path, day, days=WMT_DAYS):
    """2026-12-11: data/bing_wmt.csv（Bing Webmaster Tools の検索語ごとの値）から、day までの直近 days 日の
    平均掲載順位（表示回数で重み付け）と表示回数を検索語ごとに出す。ファイルが無ければ None"""
    path = Path(path)
    if not path.exists():
        return None
    start = (dt.date.fromisoformat(day) - dt.timedelta(days=days - 1)).isoformat()
    acc = {}
    with path.open(encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            if not (start <= r["date"] <= day):
                continue
            try:
                imp, pos = float(r["impressions"] or 0), float(r["avg_impression_position"] or 0)
            except ValueError:
                continue
            if imp <= 0 or pos <= 0:
                continue
            a = acc.setdefault(norm_q(r["query"]), [0.0, 0.0])
            a[0] += pos * imp
            a[1] += imp
    return {q: (v[0] / v[1], int(v[1])) for q, v in acc.items()}


def band_of(n):
    return 0 if n <= 3 else 1 if n <= 10 else 2


def active_profiles(day):
    """その日に計測していたブラウザ（config の since より前の日と、until より後の日は数えない）"""
    return [p for p, v in CFG["profiles"].items() if v.get("since", "") <= day and (not v.get("until") or day <= v["until"])]


def combos_all(profiles=None):
    return [(p, l["id"], k["kw"]) for l in CFG["locales"] for p in l["profiles"]
            for k in CFG["keywords"][l["keyword_set"]] if profiles is None or p in profiles]


def metrics(best, profiles=None):
    m = Counter()
    for key in combos_all(profiles):
        m["total"] += 1
        r = best.get(key)
        n = rank_of(r)
        if n is False:
            continue
        m["got"] += 1
        if n is not None:
            m["top30"] += 1
            m["top10"] += n <= 10
            m["first"] += n == 1
        if (r.get("local_rank") or "").strip():
            m["local"] += 1
    return m


def short(loc, p):
    return f"{LOCALE_LABEL[loc]}・{PROFILE_LABEL[p]}"


def movers(best, prev):
    """前日から順位が変わった組。(上がった, 下がった) を変化の大きい順に"""
    up, down = [], []
    for key in combos_all():
        a, b = rank_of(prev.get(key)), rank_of(best.get(key))
        if a is False or b is False or a == b:
            continue
        a2, b2 = (a or 31), (b or 31)  # 圏外は 31 位とみなして差を出す
        (up if b2 < a2 else down).append((abs(a2 - b2), key, a, b))
    return sorted(up, key=lambda x: -x[0]), sorted(down, key=lambda x: -x[0])


def rank_text(n):
    return OUT if n is None else f"{n} 位"


def card(ws, row, c1, label, value, unit, delta, sub="", top_color=None):
    """数字のカード（4 行 × 2 列）。delta は前日比（None なら sub を表示）"""
    c2 = c1 + 1
    for r in range(row, row + 4):
        for c in (c1, c2):
            ws.cell(r, c).fill = fill(CARD_BG)
    for c in (c1, c2):
        ws.cell(row, c).fill = fill(top_color or GREEN)  # 上の色帯
    ws.merge_cells(start_row=row + 1, start_column=c1, end_row=row + 1, end_column=c2)
    x = ws.cell(row + 1, c1, label)
    x.font, x.alignment = F(size=9, color="555B66", bold=True), CENTER
    ws.merge_cells(start_row=row + 2, start_column=c1, end_row=row + 2, end_column=c2)
    x = ws.cell(row + 2, c1)
    x.value = CellRichText([TextBlock(InlineFont(rFont=FONT, sz=26, b=True, color=NAVY), str(value)),
                            TextBlock(InlineFont(rFont=FONT, sz=10, color="555B66"), f" {unit}")])
    x.alignment = CENTER
    ws.merge_cells(start_row=row + 3, start_column=c1, end_row=row + 3, end_column=c2)
    x = ws.cell(row + 3, c1)
    if delta is None:
        x.value, x.font = sub or f"{CMP}のデータなし", F(size=9, color="8A8F98")
    else:
        mark = "▲" if delta > 0 else "▼" if delta < 0 else "±"
        col = UP if delta > 0 else DOWN if delta < 0 else "8A8F98"
        x.value = f"{CMP}比 {mark}{abs(delta)}" + (f"（{sub}）" if sub else "")
        x.font = F(size=9, bold=True, color=col)
    x.alignment = CENTER


def legend(ws, row, col, items):
    """色見本を並べる: items = [(文字, 背景, 文字色), ...]"""
    for i, (t, bg, fg) in enumerate(items):
        x = ws.cell(row, col + i, t)
        x.fill, x.font, x.alignment, x.border = fill(bg), F(size=8, color=fg, bold=True), CENTER, BOX


def paint_rank(x, rec, prv):
    n = rank_of(rec)
    if n is False:
        x.value = FAIL if rec else NOTYET
        x.fill, x.font = fill(FAIL_BG), F(size=8, color=FAIL_FG)
        return
    if n is None:
        bg, fg, txt = OUT_BG, OUT_FG, OUT
    else:
        bg, fg = BANDS[band_of(n)][1:]
        txt = str(n)
    a = rank_of(prv)
    tail = ""
    if a is not False:
        if n is not None and a is None:
            tail = " NEW"
        elif n is None and a is not None:
            tail = " ▼"
        elif n is not None and a is not None and n != a:
            tail = f" ▲{a - n}" if n < a else f" ▼{n - a}"
    x.fill = fill(bg)
    size = 10 if n else 8
    if not tail:
        x.value, x.font = txt, F(size=size, bold=bool(n), color=fg)
        return
    dark = n is not None and band_of(n) == 0
    tc = "FFFFFF" if dark else (UP if ("▲" in tail or "NEW" in tail) else DOWN)
    x.value = CellRichText([TextBlock(InlineFont(rFont=FONT, sz=size, b=bool(n), color=fg), txt),
                            TextBlock(InlineFont(rFont=FONT, sz=8, b=True, color=tc), tail)])


def paint_local(x, p, rec):
    if CFG["profiles"][p]["engine"] == "yahoo_jp":
        x.value, x.font = "対象外", F(size=8, color="B0B4BB")
        return
    if not rec or rec["status"] != "ok":
        x.value, x.fill, x.font = FAIL if rec else NOTYET, fill(FAIL_BG), F(size=8, color=FAIL_FG)
        return
    lr = (rec.get("local_rank") or "").strip()
    if lr:
        n = int(float(lr))
        bg, fg = BANDS[band_of(n)][1:]
        x.value, x.fill, x.font = str(n), fill(bg), F(size=10, bold=True, color=fg)
    elif rec.get("has_local_pack") == "TRUE":
        x.value, x.fill, x.font = "当院なし", fill(MISS_BG), F(size=8, bold=True, color=MISS_FG)
    else:
        x.value, x.font = "—", F(size=8, color="C0C4CB")


def heat(ws, top, title, keywords, cols, best, prev, field="rank"):
    """検索語 × (地点, ブラウザ) の色分け表。戻り値は次に使える行"""
    ws.cell(top, 1, title).font = F(bold=True, size=11, color=NAVY)
    ws.cell(top + 1, 1, "検索語")
    ws.cell(top + 1, 2, "種類")
    ws.merge_cells(start_row=top + 1, start_column=1, end_row=top + 2, end_column=1)
    ws.merge_cells(start_row=top + 1, start_column=2, end_row=top + 2, end_column=2)
    c = 3
    for loc, profs in cols:
        ws.cell(top + 1, c, LOCALE_LABEL[loc])
        if len(profs) > 1:
            ws.merge_cells(start_row=top + 1, start_column=c, end_row=top + 1, end_column=c + len(profs) - 1)
        for i, p in enumerate(profs):
            ws.cell(top + 2, c + i, PROFILE_LABEL[p])
        c += len(profs)
    last = c - 1
    style_header(ws, top + 1, 1, last)
    style_header(ws, top + 2, 1, last)
    ws.row_dimensions[top + 2].height = 26
    r = top + 3
    for k in keywords:
        x = ws.cell(r, 1, k["kw"])
        x.font, x.alignment, x.border = F(size=9), LEFT, BOX
        x = ws.cell(r, 2, "ブランド" if k["group"] == "brand" else "一般")
        x.font, x.alignment, x.border = F(size=8, color="555B66"), CENTER, BOX
        c = 3
        for loc, profs in cols:
            for p in profs:
                x = ws.cell(r, c)
                x.alignment, x.border = CENTER, BOX
                key = (p, loc, k["kw"])
                if field == "local_rank":
                    paint_local(x, p, best.get(key))
                else:
                    paint_rank(x, best.get(key), prev.get(key))
                c += 1
        ws.row_dimensions[r].height = 17
        r += 1
    return r + 1


def _path(url):
    """当院の URL → 表示用のパス（トップは「トップ /」）"""
    if not url:
        return ""
    from urllib.parse import unquote, urlsplit
    pth = unquote(urlsplit(url).path) or "/"
    return "トップ /" if pth == "/" else ("VI トップ /vi/" if pth == "/vi/" else pth)


def _cell(ws, r, c, v, size=9, bold=False, color="222222", align=None):
    x = ws.cell(r, c, v)
    x.border, x.font, x.alignment = BOX, F(size=size, bold=bold, color=color), align or CENTER
    return x


def build_extra(wb, rows, days, day, best):
    """2026-11-12 追加: 指名語の 7 日平均・出たページ／競合の順位／AI 概要などの枠。"""
    ws = wb.create_sheet("指名語・競合・枠", 1)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 27
    for c in range(3, 14):
        ws.column_dimensions[get_column_letter(c)].width = 10
    ws["A1"] = f"指名語の安定度・出たページ・競合・枠（{day}）"
    ws["A1"].font = F(bold=True, size=14, color=NAVY)

    # --- 1. 指名語の直近 7 日 ---
    last7 = [x for x in days if x <= day][-7:]
    picks = {x: pick_latest(rows, x) for x in last7}
    r = 3
    ws.cell(r, 1, f"1. 指名語の直近 7 日（{last7[0]}〜{last7[-1]}・取得できた日だけで数える）").font = F(bold=True, size=11, color=NAVY)
    ws.cell(r + 1, 1, "平均順位＝圏外を 31 位とみなした平均。1 位の日数＝取得できた日のうち 1 位だった日。今日出たページ＝この日、検索エンジンが出した当院のページ").font = F(size=8, color="8A8F98")
    r += 2
    for i, h in enumerate(["検索語", "地点・ブラウザ", "平均順位", "1 位の日数", "今日", "今日出たページ"], 1):
        ws.cell(r, i, h)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=11)
    style_header(ws, r, 1, 11)
    r += 1
    for l in CFG["locales"]:
        for k in CFG["keywords"][l["keyword_set"]]:
            if k["group"] != "brand":
                continue
            for pr in l["profiles"]:
                key = (pr, l["id"], k["kw"])
                got = [n for n in (rank_of(picks[x].get(key)) for x in last7) if n is not False]
                avg = round(sum((n or 31) for n in got) / len(got), 1) if got else ""
                firsts = sum(1 for n in got if n == 1)
                rec = best.get(key)
                _cell(ws, r, 1, k["kw"], align=LEFT)
                _cell(ws, r, 2, short(l["id"], pr), size=8, color="555B66", align=LEFT)
                x = _cell(ws, r, 3, avg, bold=True)
                if avg != "":
                    bg, fg = BANDS[band_of(int(avg))][1:] if avg <= 30 else (OUT_BG, OUT_FG)
                    x.fill, x.font = fill(bg), F(size=9, bold=True, color=fg)
                _cell(ws, r, 4, f"{firsts} / {len(got)} 日" if got else "")
                x = _cell(ws, r, 5, "")
                paint_rank(x, rec, None)
                ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=11)
                _cell(ws, r, 6, _path(rec.get("url")) if rec else "", size=8, color="555B66", align=LEFT)
                r += 1

    # --- 2. 出たページの内訳（今日・全部の組） ---
    r += 1
    ws.cell(r, 1, "2. 今日、当院のどのページが出たか（30 位以内の全部の組・多い順に 15 件）").font = F(bold=True, size=11, color=NAVY)
    r += 1
    ranked = [rec for rec in best.values() if rank_of(rec) not in (False, None)]
    cnt = Counter(_path(rec.get("url")) for rec in ranked)
    first = Counter(_path(rec.get("url")) for rec in ranked if rank_of(rec) == 1)
    for i, h in ((1, "ページ"), (3, "組数"), (4, "うち 1 位")):
        ws.cell(r, i, h)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    style_header(ws, r, 1, 4)
    r += 1
    for pth, n in cnt.most_common(15):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        _cell(ws, r, 1, pth, align=LEFT)
        ws.cell(r, 2).border = BOX
        _cell(ws, r, 3, n)
        _cell(ws, r, 4, first.get(pth, 0))
        r += 1

    # --- 3. 競合の順位 ---
    comps = CFG.get("competitors", [])
    measured = any(any((rec.get("rank_" + c["id"]) or "") != "" for c in comps)
                   for rec in best.values())
    r += 1
    ws.cell(r, 1, "3. 競合との比較（通常の検索結果・今日）").font = F(bold=True, size=11, color=NAVY)
    r += 1
    if not measured:
        ws.cell(r, 1, "この日は競合・枠をまだ計測していない（2026-11-13 の朝から計測）").font = F(size=9, color="8A8F98")
        return
    names = [("当院", "rank")] + [(c["label"], "rank_" + c["id"]) for c in comps]
    for i, h in enumerate(["", "30 位以内の組", "10 位以内", "1 位"], 1):
        ws.cell(r, i, h)
    style_header(ws, r, 1, 4)
    r += 1
    oks = [rec for rec in best.values() if rec.get("status") == "ok"]
    for nm, col in names:
        ns = [int(float(v)) for v in ((rec.get(col) or "").strip() for rec in oks) if v]
        own = nm == "当院"
        _cell(ws, r, 1, nm, bold=own, color=GREEN if own else "222222", align=LEFT)
        _cell(ws, r, 2, len(ns), bold=own)
        _cell(ws, r, 3, sum(n <= 10 for n in ns), bold=own)
        _cell(ws, r, 4, sum(n == 1 for n in ns), bold=own)
        r += 1
    r += 1
    for kset in ("ja", "en"):
        locs = [l for l in CFG["locales"] if l["keyword_set"] == kset and "chrome-pc" in l["profiles"]]
        ws.cell(r, 1, f"一般語の順位（Chrome（PC）・{'日本語' if kset == 'ja' else '英語'}の検索語。「—」＝30 位以内に無し）").font = F(bold=True, size=10, color=NAVY)
        r += 1
        ws.cell(r, 1, "検索語")
        c = 2
        for l in locs:
            ws.cell(r, c, LOCALE_LABEL[l["id"]])
            ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + len(names) - 1)
            c += len(names)
        style_header(ws, r, 1, c - 1)
        r += 1
        c = 2
        for l in locs:
            for nm, _ in names:
                ws.cell(r, c, nm)
                c += 1
        style_header(ws, r, 1, c - 1)
        ws.row_dimensions[r].height = 26
        r += 1
        for k in CFG["keywords"][kset]:
            if k["group"] == "brand":
                continue
            _cell(ws, r, 1, k["kw"], align=LEFT)
            c = 2
            for l in locs:
                rec = best.get(("chrome-pc", l["id"], k["kw"]))
                for nm, col in names:
                    x = _cell(ws, r, c, "")
                    if not rec or rec.get("status") != "ok":
                        x.value, x.fill, x.font = FAIL, fill(FAIL_BG), F(size=8, color=FAIL_FG)
                    else:
                        v = (rec.get(col) or "").strip()
                        if v:
                            n = int(float(v))
                            bg, fg = BANDS[band_of(n)][1:]
                            x.value, x.fill, x.font = n, fill(bg), F(size=9, bold=True, color=fg)
                        else:
                            x.value, x.font = "—", F(size=8, color="C0C4CB")
                    c += 1
            r += 1
        r += 1

    # --- 4. 強調スニペット・他の人はこちらも質問（AI 概要は 2026-11-12 に取りやめ） ---
    ws.cell(r, 1, "4. 検索結果の枠に当院が出たか（今日・全部の組）").font = F(bold=True, size=11, color=NAVY)
    r += 1
    for i, h in ((1, "枠"), (3, "枠が出た組"), (4, "うち当院あり")):
        ws.cell(r, i, h)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    style_header(ws, r, 1, 4)
    r += 1
    boxes = (
        ("強調スニペット（一番上の答えの枠）", lambda x: x.get("featured_snippet_own") in ("TRUE", "FALSE"),
         lambda x: x.get("featured_snippet_own") == "TRUE"),
        ("他の人はこちらも質問", lambda x: x.get("paa_own") in ("TRUE", "FALSE"), lambda x: x.get("paa_own") == "TRUE"),
    )
    for label, shown, own in boxes:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        _cell(ws, r, 1, label, align=LEFT)
        ws.cell(r, 2).border = BOX
        _cell(ws, r, 3, sum(1 for x in oks if shown(x)))
        _cell(ws, r, 4, sum(1 for x in oks if own(x)), bold=True, color=GREEN)
        r += 1

BING_COLOR = "0F9D8A"


def _wmt_periods(day):
    d0 = dt.date.fromisoformat(day)
    cur = ((d0 - dt.timedelta(days=WMT_DAYS - 1)).isoformat(), day)
    prv = ((d0 - dt.timedelta(days=2 * WMT_DAYS - 1)).isoformat(), (d0 - dt.timedelta(days=WMT_DAYS)).isoformat())
    return cur, prv


def _pos_txt(v):
    return "—" if v is None else f"{v:.1f}"


def bing_cards(ws, row, day):
    """1 ページ目の Bing 公式の要点（直近 28 日・前の 28 日と比べる）。データが無ければ一言だけ"""
    ws.cell(row, 1, f"Bing 公式（Bing Webmaster Tools・直近 {WMT_DAYS} 日）").font = F(bold=True, size=11, color=NAVY)
    if BING_WMT is None:
        ws.cell(row + 1, 1, "Bing Webmaster Tools のデータはまだ取り込まれていない").font = F(size=9, color="8A8F98")
        return
    (cs, ce), (ps, pe) = _wmt_periods(day)
    cur, prv = wmt_totals(wmt_window(BING_WMT, cs, ce)), wmt_totals(wmt_window(BING_WMT, ps, pe))
    last = max((r["date"] for r in BING_WMT), default="")
    ws.cell(row, 6, f"データは週ごと・約 1 週遅れ（最新 {last}）。詳しくは最後のページ").font = F(size=8, color="8A8F98")

    def dl(k):
        return cur[k] - prv[k] if prv["imp"] else None
    ws.row_dimensions[row + 1].height = 5
    ws.row_dimensions[row + 3].height = 42
    card(ws, row + 1, 1, "表示回数", cur["imp"], "回", None, sub=f"前の {WMT_DAYS} 日 {prv['imp']} 回", top_color=BING_COLOR)
    card(ws, row + 1, 3, "クリック", cur["clicks"], "回", None, sub=f"前の {WMT_DAYS} 日 {prv['clicks']} 回", top_color=BING_COLOR)
    card(ws, row + 1, 5, "平均掲載順位", _pos_txt(cur["pos"]), "位", None,
         sub=f"前の {WMT_DAYS} 日 {_pos_txt(prv['pos'])} 位", top_color=BING_COLOR)
    card(ws, row + 1, 7, "表示された検索語", cur["queries"], "語", None, sub=f"前の {WMT_DAYS} 日 {prv['queries']} 語",
         top_color=BING_COLOR)


def bing_section(ws, g, top, day):
    """最後のページ: Bing 公式（Bing Webmaster Tools）の詳細。戻り値は次に使える行"""
    (cs, ce), _ = _wmt_periods(day)
    acc = wmt_window(BING_WMT, cs, ce)
    last = max((r["date"] for r in BING_WMT), default="")
    ws.cell(top, 1, "Bing 公式 — Bing Webmaster Tools の実績").font = F(bold=True, size=14, color=NAVY)
    ws.cell(top + 1, 1, f"当院が Bing の検索結果に表示された実績（Bing 自身の集計）。直近 {WMT_DAYS} 日＝{cs}〜{ce}。"
                        f"データは週ごと・約 1 週遅れ（最新 {last}）。地点（日本・ハノイ）は分かれない").font = F(size=8, color="8A8F98")

    # 週ごとの推移（グラフ用シートに元データ）
    dates = sorted({r["date"] for r in BING_WMT})[-26:]
    g.append([])
    g.append(["Bing 週", "表示回数", "平均掲載順位"])
    head = g.max_row
    for d in dates:
        t = wmt_totals(wmt_window(BING_WMT, d, d))
        g.append([f"{int(d[5:7])}/{int(d[8:])}", t["imp"], round(t["pos"], 1) if t["pos"] else None])
    lastrow = g.max_row
    r = top + 3
    ws.cell(r, 1, "表示回数（週ごと・直近 26 週）").font = F(bold=True, size=10, color=NAVY)
    ws.cell(r, 8, "平均掲載順位（週ごと・上ほど上位）").font = F(bold=True, size=10, color=NAVY)
    if len(dates) >= 2:
        bc = BarChart()
        bc.height, bc.width = 7, 15.8
        bc.add_data(Reference(g, min_col=2, min_row=head, max_row=lastrow), titles_from_data=True)
        bc.set_categories(Reference(g, min_col=1, min_row=head + 1, max_row=lastrow))
        bc.series[0].graphicalProperties.solidFill = BING_COLOR
        bc.legend = None
        bc.x_axis.delete = bc.y_axis.delete = False
        bc.y_axis.majorGridlines = None
        bc.gapWidth = 50
        ws.add_chart(bc, f"A{r + 1}")
        pc = LineChart()
        pc.height, pc.width = 7, 11.2
        pc.add_data(Reference(g, min_col=3, min_row=head, max_row=lastrow), titles_from_data=True)
        pc.set_categories(Reference(g, min_col=1, min_row=head + 1, max_row=lastrow))
        s_ = pc.series[0]
        s_.graphicalProperties.line.solidFill = BING_COLOR
        s_.graphicalProperties.line.width = 28000
        s_.marker.symbol, s_.marker.size = "circle", 6
        s_.marker.graphicalProperties.solidFill = s_.marker.graphicalProperties.line.solidFill = BING_COLOR
        s_.smooth = False
        pc.legend = None
        pc.x_axis.delete = pc.y_axis.delete = False
        pc.y_axis.scaling.orientation = "maxMin"
        pc.y_axis.scaling.min = 1
        pc.x_axis.tickLblPos = "high"  # 上下を逆にしても日付は下に
        pc.display_blanks = "gap"
        ws.add_chart(pc, f"H{r + 1}")
    r += 19

    # 左: 計測している検索語の Bing 公式／右: 表示回数の多い検索語
    ws.cell(r, 1, f"計測している検索語の Bing 公式（直近 {WMT_DAYS} 日）").font = F(bold=True, size=10, color=NAVY)
    ws.cell(r, 7, f"表示回数の多い検索語（直近 {WMT_DAYS} 日・上位 25）").font = F(bold=True, size=10, color=NAVY)
    r += 1
    for c, h in ((1, "検索語"), (2, "種類"), (3, "表示"), (4, "クリック"), (5, "平均順位"),
                 (7, "検索語"), (10, "表示"), (11, "クリック"), (12, "平均順位")):
        ws.cell(r, c, h)
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
    style_header(ws, r, 1, 5)
    style_header(ws, r, 7, 12)
    r += 1

    def pos_cell(x, v):
        x.alignment, x.border = CENTER, BOX
        if v is None:
            x.value, x.font = "表示なし", F(size=8, color="A0A4AB")
            return
        bg, fg = BANDS[band_of(max(1, round(v)))][1:] if v <= 30.5 else (OUT_BG, OUT_FG)
        x.value, x.fill, x.font = round(v, 1), fill(bg), F(size=9, bold=True, color=fg)

    kws = CFG["keywords"]["ja"] + CFG["keywords"]["en"]
    top_q = sorted(acc.values(), key=lambda a: (-a[0], a[3]))[:25]
    for i in range(max(len(kws), len(top_q))):
        if i < len(kws):
            k = kws[i]
            a = acc.get(norm_q(k["kw"]))
            _cell(ws, r + i, 1, k["kw"], align=LEFT)
            _cell(ws, r + i, 2, "ブランド" if k["group"] == "brand" else "一般", size=8, color="555B66")
            _cell(ws, r + i, 3, int(a[0]) if a else "")
            _cell(ws, r + i, 4, int(a[1]) if a else "")
            pos_cell(ws.cell(r + i, 5), a[2] / a[0] if a else None)
        if i < len(top_q):
            a = top_q[i]
            ws.merge_cells(start_row=r + i, start_column=7, end_row=r + i, end_column=9)
            _cell(ws, r + i, 7, a[3], align=LEFT)
            for c in (8, 9):
                ws.cell(r + i, c).border = BOX
            _cell(ws, r + i, 10, int(a[0]))
            _cell(ws, r + i, 11, int(a[1]))
            pos_cell(ws.cell(r + i, 12), a[2] / a[0])
        ws.row_dimensions[r + i].height = 16
    r += max(len(kws), len(top_q))
    ws.cell(r, 1, "※ 平均順位＝Bing での平均掲載順位（表示回数で重み付け）。表示なし＝期間中に当院が Bing に表示されなかったか、"
                  "Bing の「上位の検索語」に入らなかった語").font = F(size=8, color="8A8F98")
    return r + 2


def build_dashboard(wb, rows, days, day, best, prev_day, prev):
    kw_ja, kw_en = CFG["keywords"]["ja"], CFG["keywords"]["en"]
    ws = wb.active
    ws.title = "ダッシュボード"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 8
    for c in range(3, 13):
        ws.column_dimensions[get_column_letter(c)].width = 11.5

    # --- 見出し ---
    for c in range(1, 13):
        ws.cell(1, c).fill = H_FILL
    ws.row_dimensions[1].height = 32
    x = ws.cell(1, 1, "  japangreen.vn 検索順位ダッシュボード")
    x.font, x.alignment = F(bold=True, size=16, color="FFFFFF"), Alignment(vertical="center")
    ws.merge_cells("A2:L2")
    x = ws.cell(2, 1, "当院（japangreen.vn）が通常の検索結果で何位に出たか（30 位まで）。"
                      "「組」＝検索語 × ブラウザ × 地点。ブラウザ＝" + "・".join(PROFILE_LABEL[p] for p in CFG["profiles"]))
    x.font, x.alignment = F(size=9, color="555B66"), Alignment(vertical="center")
    ws.row_dimensions[2].height = 20

    # --- 日付と数字のカード（4〜7 行目） ---
    cur = metrics(best)
    # 前日比は、両方の日に計測していたブラウザだけで比べる（ブラウザを足した日に数が跳ねないように）
    both = active_profiles(prev_day) if prev_day else None
    cur_both, pm = metrics(best, both), (metrics(prev, both) if prev else None)
    for c in (1, 2):
        ws.cell(4, c).fill = fill(NAVY)
        for r in range(5, 8):
            ws.cell(r, c).fill = fill(CARD_BG)
    for r, txt, font in (
        (5, "計測日（ベトナム時間）", F(size=9, color="555B66", bold=True)),
        (6, f"{int(day[5:7])}/{int(day[8:])}（{'月火水木金土日'[dt.date.fromisoformat(day).weekday()]}）",
         F(size=24, bold=True, color=NAVY)),
        (7, f"{day[:4]} 年 ／ 比べる日 {prev_day}" if prev_day else f"{day[:4]} 年 ／ 初回", F(size=9, color="8A8F98")),
    ):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        x = ws.cell(r, 1, txt)
        x.font, x.alignment = font, CENTER
    ws.row_dimensions[4].height = 5
    ws.row_dimensions[6].height = 42

    def d(k):
        return None if pm is None else cur_both[k] - pm[k]
    tot = cur["total"]
    card(ws, 4, 3, "30 位以内に入った組", cur["top30"], f"/ {tot} 組", d("top30"))
    card(ws, 4, 5, "10 位以内（1 ページ目）", cur["top10"], "組", d("top10"))
    card(ws, 4, 7, "1 位", cur["first"], "組", d("first"))
    card(ws, 4, 9, "地図の枠に当院", cur["local"], "組", d("local"),
         sub="Google・Bing" if "edge-pc" in CFG["profiles"] else "Google")
    rate = round(100 * cur["got"] / tot) if tot else 0
    card(ws, 4, 11, "取得できた割合", rate, "%", None, sub=f"{cur['got']} / {tot} 組（失敗 {tot - cur['got']}）")

    # --- 前日からの主な変化（9〜14 行目） ---
    ws.cell(9, 1, f"{CMP}（{int(prev_day[5:7])}/{int(prev_day[8:])}）からの主な変化" if prev_day else "前日からの主な変化").font = F(bold=True, size=12, color=NAVY)
    ws.cell(9, 2, "変化の大きい順に 4 件（圏外は 31 位とみなす）").font = F(size=8, color="8A8F98")
    up, down = movers(best, prev) if prev else ([], [])
    for j, (head, items, col, c0) in enumerate((("上がった", up, UP, 1), ("下がった", down, DOWN, 7))):
        ws.merge_cells(start_row=10, start_column=c0, end_row=10, end_column=c0 + 5)
        x = ws.cell(10, c0, f" {'▲' if j == 0 else '▼'} {head}（{len(items)} 組）")
        x.font, x.alignment = F(bold=True, size=10, color="FFFFFF"), Alignment(vertical="center")
        for c in range(c0, c0 + 6):
            ws.cell(10, c).fill = fill(col)
        for i in range(4):
            r = 11 + i
            ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c0 + 5)
            for c in range(c0, c0 + 6):
                ws.cell(r, c).fill = fill("FAFBFC")
            x = ws.cell(r, c0)
            if i < len(items):
                _, (p, loc, kw), a, b = items[i]
                x.value = CellRichText([
                    TextBlock(InlineFont(rFont=FONT, sz=9, b=True, color="222222"), kw),
                    TextBlock(InlineFont(rFont=FONT, sz=8, color="8A8F98"), f"　{short(loc, p)}　"),
                    TextBlock(InlineFont(rFont=FONT, sz=9, b=True, color=col), f"{rank_text(a)} → {rank_text(b)}")])
            elif i == 0:
                x.value, x.font = (f"{CMP}のデータなし" if not prev else "なし"), F(size=9, color="8A8F98")
            x.alignment = Alignment(vertical="center", indent=1)
            ws.row_dimensions[r].height = 18

    # --- グラフの元データ（別シート。非表示の列はグラフに出ないため） ---
    g = wb.create_sheet("グラフ用")
    g["A1"] = "ダッシュボードのグラフの元データ（自動で作る。編集不要）"
    g.append([])
    g.append(["地点・ブラウザ"] + [b[0] for b in BANDS] + [OUT, FAIL])
    band_head = g.max_row
    for l in CFG["locales"]:
        for p in l["profiles"]:
            cnt = Counter()
            for k in CFG["keywords"][l["keyword_set"]]:
                n = rank_of(best.get((p, l["id"], k["kw"])))
                cnt["fail" if n is False else "out" if n is None else band_of(n)] += 1
            g.append([short(l["id"], p), cnt[0], cnt[1], cnt[2], cnt["out"], cnt["fail"]])
    band_last = g.max_row
    g.append([])
    g.append(["日付"] + [PROFILE_LABEL[p] for p in CFG["profiles"]])
    trend_head = g.max_row
    blank = []  # 計測できなかった（そのブラウザの取得が 0 件の）日 → 0 ではなく空白にする（2026-11-10）
    for dd in [x for x in days if x <= day][-30:]:
        b = pick_latest(rows, dd)
        vals = []
        for p in CFG["profiles"]:
            keys = [key for key in combos_all() if key[0] == p]
            if not any(rank_of(b.get(key)) is not False for key in keys):
                vals.append(None)
                blank.append((dd, PROFILE_LABEL[p]))
                continue
            vals.append(sum(1 for key in keys if rank_of(b.get(key)) not in (False, None)))
        g.append([f"{int(dd[5:7])}/{int(dd[8:])}"] + vals)
    trend_last = g.max_row
    g.column_dimensions["A"].width = 32

    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "bar", "stacked", 100
    ch.height, ch.width = 11.5, 15.8  # A〜F 列の幅
    ch.add_data(Reference(g, min_col=2, max_col=5, min_row=band_head, max_row=band_last), titles_from_data=True)
    ch.set_categories(Reference(g, min_col=1, min_row=band_head + 1, max_row=band_last))
    for s_, colr in zip(ch.series, [BANDS[0][1], BANDS[1][1], BANDS[2][1], "D5D9E0"]):
        s_.graphicalProperties.solidFill = colr
        s_.graphicalProperties.line.solidFill = "FFFFFF"
    ch.x_axis.scaling.orientation = "maxMin"
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.majorGridlines = None
    ch.y_axis.scaling.min = 0
    ch.y_axis.crosses = "max"  # 項目を上から並べても数値の軸は下に
    ch.legend = None  # 色の見方は表の上に出す
    ch.gapWidth = 40
    # 2026-12-11（鍵本さん「1 ページ目を要点だけに」）: 順位の内訳は 2 ページ目へ
    P2 = 43
    ws.cell(P2, 1, "順位の内訳（検索語の数）").font = F(bold=True, size=11, color=NAVY)
    legend(ws, P2, 2, [(BANDS[0][0], BANDS[0][1], BANDS[0][2]), (BANDS[1][0], BANDS[1][1], BANDS[1][2]),
                       (BANDS[2][0], BANDS[2][1], BANDS[2][2]), (OUT, "D5D9E0", "555B66")])
    ws.add_chart(ch, f"A{P2 + 1}")

    lc = LineChart()
    lc.height, lc.width = 8.6, 27.6  # A〜L 列の全幅（1 ページ目）
    lc.add_data(Reference(g, min_col=2, max_col=1 + len(CFG["profiles"]), min_row=trend_head, max_row=trend_last),
                titles_from_data=True)
    lc.set_categories(Reference(g, min_col=1, min_row=trend_head + 1, max_row=trend_last))
    for s_, colr in zip(lc.series, [LINE_COLORS.get(p, "8A8F98") for p in CFG["profiles"]]):
        s_.graphicalProperties.line.solidFill = colr
        s_.graphicalProperties.line.width = 28000
        s_.marker.symbol = "circle"
        s_.marker.size = 7
        s_.marker.graphicalProperties.solidFill = colr
        s_.marker.graphicalProperties.line.solidFill = colr
        s_.smooth = False
    lc.x_axis.delete = False
    lc.y_axis.delete = False
    lc.y_axis.scaling.min = 0
    lc.legend.position = "t"
    lc.x_axis.tickLblSkip = 2
    lc.display_blanks = "gap"
    ws.cell(16, 1, "30 位以内に入った組数の推移（ブラウザ別・直近 30 日）").font = F(bold=True, size=11, color=NAVY)
    ws.add_chart(lc, "A17")
    note = "※ ベトナムは 11/6 からハノイ市で計測（11/5 は国単位）。11/5 の Yahoo! JAPAN は設定の不備で 2 語のみ"
    ws.cell(34, 1, note).font = F(size=8, color="8A8F98")
    if blank:
        bd = OrderedDict()
        for dd, lab in blank:
            bd.setdefault(f"{int(dd[5:7])}/{int(dd[8:])}", []).append(lab)
        txt = "／".join(f"{k}＝{'・'.join(v)}" for k, v in bd.items())
        ws.cell(35, 1, f"※ 計測できなかった日は空白（{txt}）。DataForSEO の残高切れなど").font = F(size=8, color="8A8F98")

    bing_cards(ws, 37, day)
    ws.row_breaks.append(Break(id=P2 - 1))  # ここまでが 1 ページ目（要点）

    # --- 色分け表（2 ページ目） ---
    nxt = P2 + 30
    ws.cell(nxt, 1, f"色の見方（表の中の ▲▼ は{CMP}（{int(prev_day[5:7])}/{int(prev_day[8:])}）からの変化）" if prev_day else "色の見方（表の中の ▲▼ は前日からの変化）").font = F(bold=True, size=9, color="555B66")
    legend(ws, nxt, 3, [(BANDS[0][0], BANDS[0][1], BANDS[0][2]), (BANDS[1][0], BANDS[1][1], BANDS[1][2]),
                        (BANDS[2][0], BANDS[2][1], BANDS[2][2]), (OUT, OUT_BG, OUT_FG), (FAIL, FAIL_BG, FAIL_FG),
                        ("▲ 上がった", "FFFFFF", UP), ("▼ 下がった", "FFFFFF", DOWN), ("NEW 圏外から", "FFFFFF", UP)])
    nxt += 2
    ja_cols = [(l["id"], l["profiles"]) for l in CFG["locales"] if l["keyword_set"] == "ja"]
    en_cols = [(l["id"], l["profiles"]) for l in CFG["locales"] if l["keyword_set"] == "en"]
    nxt = heat(ws, nxt, "日本語の検索語 — 通常の検索結果の順位", kw_ja, ja_cols, best, prev)
    ws.row_breaks.append(Break(id=nxt - 1))  # 英語の表からは 2 ページ目
    nxt = heat(ws, nxt, "英語の検索語 — 通常の検索結果の順位", kw_en, en_cols, best, prev)

    ws.cell(nxt, 1, "地図の枠（検索結果に出る Google マップ・Bing の地図の枠）").font = F(bold=True, size=12, color=NAVY)
    nxt += 1
    ws.cell(nxt, 1, "色の見方").font = F(bold=True, size=9, color="555B66")
    legend(ws, nxt, 3, [("数字＝位置", BANDS[0][1], BANDS[0][2]), ("当院なし", MISS_BG, MISS_FG),
                        ("— 枠が出ない", "FFFFFF", "A0A4AB")])
    ws.merge_cells(start_row=nxt + 1, start_column=1, end_row=nxt + 1, end_column=12)
    ws.cell(nxt + 1, 1, "「当院なし」＝地図の枠は出たが当院が入っていない語。Google ビジネスプロフィールの改善（MEO）で狙える").font = \
        F(size=8, bold=True, color=MISS_FG)
    nxt = heat(ws, nxt + 3, "日本語の検索語 — 地図の枠での当院の位置", kw_ja, ja_cols, best, prev, field="local_rank")
    nxt = heat(ws, nxt, "英語の検索語 — 地図の枠での当院の位置", kw_en, en_cols, best, prev, field="local_rank")

    if BING_WMT is not None:  # 2026-12-11（鍵本さん「Bing 公式を独立した欄に」）: 最後のページ
        ws.row_breaks.append(Break(id=nxt - 1))
        nxt = bing_section(ws, g, nxt, day)

    ws.print_area = f"A1:L{nxt}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.print_options.horizontalCentered = True


def main(src, out, day=None):
    rows = load(src)
    days = sorted({r["date"] for r in rows})
    day = day or days[-1]
    best = pick_latest(rows, day)
    # 比べる日: 取得できた割合が半分未満の日（計測できなかった日）は飛ばす（2026-11-10: 11/8・11/9 は Google・Bing が全件失敗）
    before = [x for x in days if x < day]
    usable = [x for x in before if (lambda m: m["total"] and m["got"] * 2 >= m["total"])(
        metrics(pick_latest(rows, x), active_profiles(x)))]
    prev_day = usable[-1] if usable else None
    global CMP
    if prev_day and (dt.date.fromisoformat(day) - dt.date.fromisoformat(prev_day)).days > 1:
        CMP = "前回"
    prev = pick_latest(rows, prev_day) if prev_day else {}
    # その日に計測していないブラウザ（since より前）は、表・グラフ・割合から外す
    act = active_profiles(day)
    CFG["profiles"] = {p: v for p, v in CFG["profiles"].items() if p in act}
    for l in CFG["locales"]:
        l["profiles"] = [p for p in l["profiles"] if p in act]
    kw_ja, kw_en = CFG["keywords"]["ja"], CFG["keywords"]["en"]
    global BING_WMT
    BING_WMT = load_wmt_rows(Path(src).with_name("bing_wmt.csv"))

    wb = Workbook()
    build_dashboard(wb, rows, days, day, best, prev_day, prev)
    build_extra(wb, rows, days, day, best)

    # --- 1 位のサイト ---
    t = wb.create_sheet("1位のサイト", 2)
    t.sheet_view.showGridLines = False
    t.column_dimensions["A"].width = 34
    t["A1"] = f"各検索語で 1 位に出たサイト（{day}）— 競合・まとめ記事の把握用"
    t["A1"].font = F(bold=True, size=12, color=NAVY)
    combos = [(l["id"], p) for l in CFG["locales"] for p in l["profiles"]]
    t.cell(3, 1, "検索語")
    for i, (loc, p) in enumerate(combos, 2):
        t.cell(3, i, f"{LOCALE_LABEL[loc]}\n{PROFILE_LABEL[p]}")
        t.column_dimensions[get_column_letter(i)].width = 17
    style_header(t, 3, 1, len(combos) + 1)
    t.row_dimensions[3].height = 32
    rr = 4
    for kset, kws in (("ja", kw_ja), ("en", kw_en)):
        for k in kws:
            x = t.cell(rr, 1, k["kw"])
            x.border, x.font = BOX, F(size=9)
            for i, (loc, p) in enumerate(combos, 2):
                lset = next(l["keyword_set"] for l in CFG["locales"] if l["id"] == loc)
                x = t.cell(rr, i)
                x.border, x.alignment, x.font = BOX, CENTER, F(size=8)
                if lset != kset:
                    x.fill = fill("F4F4F4")
                    continue
                rec = best.get((p, loc, k["kw"]))
                if rec and rec["status"] == "ok":
                    top = (rec["top10"] or "").split(" ")[0].replace("www.", "")
                    x.value = top
                    if "japangreen.vn" in top:
                        x.font, x.fill = F(size=8, bold=True, color="FFFFFF"), fill(BANDS[0][1])
                else:
                    x.value = FAIL if rec else NOTYET
                    x.font, x.fill = F(size=8, color=FAIL_FG), fill(FAIL_BG)
            rr += 1
    t.freeze_panes = "B4"

    # --- データ ---
    d = wb.create_sheet("データ", 3)
    cols = ["date", "browser_profile", "engine", "device", "os", "locale", "keyword", "group", "rank", "url",
            "local_rank", "has_local_pack", "top10", "status", "check_url",
            "featured_snippet_own", "paa_own"] + ["rank_" + c["id"] for c in CFG.get("competitors", [])]
    d.append(cols)
    style_header(d, 1, 1, len(cols))
    for rec in best.values():
        d.append([rec.get(c, "") for c in cols])
    for i, w in enumerate([11, 12, 9, 9, 9, 8, 32, 8, 6, 40, 8, 9, 60, 14, 40], 1):
        d.column_dimensions[get_column_letter(i)].width = w
    d.freeze_panes = "A2"
    d.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{d.max_row}"

    # --- 説明 ---
    n = wb.create_sheet("説明", 4)
    n.column_dimensions["A"].width = 120
    st = Counter((r["browser_profile"], r["status"] if r["status"] == "ok" else "失敗") for r in best.values())
    lines = [
        ("この表の見方", True),
        (f"・計測日 {day}。毎朝ベトナム時間 7 時台に自動で計測し、Google スプレッドシート「japangreen_検索順位」の ranks シートに追記している（このファイルはその抜粋）。", False),
        ("・順位は「通常の検索結果」だけを数えた当院（japangreen.vn）の順位。広告・地図の枠・AI の概要は数えない。30 位までに無ければ「圏外」。", False),
        (f"・「組」は検索語 × ブラウザ × 地点の組み合わせ（1 日 {len(combos_all())} 組）。前日比は、その前にデータがある日と比べている（ブラウザを足した日は、両方の日に計測したブラウザだけで比べる）。", False),
        ("・ブラウザは検索エンジン×端末で代表させている: Chrome（PC）＝Google パソコン、Edge（PC）＝Bing パソコン、Safari（iPhone）＝Google スマホ（iPhone）、Yahoo! JAPAN（PC）。Android と AI による概要は計測しない（2026-11-12 鍵本さんの決定）。Firefox・Mac の Safari は Chrome（PC）と、iPhone の Chrome は Safari（iPhone）と同じ結果。", False),
        ("・地点は日本＝国単位、ベトナム＝ハノイ市（2026-11-06 から。それ以前のベトナムは国単位なので比べない）。"
         "ログインや閲覧履歴の影響は含まない（各自の画面とは多少ずれる）。", False),
        ("・地図の枠: 数字＝枠の中の当院の位置、「当院なし」＝枠は出たが当院がいない、「—」＝枠が出ない。Yahoo! JAPAN は対象外。", False),
        ("・Edge（PC）＝Bing は、計測会社（DataForSEO）が別の検索語の結果ページを返すことがある。2026-11-14 からは上位 5 件に「ハノイ・ベトナム・ジャパングリーン」などの語が無い結果を取り直し（2026-11-26 まで最大 2 回・11/27 から 1 回）、それでも合わなければ取得失敗として数える（圏外には数えない）。2026-11-13 までの Edge の数字は、この分だけ低めに出ている。2026-12-05 からは判定を厳しくし、上位 10 件に医療の語か院名が無い結果（「ハノイ」だけの旅行の結果など）と、別の検索語と件数・上位 5 件が同じで当院がいない結果も取得失敗として数える。", False),
        ("・Chrome（PC）・Safari（iPhone）＝Google は、2026-11-14〜11-26 に、Google が自動の検索にだけ本来の結果を差し替えたページ（poisoned SERP）を返していた。この期間の Google の数字（特に院名の検索語）は実際より低い。2026-11-27 から計測会社の対策（resolve_poisoned_results）を付けて取得しているので、11/27 の前日比の大きな上昇は主にこのため（実際の順位が急に上がったわけではない）。", False),
        ("", False),
        ("数字の読み方（実際の画面と比べるとき）", True),
        ("・ハノイにいる人から見た順位は「ハノイ×〜」の行、日本にいる人から見た順位は「日本×〜」の行で読む。Google は検索した人がいる場所を強く効かせるので、ハノイから検索 URL で日本を指定しても、日本から見た順位にはならない（ハノイの値に近くなる）。日本から見た順位は、ハノイからの手作業では確かめられない（2026-11-28 の確かめ）。", False),
        ("・自分のブラウザで確かめるときは、ログインしていない画面（シークレットウィンドウ）で見る。ログイン中は、よく開くサイト（当院）が上に出やすい（例: 2026-11-28「ハノイ 日本人医師」ログイン中 3 位・シークレット 7 位）。", False),
        ("・1 日 1 回の計測なので、数位の上下は日々の揺れとして見る。続けて同じ向きに動いたときに、順位が変わったと読む。", False),
        ("", False),
        ("この日の注意", True),
        ("・Bing は同じ条件でも「結果なし」が不規則に返る。自動で送り直し（2026-11-26 まで 2 回・11/27 から 1 回）、それでも取れなかったものは「取得失敗」。", False),
        ("・同じ日に複数回計測した組は、取得できた最後の結果を使っている。", False),
        ("", False),
        ("取得の状況（ブラウザ別）", True),
    ]
    if day == "2026-11-05":
        lines.insert(lines.index(("・同じ日に複数回計測した組は、取得できた最後の結果を使っている。", False)), (YAHOO_NOTE_1105, False))
    lines += [(f"・{PROFILE_LABEL[p]}: 取得 {st[(p, 'ok')]} 件／失敗 {st[(p, '失敗')]} 件", False) for p in CFG["profiles"]]
    for i, (txt, b) in enumerate(lines, 1):
        c = n.cell(i, 1, txt)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = F(bold=True, color=NAVY) if b else F(size=10)

    wb.active = 0
    wb.save(out)
    print("saved", out, "day", day, "rows", len(best))


if __name__ == "__main__":
    main(*sys.argv[1:])
