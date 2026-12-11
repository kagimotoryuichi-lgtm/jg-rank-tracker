"""週ごとの期間報告（Excel）。2026-12-11 鍵本さんの依頼「12月1日から1週間ごとの期間報告を作って」。

使い方:
  python dashboard/build_weekly_report.py data/ranks.csv <出力.xlsx> <開始日 YYYY-MM-DD> [終了日]
  終了日を省くと開始日 + 6 日。データがまだ無い日は数えない（途中の週は「途中経過」と書く）。

数え方:
- Google（Chrome（PC）・Safari（iPhone））と Yahoo! JAPAN（PC）で数える。Bing（Edge）は取得が不安定なうえ 12/11 で
  計測をやめたので、週の比較に入れない。Bing は Bing Webmaster Tools の値（Bing 公式）を別に載せる。
- 週の平均順位は、取得できた日だけで、圏外を 31 位とみなした平均。
"""
import datetime as dt
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_excel_dashboard as D  # noqa: E402
from build_excel_dashboard import (BANDS, BOX, CENTER, CFG, DOWN, F, FAIL, LEFT, NAVY, OUT_BG, OUT_FG, UP,  # noqa: E402
                                   _cell, band_of, card, fill, legend, pick_latest, rank_of, style_header)
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Alignment  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from openpyxl.worksheet.pagebreak import Break  # noqa: E402

# 計測のしかたを変えた日（週をまたいで比べるときに数字が跳ねる理由）
CHANGES = [
    ("2026-11-27", "Google の計測を改善（自動の検索にだけ差し替えられた結果を元に戻す・d660a7f）。"
                   "11/26 以前は Google の順位が実際より低く出ていたため、これより前と比べると大きく上がって見える"),
    ("2026-12-05", "Bing の判定を厳しくした（別の語の結果を外す）。Bing はこの報告の数には入れていない"),
    ("2026-12-12", "Bing（Edge）の計測をやめ、Bing は Bing Webmaster Tools の値（Bing 公式）で見る"),
]
PROFILES = [p for p in ("chrome-pc", "iphone", "yahoo-pc") if p in CFG["profiles"]]
OUT_RANK = 31
WD = "月火水木金土日"


def md(d):
    x = dt.date.fromisoformat(d)
    return f"{x.month}/{x.day}（{WD[x.weekday()]}）"


def period_days(all_days, start, end):
    return [d for d in all_days if start <= d <= end]


def combos():
    return [(p, l["id"], k["kw"]) for l in CFG["locales"] for p in l["profiles"] if p in PROFILES
            for k in CFG["keywords"][l["keyword_set"]]]


def day_metrics(best):
    m = Counter()
    for key in combos():
        n = rank_of(best.get(key))
        m["total"] += 1
        if n is False:
            m["fail"] += 1
            continue
        m["got"] += 1
        m[f"got:{key[0]}"] += 1
        if n is not None:
            m["top30"] += 1
            m["top10"] += n <= 10
            m["first"] += n == 1
            m[f"top30:{key[0]}"] += 1
            m[f"top10:{key[0]}"] += n <= 10
            m[f"first:{key[0]}"] += n == 1
    return m


def week_ranks(rows, days):
    """{組: [その日の順位（圏外は 31）…]}（取得できた日だけ）"""
    out = {}
    for d in days:
        best = pick_latest(rows, d)
        for key in combos():
            n = rank_of(best.get(key))
            if n is False:
                continue
            out.setdefault(key, []).append(OUT_RANK if n is None else n)
    return out


def avg(v):
    return sum(v) / len(v) if v else None


def paint_avg(x, vals, prv_vals):
    x.alignment, x.border = CENTER, BOX
    a = avg(vals)
    if a is None:
        x.value, x.fill, x.font = FAIL, fill(D.FAIL_BG), F(size=8, color=D.FAIL_FG)
        return
    if a >= OUT_RANK - 0.01:
        x.value, x.fill, x.font = "圏外", fill(OUT_BG), F(size=8, color=OUT_FG)
    elif a > 30:
        x.value, x.fill, x.font = f"{a:.1f}", fill(OUT_BG), F(size=9, bold=True, color=OUT_FG)
    else:
        bg, fg = BANDS[band_of(max(1, round(a)))][1:]
        x.value, x.fill, x.font = f"{a:.1f}", fill(bg), F(size=9, bold=True, color=fg)
    p = avg(prv_vals)
    if p is not None and abs(p - a) >= 1 and isinstance(x.value, str):
        mark, col = ("▲", UP) if a < p else ("▼", DOWN)
        if a <= 3.5:  # 濃い緑の地には白で
            col = "FFFFFF"
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
        x.value = CellRichText([TextBlock(InlineFont(rFont=D.FONT, sz=9, b=True, color=x.font.color.rgb[-6:]), x.value),
                                TextBlock(InlineFont(rFont=D.FONT, sz=8, b=True, color=col), f" {mark}{abs(p - a):.0f}")])


def table(ws, top, title, keywords, cols, cur, prv):
    ws.cell(top, 1, title).font = F(bold=True, size=11, color=NAVY)
    ws.cell(top + 1, 1, "検索語")
    ws.cell(top + 1, 2, "種類")
    ws.merge_cells(start_row=top + 1, start_column=1, end_row=top + 2, end_column=1)
    ws.merge_cells(start_row=top + 1, start_column=2, end_row=top + 2, end_column=2)
    c = 3
    for loc, profs in cols:
        ws.cell(top + 1, c, D.LOCALE_LABEL[loc])
        if len(profs) > 1:
            ws.merge_cells(start_row=top + 1, start_column=c, end_row=top + 1, end_column=c + len(profs) - 1)
        for i, p in enumerate(profs):
            ws.cell(top + 2, c + i, D.PROFILE_LABEL[p])
        c += len(profs)
    style_header(ws, top + 1, 1, c - 1)
    style_header(ws, top + 2, 1, c - 1)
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
                key = (p, loc, k["kw"])
                paint_avg(ws.cell(r, c), cur.get(key, []), prv.get(key, []))
                c += 1
        ws.row_dimensions[r].height = 17
        r += 1
    return r + 1


def build(src, out, start, end=None):
    rows = D.load(src)
    all_days = sorted({r["date"] for r in rows})
    end = end or (dt.date.fromisoformat(start) + dt.timedelta(days=6)).isoformat()
    pstart = (dt.date.fromisoformat(start) - dt.timedelta(days=7)).isoformat()
    pend = (dt.date.fromisoformat(start) - dt.timedelta(days=1)).isoformat()
    days, pdays = period_days(all_days, start, end), period_days(all_days, pstart, pend)
    if not days:
        raise SystemExit(f"{start}〜{end} のデータが無い")
    partial = days[-1] < end
    D.BING_WMT = D.load_wmt_rows(Path(src).with_name("bing_wmt.csv"))

    dm = {d: day_metrics(pick_latest(rows, d)) for d in days}
    pm = {d: day_metrics(pick_latest(rows, d)) for d in pdays}

    def wavg(ms, k):
        """1 日平均。ブラウザごとに、取得できた日だけで平均してから足す（取れなかった日を 0 と数えない）"""
        if not ms:
            return None
        tot = 0.0
        for p in PROFILES:
            ok = [m for m in ms.values() if m[f"got:{p}"]]
            if ok:
                tot += sum(m[f"{k}:{p}"] for m in ok) / len(ok)
        return tot

    cur, prv = week_ranks(rows, days), week_ranks(rows, pdays)

    wb = Workbook()
    ws = wb.active
    ws.title = "週の報告"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 8
    for c in range(3, 13):
        ws.column_dimensions[get_column_letter(c)].width = 11.5

    # --- 見出し ---
    for c in range(1, 13):
        ws.cell(1, c).fill = D.H_FILL
    ws.row_dimensions[1].height = 32
    x = ws.cell(1, 1, f"  japangreen.vn 検索順位 週の報告　{md(start)}〜{md(end)}" + ("（途中経過）" if partial else ""))
    x.font, x.alignment = F(bold=True, size=15, color="FFFFFF"), Alignment(vertical="center")
    ws.merge_cells("A2:L2")
    x = ws.cell(2, 1, f"計測できた日 {len(days)} 日（{md(days[0])}〜{md(days[-1])}）。比べる週＝{md(pstart)}〜{md(pend)}（{len(pdays)} 日）。"
                      "Google（Chrome・Safari）と Yahoo! JAPAN で数える（取れなかった日は平均に入れない）。Bing は最後の欄（Bing 公式）")
    x.font, x.alignment = F(size=9, color="555B66"), Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 26

    # --- カード（1 日あたりの平均） ---
    D.CMP = "前の週"  # card の比較の言葉
    def dl(k):
        a, b = wavg(dm, k), wavg(pm, k)
        return None if b is None else round(a - b, 1)
    tot = dm[days[0]]["total"]
    ws.row_dimensions[4].height = 5
    ws.row_dimensions[6].height = 42
    card(ws, 4, 1, "30 位以内（1 日平均）", f"{wavg(dm, 'top30'):.1f}", f"/ {tot} 組", dl("top30"))
    card(ws, 4, 3, "10 位以内（1 日平均）", f"{wavg(dm, 'top10'):.1f}", "組", dl("top10"))
    card(ws, 4, 5, "1 位（1 日平均）", f"{wavg(dm, 'first'):.1f}", "組", dl("first"))
    got = sum(m["got"] for m in dm.values())
    allc = sum(m["total"] for m in dm.values())
    card(ws, 4, 7, "取得できた割合", round(100 * got / allc), "%", None, sub=f"{got} / {allc} 組・日")
    if D.BING_WMT is not None:
        wk = D.wmt_totals(D.wmt_window(D.BING_WMT, start, end))
        pk = D.wmt_totals(D.wmt_window(D.BING_WMT, pstart, pend))
        if wk["imp"]:
            card(ws, 4, 9, "Bing 公式 表示回数", wk["imp"], "回", None, sub=f"前の週 {pk['imp']} 回", top_color=D.BING_COLOR)
            card(ws, 4, 11, "Bing 公式 平均順位", D._pos_txt(wk["pos"]), "位", None,
                 sub=f"前の週 {D._pos_txt(pk['pos'])} 位", top_color=D.BING_COLOR)
        else:
            card(ws, 4, 9, "Bing 公式", "—", "", None, sub="この週の集計はまだ（約 1 週遅れ）", top_color=D.BING_COLOR)

    # --- 計測のしかたの変更（比べる週〜この週に入るもの） ---
    r = 9
    for d, txt in CHANGES:
        if pstart <= d <= end:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
            x = ws.cell(r, 1, f"※ {md(d)}から: {txt}")
            x.font, x.alignment = F(size=8, bold=True, color="B35A12"), Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[r].height = 24
            r += 1
    r += 1

    # --- 日ごとの表 ---
    ws.cell(r, 1, "日ごとの数（組数）").font = F(bold=True, size=11, color=NAVY)
    r += 1
    heads = ["日付", "30 位以内", "10 位以内", "1 位", "取得"] + [f"30 位以内 {D.PROFILE_LABEL[p]}" for p in PROFILES]
    for i, h in enumerate(heads):
        ws.cell(r, 1 + i, h)
    style_header(ws, r, 1, len(heads))
    ws.row_dimensions[r].height = 28
    r += 1
    for d in days:
        m = dm[d]
        vals = [md(d), m["top30"], m["top10"], m["first"], f"{m['got']}/{m['total']}"] + [m[f"top30:{p}"] for p in PROFILES]
        for i, v in enumerate(vals):
            _cell(ws, r, 1 + i, v, align=LEFT if i == 0 else None)
        if m["fail"]:
            ws.cell(r, 5).fill = fill(D.FAIL_BG)
        r += 1
    r += 1

    # --- 週の平均順位が大きく動いた組 ---
    ch = []
    for key, v in cur.items():
        pv = prv.get(key, [])
        if len(v) >= 2 and len(pv) >= 2:
            a, b = avg(v), avg(pv)
            if abs(a - b) >= 1:
                ch.append((b - a, key, b, a))
    up = sorted([c for c in ch if c[0] > 0], key=lambda c: -c[0])[:5]
    down = sorted([c for c in ch if c[0] < 0], key=lambda c: c[0])[:5]
    ws.cell(r, 1, "前の週から平均順位が大きく動いた組（各 5 件・圏外は 31 位とみなす・2 日以上取れた組）").font = F(bold=True, size=11, color=NAVY)
    r += 1
    for j, (head, items, col, c0) in enumerate((("上がった", up, UP, 1), ("下がった", down, DOWN, 7))):
        ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c0 + 5)
        x = ws.cell(r, c0, f" {'▲' if j == 0 else '▼'} {head}（{len([c for c in ch if (c[0] > 0) == (j == 0)])} 組）")
        x.font = F(bold=True, size=10, color="FFFFFF")
        for c in range(c0, c0 + 6):
            ws.cell(r, c).fill = fill(col)
        for i in range(5):
            rr = r + 1 + i
            ws.merge_cells(start_row=rr, start_column=c0, end_row=rr, end_column=c0 + 5)
            x = ws.cell(rr, c0)
            if i < len(items):
                _, (p, loc, kw), b, a = items[i]
                fmt = lambda v: "圏外" if v >= OUT_RANK - 0.01 else f"{v:.1f} 位"
                x.value = f"{kw}　{D.short(loc, p)}　{fmt(b)} → {fmt(a)}"
                x.font = F(size=9, color="222222")
            elif i == 0:
                x.value, x.font = "なし", F(size=9, color="8A8F98")
            for c in range(c0, c0 + 6):
                ws.cell(rr, c).fill = fill("FAFBFC")
    r += 7

    # --- 取得できなかった組 ---
    ws.cell(r, 1, "取得できなかった組（日ごと・エンジン別の理由）").font = F(bold=True, size=11, color=NAVY)
    r += 1
    any_fail = False
    for d in days:
        best = pick_latest(rows, d)
        cnt = Counter()
        for key in combos():
            rec = best.get(key)
            if rank_of(rec) is False:
                st = (rec or {}).get("status", "未計測")
                reason = "HTTP 403" if "403" in st else "結果なし" if "no-results" in st else st.split("（")[0][:30]
                cnt[(CFG["profiles"][key[0]]["engine"], reason)] += 1
        if cnt:
            any_fail = True
            txt = "・".join(f"{'Yahoo! JAPAN' if e == 'yahoo_jp' else e.capitalize()} {why} {n}" for (e, why), n in cnt.items())
            ws.cell(r, 1, f"{md(d)}: {txt}").font = F(size=9, color=D.FAIL_FG)
            r += 1
    if not any_fail:
        ws.cell(r, 1, "なし（すべて取得できた）").font = F(size=9, color="8A8F98")
        r += 1
    r += 1
    ws.row_breaks.append(Break(id=r - 1))

    # --- 検索語ごとの週の平均順位 ---
    ws.cell(r, 1, "色の見方（数字＝週の平均順位、▲▼＝前の週の平均からの変化）").font = F(bold=True, size=9, color="555B66")
    legend(ws, r, 4, [(BANDS[0][0], BANDS[0][1], BANDS[0][2]), (BANDS[1][0], BANDS[1][1], BANDS[1][2]),
                      (BANDS[2][0], BANDS[2][1], BANDS[2][2]), ("圏外", OUT_BG, OUT_FG), (FAIL, D.FAIL_BG, D.FAIL_FG)])
    r += 2
    cols = {ks: [(l["id"], [p for p in l["profiles"] if p in PROFILES]) for l in CFG["locales"] if l["keyword_set"] == ks]
            for ks in ("ja", "en")}
    r = table(ws, r, "日本語の検索語 — 週の平均順位", CFG["keywords"]["ja"], cols["ja"], cur, prv)
    r = table(ws, r, "英語の検索語 — 週の平均順位", CFG["keywords"]["en"], cols["en"], cur, prv)

    # --- Bing 公式（この週） ---
    if D.BING_WMT is not None:
        acc = D.wmt_window(D.BING_WMT, start, end)
        ws.cell(r, 1, f"Bing 公式（Bing Webmaster Tools）— {md(start)}〜{md(end)} に集計された分").font = F(bold=True, size=11, color=NAVY)
        r += 1
        if not acc:
            ws.cell(r, 1, "この週の Bing の集計はまだ出ていない（Bing のデータは週ごと・約 1 週遅れ）").font = F(size=9, color="8A8F98")
            r += 2
        else:
            for c, h in ((1, "検索語（表示回数の多い順・上位 15）"), (3, "表示"), (4, "クリック"), (5, "平均順位")):
                ws.cell(r, c, h)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            style_header(ws, r, 1, 5)
            r += 1
            for a in sorted(acc.values(), key=lambda a: (-a[0], a[3]))[:15]:
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
                _cell(ws, r, 1, a[3], align=LEFT)
                ws.cell(r, 2).border = BOX
                _cell(ws, r, 3, int(a[0]))
                _cell(ws, r, 4, int(a[1]))
                _cell(ws, r, 5, f"{a[2] / a[0]:.1f}", bold=True)
                r += 1
            r += 1

    ws.print_area = f"A1:L{r}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.print_options.horizontalCentered = True
    wb.save(out)
    print(f"saved {out} {start}〜{end} days {len(days)} prev {len(pdays)}" + (" partial" if partial else ""))


if __name__ == "__main__":
    build(*sys.argv[1:])
