"""検索結果（API の応答）から当院の順位などを取り出す。外部ライブラリを使わない純粋関数だけ置く。"""
from urllib.parse import unquote, urlparse

OUT_OF_RANGE = ""  # 圏外は空欄（スプレッドシート・Looker Studio で数値として扱いやすい）


def _host(url_or_domain):
    if not url_or_domain:
        return ""
    s = url_or_domain if "://" in url_or_domain else "http://" + url_or_domain
    return (urlparse(s).hostname or "").lower()


def is_own(url_or_domain, site_domain):
    h = _host(url_or_domain)
    d = site_domain.lower()
    return h == d or h.endswith("." + d)


def _brand_match(text, brand_names):
    t = (text or "").lower()
    return any(b.lower() in t for b in brand_names)


def _urls_in(obj):
    """入れ子の dict・list から url / domain を全部拾う（他の人はこちらも質問の中の参照元）。"""
    out = []
    if isinstance(obj, dict):
        for k in ("url", "domain"):
            if isinstance(obj.get(k), str) and obj.get(k):
                out.append(obj[k])
        for v in obj.values():
            if isinstance(v, (dict, list)):
                out += _urls_in(v)
    elif isinstance(obj, list):
        for v in obj:
            out += _urls_in(v)
    return out


def _tf(flag):
    return "TRUE" if flag else "FALSE"


def competitor_ranks(ranked, competitors):
    """ranked: [(順位, url または domain)]。competitors: [{id, domains}] → {rank_<id>: 最上位の順位 または ""}"""
    out = {}
    for c in competitors or []:
        best = OUT_OF_RANGE
        for pos, u in ranked:
            if pos and any(is_own(u, d) for d in c["domains"]):
                best = pos if best == OUT_OF_RANGE else min(best, pos)
        out["rank_" + c["id"]] = best
    return out


def serp_features(items, site_domain, engine):
    """強調スニペット・他の人はこちらも質問。枠が出なかったときは空欄（出て当院が無ければ FALSE）。
    AI 概要は 2026-11-12 から取得しない（鍵本さんの決定・列も削除）。"""
    def own_in(kind):
        found = [i for i in items if i.get("type") == kind]
        if not found:
            return ""
        return _tf(any(is_own(u, site_domain) for u in _urls_in(found)))
    return {
        "featured_snippet_own": own_in("featured_snippet"),
        "paa_own": own_in("people_also_ask"),
    }


def serp_matches(task, terms, top=5, topic_terms=None, topic_top=10):
    """結果ページが検索語に合っているか。通常の検索結果の上位 top 件のタイトル・説明・URL に terms のどれかがあれば True。
    2026-11-13: DataForSEO の Bing が、依頼と別の検索語の結果ページを返すことがある（例: 「ハノイ 病院」で zhihu.com、
    「Japan Green Vietnam Clinic」で r-project.org）。check_url は依頼どおりで、同じ URL を実際の Bing で開くと正しい結果になる。
    当院の検索語はどれも「ハノイ／Hanoi／ジャパングリーン／Japan Green」を含むので、関係するページなら上位に必ず出てくる。
    通常の検索結果が 1 件も無いときは判定しない（True）。
    2026-12-04: topic_terms があれば、上位 topic_top 件にそのどれか（医療の語・院名）も無いと不一致にする。
    「ハノイ」だけの旅行の結果（ja.wikipedia・kkday・vietvoice など）が、地名の判定をすり抜けていたため。"""
    res = (task.get("result") or [None])[0] or {}
    items = [i for i in (res.get("items") or []) if i.get("type") == "organic"]
    if not items:
        return True

    def texts(n):
        return [unquote(" ".join(str(i.get(k) or "") for k in ("title", "description", "url", "domain", "breadcrumb"))).lower()
                for i in items[:n]]

    terms = [t.lower() for t in terms]
    if not any(t in x for x in texts(top) for t in terms):
        return False
    if topic_terms:
        topic = [t.lower() for t in topic_terms]
        return any(t in x for x in texts(topic_top) for t in topic)
    return True


def parse_dataforseo(task, site_domain, brand_names, competitors=None, engine="google"):
    """DataForSEO の task_get/advanced の task 1 件 → 結果 dict。

    rank: 通常の検索結果（organic）だけで数えた順位（rank_group）。広告・地図枠は数えない
    local_rank: 地図枠（local_pack）の中の順位
    """
    res = (task.get("result") or [None])[0] or {}
    items = res.get("items") or []
    organic = [i for i in items if i.get("type") == "organic"]
    rank, url = OUT_OF_RANGE, ""
    for i in organic:
        if is_own(i.get("url") or i.get("domain"), site_domain):
            rank, url = i.get("rank_group"), i.get("url", "")
            break
    local_rank = OUT_OF_RANGE
    local_items = [i for i in items if i.get("type") in ("local_pack", "map")]
    for n, i in enumerate(local_items, 1):
        if is_own(i.get("url") or i.get("domain"), site_domain) or _brand_match(i.get("title"), brand_names):
            local_rank = i.get("rank_group") or n
            break
    top10 = [_host(i.get("url") or i.get("domain")) for i in organic[:10]]
    out = {
        "rank": rank,
        "url": url,
        "local_rank": local_rank,
        "has_local_pack": bool(local_items),
        "top10": top10,
        "results_count": res.get("se_results_count", ""),
        "check_url": res.get("check_url", ""),
    }
    out.update(competitor_ranks([(i.get("rank_group"), i.get("url") or i.get("domain")) for i in organic], competitors))
    out.update(serp_features(items, site_domain, engine))
    return out


def parse_yahoo_jp(items, keyword, site_domain, competitors=None):
    """Apify（search.yahoo.co.jp）の結果のうち、keyword に当たる行 → 結果 dict。"""
    rows = sorted((i for i in items if (i.get("query") or "") == keyword), key=lambda i: i.get("position") or 9999)
    rank, url = OUT_OF_RANGE, ""
    for i in rows:
        if is_own(i.get("url"), site_domain):
            rank, url = i.get("position"), i.get("url", "")
            break
    top10 = [_host(i.get("url")) for i in rows[:10]]
    out = {
        "rank": rank,
        "url": url,
        "local_rank": OUT_OF_RANGE,
        "has_local_pack": False,
        "top10": top10,
        "results_count": "",
        "check_url": rows[0].get("searchUrl", "") if rows else "",
    }
    out.update(competitor_ranks([(i.get("position"), i.get("url")) for i in rows], competitors))
    return out
