#!/usr/bin/env python3
"""Official Chinese Government Policy Search & Multi-Round Document-Number Verifier.

Helps `boardroom-ppt` agents enforce Red Line 2 (Authoritative Latest Policies with Verified
Document Numbers `发文字号`):
  1. `search`: Queries the live Central Government latest policy registry on `www.gov.cn`
     (national-level priority), fetches matching official primary pages, and extracts
     verbatim `title`, `doc_no` (`发文字号`), `pub_date`, `official_url`, and key excerpts.
  2. `verify`: Validates either a single official URL + expected `doc_no`, or every item inside
     `02_data_ledger.json`'s `policy_citations` list, asserting:
       - URL belongs to an authoritative official domain (`*.gov.cn` / `*.ccgp.gov.cn` / etc.)
       - Live primary page loads and contains the exact `doc_no` (when specified) and title.
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
import sys
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

GOV_LATEST_JSON = "https://www.gov.cn/zhengce/zuixin/ZUIXINZHENGCE.json"

AUTHORITATIVE_DOMAIN_SUFFIXES = (
    ".gov.cn",
    "gov.cn",
    ".npc.gov.cn",
    ".court.gov.cn",
    ".spp.gov.cn",
    ".ccgp.gov.cn",
    ".miit.gov.cn",
    ".ndrc.gov.cn",
    ".nda.gov.cn",
    ".mof.gov.cn",
    ".sasac.gov.cn",
    ".nhc.gov.cn",
    ".nhsa.gov.cn",
    ".pbc.gov.cn",
)

DOC_NO_PATTERN = re.compile(
    r"(?:[\u4e00-\u9fff]{1,12}[〔\[（(]\s*(?:19|20)\d{2}\s*[〕\]）)]\s*\d{1,4}\s*号|"
    r"(?:中华人民共和国)?[\u4e00-\u9fff]{1,12}令\s*第\s*\d{1,4}\s*号|"
    r"国令\s*第\s*\d{1,4}\s*号)"
)


def is_authoritative_url(url: str) -> bool:
    """Return True only if `url` points to a real Chinese official government domain (`*.gov.cn`)."""
    try:
        parsed = urllib.parse.urlparse(url.strip())
    except Exception:
        return False
    if parsed.scheme not in ("http", "https"):
        return False
    host = (parsed.hostname or "").lower()
    if not host:
        return False
    return host == "gov.cn" or host.endswith(".gov.cn")


def normalize_doc_no(doc_no: str) -> str:
    """Normalize brackets and whitespace in a Chinese official document number."""
    s = re.sub(r"\s+", "", doc_no.strip())
    s = s.replace("[", "〔").replace("]", "〕").replace("(", "〔").replace(")", "〕").replace("（", "〔").replace("）", "〕")
    return s


def fetch_url_text(url: str, timeout: int = 12) -> str:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            "Accept": "text/html,application/json;q=0.9,*/*;q=0.8",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read()
        for enc in ("utf-8", "gb18030", "gbk"):
            try:
                return raw.decode(enc)
            except UnicodeDecodeError:
                continue
        return raw.decode("utf-8", errors="ignore")


def strip_html_text(raw_html: str) -> str:
    cleaned = re.sub(r"<(script|style|noscript)[^>]*>.*?</\1>", "", raw_html, flags=re.S | re.I)
    cleaned = re.sub(r"<(br|p|div|li|tr|h[1-6])[^>]*>", "\n", cleaned, flags=re.I)
    cleaned = html.unescape(re.sub(r"<[^>]+>", "", cleaned))
    lines = [re.sub(r"[ \t\u3000\xa0]+", " ", ln).strip() for ln in cleaned.splitlines()]
    return "\n".join(ln for ln in lines if ln)


def extract_doc_numbers(text: str) -> List[str]:
    found: List[str] = []
    for m in DOC_NO_PATTERN.finditer(text):
        norm = normalize_doc_no(m.group(0))
        if norm not in found:
            found.append(norm)
    return found


def search_national_policies(keywords: Sequence[str], limit: int = 10, fetch_pages: bool = True) -> List[Dict[str, Any]]:
    """Search latest national policies from `www.gov.cn/zhengce/zuixin/ZUIXINZHENGCE.json`."""
    raw = fetch_url_text(GOV_LATEST_JSON, timeout=12)
    items = json.loads(raw)
    kws = [k.strip() for k in keywords if k.strip()]
    scored: List[tuple[int, str, Dict[str, Any]]] = []
    for it in items:
        title = (it.get("TITLE") or "").strip()
        sub = (it.get("SUB_TITLE") or "").strip()
        hay = f"{title} {sub}"
        hits = sum(1 for kw in kws if kw in hay)
        if hits > 0:
            scored.append((hits, it.get("DOCRELPUBTIME", ""), it))

    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    results: List[Dict[str, Any]] = []
    for _, pub_date, it in scored[:limit]:
        url = (it.get("URL") or "").strip()
        rec: Dict[str, Any] = {
            "level": "national",
            "title": (it.get("TITLE") or "").strip(),
            "pub_date": pub_date,
            "official_url": url,
            "doc_no": None,
            "doc_nos_found": [],
            "excerpt": "",
            "authoritative_domain": is_authoritative_url(url),
        }
        if fetch_pages and url and is_authoritative_url(url):
            try:
                page_html = fetch_url_text(url, timeout=10)
                page_text = strip_html_text(page_html)
                nos = extract_doc_numbers(page_text)
                rec["doc_nos_found"] = nos
                rec["doc_no"] = nos[0] if nos else None
                # Grab first informative paragraph (>30 chars)
                for ln in page_text.splitlines():
                    if len(ln) >= 35 and "中国政府网" not in ln and "索引号" not in ln:
                        rec["excerpt"] = ln[:160]
                        break
            except Exception as e:
                rec["fetch_error"] = str(e)
        results.append(rec)
    return results


def verify_single_policy(
    url: str,
    expected_doc_no: Optional[str] = None,
    expected_title: Optional[str] = None,
    offline_only: bool = False,
) -> Dict[str, Any]:
    """Verify that a policy citation resolves to an official `.gov.cn` page with verbatim doc_no."""
    auth_ok = is_authoritative_url(url)
    res: Dict[str, Any] = {
        "official_url": url,
        "authoritative_domain": auth_ok,
        "expected_doc_no": expected_doc_no,
        "doc_no_matched": None,
        "title_matched": None,
        "doc_nos_found": [],
        "verified": False,
        "checked_at": dt.datetime.now().isoformat(timespec="seconds"),
    }
    if not auth_ok:
        res["error"] = f"Non-authoritative URL domain (must be official *.gov.cn): {url}"
        return res
    if offline_only:
        res["verified"] = True
        return res

    try:
        page_html = fetch_url_text(url, timeout=12)
        page_text = strip_html_text(page_html)
        found_nos = extract_doc_numbers(page_text)
        res["doc_nos_found"] = found_nos
        norm_text = normalize_doc_no(page_text)

        if expected_doc_no:
            norm_exp = normalize_doc_no(expected_doc_no)
            res["doc_no_matched"] = (norm_exp in found_nos) or (norm_exp in norm_text)
        else:
            res["doc_no_matched"] = True

        if expected_title:
            core = re.sub(r"[《》\s]", "", expected_title)
            probe = core[: min(len(core), 14)]
            res["title_matched"] = probe in re.sub(r"[《》\s]", "", page_text)
        else:
            res["title_matched"] = True

        res["verified"] = bool(auth_ok and res["doc_no_matched"] and res["title_matched"])
    except Exception as e:
        res["error"] = str(e)
        res["verified"] = False
    return res


def main() -> None:
    parser = argparse.ArgumentParser(description="Search latest official gov.cn policies and verify document numbers (发文字号).")
    sub = parser.add_subparsers(dest="command", required=True)

    p_search = sub.add_parser("search", help="Search latest national policies from www.gov.cn.")
    p_search.add_argument("--keywords", required=True, help="Comma-separated Chinese keywords (e.g. 数据要素,公共数据,人工智能).")
    p_search.add_argument("--limit", type=int, default=10, help="Max results to fetch and inspect (default 10).")
    p_search.add_argument("--no-fetch", action="store_true", help="Only match index titles without fetching individual pages.")

    p_ver = sub.add_parser("verify", help="Verify official URL + doc_no, or verify all policy_citations in 02_data_ledger.json.")
    p_ver.add_argument("--url", default=None, help="Official .gov.cn URL to verify.")
    p_ver.add_argument("--expected-doc-no", default=None, help="Expected 发文字号 (e.g. 国办发〔2026〕34号).")
    p_ver.add_argument("--expected-title", default=None, help="Expected policy title.")
    p_ver.add_argument("--ledger", default=None, help="Path to 02_data_ledger.json to verify all policy_citations.")
    p_ver.add_argument("--offline", action="store_true", help="Check domain format only without live HTTP requests.")

    args = parser.parse_args()

    if args.command == "search":
        kws = [k.strip() for k in args.keywords.split(",") if k.strip()]
        hits = search_national_policies(kws, limit=args.limit, fetch_pages=not args.no_fetch)
        print(json.dumps(hits, ensure_ascii=False, indent=2))
        return

    if args.command == "verify":
        if args.ledger:
            ledger = json.loads(Path(args.ledger).read_text(encoding="utf-8"))
            cites = ledger.get("policy_citations", [])
            if not cites:
                print("[warn] No `policy_citations` found in ledger.")
                sys.exit(1)
            results = []
            failures = 0
            for c in cites:
                r = verify_single_policy(
                    c.get("official_url", ""),
                    expected_doc_no=c.get("doc_no"),
                    expected_title=c.get("title"),
                    offline_only=args.offline,
                )
                r["title"] = c.get("title")
                r["level"] = c.get("level")
                results.append(r)
                if not r["verified"]:
                    failures += 1
            print(json.dumps(results, ensure_ascii=False, indent=2))
            if failures > 0:
                sys.exit(1)
        elif args.url:
            r = verify_single_policy(
                args.url,
                expected_doc_no=args.expected_doc_no,
                expected_title=args.expected_title,
                offline_only=args.offline,
            )
            print(json.dumps(r, ensure_ascii=False, indent=2))
            if not r["verified"]:
                sys.exit(1)
        else:
            parser.error("Provide either --url or --ledger.")


if __name__ == "__main__":
    main()
