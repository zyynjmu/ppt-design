#!/usr/bin/env python3
"""fetch_assets.py — Zero-key open-access asset finder for ppt-design.

Uses ONLY Python standard library (plus optional Pillow for metadata) and public,
documented APIs. Never scrapes websites or bypasses paywalls.

Subcommands:
    wikimedia  Search Wikimedia Commons for CC/public-domain images (+ optional --download).
    epmc       Search Europe PMC Open Access (CC-BY) peer-reviewed articles.
    iconify    Search Iconify icons or download a single-color tinted SVG icon.

Examples:
    python3 fetch_assets.py wikimedia "retinal vein occlusion" --limit 6
    python3 fetch_assets.py wikimedia "branch retinal vein occlusion" --limit 3 --download ./assets_fetched
    python3 fetch_assets.py epmc "branch retinal vein occlusion OCTA" --limit 5
    python3 fetch_assets.py iconify search "eye" --limit 8
    python3 fetch_assets.py iconify get "mdi:eye-outline" --color 244068 --out ./eye.svg
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request

UA = "ppt-design-skill/1.1 (https://github.com/zyynjmu/ppt-design; open-access asset helper)"
ALLOWED_MIMES = {"image/jpeg", "image/png", "image/webp", "image/svg+xml"}


def _strip_html(text: str | None) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", text)).strip()


def _http_get_bytes(url: str, timeout: int = 20) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _http_get_json(url: str, timeout: int = 20) -> dict:
    return json.loads(_http_get_bytes(url, timeout=timeout).decode("utf-8"))


def _safe_filename(name: str) -> str:
    base = name.replace("File:", "").strip()
    base = re.sub(r"[^\w.\-\u4e00-\u9fff]+", "_", base)
    return base[:110].strip("_") or "asset"


def _license_ok(license_str: str, allow_sa: bool = True) -> bool:
    low = license_str.lower()
    if any(k in low for k in ("public domain", "cc0", "cc-zero", "pdm")):
        return True
    if "cc by" in low or "cc-by" in low:
        if "nc" in low or "nd" in low:
            return False
        if "sa" in low and not allow_sa:
            return False
        return True
    return False


def cmd_wikimedia(args: argparse.Namespace) -> int:
    params = urllib.parse.urlencode({
        "action": "query",
        "format": "json",
        "generator": "search",
        "gsrnamespace": "6",
        "gsrsearch": args.query,
        "gsrlimit": str(min(50, max(args.limit * 4, 15))),
        "prop": "imageinfo",
        "iiprop": "url|size|mime|extmetadata",
        "iiurlwidth": str(args.width),
    })
    data = _http_get_json(f"https://commons.wikimedia.org/w/api.php?{params}")
    if "error" in data:
        err = data["error"]
        print(f"Wikimedia API error ({err.get('code')}): {err.get('info')}", file=sys.stderr)
        return 1
    pages = list(data.get("query", {}).get("pages", {}).values())
    pages.sort(key=lambda p: p.get("index", 9999))

    results = []
    for p in pages:
        ii = (p.get("imageinfo") or [{}])[0]
        mime = ii.get("mime", "")
        if mime not in ALLOWED_MIMES:
            continue
        meta = ii.get("extmetadata", {})
        lic = _strip_html(meta.get("LicenseShortName", {}).get("value"))
        if not args.all_licenses and not _license_ok(lic, allow_sa=not args.no_share_alike):
            continue
        w, h = ii.get("width") or 0, ii.get("height") or 0
        if max(w, h) < args.min_px:
            continue
        item = {
            "title": p.get("title", ""),
            "mime": mime,
            "size_px": f"{w}x{h}",
            "width": w,
            "height": h,
            "license": lic or "unknown",
            "artist": _strip_html(meta.get("Artist", {}).get("value"))[:180],
            "credit": _strip_html(meta.get("Credit", {}).get("value"))[:220],
            "description": _strip_html(meta.get("ImageDescription", {}).get("value"))[:260],
            "download_url": ii.get("thumburl") or ii.get("url", ""),
            "page_url": ii.get("descriptionurl") or f"https://commons.wikimedia.org/wiki/{urllib.parse.quote(p.get('title', ''))}",
        }
        results.append(item)
        if len(results) >= args.limit:
            break

    if args.download and results:
        os.makedirs(args.download, exist_ok=True)
        sources_path = os.path.join(args.download, "sources.json")
        existing = []
        if os.path.isfile(sources_path):
            try:
                existing = json.load(open(sources_path, encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                existing = []
        for idx, item in enumerate(results, 1):
            url = item["download_url"]
            if not url:
                continue
            fname = _safe_filename(item["title"])
            if not os.path.splitext(fname)[1]:
                ext = ".png" if "png" in item["mime"] else ".svg" if "svg" in item["mime"] else ".jpg"
                fname += ext
            dst = os.path.join(args.download, fname)
            try:
                raw = _http_get_bytes(url, timeout=30)
                with open(dst, "wb") as f:
                    f.write(raw)
                item["local_file"] = dst
                item["downloaded_bytes"] = len(raw)
                existing.append(item)
            except (urllib.error.URLError, OSError) as exc:
                item["download_error"] = str(exc)
        with open(sources_path, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False, indent=2)
        print(f"Downloaded {sum(1 for r in results if 'local_file' in r)}/{len(results)} file(s) -> {args.download}", file=sys.stderr)
        print(f"Metadata saved -> {sources_path}", file=sys.stderr)

    print(json.dumps(results, ensure_ascii=False, indent=2))
    if results:
        print("REMINDER: Visually inspect every downloaded image for disease/modality match, baked-in annotations, resolution, and de-identification.", file=sys.stderr)
    return 0


def cmd_epmc(args: argparse.Namespace) -> int:
    q = f'({args.query}) AND OPEN_ACCESS:y AND LICENSE:"cc by"'
    params = urllib.parse.urlencode({
        "query": q,
        "format": "json",
        "pageSize": str(args.limit),
        "sort": args.sort,
    })
    data = _http_get_json(f"https://www.ebi.ac.uk/europepmc/webservices/rest/search?{params}")
    results = []
    for r in data.get("resultList", {}).get("result", []):
        pmcid = r.get("pmcid", "")
        results.append({
            "pmcid": pmcid,
            "pmid": r.get("pmid", ""),
            "doi": r.get("doi", ""),
            "year": r.get("pubYear", ""),
            "journal": r.get("journalTitle", ""),
            "title": r.get("title", ""),
            "is_open_access": r.get("isOpenAccess", ""),
            "pmc_url": f"https://pmc.ncbi.nlm.nih.gov/articles/{pmcid}/" if pmcid else "",
        })
    print(json.dumps(results, ensure_ascii=False, indent=2))
    return 0


def cmd_iconify_search(args: argparse.Namespace) -> int:
    params = urllib.parse.urlencode({"query": args.query, "limit": str(args.limit)})
    data = _http_get_json(f"https://api.iconify.design/search?{params}")
    icons = data.get("icons", [])[:args.limit]
    collections = data.get("collections", {})
    out = []
    for ic in icons:
        prefix = ic.split(":", 1)[0] if ":" in ic else ""
        col = collections.get(prefix, {})
        out.append({
            "icon": ic,
            "collection": col.get("name", prefix),
            "license": (col.get("license") or {}).get("spdx", "check collection"),
        })
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def cmd_iconify_get(args: argparse.Namespace) -> int:
    if ":" not in args.icon:
        print("Error: icon must be in 'prefix:name' format (e.g. mdi:eye-outline).", file=sys.stderr)
        return 2
    prefix, name = args.icon.split(":", 1)
    color = args.color.lstrip("#")
    params = urllib.parse.urlencode({"color": f"#{color}", "height": str(args.size)})
    url = f"https://api.iconify.design/{urllib.parse.quote(prefix)}/{urllib.parse.quote(name)}.svg?{params}"
    svg = _http_get_bytes(url, timeout=15)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "wb") as f:
        f.write(svg)
    print(json.dumps({"icon": args.icon, "color": f"#{color}", "out": args.out, "bytes": len(svg), "source_url": url}, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Zero-key open-access asset helper for ppt-design.")
    sub = p.add_subparsers(dest="cmd", required=True)

    pw = sub.add_parser("wikimedia", help="Search/download CC or public-domain images from Wikimedia Commons.")
    pw.add_argument("query", help="Search keywords (English usually yields better medical hits).")
    pw.add_argument("--limit", type=int, default=6)
    pw.add_argument("--width", type=int, default=1400, help="Requested thumbnail width in px.")
    pw.add_argument("--min-px", type=int, default=400, help="Filter out tiny images below this max dimension.")
    pw.add_argument("--no-share-alike", action="store_true", help="Exclude CC BY-SA licenses.")
    pw.add_argument("--all-licenses", action="store_true", help="Do not filter licenses (inspect manually).")
    pw.add_argument("--download", metavar="DIR", help="Download matching images into DIR and write sources.json.")
    pw.set_defaults(func=cmd_wikimedia)

    pe = sub.add_parser("epmc", help="Search Europe PMC Open Access (CC-BY) articles.")
    pe.add_argument("query", help="Europe PMC search query.")
    pe.add_argument("--limit", type=int, default=6)
    pe.add_argument("--sort", default="CITED desc", help="Sort order, e.g. 'CITED desc' or 'P_PDATE_D desc'.")
    pe.set_defaults(func=cmd_epmc)

    pi = sub.add_parser("iconify", help="Search or fetch single-color SVG icons via Iconify API.")
    isub = pi.add_subparsers(dest="icmd", required=True)
    pis = isub.add_parser("search", help="Search Iconify icon IDs.")
    pis.add_argument("query")
    pis.add_argument("--limit", type=int, default=10)
    pis.set_defaults(func=cmd_iconify_search)
    pig = isub.add_parser("get", help="Download a tinted SVG icon.")
    pig.add_argument("icon", help="Icon ID like 'mdi:eye-outline'.")
    pig.add_argument("--color", default="244068", help="Hex color without '#'.")
    pig.add_argument("--size", type=int, default=256, help="SVG height attribute.")
    pig.add_argument("--out", required=True, help="Output .svg path.")
    pig.set_defaults(func=cmd_iconify_get)
    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    try:
        return args.func(args)
    except urllib.error.URLError as exc:
        print(f"Network/API error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
