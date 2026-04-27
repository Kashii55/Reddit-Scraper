"""
Reddit Scraper for 8 Subreddits
================================
Scrapes posts + ALL comments and saves to JSON, CSV, and Excel.
IMPORTANT - output files are saved in the SAME folder as this script.
No API key required. Uses Reddit's public .json endpoints.
Install dependencies first:
    pip install requests openpyxl python-dateutil
Run:
    python reddit_scraper.py
"""
import os
import sys
import re
import requests
import csv
import json
import time
from datetime import datetime, timezone, timedelta
from dateutil.relativedelta import relativedelta

# ── Output directory = same folder as this script ─────────────────────────────
SCRIPT_DIR   = os.path.dirname(os.path.abspath(__file__))
OUTPUT_JSON  = os.path.join(SCRIPT_DIR, "reddit_data.json")
OUTPUT_CSV   = os.path.join(SCRIPT_DIR, "reddit_data.csv")
OUTPUT_EXCEL = os.path.join(SCRIPT_DIR, "reddit_data.xlsx")
# ── Configuration ──────────────────────────────────────────────────────────────
SUBREDDITS = [
    "projectmanagement",
    "managers",
    "leadership",
    "scrum",
    "agile",
    "entrepreneur",
    "startups",
    "consulting",
]
POSTS_PER_SUBREDDIT = 1000  # Reddit's /new feed caps at ~1000 posts
FETCH_COMMENTS      = True  # False = posts only, much faster (~20 min)
REQUEST_DELAY       = 0.5   # Reduced — proxy handles rate limiting
COMMENT_DELAY       = 1.0   # Reduced — proxy handles rate limiting
COMMENT_LIMIT       = 500   # Max comments per API call (Reddit max = 500)
HEADERS = {"User-Agent": "Mozilla/5.0 (RedditResearchScraper/3.0)"}

# ── ZenRows API config ─────────────────────────────────────────────────────────
# ZenRows works as an API — you send the target URL as a parameter to ZenRows,
# NOT as a traditional proxy tunnel. js_render is disabled for JSON endpoints
# (Reddit .json doesn't need JS rendering and it breaks JSON parsing).
ZENROWS_API_KEY = "Apply Your Zenrows API Key "
ZENROWS_API_URL = "https://api.zenrows.com/v1/"
ZENROWS_PARAMS  = {
    "apikey":          ZENROWS_API_KEY,
    "premium_proxy":   "true",
    "js_render":       "false",   # must be false — JS render returns HTML, breaks JSON
}

# ── Helpers ────────────────────────────────────────────────────────────────────
def format_time(utc_ts: float) -> str:
    now     = datetime.now(timezone.utc)
    pt      = datetime.fromtimestamp(utc_ts, tz=timezone.utc)
    secs    = int((now - pt).total_seconds())
    if secs < 60:       return f"{secs} sec. ago"
    if secs < 3600:     return f"{secs // 60} min. ago"
    if secs < 86400:    return f"{secs // 3600} hr. ago"
    if secs < 604800:   return f"{secs // 86400} days ago"
    return pt.strftime("%b %d, %Y")

def parse_relative_time(text: str, now=None) -> str:
    if not now:
        now = datetime.now()
    text = text.lower().strip()
    if "just now" in text:
        return str(now)
    text = re.sub(r'\b(an?|one)\b', '1', text)
    match = re.search(
        r'(\d+)\s*(min|mins|minute|minutes|hr|hrs|hour|hours|'
        r'day|days|week|weeks|month|months|year|years)',
        text
    )
    if not match:
        return ""
    value = int(match.group(1))
    unit  = match.group(2)
    if unit.startswith('min'):
        return str(now - timedelta(minutes=value))
    elif unit.startswith(('hr', 'hour')):
        return str(now - timedelta(hours=value))
    elif unit.startswith('day'):
        return str(now - timedelta(days=value))
    elif unit.startswith('week'):
        return str(now - timedelta(weeks=value))
    elif unit.startswith('month'):
        return str(now - relativedelta(months=value))
    elif unit.startswith('year'):
        return str(now - relativedelta(years=value))
    return ""

def fetch_json(url: str, retries: int = 3):
    for attempt in range(retries):
        try:
            params = {**ZENROWS_PARAMS, "url": url}
            r = requests.get(ZENROWS_API_URL, params=params, timeout=30)
            if r.status_code == 400:
                return None   # silently skip — unsupported params
            if r.status_code == 422:
                # ZenRows couldn't process — skip silently
                return None
            if r.status_code == 429:
                wait = int(r.headers.get("Retry-After", 15))
                print(f"    [RATE LIMIT] Sleeping {wait}s ...")
                time.sleep(wait)
                continue
            r.raise_for_status()
            # Safety check — ZenRows should return JSON, not HTML
            text = r.text.strip()
            if text.startswith("<"):
                print(f"    [WARN] Got HTML instead of JSON (attempt {attempt+1})")
                time.sleep(3)
                continue
            return r.json()
        except Exception as e:
            print(f"    [ERROR] {e} (attempt {attempt+1}/{retries})")
            time.sleep(5)
    return None
# ── Comment Extraction (recursive) ────────────────────────────────────────────
def extract_comments(children: list) -> list:
    out = []
    for item in children:
        if item.get("kind") != "t1":
            continue
        d      = item.get("data", {})
        author = d.get("author", "[deleted]")
        body   = (d.get("body") or "").strip()
        if body and body not in ("[deleted]", "[removed]"):
            out.append({"username": author, "comment": body})
        # recurse into nested replies
        replies = d.get("replies")
        if isinstance(replies, dict):
            out.extend(extract_comments(replies.get("data", {}).get("children", [])))
    return out
def fetch_all_comments(subreddit: str, post_id: str) -> list:
    """
    Fetch all comments using a single 'top' sort pass with limit=500.
    One pass is enough to get all top-level + nested comments.
    Using a single call avoids rate limiting from 3x requests per post.
    """
    url  = (f"https://www.reddit.com/r/{subreddit}/comments/{post_id}.json"
            f"?limit={COMMENT_LIMIT}&sort=top&depth=10")
    data = fetch_json(url)
    if not data or len(data) < 2:
        return []
    children = data[1].get("data", {}).get("children", [])
    time.sleep(COMMENT_DELAY)
    return extract_comments(children)
# ── Post Fetching (paginated) ──────────────────────────────────────────────────
def fetch_subreddit_posts(subreddit: str) -> list:
    print(f"\n{'='*55}")
    print(f"  Scraping r/{subreddit}  (target: {POSTS_PER_SUBREDDIT})")
    print(f"{'='*55}")
    posts = []
    after = None
    page  = 0
    while len(posts) < POSTS_PER_SUBREDDIT:
        batch = min(100, POSTS_PER_SUBREDDIT - len(posts))
        url   = f"https://www.reddit.com/r/{subreddit}/new.json?limit={batch}"
        if after:
            url += f"&after={after}"
        page += 1
        print(f"\n  [Page {page}]  collected={len(posts)}")
        data = fetch_json(url)
        if not data:
            print("  [WARN] No data returned. Stopping pagination.")
            break
        listing  = data.get("data", {})
        children = listing.get("children", [])
        after    = listing.get("after")
        if not children:
            print("  [INFO] Feed exhausted.")
            break
        for child in children:
            pd       = child.get("data", {})
            selftext = (pd.get("selftext") or "")
            if selftext in ("[removed]", "[deleted]"):
                selftext = ""
            relative_time = format_time(pd.get("created_utc", 0))
            post = {
                "subreddit":    f"r/{subreddit}",
                "author":       pd.get("author", "[unknown]"),
                "time":         relative_time,
                "timestamp":    parse_relative_time(relative_time),
                "title":        pd.get("title", ""),
                "description":  selftext,
                "url":          f"https://www.reddit.com{pd.get('permalink', '')}",
                "score":        pd.get("score", 0),
                "num_comments": pd.get("num_comments", 0),
                "comments":     [],
            }
            if FETCH_COMMENTS and pd.get("num_comments", 0) > 0:
                print(f"    [{len(posts)+1:>4}] Fetching {pd['num_comments']} comments -> {post['title'][:55]}")
                post["comments"] = fetch_all_comments(subreddit, pd.get("id", ""))
            else:
                print(f"    [{len(posts)+1:>4}] {post['title'][:80]}")
                if not FETCH_COMMENTS:
                    time.sleep(0.3)
            posts.append(post)
            if len(posts) >= POSTS_PER_SUBREDDIT:
                break
        if not after:
            print("  [INFO] No more pages.")
            break
        time.sleep(REQUEST_DELAY)
    print(f"\n  => {len(posts)} posts collected from r/{subreddit}")
    return posts
# ── Serialise comments ─────────────────────────────────────────────────────────
def comments_to_str(comments: list) -> str:
    return " | ".join(
        f"username: {c['username']} , Comment: {c['comment']}"
        for c in comments
    )
# ── Save: JSON ─────────────────────────────────────────────────────────────────
def save_json(all_data: dict):
    try:
        with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
            json.dump(all_data, f, indent=2, ensure_ascii=False)
        size = os.path.getsize(OUTPUT_JSON)
        print(f"  [JSON]  SAVED  {OUTPUT_JSON}  ({size:,} bytes)")
    except Exception as e:
        print(f"  [JSON]  FAILED: {e}")
# ── Save: CSV ──────────────────────────────────────────────────────────────────
FIELDNAMES = [
    "subreddit", "author", "time", "timestamp", "title",
    "description", "url", "score", "num_comments", "comments"
]
def save_csv(all_data: dict):
    try:
        with open(OUTPUT_CSV, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
            writer.writeheader()
            for posts in all_data.values():
                for p in posts:
                    writer.writerow({
                        "subreddit":    p["subreddit"],
                        "author":       p["author"],
                        "time":         p["time"],
                        "timestamp":    p.get("timestamp", ""),
                        "title":        p["title"],
                        "description":  p["description"],
                        "url":          p["url"],
                        "score":        p["score"],
                        "num_comments": p["num_comments"],
                        "comments":     comments_to_str(p["comments"]),
                    })
        size = os.path.getsize(OUTPUT_CSV)
        print(f"  [CSV]   SAVED  {OUTPUT_CSV}  ({size:,} bytes)")
    except Exception as e:
        print(f"  [CSV]   FAILED: {e}")
# ── Save: Excel ────────────────────────────────────────────────────────────────
def save_excel(all_data: dict):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("  [XLSX]  SKIPPED — openpyxl not installed. Run: pip install openpyxl")
        return
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Reddit Data"
        hdr_font  = Font(bold=True, color="FFFFFF")
        hdr_fill  = PatternFill("solid", fgColor="2D7DD2")
        hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        alt_fill  = PatternFill("solid", fgColor="EBF5FB")
        dat_align = Alignment(wrap_text=True, vertical="top")
        # Header row
        for col, h in enumerate(FIELDNAMES, 1):
            cell = ws.cell(row=1, column=col, value=h.upper())
            cell.font      = hdr_font
            cell.fill      = hdr_fill
            cell.alignment = hdr_align
        # Data rows
        row = 2
        for posts in all_data.values():
            for p in posts:
                vals = [
                    p["subreddit"], p["author"], p["time"],
                    p.get("timestamp", ""),
                    p["title"], p["description"], p["url"],
                    p["score"], p["num_comments"],
                    comments_to_str(p["comments"]),
                ]
                fill = alt_fill if row % 2 == 0 else None
                for col, v in enumerate(vals, 1):
                    cell = ws.cell(row=row, column=col, value=v)
                    cell.alignment = dat_align
                    if fill:
                        cell.fill = fill
                row += 1
        # Column widths: subreddit, author, time, timestamp, title, desc, url, score, num_comments, comments
        for col, w in enumerate([22, 22, 14, 26, 45, 60, 55, 8, 14, 80], 1):
            ws.column_dimensions[get_column_letter(col)].width = w
        ws.freeze_panes    = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(OUTPUT_EXCEL)
        size = os.path.getsize(OUTPUT_EXCEL)
        print(f"  [XLSX]  SAVED  {OUTPUT_EXCEL}  ({size:,} bytes)")
    except Exception as e:
        print(f"  [XLSX]  FAILED: {e}")
# ── Incremental save (called after each subreddit) ─────────────────────────────
def incremental_save(all_data: dict):
    """Save progress after every subreddit so data is never lost mid-run."""
    print("\n  [SAVING PROGRESS ...]")
    save_json(all_data)
    save_csv(all_data)
    # Skip Excel during incremental saves (slow); final save handles it
    print("  [PROGRESS SAVED]")
# ── Main ───────────────────────────────────────────────────────────────────────
def main():
    print("\n" + "="*60)
    print("  Reddit Scraper  |  JSON + CSV + Excel")
    print(f"  Output directory : {SCRIPT_DIR}")
    print(f"  Posts per sub    : {POSTS_PER_SUBREDDIT}")
    print(f"  Fetch comments   : {FETCH_COMMENTS}")
    print("="*60)
    # Verify we can write to output dir
    test_file = os.path.join(SCRIPT_DIR, "_write_test.tmp")
    try:
        with open(test_file, "w") as f:
            f.write("ok")
        os.remove(test_file)
        print(f"  Write access OK: {SCRIPT_DIR}")
    except Exception as e:
        print(f"  [FATAL] Cannot write to {SCRIPT_DIR}: {e}")
        sys.exit(1)
    all_data    = {}
    total_posts = 0
    for subreddit in SUBREDDITS:
        posts = fetch_subreddit_posts(subreddit)
        all_data[subreddit] = posts
        total_posts += len(posts)
        # Save after each subreddit so progress is preserved
        incremental_save(all_data)
        time.sleep(REQUEST_DELAY)
    # Final save including Excel
    print(f"\n{'='*60}")
    print(f"  All subreddits done. Saving final outputs ...")
    print(f"{'='*60}")
    save_json(all_data)
    save_csv(all_data)
    save_excel(all_data)
    print(f"\n{'='*60}")
    print(f"  COMPLETE  |  {total_posts} posts  |  {len(SUBREDDITS)} subreddits")
    print(f"  JSON  -> {OUTPUT_JSON}")
    print(f"  CSV   -> {OUTPUT_CSV}")
    print(f"  Excel -> {OUTPUT_EXCEL}")
    print(f"{'='*60}\n")
if __name__ == "__main__":
    main()