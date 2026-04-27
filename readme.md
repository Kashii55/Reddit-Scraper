# Reddit Scraper

[![Reddit](https://img.shields.io/badge/Reddit-FF4500?style=flat&logo=reddit&logoColor=white)](https://reddit.com) [![Python 3.8+](https://img.shields.io/badge/Python-3.8+-3572A5?style=flat&logo=python&logoColor=white)](https://python.org) [![ZenRows](https://img.shields.io/badge/ZenRows-7B2D8B?style=flat)](https://zenrows.com) ![No API Key](https://img.shields.io/badge/No%20Reddit%20API%20Key-Required-lightgrey?style=flat)

Scrapes posts and all nested comments from 8 project-management subreddits via Reddit's public `.json` endpoints, with ZenRows as a proxy layer. Saves to JSON, CSV, and Excel.

## Overview

The scraper hits Reddit's unauthenticated `/r/{subreddit}/new.json` feed in pages of 100, then for each post fetches the full comment tree via `/comments/{id}.json` (depth=10, limit=500, sort=top). All three output files are written after every subreddit so progress is never lost mid-run.

```
/new.json paginated → comment tree fetch → incremental JSON+CSV → final Excel
```

## Project structure

```
reddit_scraper/
├── ready.py          # main scraper — run this
├── conv.py           # standalone JSON → Excel converter
├── reddit_data.json  # output: full nested data
├── reddit_data.csv   # output: flat rows
└── reddit_data.xlsx  # output: formatted spreadsheet
```

## Installation

```bash
pip install requests openpyxl python-dateutil
```

No Reddit developer account or API key is required. ZenRows handles proxy rotation to avoid rate limiting.

## Configuration

### ZenRows API key

Open `ready.py` and set your key:

```python
ZENROWS_API_KEY = "your_key_here"
```

> **Warning:** Set `js_render: false` — Reddit's `.json` endpoints return JSON directly. Enabling JS rendering causes ZenRows to return HTML, which breaks JSON parsing.

### Subreddits

Edit `SUBREDDITS` to add or remove communities. The default 8:

- r/projectmanagement
- r/managers
- r/leadership
- r/scrum
- r/agile
- r/entrepreneur
- r/startups
- r/consulting

### Key settings

| Setting | Value | Description |
|---------|-------|-------------|
| POSTS_PER_SUBREDDIT | 1000 | Reddit's `/new` feed caps at ~1000 posts per subreddit. |
| FETCH_COMMENTS | True | To fetch full threads. Set `False` for posts-only mode (~20 min faster). |
| REQUEST_DELAY | 0.5 s | Between post-feed pages. |
| COMMENT_DELAY | 1.0 s | After each comment thread fetch. |

## Running

```bash
python ready.py
```

Output files are saved in the same directory as the script. Progress is printed per-post and per-page. All three files are updated after each subreddit completes.

> **Tip:** If the run is interrupted, the JSON and CSV already contain all subreddits scraped so far — only the failed subreddit needs to be re-run (edit `SUBREDDITS` to include only remaining ones).

### JSON → Excel only (conv.py)

If you already have `reddit_data.json` and just want to regenerate the spreadsheet:

```bash
python conv.py
```

This is a lightweight standalone script that reads the JSON and writes `reddit_data.xlsx` — no proxy or network access needed.

## Output files

### reddit_data.json

Full nested structure. Top-level keys are subreddit names; each maps to an array of post objects with a `comments` array containing `{username, comment}` objects.

### reddit_data.csv

Flat rows, UTF-8 with BOM (Excel-friendly). Comments are serialised as a single pipe-delimited string: `username: X , Comment: Y | username: …`

### reddit_data.xlsx

Single "Reddit Data" sheet with alternating row fills, freeze row, and auto-filter. Same comment serialisation as CSV.

## Fields per post

- `subreddit` — e.g. `r/projectmanagement`
- `author` — Reddit username
- `time` — human-readable relative age (e.g. `3 days ago`)
- `timestamp` — parsed absolute datetime string
- `title` — post title
- `description` — post body (`[removed]`/`[deleted]` cleared to empty string)
- `url` — full permalink (`https://www.reddit.com/r/…`)
- `score` — upvote score at time of scrape
- `num_comments` — Reddit's reported comment count
- `comments` — list of `{username, comment}` (recursive, depth 10)

## Notes & limitations

- Reddit's `/new` feed hard-caps at ~1000 posts per subreddit regardless of `POSTS_PER_SUBREDDIT`.
- Comment counts in `num_comments` reflect Reddit's total at scrape time; the actual comments fetched may differ if some were deleted or are behind "load more" stubs beyond depth 10.
- The `timestamp` field is derived by parsing the relative `time` string — slight precision loss vs. the raw UTC timestamp. For analysis, prefer `time` + `timestamp` together.
- ZenRows free tier has a monthly credit cap; large runs (8 subs × 1000 posts × comments) consume credits quickly. Monitor usage in the ZenRows dashboard.
- `conv.py` uses a slightly different column set than `ready.py`'s `save_excel` — it omits the `timestamp` column. Use `ready.py`'s built-in Excel output for the full field set.