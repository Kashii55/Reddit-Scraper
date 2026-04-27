import json
import openpyxl
from openpyxl.styles import Font, Alignment

with open("reddit_data.json", "r", encoding="utf-8") as f:
    data = json.load(f)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Reddit Data"

headers = ["subreddit", "author", "time", "title", "description", "url", "score", "num_comments", "comments"]
ws.append(headers)

for cell in ws[1]:
    cell.font = Font(bold=True, name="Arial")
    cell.alignment = Alignment(horizontal="center")

for subreddit_key, posts in data.items():
    for post in posts:
        comments_str = " | ".join(
            f"username: {c.get('username', '')} , Comment: {c.get('comment', '').replace(chr(10), ' ')}"
            for c in post.get("comments", [])
        )
        ws.append([
            post.get("subreddit", ""),
            post.get("author", ""),
            post.get("time", ""),
            post.get("title", ""),
            post.get("description", ""),
            post.get("url", ""),
            post.get("score", 0),
            post.get("num_comments", 0),
            comments_str,
        ])

for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.font = Font(name="Arial")
        cell.alignment = Alignment(wrap_text=True, vertical="top")

col_widths = [20, 18, 12, 40, 60, 50, 8, 14, 80]
for i, width in enumerate(col_widths, 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width

wb.save("reddit_data.xlsx")
print("Saved reddit_data.xlsx")