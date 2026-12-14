import re, json, csv, sys, urllib.request as u
from openpyxl import Workbook
from openpyxl.styles import Font
UA = {"User-Agent": "Mozilla/5.0"}
get = lambda url: u.urlopen(u.Request(url, headers=UA), timeout=20).read().decode()
url = sys.argv[1] if len(sys.argv) > 1 else "https://soundcloud.com/kodak-black"
page = get(url)
assets = re.findall(r'src="(https://a-v2[^"]+\.js)"', page)
cid = next(m for a in assets for m in re.findall(r'client_id:"([a-zA-Z0-9]{32})"', get(a))[:1])
api, auth = "https://api-v2.soundcloud.com", f"client_id={cid}"
user = json.loads(get(f"{api}/resolve?url={url}&{auth}"))
tracks, nxt = [], f"{api}/users/{user['id']}/tracks?{auth}&limit=50"
while nxt:
    d = json.loads(get(nxt + ("&" if "?" in nxt else "?") + auth))
    tracks += d["collection"]
    nxt = d.get("next_href")
rows = [{"Title": t["title"], "Plays": t.get("playback_count") or 0,
         "Likes": t.get("likes_count") or t.get("favoritings_count") or 0,
         "Reposts": t.get("reposts_count") or 0, "Comments": t.get("comment_count") or 0,
         "Date": (t.get("display_date") or "")[:10], "URL": t["permalink_url"]} for t in tracks]
print(f"{user['username']}: {user['followers_count']:,} followers, {user['track_count']} tracks")
print(f"{'Plays':>13} {'Likes':>8} {'Reposts':>8} {'Comments':>8}  Date        Title")
for r in rows:
    print(f"{r['Plays']:>13,} {r['Likes']:>8,} {r['Reposts']:>8,} {r['Comments']:>8,}  {r['Date']}  {r['Title']}")
tot = lambda k: sum(r[k] for r in rows)
print(f"\nTotal ({len(rows)} tracks): plays {tot('Plays'):,} | likes {tot('Likes'):,} | "
      f"reposts {tot('Reposts'):,} | comments {tot('Comments'):,}")
with open("soundcloud_stats.csv", "w", newline="", encoding="utf-8-sig") as f:
    w = csv.DictWriter(f, fieldnames=rows[0].keys())
    w.writeheader(); w.writerows(rows)
wb = Workbook()
ws = wb.active; ws.title = "Tracks"
ws.append(list(rows[0].keys()))
for r in rows:
    ws.append(list(r.values()))
for c in ws[1]:
    c.font = Font(bold=True)
ws.freeze_panes = "A2"
for col, width in zip("ABCDEFG", (45, 13, 10, 10, 11, 12, 60)):
    ws.column_dimensions[col].width = width
sm = wb.create_sheet("Summary")
sm.append(["Metric", "Value"])
for k, v in (("Username", user["username"]), ("Followers", user["followers_count"]),
             ("Tracks (profile)", user["track_count"]), ("Tracks (exported)", len(rows)),
             ("Plays", tot("Plays")), ("Likes", tot("Likes")),
             ("Reposts", tot("Reposts")), ("Comments", tot("Comments"))):
    sm.append([k, v])
for c in sm[1] + sm["B"]:
    c.font = Font(bold=True)
sm.column_dimensions["A"].width = 20; sm.column_dimensions["B"].width = 30
wb.save("soundcloud_stats.xlsx")
print("Files: soundcloud_stats.xlsx, soundcloud_stats.csv")