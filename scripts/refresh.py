"""Refresh data/videos.csv from public YouTube RSS feeds (no API key, stdlib only).
Keeps old rows (the feed only returns the latest 15 videos) and updates views and likes by video id."""
import csv, json, re, html, urllib.request, datetime, os
CHANNELS = {"بداية التاريخ": "UCg9p4IAeHj3YRNLc60vMHAw", "قصص ستيكو": "UCNc9hwEBr273EhWDHeQwrbw", "على قد الراتب": "UCa4Y-NihgncLHwgDwm9r4Tw"}
HEAD = ["المعرف", "العنوان", "المنصة", "التصنيف", "تاريخ النشر", "ساعة النشر", "المشاهدات", "الإعجابات", "المدة بالثواني"]
path = os.path.join(os.path.dirname(__file__), "..", "data", "videos.csv")
rows = {}
if os.path.exists(path):
    for r in csv.DictReader(open(path, encoding="utf-8-sig")):
        rows[r["المعرف"]] = r
def utc_to_cairo(s):
    d = datetime.datetime.fromisoformat(s).astimezone(datetime.timezone.utc)
    off = 3 if 4 <= d.month <= 10 else 2  # Egypt DST (approximate)
    return d + datetime.timedelta(hours=off)
for name, cid in CHANNELS.items():
    req = urllib.request.Request(f"https://www.youtube.com/feeds/videos.xml?channel_id={cid}", headers={"User-Agent": "Mozilla/5.0"})
    x = urllib.request.urlopen(req, timeout=30).read().decode()
    for e in re.findall(r"<entry>(.*?)</entry>", x, re.S):
        g = lambda p: (re.search(p, e, re.S) or [None, ""])[1]
        vid = g(r"<yt:videoId>(.*?)<")
        d = utc_to_cairo(g(r"<published>(.*?)<"))
        old = rows.get(vid, {})
        rows[vid] = {"المعرف": vid, "العنوان": html.unescape(g(r"<title>(.*?)<")), "المنصة": name,
                     "التصنيف": old.get("التصنيف", ""), "تاريخ النشر": d.strftime("%Y-%m-%d"), "ساعة النشر": d.hour,
                     "المشاهدات": g(r'statistics views="(\d+)"'), "الإعجابات": g(r'starRating count="(\d+)"'),
                     "المدة بالثواني": old.get("المدة بالثواني", "")}
with open(path, "w", encoding="utf-8", newline="") as f:
    w = csv.DictWriter(f, HEAD); w.writeheader()
    for r in sorted(rows.values(), key=lambda r: r["تاريخ النشر"]): w.writerow(r)
json.dump({"updated": datetime.datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC"), "videos": len(rows)}, open(os.path.join(os.path.dirname(path), "meta.json"), "w"))
print(len(rows), "videos")
