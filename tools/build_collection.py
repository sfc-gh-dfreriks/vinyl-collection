"""Convert Freriks_Vinyl_Collection.xlsx -> collection.json with Deezer cover art.
Resumable: lookups are cached in tools/cover_cache.json."""
import json, sys, os, re, time, unicodedata, requests, openpyxl
from difflib import SequenceMatcher

src, out = sys.argv[1], sys.argv[2]
cache_path = os.path.join(os.path.dirname(__file__), "cover_cache.json")
cache = json.load(open(cache_path)) if os.path.exists(cache_path) else {}

rows = []
for r in openpyxl.load_workbook(src).active.iter_rows(min_row=2, values_only=True):
    a, al, g = (str(x).strip() if x else "" for x in (tuple(r) + (None,) * 3)[:3])
    if a or al:
        rows.append({"artist": a, "album": al, "genre": g.replace("County", "Country") or "Uncategorized"})

def clean(s):
    return re.sub(r"\(.*?\)", "", s).strip()

GENERIC = re.compile(r"various|original|soundtrack|video game|disney", re.I)

def norm(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", s.lower().replace("the ", "").replace("&", "and"))

def title_ok(rec, title):
    a, b = norm(clean(rec["album"])), norm(title)
    return a in b or SequenceMatcher(None, a, b).ratio() >= 0.75

def artist_ok(rec, hit):
    if GENERIC.search(rec["artist"]):
        return title_ok(rec, hit["title"])
    a, b = norm(rec["artist"]), norm(hit["artist"]["name"])
    return a in b or b in a or SequenceMatcher(None, a, b).ratio() >= 0.75

UA = {"User-Agent": "FreriksVinyl/1.0 ( https://sfc-gh-dfreriks.github.io/vinyl-collection )"}

def musicbrainz(rec):
    """Open-data fallback: MusicBrainz release-group search + Cover Art Archive front image."""
    q = f'releasegroup:"{clean(rec["album"])}"' + ("" if GENERIC.search(rec["artist"]) else f' AND artist:"{rec["artist"]}"~')
    for _ in range(4):
        try:
            d = requests.get("https://musicbrainz.org/ws/2/release-group/", headers=UA,
                             params={"query": q, "fmt": "json", "limit": 5}, timeout=15).json()
        except (requests.RequestException, ValueError):
            time.sleep(3); continue
        if "error" in d:
            time.sleep(3); continue
        for g in d.get("release-groups", []):
            if not title_ok(rec, g["title"]):
                continue
            url = f"https://coverartarchive.org/release-group/{g['id']}/front-500"
            try:
                if requests.head(url, headers=UA, timeout=15, allow_redirects=True).status_code == 200:
                    return url
            except requests.RequestException:
                pass
            time.sleep(1)
        return ""
    return ""

def search(q):
    for _ in range(5):
        try:
            d = requests.get("https://api.deezer.com/search/album", params={"q": q, "limit": 5}, timeout=15).json()
        except requests.RequestException:
            time.sleep(5); continue
        if "error" in d:  # quota exceeded
            time.sleep(5); continue
        return d.get("data", [])
    return []

for i, rec in enumerate(rows):
    key = f"{rec['artist']}|{rec['album']}"
    if key not in cache:
        ctx = {"Soundtrack": "soundtrack", "Musicals": "original cast", "Holiday": "christmas"}.get(rec["genre"], "")
        queries = ([f"{clean(rec['album'])} {ctx}".strip(), f'album:"{clean(rec["album"])}"']
                   if GENERIC.search(rec["artist"]) else
                   [f'artist:"{rec["artist"]}" album:"{clean(rec["album"])}"', f"{rec['artist']} {clean(rec['album'])}", clean(rec["album"])])
        hits = [h for q in queries
                for h in search(q) if artist_ok(rec, h)]
        hits.sort(key=lambda h: not title_ok(rec, h["title"]))  # prefer real title matches
        cache[key] = hits[0]["cover_xl"] if hits else ""
        time.sleep(0.15)
        if i % 20 == 0:
            json.dump(cache, open(cache_path, "w"))
            print(i, "done", flush=True)
    if not cache[key] and f"mb|{key}" not in cache:
        cache[f"mb|{key}"] = 1
        cache[key] = musicbrainz(rec)
        time.sleep(1.1)  # MusicBrainz asks for <= 1 request/sec
        print("  MB", key, "OK" if cache[key] else "--", flush=True)
        json.dump(cache, open(cache_path, "w"))
    rec["cover"] = cache[key]
    rec["id"] = f"r{i}"
    rec["added"] = "2026-01-01"

json.dump(cache, open(cache_path, "w"))
json.dump(rows, open(out, "w"), indent=1)
print(len(rows), "records,", sum(1 for r in rows if r["cover"]), "with covers")
