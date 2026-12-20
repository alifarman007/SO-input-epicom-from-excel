import json, sys, urllib.request, os
from mutagen.mp3 import MP3
src, outdir = sys.argv[1], sys.argv[2]
raw = open(src, encoding="utf-8").read()
data = json.loads(raw)
if isinstance(data, list):
    data = json.loads(next(b["text"] for b in data if b.get("type") == "text"))
print({k: v for k, v in data.items() if k not in ("generation_links", "sessions", "nodes", "generations")}.__repr__()[:600])
order = ["SHYypzY5F3JCw727KL8a","tM915bNHC8MVd0gmm5ig","oUMcAmwwWdbs59LxmR4T","5MUHWiGGnegvdZr8Aiwt","kLBszsQkTBKGijskrvrE","aI8pjJz94Xx0xN310Ort","KPDiQY9vTdvvEuFyGHxR","qYXIXWFVGtXW5gyArg6l","4SR4n3QV8yvEsCNza1gl","A9tiVD1RINWcy4I6bDup","6wMpJmil7Mc6QVEpjQco","FmZAw9MpmLEyDA5Y8YLK","7JlAaOPfOa5GbgbdSToo","7i7uJnN8B5hE8cIV2oK9","j0sU81ZqpcLiUXyDHV1p","hUnLlGH6jGLRux1uj9nM"]
os.makedirs(outdir, exist_ok=True)
got = {}
for g in data.get("generation_links", []):
    url = g.get("download_url") or ""
    sid = next((s for s in order if "/" + s + "/" in url), None)
    if not sid:
        print("unmatched", g.get("generation_id")); continue
    i = order.index(sid); name = "s%d_%s.mp3" % (i // 2 + 1, "ab"[i % 2])
    path = os.path.join(outdir, name)
    for u in (url, g.get("fallback_download_url")):
        try:
            req = urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=60) as r, open(path, "wb") as f:
                f.write(r.read())
            break
        except Exception as e:
            print("retry", name, type(e).__name__, str(e)[:80])
    got[name] = round(MP3(path).info.length, 3)
print(json.dumps(dict(sorted(got.items())), indent=0))
print("missing:", [("s%d_%s" % (i // 2 + 1, "ab"[i % 2])) for i in range(16) if ("s%d_%s.mp3" % (i // 2 + 1, "ab"[i % 2])) not in got])
