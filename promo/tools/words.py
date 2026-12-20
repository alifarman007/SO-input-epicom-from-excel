import json, sys, os
from mutagen.mp3 import MP3
data = json.loads(open(sys.argv[1], encoding="utf-8").read())
if isinstance(data, list):
    data = json.loads(next(b["text"] for b in data if b.get("type") == "text"))
take = {"SHYypzY5F3JCw727KL8a":"s1_a","5MUHWiGGnegvdZr8Aiwt":"s2_b","kLBszsQkTBKGijskrvrE":"s3_a","KPDiQY9vTdvvEuFyGHxR":"s4_a","A9tiVD1RINWcy4I6bDup":"s5_b","FmZAw9MpmLEyDA5Y8YLK":"s6_b","j0sU81ZqpcLiUXyDHV1p":"s8_a"}
out = {}
for m in data.get("media", []):
    sid = next((s for s in take if "/" + s + "/" in m.get("url", "")), None)
    if sid:
        out[take[sid]] = [[w["text"], w["start"], w["end"]] for w in m.get("words", []) if w.get("type") == "word"]
json.dump(out, open("audio/words.json", "w"), indent=0)
for k in sorted(out):
    print(k, round(MP3("audio/%s.mp3" % k).info.length, 3), " ".join("%s@%s" % (w[0], w[1]) for w in out[k]))
print("s7_a", round(MP3("audio/s7_a.mp3").info.length, 3))
