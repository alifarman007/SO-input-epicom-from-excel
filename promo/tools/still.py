import argparse, os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *
ap = argparse.ArgumentParser()
ap.add_argument("--html", default="video.html"); ap.add_argument("--times", required=True)
ap.add_argument("--out", default="out/stills"); ap.add_argument("--sheet"); ap.add_argument("--cols", type=int, default=3)
a = ap.parse_args()
if __name__ == "__main__":
    from playwright.sync_api import sync_playwright
    srv, port = start_server()
    out = rel(a.out); os.makedirs(out, exist_ok=True)
    fl = []
    with sync_playwright() as p:
        br = p.chromium.launch(channel="chrome", headless=True)
        page = open_page(br, port, a.html)
        for t in [float(x) for x in a.times.split(",")]:
            page.evaluate("seek(" + repr(t) + ")")
            f = os.path.join(out, "t_%07.2f.png" % t)
            page.screenshot(path=f, type="png"); fl.append((f, "t=%.2f" % t)); print(f)
        br.close()
    srv.shutdown()
    if a.sheet: sheet(fl, rel(a.sheet), a.cols); print("sheet", rel(a.sheet))
