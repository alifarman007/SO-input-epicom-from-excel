import argparse, os, sys, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *
import imageio_ffmpeg
ap = argparse.ArgumentParser()
ap.add_argument("--video", required=True); ap.add_argument("--times", required=True)
ap.add_argument("--out", required=True); ap.add_argument("--sheet"); ap.add_argument("--cols", type=int, default=4); ap.add_argument("--fps", type=float, default=30)
a = ap.parse_args()
out = rel(a.out); os.makedirs(out, exist_ok=True); fl = []
for t in [float(x) for x in a.times.split(",")]:
    f = os.path.join(out, "f_%07.3f.png" % t)
    subprocess.check_call([imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-loglevel", "error", "-i", rel(a.video), "-ss", repr(max(0.0, t - 0.5 / a.fps)), "-frames:v", "1", f])
    fl.append((f, "t=%.3f" % t)); print(f)
if a.sheet: sheet(fl, rel(a.sheet), a.cols)
