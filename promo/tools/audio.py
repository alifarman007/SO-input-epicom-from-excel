import argparse, os, sys, json, subprocess, glob
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *
import imageio_ffmpeg
FF = imageio_ffmpeg.get_ffmpeg_exe()

def dur(f):
    try:
        from mutagen import File
        return round(File(f).info.length, 3)
    except Exception:
        import re
        r = subprocess.run([FF, "-i", f], capture_output=True, text=True).stderr
        m = re.search(r"Duration: (\d+):(\d+):([\d.]+)", r)
        return round(int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]), 3)

def probe(items):
    fs = []
    for it in items:
        it = rel(it)
        if os.path.isdir(it): fs += sorted(glob.glob(os.path.join(it, "*.mp3")) + glob.glob(os.path.join(it, "*.wav")))
        else: fs.append(it)
    print(json.dumps({os.path.relpath(f, PROMO).replace(os.sep, "/") if f.startswith(PROMO) else f: dur(f) for f in fs}, indent=1))

def mix(plan, out):
    P = json.load(open(rel(plan), encoding="utf-8")); D = P["duration"]; cl = P["clips"]
    cmd = [FF, "-y", "-loglevel", "error"]
    for c in cl: cmd += ["-i", rel(c["file"])]
    cmd += ["-f", "lavfi", "-t", str(D), "-i", "anullsrc=r=48000:cl=stereo"]
    import re
    fc = []; N = len(cl)
    for i, c in enumerate(cl):
        # one fixed gain per clip (keeps the voice's own dynamics): mean level to about -19 dB, peak never above -1.5 dB
        r = subprocess.run([FF, "-hide_banner", "-i", rel(c["file"]), "-af", "volumedetect", "-f", "null", "-"], capture_output=True, text=True).stderr
        mean = float(re.search(r"mean_volume: ([-\d.]+) dB", r)[1]); peak = float(re.search(r"max_volume: ([-\d.]+) dB", r)[1])
        gain = min(-19.0 - mean, -1.5 - peak) + c.get("gain_db", 0)
        print("%s mean %.1f peak %.1f gain %+.1f dB" % (c["file"], mean, peak, gain))
        ms = int(round(c.get("start", 0) * 1000))
        fc.append("[%d:a]aresample=48000,aformat=sample_fmts=fltp:channel_layouts=stereo,volume=%.2fdB,adelay=%d|%d[a%d]" % (i, gain, ms, ms, i))
    # the silent track of the full length comes first, so "duration=first" is the whole video
    ins = "[%d:a]" % N + "".join("[a%d]" % i for i in range(N))
    fc.append("%samix=inputs=%d:normalize=0:duration=first:dropout_transition=0,alimiter=limit=0.95,atrim=0:%s[o]" % (ins, N + 1, D))
    cmd += ["-filter_complex", ";".join(fc), "-map", "[o]", "-ar", "48000", "-ac", "2", "-c:a", "pcm_s16le", rel(out)]
    os.makedirs(os.path.dirname(rel(out)), exist_ok=True)
    subprocess.check_call(cmd); print("wrote", rel(out))

ap = argparse.ArgumentParser(); sp = ap.add_subparsers(dest="cmd", required=True)
a1 = sp.add_parser("probe"); a1.add_argument("files", nargs="*", default=["audio"])
a2 = sp.add_parser("mix"); a2.add_argument("--plan", default="audio/plan.json"); a2.add_argument("--out", default="out/voiceover.wav")
a = ap.parse_args()
probe(a.files) if a.cmd == "probe" else mix(a.plan, a.out)
