import argparse, os, sys, subprocess, time, multiprocessing as mp
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *

def ffmpeg():
    import imageio_ffmpeg
    return imageio_ffmpeg.get_ffmpeg_exe()

def worker(args):
    idx, a, b, html, port, fps, q, seg = args
    from playwright.sync_api import sync_playwright
    cmd = [ffmpeg(), "-y", "-loglevel", "error", "-f", "image2pipe", "-c:v", "mjpeg", "-framerate", str(fps), "-i", "-",
           "-vf", "scale=in_range=full:out_range=tv:out_color_matrix=bt709,format=yuv420p",
           "-c:v", "libx264", "-crf", "16", "-preset", "medium", "-pix_fmt", "yuv420p",
           "-colorspace", "bt709", "-color_primaries", "bt709", "-color_trc", "bt709", "-color_range", "tv", "-r", str(fps), seg]
    time.sleep(0.4 * idx)
    ff = subprocess.Popen(cmd, stdin=subprocess.PIPE)
    with sync_playwright() as p:
        br = p.chromium.launch(channel="chrome", headless=True)
        page = open_page(br, port, html) if False else open_page(br, port, html)
        for n, i in enumerate(range(a, b)):
            page.evaluate("seek(" + repr(i / fps) + ")")
            ff.stdin.write(page.screenshot(type="jpeg", quality=q))
            if n % 100 == 99:
                print("worker %d: %d/%d" % (idx, n + 1, b - a), flush=True)
        br.close()
    ff.stdin.close(); ff.wait()
    return seg

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--html", default="video.html"); ap.add_argument("--out", default="out/video_silent.mp4")
    ap.add_argument("--fps", type=int, default=30); ap.add_argument("--workers", type=int, default=4)
    ap.add_argument("--start", type=float); ap.add_argument("--end", type=float)
    ap.add_argument("--quality", type=int, default=95)
    a = ap.parse_args()
    t0 = time.time()
    srv, port = start_server()
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        br = p.chromium.launch(channel="chrome", headless=True)
        pg = open_page(br, port, a.html)
        dur = pg.evaluate("window.VIDEO.duration"); br.close()
    total = round(dur * a.fps)
    s = round(a.start * a.fps) if a.start is not None else 0
    e = min(total, round(a.end * a.fps)) if a.end is not None else total
    n = e - s; w = max(1, min(a.workers, n))
    out = rel(a.out); os.makedirs(os.path.dirname(out), exist_ok=True)
    segdir = out + "_segs"; os.makedirs(segdir, exist_ok=True)
    bounds = [s + n * k // w for k in range(w + 1)]
    jobs = [(k, bounds[k], bounds[k + 1], a.html, port, a.fps, a.quality, os.path.join(segdir, "seg%02d.mp4" % k)) for k in range(w)]
    print("frames %d..%d (%d) workers %d" % (s, e, n, w), flush=True)
    with mp.Pool(w) as pool:
        segs = pool.map(worker, jobs, chunksize=1)
    lst = os.path.join(segdir, "list.txt")
    with open(lst, "w") as f:
        for sg in segs: f.write("file '%s'\n" % os.path.basename(sg))
    subprocess.check_call([ffmpeg(), "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", lst, "-c", "copy", out])
    for sg in segs: os.remove(sg)
    os.remove(lst); os.rmdir(segdir)
    srv.shutdown()
    dt = time.time() - t0
    print("done %s: %d frames in %.1fs (%.1f fps incl. startup)" % (out, n, dt, n / dt))

if __name__ == "__main__":
    main()
