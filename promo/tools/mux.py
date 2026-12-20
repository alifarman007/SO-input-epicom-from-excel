import argparse, os, sys, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *
import imageio_ffmpeg
ap = argparse.ArgumentParser()
ap.add_argument("--video", default="out/video_silent.mp4"); ap.add_argument("--audio", default="out/voiceover.wav")
ap.add_argument("--out", default="out/SO-Portal-promo.mp4")
a = ap.parse_args()
subprocess.check_call([imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-loglevel", "error", "-i", rel(a.video), "-i", rel(a.audio),
  "-map", "0:v:0", "-map", "1:a:0", "-c:v", "copy", "-c:a", "aac", "-b:a", "192k", "-t", "0", "-movflags", "+faststart", rel(a.out)] if False else
  [imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-loglevel", "error", "-i", rel(a.video), "-i", rel(a.audio),
  "-map", "0:v:0", "-map", "1:a:0", "-c:v", "copy", "-c:a", "aac", "-b:a", "192k", "-af", "apad", "-shortest", "-movflags", "+faststart", rel(a.out)])
print("wrote", rel(a.out))
