# /// script
# requires-python = ">=3.11"
# dependencies = ["pillow", "numpy"]
# ///
"""
Sample frames from Teams meeting recordings of a screen share, drop near-duplicates,
and name each kept frame by its timestamp so it can be matched to the .vtt transcript.

Usage:
    uv run tools/sample_frames.py <video.mp4> <out_dir> [--every 5] [--tag v1]

Assumptions (checked against the Jennifer recordings, 1920x1080):
  - The shared screen sits at x=0..1674, y=68..1012. Participant tiles live to the right,
    so we crop them away (they move/blink and would trigger false "changes").
  - The bottom ~45 px of the crop is the Windows taskbar; its clock ticks every minute,
    so it is masked out when comparing frames (but kept in the saved image).
"""
import argparse
import csv
import shutil
import subprocess
import tempfile
from pathlib import Path

import numpy as np
from PIL import Image

CROP = (1674, 944, 0, 68)  # w, h, x, y  (ffmpeg crop order)
TASKBAR_PX = 45            # ignored when diffing
THUMB = (240, 135)         # downscale size used for the diff
PIX_DELTA = 18             # per-pixel grayscale change that counts as "changed"
CHANGED_FRAC = 0.004       # fraction of changed thumb pixels needed to keep a frame (~130 px)


def hms(seconds: float) -> str:
    s = int(round(seconds))
    return f"{s // 3600:02d}-{s % 3600 // 60:02d}-{s % 60:02d}"


def thumb(path: Path) -> np.ndarray:
    """Small grayscale version with the taskbar cut off, for cheap comparison."""
    im = Image.open(path).convert("L")
    im = im.crop((0, 0, im.width, im.height - TASKBAR_PX)).resize(THUMB, Image.BILINEAR)
    return np.asarray(im, dtype=np.int16)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("video", type=Path)
    ap.add_argument("out_dir", type=Path)
    ap.add_argument("--every", type=float, default=5.0, help="seconds between samples")
    ap.add_argument("--tag", default="", help="filename prefix, e.g. v1")
    args = ap.parse_args()

    args.out_dir.mkdir(parents=True, exist_ok=True)
    w, h, x, y = CROP

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        # 1) Let ffmpeg do the heavy lifting: sample + crop in one decode pass.
        #    Frame n of the output corresponds to t = n * every seconds.
        subprocess.run(
            ["ffmpeg", "-v", "error", "-i", str(args.video),
             "-vf", f"fps=1/{args.every},crop={w}:{h}:{x}:{y}",
             "-q:v", "2", str(tmp / "f_%06d.jpg")],
            check=True,
        )
        frames = sorted(tmp.glob("f_*.jpg"))

        # 2) Keep a frame only if it differs enough from the last *kept* frame.
        #    Comparing to the last kept (not the previous sample) stops slow drift
        #    (e.g. a cursor creeping) from being missed, and stops jitter from piling up.
        kept, last = [], None
        for i, f in enumerate(frames):
            t = i * args.every
            cur = thumb(f)
            if last is not None:
                frac = float((np.abs(cur - last) > PIX_DELTA).mean())
                if frac < CHANGED_FRAC:
                    continue
            else:
                frac = 1.0
            name = f"{args.tag + '_' if args.tag else ''}{hms(t)}.jpg"
            shutil.copy(f, args.out_dir / name)
            kept.append((name, t, hms(t).replace("-", ":"), round(frac, 4)))
            last = cur

    # 3) Index so a reader can find "what was on screen at time T" = last frame with t <= T.
    with open(args.out_dir / "index.csv", "w", newline="") as fh:
        wr = csv.writer(fh)
        wr.writerow(["file", "seconds", "timestamp", "changed_frac"])
        wr.writerows(kept)
    print(f"{args.video.name}: sampled {len(frames)}, kept {len(kept)} -> {args.out_dir}")


if __name__ == "__main__":
    main()
