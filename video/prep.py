#!/usr/bin/env python3
"""Cuts the Excel captures into per-card clips for the Remotion composition.

    python3 -I video/prep.py CAPTURE_DIR PUBLIC_DIR

CAPTURE_DIR has one folder per beat (loan, years, data, follow, donut, objects) written by
video/capture/beats.mjs: the CDP screencast frames of Excel on the web (f000000.jpg ...,
3840x2160 for a 1920x1080 CSS viewport), frames.txt (frame number and screencast timestamp) and
events.jsonl (clicks, glides, keys and pane status in the same clock).

For every beat the segments in src/timeline.json ([raw from, raw to, rate]) are applied: the
frames become a 30 fps stream, each segment is trimmed and sped up by its rate (only the model
waits and the streaming are sped up, the film labels those beats), and each card's region is
cropped and scaled to about the size the film shows it. Nothing is drawn onto the footage. The
events are mapped to beat time and written to PUBLIC_DIR/props.json with the crop rectangles in
CSS pixels, so the composition can put the pointer where the real clicks went.
"""
import json
import os
import subprocess
import sys

cap, public = sys.argv[1:3]
here = os.path.dirname(os.path.abspath(__file__))
TL = json.load(open(os.path.join(here, "src", "timeline.json")))
foot = os.path.join(public, "footage")
os.makedirs(foot, exist_ok=True)
DPR = 2  # screencast pixels per CSS pixel

LIMIT = ["nice", "-n", "10"]
if subprocess.run(["systemd-run", "--user", "--scope", "-q", "true"], capture_output=True).returncode == 0:
    LIMIT = ["systemd-run", "--user", "--scope", "-q", "-p", "CPUQuota=200%", "-p", "MemoryMax=3G", "nice", "-n", "10"]

# Card regions in CSS pixels of the 1920x1080 capture, and the width each is shown at (the clip is
# stored a little larger, for the push-in).
SHEET = [0, 124, 1020, 500]  # column headers to row 22, columns A to L
PANE = [1578, 180, 341, 700]  # the task pane under Excel's own pane title
CARDS = {
    "loan": {"sheet": (SHEET, 1360), "pane": (PANE, 560)},
    "years": {"sheet": (SHEET, 1560), "fx": ([0, 86, 760, 26], 1520)},
    "data": {"src": ([0, 124, 400, 520], 692), "sheet": (SHEET, 1360), "pane": (PANE, 560)},
    "follow": {"src": ([0, 124, 400, 260], 900), "sheet": (SHEET, 1500)},
    "donut": {"sheet": (SHEET, 1360), "pane": ([1578, 345, 341, 320], 560)},
    "objects": {"sheet": ([0, 124, 700, 766], 1300), "fx": ([0, 86, 760, 26], 1520)},
}


def even(v):
    return int(round(v / 2.0)) * 2


def frames(beat):
    d = os.path.join(cap, beat)
    rows = [line.split() for line in open(os.path.join(d, "frames.txt"))]
    ts = [float(r[1]) for r in rows]
    events = [json.loads(line) for line in open(os.path.join(d, "events.jsonl"))]
    stop = next(e["t"] for e in events if e["type"] == "stop")
    lst = os.path.join(d, "list.txt")
    with open(lst, "w") as f:
        for i, (n, t) in enumerate(zip([r[0] for r in rows], ts)):
            nxt = ts[i + 1] if i + 1 < len(ts) else max(stop, t + 0.04)
            f.write(f"file 'f{int(n):06d}.jpg'\nduration {max(nxt - t, 0.001):.6f}\n")
        f.write(f"file 'f{int(rows[-1][0]):06d}.jpg'\n")
    return lst, ts[0], events


def mapper(segs):
    def m(t):
        acc = 0.0
        for a, b, r in segs:
            if t < a:
                return acc
            if t <= b:
                return acc + (t - a) / r
            acc += (b - a) / r
        return acc
    return m


props = {}
for beat, spec in TL["beats"].items():
    segs = spec["segs"]
    lst, t0, events = frames(beat)
    m = mapper(segs)
    dur = sum((b - a) / r for a, b, r in segs)
    clips = {}
    for card, (rect, show) in CARDS[beat].items():
        x, y, w, h = [v * DPR for v in rect]
        k = show * 1.08 / w
        ow, oh = even(w * k), even(h * k)
        parts = "".join(f"[s{i}]trim=start={a}:end={b},setpts=(PTS-STARTPTS)/{r}[t{i}];" for i, (a, b, r) in enumerate(segs))
        graph = (f"[0:v]fps=30,crop={w}:{h}:{x}:{y},scale={ow}:{oh}:flags=lanczos,split={len(segs)}" + "".join(f"[s{i}]" for i in range(len(segs))) + ";"
                 + parts + "".join(f"[t{i}]" for i in range(len(segs))) + f"concat=n={len(segs)}:v=1:a=0,fps=30[o]")
        out = os.path.join(foot, f"{beat}-{card}.mp4")
        subprocess.run(LIMIT + ["ffmpeg", "-nostdin", "-v", "error", "-y", "-f", "concat", "-safe", "0", "-i", lst,
                                "-filter_complex", graph, "-map", "[o]", "-an", "-c:v", "libx264", "-preset", "medium",
                                "-crf", "12", "-g", "15", "-pix_fmt", "yuv420p", out], check=True)
        got = float(subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", out],
                                   capture_output=True, text=True, check=True).stdout)
        clips[card] = {"src": f"footage/{beat}-{card}.mp4", "w": ow, "h": oh, "dur": got, "rect": rect}
        print(f"{beat}-{card}: {ow}x{oh}, {got:.2f} s (planned {dur:.2f} s)")
    ev = []
    for e in events:
        if e["type"] in ("start", "stop"):
            continue
        t = e["t"] - t0
        o = {"t": round(m(t), 3), "type": e["type"], "raw": round(t, 3)}
        if e["type"] == "glide":
            o.update({"dur": e["dur"], "from": e["from"], "to": e["to"], "label": e.get("label", "")})
            # a glide's end, in beat time, so a sped-up glide stays in step with the footage
            o["end"] = round(m(t + e["dur"]), 3)
        elif e["type"] == "press":
            o.update({"x": e["x"], "y": e["y"], "label": e.get("label", "")})
        elif e["type"] == "mark":
            o.update({"id": e["id"], "text": e.get("text", "")})
        elif e["type"] in ("type", "key"):
            o.update({k: e[k] for k in ("text", "key") if k in e})
        ev.append(o)
    start = next((json.loads(line) for line in open(os.path.join(cap, beat, "events.jsonl")) if '"start"' in line), {})
    props[beat] = {"dur": round(dur, 3), "clips": clips, "events": ev, "mouse": start.get("mouse")}

json.dump(props, open(os.path.join(public, "props.json"), "w"), indent=1)
print("props.json written")
