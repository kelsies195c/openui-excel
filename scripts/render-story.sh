#!/usr/bin/env bash
# The story video in one command: preview/video/openui-excel-story.mp4 (about 60 s, 1920x1080,
# 30 fps, H.264 + AAC, voice-over and music) and review frames in preview/video/frames/.
#
#   ./scripts/render-story.sh                          # every step after the capture
#   STEPS="render mix frames" ./scripts/render-story.sh
#
# The footage is captured first, from the real Excel on the web, with video/capture/ (a CDP
# daemon and one script per beat, see video/capture/beats.mjs). The frames land in
# $WORK/capture/<beat>/. That step needs a signed-in Excel session with the add-in sideloaded, so
# it is not run from here.
#
# Steps (scratch in WORK, default /tmp/openui-excel-story; node_modules stays in video/, gitignored):
#   prep     video/prep.py: per-card clips cut from the screencast frames, sped up only where the
#            model waits or streams (the film labels those beats), into video/public/
#   install  npm install in video/ (Remotion, Inter and JetBrains Mono from @fontsource)
#   vo       only if a line in video/vo/ is missing: Kokoro-82M (local TTS) speaks
#            video/vo/lines.json (venv and model files in WORK)
#   music    "Chill lofi inspired" by omfgdude (CC0, OpenGameArt; video/MUSIC.md), sha256 checked
#   render   Remotion renders video/src (headless Chromium, --muted: nothing is played)
#   mix      video/mix.py: voice at -22 LUFS per line, bed at -28 LUFS ducked under the voice,
#            -16 LUFS integrated, AAC 192k
#   frames   one review frame every 2 s
# Heavy steps run as capped, low-priority user scopes. Needs network once (npm, model, music).
set -euo pipefail
here="$(cd "$(dirname "$0")" && pwd)"
root="$(cd "$here/.." && pwd)"
cd "$root"
WORK="${WORK:-/tmp/openui-excel-story}"
STEPS="${STEPS:-prep install vo music render mix frames}"
OUT="$root/preview/video/openui-excel-story.mp4"
MASTER="$root/preview/video/openui-excel-story-master.mp4"
mkdir -p "$WORK" "$root/preview/video"
LIMIT=(nice -n 10)
if systemd-run --user --scope -q true 2>/dev/null; then
  LIMIT=(systemd-run --user --scope -q -p CPUQuota=200% -p MemoryMax=3G nice -n 10)
fi
step() { [[ " $STEPS " == *" $1 "* ]]; }

if step prep; then
  echo "== prep"
  rm -rf video/public/footage
  python3 -I video/prep.py "$WORK/capture" video/public
fi

if step install; then
  echo "== install"
  [ -d video/node_modules/remotion ] || (cd video && nice -n 10 npm install --no-audit --no-fund)
  mkdir -p video/public/fonts
  cp video/node_modules/@fontsource/inter/files/inter-latin-{400,500,600,700}-normal.woff2 \
     video/node_modules/@fontsource/jetbrains-mono/files/jetbrains-mono-latin-{400,500}-normal.woff2 video/public/fonts/
fi

if step vo; then
  missing=$(python3 -I -c 'import json,os,sys; d=sys.argv[1]; print(" ".join(k for k in json.load(open(d+"/lines.json")) if not os.path.exists(f"{d}/{k}.flac")))' video/vo)
  if [ -n "$missing" ]; then
    echo "== vo ($missing)"
    [ -x "$WORK/venv/bin/python" ] || { python3 -m venv "$WORK/venv" && "$WORK/venv/bin/pip" install -q kokoro-onnx soundfile; }
    mkdir -p "$WORK/kokoro"
    base=https://github.com/thewh1teagle/kokoro-onnx/releases/download/model-files-v1.0
    for f in kokoro-v1.0.onnx voices-v1.0.bin; do
      [ -s "$WORK/kokoro/$f" ] || curl -fsSL -o "$WORK/kokoro/$f" "$base/$f"
    done
    "${LIMIT[@]}" "$WORK/venv/bin/python" video/vo/make_vo.py "$WORK/kokoro" af_heart
  fi
fi

MUSIC="$WORK/music/ChillLofiR_0.mp3"
if step music; then
  echo "== music"
  mkdir -p "$WORK/music"
  [ -s "$MUSIC" ] || curl -fsSL -o "$MUSIC" https://opengameart.org/sites/default/files/ChillLofiR_0.mp3
  echo "1796a480e3db0c02d5e58059b2ae7cfbeab344f95e0443496790da022cbe91b5  $MUSIC" | sha256sum -c --quiet
fi

if step render; then
  echo "== render"
  (cd video && "${LIMIT[@]}" npx remotion render src/index.ts story "$WORK/story-silent.mp4" \
    --props public/props.json --codec h264 --crf 16 --x264-preset slow --pixel-format yuv420p --muted \
    --concurrency "${CONCURRENCY:-2}" --offthreadvideo-cache-size-in-bytes 300000000 \
    --offthreadvideo-video-threads 2 --timeout 120000 ${FRAMES:+--frames "$FRAMES"} --log error)
fi

if step mix; then
  echo "== mix"
  "${LIMIT[@]}" python3 -I video/mix.py "$WORK/story-silent.mp4" "$MUSIC" "$MASTER" "$WORK/mix"
  # ponytail: the CRF 16 master (for uploading) stays local; git gets a CRF 21 copy.
  "${LIMIT[@]}" ffmpeg -nostdin -v error -y -i "$MASTER" -map 0 -c:v libx264 -preset slow -crf 21 \
    -pix_fmt yuv420p -c:a copy -movflags +faststart "$OUT"
fi

if step frames; then
  echo "== frames"
  frames="$root/preview/video/frames"
  rm -rf "$frames" && mkdir -p "$frames"
  "${LIMIT[@]}" ffmpeg -nostdin -v error -i "$OUT" -vf "fps=1/2,scale=960:-1" -q:v 3 -start_number 0 "$frames/t%02d.jpg"
  # names in seconds: t00 = 0 s, t01 = 2 s, ...
  for f in "$frames"/t*.jpg; do n=$(basename "$f" .jpg); n=${n#t}; mv "$f" "$frames/$(printf '%04.1f' "$((10#$n * 2))")s.jpg"; done
  ls "$frames" | wc -l | xargs echo "review frames:"
fi
d=$(ffprobe -v error -show_entries format=duration -of csv=p=0 "$OUT" 2>/dev/null || echo "?")
echo "==> $OUT ($d s)"
