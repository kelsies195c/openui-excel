# Music and voice of the story video

## Music

- **Track:** "Chill lofi inspired" by omfgdude
- **Source page:** https://opengameart.org/content/chill-lofi-inspired
- **File:** https://opengameart.org/sites/default/files/ChillLofiR_0.mp3
  (123.2 s, MP3 about 176 kbps, 44.1 kHz stereo; sha256
  `1796a480e3db0c02d5e58059b2ae7cfbeab344f95e0443496790da022cbe91b5`)
- **License:** CC0 (the page lists "License(s): CC0"; the author writes "You may use this
  however you like"). No attribution is required; it is credited here anyway.
- Downloaded without an account by `scripts/render-story.sh` (step `music`), not committed.
- Use: the first 60.5 s, 1.2 s fade-in, 3.5 s fade-out, levelled to a -28 LUFS bed and ducked
  under the voice with `sidechaincompress` (`video/mix.py`).

## Voice

- Generated locally with **Kokoro-82M** (Apache-2.0) through `kokoro-onnx`, voice `af_heart`,
  from `video/vo/lines.json` by `video/vo/make_vo.py`; the takes are committed as
  `video/vo/*.flac`. "Open U I" is spelled out so it is spoken as letters.
- `video/mix.py` trims each line, speeds it up 6%, levels it to -22 LUFS and places it at its cue
  in `video/src/timeline.json`; the final mix is normalised to -16 LUFS integrated. To swap in
  other takes, replace the `.flac` files (same keys) and run `STEPS="mix frames" ./scripts/render-story.sh`.
