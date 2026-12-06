# UpKidz video ads

Animated ads for UpKidz Tutorial Services, in the style of quiz/card motion-graphics ads.

- `ads.js`: all copy, timing and layout. Edit this, then re-render.
- `index.html`: animation engine. Open it in a browser to preview (`index.html?ad=quiz&w=1080&h=1920`).
- `render.js`: renders MP4s with Playwright and ffmpeg.

```bash
node render.js                    # every ad: square, 4:5 feed, 9:16 vertical
node render.js quiz 1080x1920     # one ad, one size
node render.js --stills           # PNG frames for a quick review
```

Output goes to `out/`. Videos have a silent audio track; add music in Ads Manager or CapCut.
