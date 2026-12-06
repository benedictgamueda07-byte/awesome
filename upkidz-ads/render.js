// Render ads to MP4.  Usage:
//   node render.js                 -> all ads, square + vertical
//   node render.js quiz 1080x1920  -> one ad, one size
//   node render.js --stills        -> contact-sheet PNG frames only (for review)
const { chromium } = require('playwright');
const { spawn } = require('child_process');
const path = require('path');
const fs = require('fs');

const FPS = 30;
const SIZES = { square: [1080, 1080], vertical: [1080, 1920], feed: [1080, 1350] };
const args = process.argv.slice(2);
const stills = args.includes('--stills');
const pos = args.filter(a => !a.startsWith('--'));
const outDir = path.join(__dirname, 'out');
fs.mkdirSync(outDir, { recursive: true });

(async () => {
  const browser = await chromium.launch();
  const html = 'file://' + path.join(__dirname, 'index.html');
  // discover ad names
  const probe = await browser.newPage();
  await probe.goto(html + '?render=1');
  const allAds = await probe.evaluate(() => Object.keys(window.ADS));
  await probe.close();

  const ads = pos[0] ? [pos[0]] : allAds;
  const sizes = pos[1] ? [pos[1].split('x').map(Number)] : [SIZES.square, SIZES.feed, SIZES.vertical];

  for (const ad of ads) for (const [w, h] of sizes) {
    const page = await browser.newPage({ viewport: { width: w, height: h } });
    await page.goto(`${html}?render=1&ad=${ad}&w=${w}&h=${h}`);
    await page.waitForFunction(() => window.READY);
    const dur = await page.evaluate(() => window.DURATION);
    const tag = w === h ? 'square' : (h > w * 1.5 ? 'vertical' : 'feed');
    if (stills) {
      for (let t = 0.5; t < dur; t += dur > 20 ? 2 : 1) {
        await page.evaluate(t => window.render(t), t);
        await page.screenshot({ path: path.join(outDir, `still_${ad}_${tag}_${t.toFixed(1).padStart(4, '0')}.png`) });
      }
      await page.close(); continue;
    }
    const out = path.join(outDir, `upkidz_${ad}_${tag}.mp4`);
    const ff = spawn('ffmpeg', ['-y', '-loglevel', 'error', '-f', 'image2pipe', '-framerate', String(FPS), '-c:v', 'mjpeg', '-i', '-',
      '-f', 'lavfi', '-i', 'anullsrc=r=44100:cl=stereo', '-shortest',
      '-c:v', 'libx264', '-pix_fmt', 'yuv420p', '-preset', 'medium', '-crf', '20', '-c:a', 'aac', '-movflags', '+faststart', out],
      { stdio: ['pipe', 'inherit', 'inherit'] });
    const frames = Math.round(dur * FPS);
    for (let i = 0; i < frames; i++) {
      await page.evaluate(t => window.render(t), i / FPS);
      const buf = await page.screenshot({ type: 'jpeg', quality: 92 });
      if (!ff.stdin.write(buf)) await new Promise(r => ff.stdin.once('drain', r));
    }
    ff.stdin.end();
    await new Promise(r => ff.on('close', r));
    console.log('wrote', out);
    await page.close();
  }
  await browser.close();
})();
