// Usage: node render_reel.js   ->  out/reel1_square.mp4 (1080 x 1080, 30 fps, with VO)
const { chromium } = require('playwright');
const { execFileSync } = require('child_process');
const fs = require('fs'), os = require('os'), path = require('path');
const FPS = 30, DUR = 16, VO = 0.25, WORKERS = 6, N = FPS * DUR;
(async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'reel-'));
  const browser = await chromium.launch();
  await Promise.all([...Array(WORKERS)].map(async (_, w) => {
    const page = await browser.newPage({ viewport: { width: 1080, height: 1080 } });
    await page.goto('file://' + path.join(__dirname, 'reel1.html') + '?t=0');
    await page.evaluate(() => Promise.all([document.fonts.ready, ...[...document.images].map(i => i.decode())]));
    for (let f = w; f < N; f += WORKERS) {
      await page.evaluate(t => window.seek(t), f / FPS);
      await page.screenshot({ path: path.join(dir, String(f).padStart(4, '0') + '.jpg'), type: 'jpeg', quality: 97 });
    }
  }));
  await browser.close();
  execFileSync('ffmpeg', ['-y', '-v', 'error', '-framerate', FPS, '-i', dir + '/%04d.jpg', '-i', path.join(__dirname, 'audio/reel1_vo.mp3'),
    '-af', `loudnorm=I=-16:TP=-1.5,adelay=${VO * 1000}:all=1,apad`, '-t', DUR, '-c:v', 'libx264', '-crf', '17', '-preset', 'medium',
    '-vf', 'scale=out_color_matrix=bt709:out_range=tv,format=yuv420p', '-colorspace', 'bt709', '-color_primaries', 'bt709', '-color_trc', 'bt709',
    '-c:a', 'aac', '-b:a', '192k', '-ar', '48000', '-movflags', '+faststart', path.join(__dirname, 'out/reel1_square.mp4')].map(String));
  fs.rmSync(dir, { recursive: true });
})();
