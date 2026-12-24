// Usage: node render_reel.js reel2   ->  out/reel2_square.mp4 (1080 x 1080, 30 fps, with VO); gift, roadmap, classroom and lookagain are 1080 x 1920, samesong is 1080 x 1350 with pops only
const { chromium } = require('playwright');
const { execFileSync } = require('child_process');
const fs = require('fs'), os = require('os'), path = require('path');
const NAME = process.argv[2] || 'reel1', FPS = 30, DUR = { reel1: 16, reel2: 16.5, reel3: 18, gift: 21, roadmap: 42.5, classroom: 22.5, lookagain: 21, samesong: 9 }[NAME], TALL = ['gift', 'roadmap', 'classroom', 'lookagain'].includes(NAME), FEED = NAME === 'samesong', VO = 0.25, WORKERS = 4, N = FPS * DUR;
(async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'reel-'));
  await Promise.all([...Array(WORKERS)].map(async (_, w) => {
    const browser = await chromium.launch(); // one browser each: pages in a shared browser wait for each other
    const page = await browser.newPage({ viewport: { width: 1080, height: FEED ? 1350 : TALL ? 1920 : 1080 } });
    await page.goto('file://' + path.join(__dirname, NAME + '.html') + '?t=0');
    await page.evaluate(() => Promise.all([document.fonts.ready, ...[...document.images].map(i => i.decode())]));
    for (let f = w; f < N; f += WORKERS) {
      await page.evaluate(t => window.seek(t), f / FPS);
      await page.screenshot({ path: path.join(dir, String(f).padStart(4, '0') + '.jpg'), type: 'jpeg', quality: 97 });
    }
    await browser.close();
  }));
  execFileSync('ffmpeg', ['-y', '-v', 'error', '-framerate', FPS, '-i', dir + '/%04d.jpg', '-i', path.join(__dirname, `audio/${NAME}_${TALL || FEED ? 'mix' : 'vo'}.mp3`),
    '-af', FEED ? 'apad' : `loudnorm=I=-16:TP=-1.5,adelay=${VO * 1000}:all=1,apad`, '-t', DUR, '-c:v', 'libx264', '-crf', '17', '-preset', 'medium',
    '-vf', 'scale=out_color_matrix=bt709:out_range=tv,format=yuv420p', '-colorspace', 'bt709', '-color_primaries', 'bt709', '-color_trc', 'bt709',
    '-c:a', 'aac', '-b:a', '192k', '-ar', '48000', '-movflags', '+faststart', path.join(__dirname, `out/${NAME}_${FEED ? '4x5' : TALL ? '9x16' : 'square'}.mp4`)].map(String));
  fs.rmSync(dir, { recursive: true });
})();
