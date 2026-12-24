// Usage: node render.js [names...]   (default: every poster)
//   poster1         -> out/poster1.png         (4:5, 2160 x 2700)
//   poster1_square, poster2, poster3, poster4 -> square (2160 x 2160)
const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const names = process.argv.slice(2).length ? process.argv.slice(2) : ['poster1', 'poster1_square', 'poster2', 'poster3'];
  const browser = await chromium.launch();
  await Promise.all(names.map(async name => {
    const [page_, sq] = name.split('_');
    const page = await browser.newPage({ viewport: { width: 1080, height: name === 'poster1' ? 1350 : 1080 }, deviceScaleFactor: 2 });
    page.on('pageerror', e => console.log(name, e.message));
    await page.goto('file://' + path.join(__dirname, page_ + '.html') + (sq ? '?square=1' : ''));
    await page.evaluate(() => document.fonts.ready);
    await page.screenshot({ path: path.join(__dirname, 'out', name + '.png') });
  }));
  await browser.close();
})();
