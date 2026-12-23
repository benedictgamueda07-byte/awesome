// Usage: node render.js poster1 [square]
//   poster1         -> out/poster1.png         (4:5, 2160 x 2700)
//   poster1 square  -> out/poster1_square.png  (1:1, 2160 x 2160)
const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const name = process.argv[2] || 'poster1';
  const square = process.argv[3] === 'square';
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1080, height: square ? 1080 : 1350 }, deviceScaleFactor: 2 });
  await page.goto('file://' + path.join(__dirname, name + '.html') + (square ? '?square=1' : ''));
  await page.evaluate(() => document.fonts.ready);
  await page.screenshot({ path: path.join(__dirname, 'out', name + (square ? '_square' : '') + '.png') });
  await browser.close();
})();
