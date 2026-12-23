// Usage: node render.js poster1   ->  out/poster1.png (2160 x 2700)
const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const name = process.argv[2] || 'poster1';
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1080, height: 1350 }, deviceScaleFactor: 2 });
  await page.goto('file://' + path.join(__dirname, name + '.html'));
  await page.evaluate(() => document.fonts.ready);
  await page.screenshot({ path: path.join(__dirname, 'out', name + '.png') });
  await browser.close();
})();
