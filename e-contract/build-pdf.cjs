// 確認ページ（important-checks.html）とお客様情報の入力ページ（customer-info.html）から A4 の PDF を作る。
// 使い方：node e-contract/build-pdf.cjs
const path = require('path');
const { chromium } = require('playwright');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage();
  for (const name of ['important-checks', 'customer-info']) {
    const src = path.join(__dirname, name + '.html');
    const out = path.join(__dirname, name + '.pdf');
    await page.goto('file://' + src);
    await page.pdf({ path: out, format: 'A4', preferCSSPageSize: true, printBackground: true });
    console.log('作成しました: ' + out);
  }
  await browser.close();
})();
