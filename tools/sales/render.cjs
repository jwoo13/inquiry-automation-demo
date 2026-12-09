/**
 * 방문용 소개서 만들기 — tools/sales/leaflet.html 을 PDF와 PNG로 저장합니다.
 *
 *   node tools/sales/render.cjs
 *
 * 필요: Playwright (tools/kmong/render.cjs 와 같음)
 * 결과: docs/sales/leaflet.pdf  인쇄용 A4 한 장
 *       docs/sales/leaflet.png  휴대폰으로 보여 줄 때 (A4 비율, 2배 해상도)
 *       docs/sales/wishket-cover.png  위시켓 포트폴리오 표지 (480×480의 2배, tools/sales/wishket-cover.html)
 */
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..', '..');
const OUT = path.join(ROOT, 'docs', 'sales');
const fileUrl = p => 'file://' + p.split(path.sep).join('/');

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  const browser = await chromium.launch({ channel: 'chrome' }).catch(() => chromium.launch());
  const page = await browser.newPage({ viewport: { width: 900, height: 1200 }, deviceScaleFactor: 2 });
  await page.goto(fileUrl(path.join(__dirname, 'leaflet.html')));
  await page.evaluate(() => document.fonts.ready);

  // 내용이 A4 한 장을 넘으면 맨 아래 표제란이 잘리므로 먼저 확인합니다.
  const fit = await page.evaluate(() => {
    const sheet = document.querySelector('.sheet');
    const tb = document.querySelector('.tb');
    return { sheet: sheet.getBoundingClientRect().bottom, tb: tb.getBoundingClientRect().bottom, scroll: sheet.scrollHeight, client: sheet.clientHeight };
  });
  if (fit.scroll > fit.client + 1) {
    console.error('내용이 A4를 넘습니다: ' + fit.scroll + 'px > ' + fit.client + 'px. 문구를 줄여 주세요.');
    process.exit(1);
  }

  await page.locator('.sheet').screenshot({ path: path.join(OUT, 'leaflet.png') });
  await page.pdf({ path: path.join(OUT, 'leaflet.pdf'), format: 'A4', printBackground: true, preferCSSPageSize: true });

  // 위시켓 포트폴리오 표지
  await page.goto(fileUrl(path.join(__dirname, 'wishket-cover.html')));
  await page.evaluate(() => document.fonts.ready);
  await page.evaluate(() => Promise.all([...document.images].map(img => img.decode().catch(() => {}))));
  await page.locator('.cover').screenshot({ path: path.join(OUT, 'wishket-cover.png') });

  await browser.close();
  console.log('만든 파일: docs/sales/leaflet.pdf, docs/sales/leaflet.png, docs/sales/wishket-cover.png');
})().catch(err => { console.error(err); process.exit(1); });
