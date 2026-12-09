/**
 * 크몽 이미지 만들기 — tools/kmong/slides.html 을 PNG로 저장합니다.
 *
 *   node tools/kmong/render.cjs
 *
 * 필요: Playwright (npm i -D playwright && npx playwright install chromium)
 * 결과: docs/kmong/*.png (2배 해상도. 썸네일 1304×976, 상세 1720px 폭)
 *
 * 실제 캡처가 있을 때만 해당 장이 만들어집니다.
 *   02  tools/video/assets/s6-result-card.png   AI 결과 카드 (node tools/video/capture-landing.cjs 로 생성)
 *   03  docs/screenshots/slack.png              슬랙 알림 (긴급 멘션이 보이게)
 *   04  tools/video/assets/sheet-after.png      '문의' 시트 승인 전후 (sheet-before.png 와 한 쌍)
 *   05  docs/screenshots/dashboard.png          '대시보드' 시트
 */
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..', '..');
const OUT = path.join(ROOT, 'docs', 'kmong');
const fileUrl = p => 'file://' + p.split(path.sep).join('/');

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  // 설치된 구글 크롬을 먼저 쓰고, 없으면 Playwright에 딸린 크로미움을 씁니다
  const browser = await chromium.launch({ channel: 'chrome' }).catch(() => chromium.launch());

  // 슬라이드 저장
  const page = await browser.newPage({ viewport: { width: 1000, height: 1200 }, deviceScaleFactor: 2 });
  // 다른 원본을 쓰려면 파일 이름을 넘깁니다: node tools/kmong/render.cjs custom.html
  await page.goto(fileUrl(path.join(__dirname, process.argv[2] || 'slides.html')));
  await page.evaluate(() => document.fonts.ready);
  const slides = await page.locator('.slide').all();
  const made = [];
  const skipped = [];
  for (const slide of slides) {
    const name = await slide.getAttribute('data-name');
    const requires = await slide.getAttribute('data-requires');
    if (requires && !fs.existsSync(path.join(ROOT, requires))) {
      skipped.push(name + ' (' + requires + ' 없음)');
      continue;
    }
    // 한 장씩만 보이게 하고 높이를 정수로 맞춰, 가장자리에 배경 줄이 끼지 않게 합니다.
    await slide.evaluate(async el => {
      document.querySelectorAll('.slide').forEach(s => { s.style.display = s === el ? '' : 'none'; s.style.height = ''; });
      await Promise.all([...el.querySelectorAll('img')].map(img => img.decode().catch(() => {})));
      el.style.height = Math.ceil(el.getBoundingClientRect().height) + 'px';
    });
    await slide.screenshot({ path: path.join(OUT, name + '.png') });
    made.push(name);
  }
  await browser.close();

  console.log('만든 이미지: ' + made.map(n => 'docs/kmong/' + n + '.png').join(', '));
  if (skipped.length) console.log('건너뜀 (캡처를 넣고 다시 실행하세요): ' + skipped.join(', '));
})().catch(err => { console.error(err); process.exit(1); });
