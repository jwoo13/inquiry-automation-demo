/**
 * 크몽 이미지 만들기 — tools/kmong/slides.html 을 PNG로 저장합니다.
 *
 *   node tools/kmong/render.cjs
 *
 * 필요: Playwright (npm i -D playwright). 구글 크롬이 설치돼 있으면 그걸 쓰고, 없으면 npx playwright install chromium
 * 결과: docs/kmong/*.png (2배 해상도. 썸네일 1304×976, 상세 1720px 폭)
 *
 * 03~05번은 docs/screenshots/ 에 실제 캡처가 있을 때만 만들어집니다.
 *   slack.png      슬랙 알림 (긴급 멘션이 보이게)
 *   sheet.png      '문의' 시트 (승인 체크와 발송 상태가 보이게)
 *   dashboard.png  '대시보드' 시트
 */
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..', '..');
const OUT = path.join(ROOT, 'docs', 'kmong');
const ASSETS = path.join(__dirname, 'assets');
const fileUrl = p => 'file://' + p.split(path.sep).join('/');

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  fs.mkdirSync(ASSETS, { recursive: true });
  // 설치된 구글 크롬을 먼저 쓰고, 없으면 Playwright의 크로미엄을 씁니다 (tools/video/render.cjs와 같은 방식).
  const browser = await chromium.launch({ channel: 'chrome' }).catch(() => chromium.launch());

  // 1) 랜딩 페이지에서 결과 카드 캡처 (예시 '누수 AS' 문의)
  const landing = await browser.newPage({ viewport: { width: 1280, height: 1000 }, deviceScaleFactor: 2 });
  await landing.goto(fileUrl(path.join(ROOT, 'landing', 'index.html')));
  await landing.click('[data-example="1"]');
  await landing.click('#submit-btn');
  await landing.waitForSelector('#result .chip');
  // 개발용 배지(미리보기 모드 등)는 이미지에서 숨깁니다. 대신 이미지 아래에 '데모 화면' 문구를 넣습니다.
  await landing.addStyleTag({ content: '.badge-mode { display: none !important; }' });
  await landing.locator('#result').screenshot({ path: path.join(ASSETS, 'result-card.png') });
  await landing.close();

  // 2) 슬라이드 저장
  const page = await browser.newPage({ viewport: { width: 1000, height: 1200 }, deviceScaleFactor: 2 });
  await page.goto(fileUrl(path.join(__dirname, 'slides.html')));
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
