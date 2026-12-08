/**
 * 영상용 랜딩 화면 캡처 — 실제 서버로는 아무것도 보내지 않습니다.
 *   node tools/video/capture-landing.cjs
 * 웹 앱 요청은 가로채서, 같은 예시(누수 AS)를 실제 AI가 정리했던 결과(시트 BD2D 줄)로 응답합니다.
 */
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..', '..');
const OUT = path.join(__dirname, 'assets');
const fileUrl = p => 'file://' + p.split(path.sep).join('/');

// 시트 '문의' 2행(Q261208-150155-BD2D)에 저장된 실제 AI 결과
const REAL = {
  ok: true, id: 'Q261208-150155-BD2D', engine: 'claude',
  analysis: {
    category: 'AS·하자', urgency: '높음',
    summary: '서울 송파구 이준호 고객, 작년 가을 시공한 욕실 천장 누수 발생.\n아래층 세대에서 연락이 와 급한 상황.\n오늘 또는 내일 방문 점검을 요청함.',
    missingInfo: ['정확한 주소 및 연락 가능 시간', '누수 부위 현장 사진', '시공 계약 정보(계약자명·시공 일자)', '아래층 피해 상황'],
    replyDraft: '이준호 고객님, 안녕하세요. 욕실 천장 누수로 아래층까지 연락을 받으셨다니 많이 놀라고 걱정되셨을 것 같습니다. 불편을 드려 진심으로 죄송합니다. 최대한 빠르게 방문할 수 있도록 지금 바로 AS 일정을 확인하고 있으며, 방문 가능 시간이 정해지는 대로 곧바로 연락드리겠습니다. 신속한 확인을 위해 정확한 주소와 연락 가능한 시간, 그리고 누수 부위 사진을 보내주시면 큰 도움이 됩니다. 아울러 계약자 성함과 시공 일자, 아래층 피해 상황도 알려주시면 함께 확인하겠습니다. 방문 전까지는 가급적 해당 욕실의 물 사용을 줄여주시기 바랍니다.\n샘플인테리어 김담당 드림',
  },
};

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  const browser = await chromium.launch({ channel: 'chrome' }).catch(() => chromium.launch());
  const page = await browser.newPage({ viewport: { width: 1920, height: 1080 }, deviceScaleFactor: 2 });
  const sent = [];
  // 외부로 나가는 요청 중 웹 앱 호출은 모두 가로챕니다.
  await page.route(/script\.google(usercontent)?\.com/, async route => {
    sent.push(route.request().url());
    await new Promise(r => setTimeout(r, 2500));
    await route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify(REAL) });
  });
  await page.goto(fileUrl(path.join(ROOT, 'landing', 'index.html')));
  await page.evaluate(() => document.fonts.ready);
  await page.addStyleTag({ content: '.badge-mode{display:none!important} html{scroll-behavior:auto!important} *{caret-color:transparent!important}' });

  const box = async sel => { const b = await page.locator(sel).first().boundingBox(); return b && { x: b.x, y: b.y, w: b.width, h: b.height }; };
  const shot = name => page.screenshot({ path: path.join(OUT, name + '.png') });
  const meta = {};

  await shot('s1-hero');
  // 문의 섹션이 화면 위쪽에 오도록
  await page.evaluate(() => { const c = document.querySelector('#contact'); window.scrollTo(0, c.getBoundingClientRect().top + window.scrollY - 24); });
  await page.waitForTimeout(300);
  meta.scrollContact = await page.evaluate(() => window.scrollY);
  await shot('s2-form');
  meta.example = await box('[data-example="1"]');
  meta.submit = await box('#submit-btn');
  meta.resultCard = await box('#result');

  await page.click('[data-example="1"]');
  await page.evaluate(() => document.activeElement && document.activeElement.blur());
  await page.waitForTimeout(200);
  await shot('s3-filled');

  await page.click('#submit-btn');
  await page.waitForTimeout(400);
  await shot('s4-loading');
  await page.waitForSelector('#result .chip');
  await page.waitForTimeout(300);
  await shot('s5-result');
  meta.resultAfter = await box('#result');
  meta.blocks = await page.$$eval('#result .chips, #result .block', els => els.map(e => { const b = e.getBoundingClientRect(); return { x: b.x, y: b.y, w: b.width, h: b.height }; }));
  await page.locator('#result').screenshot({ path: path.join(OUT, 's6-result-card.png') });
  meta.resultCardSize = await page.locator('#result').evaluate(e => ({ w: e.offsetWidth, h: e.offsetHeight }));
  meta.blocksInCard = await page.$$eval('#result .chips, #result .block', els => { const r = document.querySelector('#result').getBoundingClientRect(); return els.map(e => { const b = e.getBoundingClientRect(); return { x: b.x - r.x, y: b.y - r.y, w: b.width, h: b.height }; }); });

  fs.writeFileSync(path.join(OUT, 'landing-meta.json'), JSON.stringify(meta, null, 1));
  console.log('intercepted requests:', sent.length, sent.map(u => u.slice(0, 60)));
  console.log(JSON.stringify(meta));
  await browser.close();
})().catch(e => { console.error(e); process.exit(1); });
