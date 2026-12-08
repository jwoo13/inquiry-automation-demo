/**
 * 시연 영상 만들기 — 장면 페이지를 1/30초씩 찍어 영상으로 묶습니다.
 *
 *   node tools/video/render.cjs                 60초 가로 MP4 (docs/video/demo-60s.mp4, 1920×1080 30fps, H.264, 소리 없음)
 *   node tools/video/render.cjs --short         15초 세로 MP4 (docs/video/demo-15s.mp4, 1080×1920, 릴스·쇼츠용, tools/video/short.html)
 *   node tools/video/render.cjs --webm          WebM (Playwright에 딸린 ffmpeg로 VP9)
 *   node tools/video/render.cjs --stills 3,12   해당 시각(초)의 정지 화면만 PNG로 (tools/video/out/), --short 와 함께 쓸 수 있음
 *
 * MP4는 ffmpeg 없이, 설치된 구글 크롬의 H.264 인코더(WebCodecs)로 만들고 tools/video/mp4.cjs 로 묶습니다.
 * 장면에 쓰는 랜딩 캡처는 먼저 node tools/video/capture-landing.cjs 로 만듭니다.
 */
const { chromium } = require('playwright');
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');
const { writeMp4 } = require('./mp4.cjs');

const ROOT = path.resolve(__dirname, '..', '..');
const OUT_DIR = path.join(ROOT, 'docs', 'video');
const SHORT = process.argv.includes('--short');
const FPS = 30;
const { W, H, PAGE, NAME } = SHORT
  ? { W: 1080, H: 1920, PAGE: 'short.html', NAME: 'demo-15s' }
  : { W: 1920, H: 1080, PAGE: 'scenes.html', NAME: 'demo-60s' };
const fileUrl = p => 'file://' + p.split(path.sep).join('/');

async function openScenes(browser) {
  const page = await browser.newPage({ viewport: { width: W, height: H }, deviceScaleFactor: 1 });
  page.on('pageerror', e => console.error('페이지 오류:', e.message));
  await page.goto(fileUrl(path.join(__dirname, PAGE)));
  await page.evaluate(() => window.ready);
  return page;
}

// 설치된 구글 크롬을 먼저 쓰고, 없으면 Playwright에 딸린 크로미움을 씁니다
const launch = () => chromium.launch({ channel: 'chrome' }).catch(() => chromium.launch());

async function stills(list) {
  const browser = await launch();
  const page = await openScenes(browser);
  const outDir = path.join(__dirname, 'out');
  fs.mkdirSync(outDir, { recursive: true });
  for (const s of list.split(',').map(Number)) {
    await page.evaluate(t => window.render(t), s);
    const file = path.join(outDir, (SHORT ? 'short-' : 'still-') + String(s).replace('.', '_') + '.png');
    await page.screenshot({ path: file });
    console.log(file);
  }
  await browser.close();
}

// ---------- MP4: 크롬 WebCodecs ----------
async function encodeMp4(latencyMode) {
  const browser = await chromium.launch({ channel: 'chrome' });
  try {
    const scenes = await openScenes(browser);
    const duration = await scenes.evaluate(() => window.DURATION);

    // WebCodecs는 보안 출처(https)에서만 되므로, 가짜 주소의 빈 페이지를 씁니다 (외부 요청 없음)
    const enc = await browser.newPage();
    await enc.route('https://local.encoder/**', r => r.fulfill({ status: 200, contentType: 'text/html', body: '<!DOCTYPE html><title>enc</title>' }));
    await enc.goto('https://local.encoder/');
    const codec = await enc.evaluate(async ({ W, H, FPS, latencyMode, hw }) => {
      const toB64 = u => { let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
      window.state = { chunks: [], desc: null, err: null };
      let config = null;
      for (const codec of ['avc1.640028', 'avc1.4d0028', 'avc1.42e028']) {
        const c = { codec, width: W, height: H, bitrate: 8_000_000, bitrateMode: 'variable', framerate: FPS, latencyMode, avc: { format: 'avc' }, ...(hw ? { hardwareAcceleration: hw } : {}) };
        if ((await VideoEncoder.isConfigSupported(c)).supported) { config = c; break; }
      }
      if (!config) throw new Error('이 크롬은 H.264 인코딩을 지원하지 않습니다');
      window.encoder = new VideoEncoder({
        output: (chunk, meta) => {
          const b = new Uint8Array(chunk.byteLength); chunk.copyTo(b);
          window.state.chunks.push({ key: chunk.type === 'key', ts: chunk.timestamp, b64: toB64(b) });
          const d = meta && meta.decoderConfig && meta.decoderConfig.description;
          if (d && !window.state.desc) window.state.desc = toB64(new Uint8Array(d instanceof ArrayBuffer ? d : d.buffer));
        },
        error: e => { window.state.err = String(e); },
      });
      window.encoder.configure(config);
      // RGB → YUV 4:2:0 (BT.709, 제한 범위)을 직접 계산합니다. 브라우저에 맡기면 밝기 범위가 어긋나 색이 하얗게 뜹니다.
      const canvas = new OffscreenCanvas(W, H);
      const g = canvas.getContext('2d', { willReadFrequently: true });
      const yuv = new Uint8Array(W * H * 3 / 2);
      const toI420 = rgba => {
        const Y = yuv.subarray(0, W * H), U = yuv.subarray(W * H, W * H * 5 / 4), V = yuv.subarray(W * H * 5 / 4);
        for (let p = 0, q = 0; p < W * H; p++, q += 4) Y[p] = Math.round(16 + (46.559 * rgba[q] + 156.629 * rgba[q + 1] + 15.812 * rgba[q + 2]) / 255);
        for (let y = 0; y < H; y += 2) for (let x = 0; x < W; x += 2) {
          const a = (y * W + x) * 4, b = a + 4, c = a + W * 4, d = c + 4;
          const r = (rgba[a] + rgba[b] + rgba[c] + rgba[d]) / 4, gg = (rgba[a + 1] + rgba[b + 1] + rgba[c + 1] + rgba[d + 1]) / 4, bl = (rgba[a + 2] + rgba[b + 2] + rgba[c + 2] + rgba[d + 2]) / 4;
          const k = (y / 2) * (W / 2) + x / 2;
          U[k] = Math.round(128 + (-25.67 * r - 86.33 * gg + 112 * bl) / 255);
          V[k] = Math.round(128 + (112 * r - 101.741 * gg - 10.259 * bl) / 255);
        }
        return yuv;
      };
      window.encodeFrame = async (b64, i, key) => {
        if (window.state.err) throw new Error(window.state.err);
        const blob = await (await fetch('data:image/jpeg;base64,' + b64)).blob();
        const bmp = await createImageBitmap(blob);
        g.drawImage(bmp, 0, 0);
        const data = toI420(g.getImageData(0, 0, W, H).data);
        const frame = new VideoFrame(data, {
          format: 'I420', codedWidth: W, codedHeight: H,
          timestamp: Math.round(i * 1e6 / FPS), duration: Math.round(1e6 / FPS),
          colorSpace: { primaries: 'bt709', transfer: 'bt709', matrix: 'bt709', fullRange: false },
        });
        window.encoder.encode(frame, { keyFrame: key });
        frame.close(); bmp.close();
        while (window.encoder.encodeQueueSize > 4) await new Promise(r => setTimeout(r, 5));
        const out = window.state.chunks; window.state.chunks = []; return out;
      };
      window.finish = async () => { await window.encoder.flush(); const out = window.state.chunks; window.state.chunks = []; return { out, desc: window.state.desc, err: window.state.err }; };
      return config.codec;
      // 하드웨어 인코더는 1080줄을 1088줄로 채울 때 아래 끝에 초록 줄이 생겨서, 기본은 소프트웨어 인코더를 씁니다
    }, { W, H, FPS, latencyMode, hw: process.env.VIDEO_HW || 'prefer-software' });

    const total = process.env.VIDEO_FRAMES ? Number(process.env.VIDEO_FRAMES) : Math.round(duration * FPS); // 시험용으로 앞부분만 만들 때
    const chunks = [];
    const started = Date.now();
    for (let i = 0; i < total; i++) {
      await scenes.evaluate(t => window.render(t), i / FPS);
      const jpg = await scenes.screenshot({ type: 'jpeg', quality: 95 });
      chunks.push(...await enc.evaluate(([b, i, k]) => window.encodeFrame(b, i, k), [jpg.toString('base64'), i, i % (FPS * 2) === 0]));
      if (i % 150 === 0) console.log(`${i}/${total} 프레임 (${Math.round((Date.now() - started) / 1000)}초 경과)`);
    }
    const end = await enc.evaluate(() => window.finish());
    if (end.err) throw new Error('인코더 오류: ' + end.err);
    chunks.push(...end.out);
    if (!end.desc) throw new Error('H.264 설정 정보(avcC)를 받지 못했습니다');
    if (chunks.length !== total) throw new Error(`프레임 수가 맞지 않습니다: ${chunks.length}/${total}`);
    const reordered = chunks.some((c, i) => i > 0 && c.ts <= chunks[i - 1].ts);
    return { codec, reordered, avcC: Buffer.from(end.desc, 'base64'), samples: chunks.map(c => ({ key: c.key, data: Buffer.from(c.b64, 'base64') })), seconds: Math.round((Date.now() - started) / 1000) };
  } finally {
    await browser.close();
  }
}

async function mp4() {
  let r = await encodeMp4('quality');
  // B프레임이 섞이면(순서 바뀜) 이 간단한 묶개로는 못 담으므로 실시간 모드로 다시 만듭니다
  if (r.reordered) { console.log('프레임 순서가 바뀌어 실시간 모드로 다시 만듭니다'); r = await encodeMp4('realtime'); }
  if (r.reordered) throw new Error('인코더가 B프레임을 만들어 MP4로 묶을 수 없습니다');
  fs.mkdirSync(OUT_DIR, { recursive: true });
  const out = path.join(OUT_DIR, NAME + '.mp4');
  writeMp4(out, { width: W, height: H, fps: FPS, avcC: r.avcC, samples: r.samples });
  console.log(`만든 영상: ${path.relative(ROOT, out)} (${(fs.statSync(out).size / 1e6).toFixed(1)}MB, ${r.codec}, ${r.seconds}초 걸림)`);
}

// ---------- WebM: Playwright ffmpeg ----------
function findFfmpeg() {
  if (process.env.FFMPEG) return process.env.FFMPEG;
  const base = path.join(process.env.LOCALAPPDATA || path.join(require('os').homedir(), '.cache'), 'ms-playwright');
  const dirs = fs.existsSync(base) ? fs.readdirSync(base).filter(d => d.startsWith('ffmpeg-')).sort().reverse() : [];
  for (const d of dirs) for (const exe of ['ffmpeg-win64.exe', 'ffmpeg-linux', 'ffmpeg-mac']) {
    const p = path.join(base, d, exe); if (fs.existsSync(p)) return p;
  }
  throw new Error('ffmpeg를 찾지 못했습니다. npx playwright install ffmpeg 를 실행하거나 FFMPEG 환경 변수를 지정하세요.');
}

async function webm() {
  const browser = await launch();
  const page = await openScenes(browser);
  const duration = await page.evaluate(() => window.DURATION);
  fs.mkdirSync(OUT_DIR, { recursive: true });
  const out = path.join(OUT_DIR, NAME + '.webm');
  const ff = spawn(findFfmpeg(), ['-loglevel', 'error', '-y', '-f', 'image2pipe', '-framerate', String(FPS), '-c:v', 'mjpeg', '-i', 'pipe:0',
    '-c:v', 'libvpx-vp9', '-b:v', '0', '-crf', '24', '-deadline', 'good', '-cpu-used', '2', '-row-mt', '1', '-pix_fmt', 'yuv420p', '-r', String(FPS), out],
    { stdio: ['pipe', 'inherit', 'inherit'] });
  const done = new Promise((res, rej) => ff.on('close', code => code === 0 ? res() : rej(new Error('ffmpeg 종료 코드 ' + code))));
  const total = Math.round(duration * FPS);
  for (let i = 0; i < total; i++) {
    await page.evaluate(t => window.render(t), i / FPS);
    const buf = await page.screenshot({ type: 'jpeg', quality: 94 });
    if (!ff.stdin.write(buf)) await new Promise(r => ff.stdin.once('drain', r));
    if (i % 150 === 0) console.log(`${i}/${total} 프레임`);
  }
  ff.stdin.end();
  await done;
  await browser.close();
  console.log(`만든 영상: ${path.relative(ROOT, out)} (${(fs.statSync(out).size / 1e6).toFixed(1)}MB)`);
}

(async () => {
  const args = process.argv.slice(2);
  if (args.includes('--stills')) return stills(args[args.indexOf('--stills') + 1]);
  if (args.includes('--webm')) return webm();
  return mp4();
})().catch(e => { console.error(e); process.exit(1); });
