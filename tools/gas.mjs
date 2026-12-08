#!/usr/bin/env node
/**
 * 명령어로 구글 시트 + Apps Script를 만들고 배포하는 도우미 (clasp 사용)
 *
 *   npm run gas:create   새 구글 시트와 거기에 붙은 스크립트를 만들고 코드를 올립니다
 *   npm run gas:push     apps-script 폴더의 코드를 다시 올립니다
 *   npm run gas:deploy   웹 앱으로 배포하고, 주소를 landing/index.html의 ENDPOINT에 넣습니다
 *                        (두 번째부터는 같은 주소를 유지한 채 새 버전으로 바꿉니다)
 *
 * 먼저 한 번: https://script.google.com/home/usersettings 에서 "Google Apps Script API"를 켜고
 *             npm run gas:login 으로 구글 계정에 로그인하세요.
 */
import { spawnSync } from 'node:child_process';
import { createRequire } from 'node:module';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const CLASP_PROJECT = path.join(ROOT, '.clasp.json');
const DEPLOYMENT_FILE = path.join(ROOT, '.deployment.json');
const LANDING = path.join(ROOT, 'landing', 'index.html');
const DEFAULT_TITLE = '문의 자동 처리 데모';

function claspEntry() {
  if (process.env.CLASP_BIN) return process.env.CLASP_BIN; // 테스트용
  // package.json의 exports 때문에 require.resolve('@google/clasp/package.json')은 막혀 있어 폴더를 직접 읽습니다.
  const pkgDir = path.join(ROOT, 'node_modules', '@google', 'clasp');
  try {
    const pkg = JSON.parse(fs.readFileSync(path.join(pkgDir, 'package.json'), 'utf8'));
    const bin = typeof pkg.bin === 'string' ? pkg.bin : pkg.bin.clasp;
    return path.join(pkgDir, bin);
  } catch {
    try {
      return createRequire(import.meta.url).resolve('@google/clasp');
    } catch {
      fail('clasp가 설치되어 있지 않습니다. 먼저 npm install 을 실행하세요.');
    }
  }
}

function clasp(args, { cwd = ROOT, capture = false } = {}) {
  const res = spawnSync(process.execPath, [claspEntry(), ...args], {
    cwd,
    encoding: 'utf8',
    stdio: capture ? ['inherit', 'pipe', 'inherit'] : 'inherit',
  });
  if (res.error) fail('clasp를 실행하지 못했습니다: ' + res.error.message);
  if (res.status !== 0) {
    if (capture && res.stdout) process.stdout.write(res.stdout);
    fail('clasp ' + args[0] + ' 실패 (위 메시지를 확인하세요). 로그인했는지, Apps Script API를 켰는지 확인하세요.');
  }
  return res.stdout || '';
}

function parseJsonOutput(text) {
  const start = text.indexOf('{');
  const end = text.lastIndexOf('}');
  if (start < 0 || end < start) fail('clasp 출력에서 결과를 읽지 못했습니다:\n' + text);
  return JSON.parse(text.slice(start, end + 1));
}

function fail(message) {
  console.error('\n✗ ' + message);
  process.exit(1);
}

function create(title) {
  if (fs.existsSync(CLASP_PROJECT)) {
    fail('.clasp.json이 이미 있습니다. 이미 만든 프로젝트에는 npm run gas:push 를 쓰세요.');
  }
  // clasp는 프로젝트를 만든 뒤 기본 파일(Code.js, appsscript.json)을 받아 옵니다.
  // 우리 코드를 덮어쓰지 않도록 빈 임시 폴더에서 만들고, 스크립트 ID만 가져옵니다.
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'gas-create-'));
  try {
    const out = parseJsonOutput(clasp(['create-script', '--type', 'sheets', '--title', title, '--json'], { cwd: tmp, capture: true }));
    const created = JSON.parse(fs.readFileSync(path.join(tmp, '.clasp.json'), 'utf8'));
    const scriptId = out.scriptId || created.scriptId;
    const sheetId = out.parentId || (Array.isArray(created.parentId) ? created.parentId[0] : created.parentId);
    if (!scriptId) fail('스크립트 ID를 받지 못했습니다.');

    const project = { scriptId, rootDir: 'apps-script' };
    if (sheetId) project.parentId = [sheetId];
    fs.writeFileSync(CLASP_PROJECT, JSON.stringify(project, null, 2) + '\n');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }

  console.log('\n코드를 올리는 중…');
  push();

  const project = JSON.parse(fs.readFileSync(CLASP_PROJECT, 'utf8'));
  const sheetId = project.parentId && project.parentId[0];
  console.log('\n✓ 만들기 완료');
  if (sheetId) console.log('  시트:   https://docs.google.com/spreadsheets/d/' + sheetId + '/edit');
  console.log('  스크립트: https://script.google.com/d/' + project.scriptId + '/edit');
  console.log('\n다음 단계 (README 설치 2~4단계)');
  console.log('  1. 스크립트 편집기 → 프로젝트 설정 → 스크립트 속성에 ANTHROPIC_API_KEY (선택: SLACK_WEBHOOK_URL)');
  console.log('  2. 편집기에서 setup 실행 → 권한 승인');
  console.log('  3. testWithSampleInquiry 실행 → 시트·슬랙 확인');
  console.log('  4. npm run gas:deploy');
}

function push() {
  if (!fs.existsSync(CLASP_PROJECT)) fail('.clasp.json이 없습니다. 먼저 npm run gas:create 를 실행하세요.');
  clasp(['push', '--force']);
}

function deploy() {
  if (!fs.existsSync(CLASP_PROJECT)) fail('.clasp.json이 없습니다. 먼저 npm run gas:create 를 실행하세요.');
  push();

  const previous = fs.existsSync(DEPLOYMENT_FILE) ? JSON.parse(fs.readFileSync(DEPLOYMENT_FILE, 'utf8')) : null;
  const stamp = new Date().toISOString().slice(0, 16).replace('T', ' ');
  const args = ['create-deployment', '--description', '데모 ' + stamp, '--json'];
  if (previous && previous.deploymentId) args.push('--deploymentId', previous.deploymentId);
  const out = parseJsonOutput(clasp(args, { capture: true }));
  const deploymentId = out.deploymentId || (previous && previous.deploymentId);
  if (!deploymentId) fail('배포 ID를 받지 못했습니다.');

  const url = 'https://script.google.com/macros/s/' + deploymentId + '/exec';
  fs.writeFileSync(DEPLOYMENT_FILE, JSON.stringify({ deploymentId, url, versionNumber: out.versionNumber, updatedAt: stamp }, null, 2) + '\n');

  const html = fs.readFileSync(LANDING, 'utf8');
  const pattern = /ENDPOINT: '[^']*'/;
  if (pattern.test(html)) {
    fs.writeFileSync(LANDING, html.replace(pattern, "ENDPOINT: '" + url + "'"));
    console.log('\n✓ landing/index.html의 ENDPOINT를 바꿨습니다.');
  } else {
    console.log('\n! landing/index.html에서 ENDPOINT를 찾지 못했습니다. 직접 넣어 주세요.');
  }
  console.log((previous ? '✓ 같은 주소로 새 버전 배포: ' : '✓ 웹 앱 배포: ') + url);
  if (!previous) {
    console.log('\n처음 배포했다면 브라우저로 위 주소를 열어 {"ok":true,...}가 보이는지 확인하세요.');
    console.log('권한 오류가 나오면 편집기에서 setup을 한 번 실행해 권한을 승인한 뒤 다시 배포하세요.');
  }
}

const [command, ...rest] = process.argv.slice(2);
if (command === 'create') create(rest.join(' ').trim() || DEFAULT_TITLE);
else if (command === 'push') push();
else if (command === 'deploy') deploy();
else {
  console.log('사용법: node tools/gas.mjs <create [제목] | push | deploy>');
  process.exit(command ? 1 : 0);
}
