/**
 * tools/gas.mjs 테스트 — 가짜 clasp로 흐름만 확인합니다 (구글에 접속하지 않음).
 * 실행: node test/gas-tool.test.mjs
 */
import assert from 'node:assert';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const work = fs.mkdtempSync(path.join(os.tmpdir(), 'gas-tool-test-'));

// 프로젝트 사본
for (const dir of ['apps-script', 'landing', 'tools']) {
  fs.cpSync(path.join(ROOT, dir), path.join(work, dir), { recursive: true });
}
const log = path.join(work, 'clasp-calls.log');

// 가짜 clasp: 실제 clasp처럼 create-script 때 기본 파일을 받아 오고 .clasp.json을 씁니다.
const fakeClasp = path.join(work, 'fake-clasp.mjs');
fs.writeFileSync(fakeClasp, `
import fs from 'node:fs';
import path from 'node:path';
const args = process.argv.slice(2);
fs.appendFileSync(${JSON.stringify(log)}, JSON.stringify({ cwd: process.cwd(), args }) + '\\n');
const cmd = args[0];
if (cmd === 'create-script') {
  fs.writeFileSync('.clasp.json', JSON.stringify({ scriptId: 'SCRIPT_1', rootDir: '', parentId: ['SHEET_1'] }));
  fs.writeFileSync('Code.js', 'function myFunction() {}');
  fs.writeFileSync('appsscript.json', '{"timeZone":"America/New_York"}');
  console.log(JSON.stringify({ scriptId: 'SCRIPT_1', parentId: 'SHEET_1', files: ['Code.js', 'appsscript.json'] }, null, 2));
} else if (cmd === 'push') {
  const p = JSON.parse(fs.readFileSync('.clasp.json', 'utf8'));
  if (p.rootDir !== 'apps-script') { console.error('wrong rootDir'); process.exit(1); }
  console.log('Pushed 2 files.');
} else if (cmd === 'create-deployment') {
  const i = args.indexOf('--deploymentId');
  const id = i >= 0 ? args[i + 1] : 'AKfycbFAKE';
  console.log(JSON.stringify({ deploymentId: id, versionNumber: i >= 0 ? 2 : 1 }, null, 2));
} else { process.exit(2); }
`);

function run(...args) {
  const res = spawnSync(process.execPath, [path.join(work, 'tools', 'gas.mjs'), ...args], {
    cwd: work, encoding: 'utf8', env: { ...process.env, CLASP_BIN: fakeClasp },
  });
  return res;
}
const calls = () => fs.readFileSync(log, 'utf8').trim().split('\n').map(JSON.parse);
const codeBefore = fs.readFileSync(path.join(work, 'apps-script', 'Code.gs'), 'utf8');
const manifestBefore = fs.readFileSync(path.join(work, 'apps-script', 'appsscript.json'), 'utf8');

let failed = 0;
function check(name, fn) {
  try { fn(); console.log('✓ ' + name); } catch (err) { failed++; console.log('✗ ' + name + '\n    ' + err.message); }
}

check('deploy는 create 전에 실행하면 안내하고 멈춘다', () => {
  const r = run('deploy');
  assert.notStrictEqual(r.status, 0);
  assert.match(r.stderr, /gas:create/);
});

check('create: 임시 폴더에서 만들고, 우리 코드를 덮어쓰지 않고, rootDir을 apps-script로 둔다', () => {
  const r = run('create', '테스트 데모');
  assert.strictEqual(r.status, 0, r.stderr);
  const first = calls()[0];
  assert.deepStrictEqual(first.args, ['create-script', '--type', 'sheets', '--title', '테스트 데모', '--json']);
  assert.notStrictEqual(path.resolve(first.cwd), path.resolve(work), '프로젝트 폴더가 아닌 곳에서 만듦');
  assert(!fs.existsSync(first.cwd), '임시 폴더는 지움');
  const project = JSON.parse(fs.readFileSync(path.join(work, '.clasp.json'), 'utf8'));
  assert.deepStrictEqual(project, { scriptId: 'SCRIPT_1', rootDir: 'apps-script', parentId: ['SHEET_1'] });
  assert.strictEqual(fs.readFileSync(path.join(work, 'apps-script', 'Code.gs'), 'utf8'), codeBefore);
  assert.strictEqual(fs.readFileSync(path.join(work, 'apps-script', 'appsscript.json'), 'utf8'), manifestBefore);
  assert(!fs.existsSync(path.join(work, 'apps-script', 'Code.js')));
  assert.deepStrictEqual(calls()[1].args, ['push', '--force']);
  assert.match(r.stdout, /docs\.google\.com\/spreadsheets\/d\/SHEET_1/);
});

check('create를 두 번 하면 막는다', () => {
  const r = run('create');
  assert.notStrictEqual(r.status, 0);
  assert.match(r.stderr, /이미 있습니다/);
});

check('deploy: 첫 배포 주소를 저장하고 랜딩 ENDPOINT에 넣는다', () => {
  const r = run('deploy');
  assert.strictEqual(r.status, 0, r.stderr);
  const url = 'https://script.google.com/macros/s/AKfycbFAKE/exec';
  const saved = JSON.parse(fs.readFileSync(path.join(work, '.deployment.json'), 'utf8'));
  assert.strictEqual(saved.url, url);
  const html = fs.readFileSync(path.join(work, 'landing', 'index.html'), 'utf8');
  assert(html.includes("ENDPOINT: '" + url + "'"));
  const deployCall = calls().find(c => c.args[0] === 'create-deployment');
  assert(!deployCall.args.includes('--deploymentId'));
});

check('deploy 두 번째: 같은 배포 ID로 새 버전 (주소 유지)', () => {
  const r = run('deploy');
  assert.strictEqual(r.status, 0, r.stderr);
  const deployCalls = calls().filter(c => c.args[0] === 'create-deployment');
  assert.strictEqual(deployCalls.length, 2);
  const args = deployCalls[1].args;
  assert.strictEqual(args[args.indexOf('--deploymentId') + 1], 'AKfycbFAKE');
  assert.match(r.stdout, /같은 주소로 새 버전/);
  const html = fs.readFileSync(path.join(work, 'landing', 'index.html'), 'utf8');
  assert.strictEqual(html.match(/ENDPOINT: '[^']*'/g).length, 1);
});

fs.rmSync(work, { recursive: true, force: true });
console.log(`\n도구 테스트: ${failed ? '실패 ' + failed + '건' : '모두 통과'}`);
process.exit(failed ? 1 : 0);
