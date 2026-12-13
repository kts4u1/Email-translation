// 브라우저 동작 확인 (Playwright 필요): npm run test:e2e
//   - Outlook 처럼 HTML 이 담긴 붙여넣기 → 인식 → 추가 입력 → 미리보기
//   - 설정 저장 → 엔지니어 연락처 자동 채움
//   - "본문 복사" 결과가 서식(HTML 표) 그대로 클립보드에 들어가는지
// SCREENSHOT=경로 를 주면 결과 화면을 저장한다.
import { createRequire } from 'node:module';
import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';
import { dirname, join, extname } from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';

const require = createRequire(import.meta.url);
const { chromium } = require('playwright');
const S = require('../samples.js');
const root = join(dirname(fileURLToPath(import.meta.url)), '..');

const types = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8' };
const server = createServer(async (req, res) => {
  try {
    const path = decodeURIComponent(new URL(req.url, 'http://x').pathname);
    const body = await readFile(join(root, path === '/' ? 'index.html' : path));
    res.writeHead(200, { 'content-type': types[extname(path)] || 'text/html; charset=utf-8' });
    res.end(body);
  } catch {
    res.writeHead(404).end();
  }
});
await new Promise((r) => server.listen(0, '127.0.0.1', r));
const url = `http://127.0.0.1:${server.address().port}/`;

// 로케일이 비어 있으면 Linux 의 Chromium 이 한글 파일명을 'download' 로 바꾸므로 UTF-8 지정
const browser = await chromium.launch({ env: { ...process.env, LANG: 'C.UTF-8', LC_ALL: 'C.UTF-8' } });
const errors = [];
try {
  const context = await browser.newContext({ viewport: { width: 1400, height: 1000 }, deviceScaleFactor: Number(process.env.DSF || 1) });
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: url });
  const page = await context.newPage();
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('console', (m) => { if (m.type() === 'error' && !/config\.local\.js|404/.test(m.text())) errors.push(m.text()); });
  await page.goto(url);

  // 1) Outlook 에서 복사한 것처럼 HTML + 텍스트가 함께 담긴 붙여넣기
  await page.fill('#srcSubject', S.subject);
  await page.evaluate((html) => {
    const dt = new DataTransfer();
    dt.setData('text/html', html);
    dt.setData('text/plain', 'Engineer\t홍길동');
    document.getElementById('src').dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }, S.requestHtml);
  assert.match(await page.textContent('#srcMode'), /표\(HTML\) 서식으로 인식 · 17\/17/);
  assert.equal(await page.inputValue('#f_hospital'), '한빛대병원');
  assert.equal(await page.locator('#partsBody tr').count(), 2);

  // 2) 원본에 없는 값 입력
  await page.fill('#f_wo', '10000001');
  await page.locator('#f_wo').blur();
  assert.equal(await page.inputValue('#f_wo'), 'WO-10000001');
  await page.fill('#f_caseNo', '800000001');

  // 3) 설정: 받는 사람·참조·엔지니어 목록
  await page.click('#btnSettings');
  await page.fill('#s_to', 'ups-team@example.com; Lastname, Firstname');
  await page.fill('#s_cc', '{engineerEmail}; scm-dl@example.com');
  await page.fill('#s_engineers', '홍길동 | 01000000000 | Hong, Gildong');
  await page.click('#btnSaveSettings');
  assert.equal(await page.inputValue('#f_phone'), '010-0000-0000');
  assert.equal(await page.inputValue('#f_wo'), 'WO-10000001', '설정 저장 후에도 입력값 유지');

  assert.equal(await page.textContent('#pvSubject'), '[DN Request] WO-10000001 + 한빛대병원 + 800000001');
  assert.equal(await page.textContent('#pvTo'), 'ups-team@example.com; Lastname, Firstname');
  assert.equal(await page.textContent('#pvCc'), 'Hong, Gildong; scm-dl@example.com');
  const cells = await page.$$eval('#pvBody tr', (trs) => trs.map((tr) => [...tr.cells].map((c) => c.textContent)));
  assert.deepEqual(cells, [
    ['Order/DN', 'Part#', 'Part Desc.', 'Qty', 'Work order', 'DN Level', '보내는곳', '받는사람', '연락처'],
    ['DN', '453530335876', 'FRU, DS HEAD 32 CH 3.0T', '1', 'WO-10000001', '명일 NDAM', '한빛대병원 7동 1층 MRI실', '홍길동', '010-0000-0000'],
    ['Order', '453530335876', 'FRU, DS HEAD 32 CH 3.0T', '1', 'WO-10000001', 'MR', '한빛대병원 7동 1층 MRI실 (입고시 요청)', '홍길동', '010-0000-0000'],
  ]);
  assert.match(await page.textContent('#warnings'), /모든 항목이 채워졌습니다/);

  // 4) 본문 복사 → 클립보드에 HTML 표가 들어갔는지
  await page.click('#btnCopyBody');
  const clip = await page.evaluate(async () => {
    const items = await navigator.clipboard.read();
    const out = {};
    for (const t of items[0].types) out[t] = await (await items[0].getType(t)).text();
    return out;
  });
  assert.ok(clip['text/html'].includes('<table'), 'HTML 표 복사');
  assert.ok(clip['text/html'].includes('background:#548235'), '머리글 색 유지');
  // Outlook(Word) 에 붙여 넣을 때 필요한 표기가 클립보드에 그대로 들어가는지 (한글 글꼴 고정, 단락 기호 크기, 머리글 줄바꿈 방지)
  assert.ok(clip['text/html'].includes("mso-fareast-font-family:'맑은 고딕'"), '한글 글꼴 지정 유지');
  assert.ok(clip['text/html'].includes('<p class="MsoNormal"') && clip['text/html'].includes('<o:p></o:p>'), 'Word 단락 표기 유지');
  assert.ok(/<th[^>]* nowrap/.test(clip['text/html']), '머리글 nowrap 유지');
  assert.ok(clip['text/plain'].startsWith('MR 800000001\nOrder/DN\tPart#'), '텍스트 대체본');

  // 5) .eml 저장: Outlook 에서 '보내기 전 메일'로 열리는 형식
  const [download] = await Promise.all([page.waitForEvent('download'), page.click('#btnEml')]);
  assert.equal(download.suggestedFilename(), '[DN Request] WO-10000001 + 한빛대병원 + 800000001.eml');
  const eml = await readFile(await download.path(), 'utf8');
  assert.match(eml, /^X-Unsent: 1\r\nTo: ups-team@example\.com,/);

  // 6) 설정은 새로고침 후에도 유지
  await page.reload();
  await page.click('#btnSample');
  assert.equal(await page.inputValue('#f_phone'), '010-0000-0000');

  // 7) 부품 행 편집: Order → DN 으로 바꾸면 DN Level·보내는곳도 DN 기본값으로
  await page.selectOption('#partsBody tr:nth-child(2) select', 'DN');
  assert.equal(await page.inputValue('#partsBody tr:nth-child(2) input[data-k="dnLevel"]'), '명일 NDAM');
  assert.equal(await page.inputValue('#partsBody tr:nth-child(2) input[data-k="location"]'), '한빛대병원 7동 1층 MRI실');
  await page.selectOption('#partsBody tr:nth-child(2) select', 'Order');

  if (process.env.SCREENSHOT) {
    await page.fill('#f_wo', 'WO-10000001');
    await page.fill('#f_caseNo', '800000001');
    await page.screenshot({ path: process.env.SCREENSHOT, fullPage: true });
  }
  assert.deepEqual(errors, [], '브라우저 오류 없음');
  console.log('e2e OK');
} finally {
  await browser.close();
  server.close();
}
