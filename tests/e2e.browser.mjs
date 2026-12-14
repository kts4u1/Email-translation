// 브라우저 동작 확인 (Playwright 필요): npm run test:e2e
//   - Outlook 처럼 HTML 이 담긴 붙여넣기 → 인식 → 추가 입력 → 미리보기
//   - 설정 저장 → 엔지니어 연락처 자동 채움
//   - "본문 복사" 결과가 서식(HTML 표) 그대로 클립보드에 들어가는지
//   - 받는 사람·참조: 기본값으로 시작, 보낸 주소 기억(자주 쓴 순서), 기본으로 저장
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
  assert.equal(await page.inputValue('#s_subject'), '{subject}', '기본 제목 양식 = 받은 메일 제목');
  assert.equal(await page.inputValue('#s_intro'), '안녕하세요.\n업무에 노고 많으십니다.\n해당 파트 요청 드립니다.\n감사합니다.', '기본 본문 글 4줄 (여러 줄 칸)');
  await page.click('#btnSaveSettings');
  assert.equal(await page.inputValue('#f_phone'), '010-0000-0000');
  assert.equal(await page.inputValue('#f_wo'), 'WO-10000001', '설정 저장 후에도 입력값 유지');

  assert.equal(await page.textContent('#pvSubject'), S.subject, '제목 = 받은 메일 제목');
  const lines = await page.$$eval('#pvBody > div > p', (ps) => ps.map((p) => p.textContent));
  assert.deepEqual(lines.slice(0, 5), ['안녕하세요.', '업무에 노고 많으십니다.', '해당 파트 요청 드립니다.', '감사합니다.', 'MR 800000001'], '본문 글 4줄 + MR 번호 줄');
  assert.equal(await page.inputValue('#pvTo'), 'ups-team@example.com; Lastname, Firstname');
  assert.equal(await page.inputValue('#pvCc'), 'Hong, Gildong; scm-dl@example.com');
  assert.ok(await page.isVisible('#toChips'), '주소록이 비어 있을 때 안내');
  assert.match(await page.textContent('#toChips'), /자동으로 기억/);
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
  assert.ok(clip['text/plain'].startsWith('안녕하세요.\n업무에 노고 많으십니다.\n해당 파트 요청 드립니다.\n감사합니다.\nMR 800000001\nOrder/DN\tPart#'), '텍스트 대체본');

  // 5) .eml 저장: Outlook 에서 '보내기 전 메일'로 열리는 형식
  const [download] = await Promise.all([page.waitForEvent('download'), page.click('#btnEml')]);
  assert.equal(download.suggestedFilename(), 'MR CM 한빛대병원 DN 1개 Part Order 1개.eml');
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

  // 8) 받는 사람·참조: 보낸 주소를 기억해 자주 쓴 순서로 보여 주고, 기본으로 저장하면 다음부터 처음에 들어간다
  const book = () => page.evaluate(() => JSON.parse(localStorage.getItem('dnRequestConverter.addressBook.v1') || '{}'));
  const chips = (id) => page.$$eval(`#${id} button.add`, (bs) => bs.map((b) => b.dataset.addr));
  let b = await book();
  assert.deepEqual(Object.values(b).map((e) => [e.addr, e.to, e.cc]).sort(), [
    ['Hong, Gildong', 0, 1], ['Lastname, Firstname', 1, 0], ['scm-dl@example.com', 0, 1], ['ups-team@example.com', 1, 0],
  ], '본문 복사 때 한 번 기록, 같은 메일의 .eml 저장은 다시 세지 않음');
  assert.equal(await page.isVisible('#toChips'), false, '모두 칸에 들어 있으면 버튼 없음');
  assert.equal(await page.inputValue('#pvTo'), 'ups-team@example.com; Lastname, Firstname', '새로고침 뒤에도 기본값으로 시작');

  await page.fill('#pvCc', 'Hong, Gildong; scm-dl@example.com; new-person@example.com');
  await page.press('#pvCc', 'Tab');
  assert.equal(await page.inputValue('#pvCc'), 'Hong, Gildong; scm-dl@example.com; new-person@example.com');
  assert.equal(await page.textContent('#rcptNote'), '이번 메일만 바뀝니다.');
  await Promise.all([page.waitForEvent('download'), page.click('#btnEml')]);
  b = await book();
  assert.deepEqual([b['new-person@example.com'].cc, b['ups-team@example.com'].to, b['hong, gildong'].cc], [1, 2, 2], '바뀐 받는 사람·참조로 다시 기록');

  await page.click('#btnResetRcpt');
  assert.equal(await page.inputValue('#pvCc'), 'Hong, Gildong; scm-dl@example.com', '기본값으로 되돌리기');
  assert.deepEqual(await chips('ccChips'), ['new-person@example.com']);
  await page.click('#ccChips button.add');
  assert.equal(await page.inputValue('#pvCc'), 'Hong, Gildong; scm-dl@example.com; new-person@example.com', '누르면 칸에 추가');
  assert.deepEqual(await chips('ccChips'), [], '추가한 주소는 버튼에서 빠짐');

  // 받는 사람을 비우면 받는 사람으로 많이 쓴 주소부터 (같으면 가나다·ABC 순)
  await page.fill('#pvTo', '');
  assert.deepEqual(await chips('toChips'), ['Lastname, Firstname', 'ups-team@example.com']);
  assert.match(await page.textContent('#warnings'), /받는 사람\(To\)이 비어 있습니다/);
  await page.click('#toChips button[aria-label="Lastname, Firstname 주소록에서 지우기"]');
  assert.deepEqual(await chips('toChips'), ['ups-team@example.com'], '× 로 주소록에서 지우기');
  assert.equal((await book())['lastname, firstname'], undefined);
  await page.click('#toChips button.add');
  assert.equal(await page.inputValue('#pvTo'), 'ups-team@example.com');

  // 기본으로 저장: 엔지니어 주소는 {engineerEmail} 로 저장되어 다른 엔지니어 메일에도 맞게 들어간다
  await page.click('#btnSaveRcpt');
  const saved = await page.evaluate(() => JSON.parse(localStorage.getItem('dnRequestConverter.settings.v1')));
  assert.equal(saved.to, 'ups-team@example.com');
  assert.equal(saved.cc, '{engineerEmail}; scm-dl@example.com; new-person@example.com');
  assert.equal(await page.isVisible('#btnResetRcpt'), false);
  await page.reload();
  await page.click('#btnSample');
  assert.equal(await page.inputValue('#pvTo'), 'ups-team@example.com', '저장한 기본값이 처음부터 들어감');
  assert.equal(await page.inputValue('#pvCc'), 'Hong, Gildong; scm-dl@example.com; new-person@example.com');
  await page.click('#btnSettings');
  assert.equal(await page.inputValue('#s_cc'), '{engineerEmail}; scm-dl@example.com; new-person@example.com', '설정 창에도 반영');
  await page.click('#btnCancelSettings');

  // 본문 글: 설정 창의 여러 줄 칸에서 "{표}" 줄로 감사합니다. 를 표 아래로
  await page.click('#btnSettings');
  await page.fill('#s_intro', '안녕하세요.\n해당 파트 요청 드립니다.\n{표}\n감사합니다.');
  await page.click('#btnSaveSettings');
  const around = await page.$eval('#pvBody > div', (div) => {
    const t = div.querySelector('table');
    const out = { above: [], below: [] };
    for (const p of div.querySelectorAll(':scope > p')) out[t.compareDocumentPosition(p) & Node.DOCUMENT_POSITION_FOLLOWING ? 'below' : 'above'].push(p.textContent);
    return out;
  });
  assert.deepEqual(around, { above: ['안녕하세요.', '해당 파트 요청 드립니다.'], below: ['감사합니다.'] }, '{표} 아래 줄은 표 밑으로');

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
