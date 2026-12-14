// Outlook 매크로의 HTML 읽기 경로 확인 (Playwright 필요): npm run test:e2e
//   Outlook 은 CreateObject("htmlfile") 로 메일 HTML 을 읽는다. Node 에는 HTML 엔진이 없으므로
//   브라우저의 DOM 을 htmlfile 대신 넣어 매크로를 실행하고, 결과를 converter.js 와 비교한다.
//   메일 HTML 의 스크립트가 실행되거나 외부 이미지를 불러오지 않는지도 확인한다.
import { createRequire } from 'node:module';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';

const require = createRequire(import.meta.url);
const { chromium } = require('playwright');
const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const read = (p) => readFile(join(root, p), 'utf8');

const sources = await Promise.all(['DNRequestConfig', 'DNRequestAuto'].map(async (name) => ({ name, source: await read('outlook/' + name + '.bas') })));
const config = {
  CFG_TO: 'ups-team@example.com',
  CFG_CC: '{engineerEmail}',
  CFG_ENGINEERS: '홍길동|010-0000-0000|Hong, Gildong',
};

const browser = await chromium.launch();
const requests = [];
const errors = [];
try {
  const page = await browser.newPage();
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('request', (r) => requests.push(r.url()));
  await page.route('**/*', (route) => route.fulfill({ status: 200, contentType: 'text/html', body: '<!doctype html><meta charset="utf-8"><body></body>' }));
  await page.goto('http://mail.test/');
  for (const file of ['converter.js', 'samples.js', 'tests/vba/vba.js', 'tests/vba/outlook.js']) {
    await page.addScriptTag({ content: await read(file) });
  }
  requests.length = 0;

  const result = await page.evaluate(({ sources, config }) => {
    const C = window.DNConverter;
    const S = window.DNSamples;
    // htmlfile 대신: 화면 밖에 둔 div (innerText 가 줄바꿈을 반영하도록 문서에 붙인다)
    const createHtmlFile = () => {
      const host = document.createElement('div');
      host.style.cssText = 'position:absolute;left:-10000px;top:0;width:2000px';
      document.body.appendChild(host);
      return { body: host, getElementsByTagName: (tag) => host.getElementsByTagName(tag) };
    };
    const run = (html, inputs) => {
      const o = window.OutlookMock.setup({ sources, config, inputs, createHtmlFile });
      // Body(텍스트 본문)는 요청 메일인지 판별할 때만 쓰고, 표는 HTMLBody 에서 읽는다
      const src = o.mail({ Subject: S.subject, HTMLBody: html, Body: C.htmlToText(html) });
      o.newMail(src);
      // 텍스트 본문 대체 경로가 섞이지 않도록 HTML 읽기(AddHtmlRows)를 직접 부른다
      const rows = window.VBA.list([]);
      o.call('AddHtmlRows', rows, html);
      const fields = window.VBA.toPlain(o.call('ParseRows', rows));
      return { o, fields, draft: o.drafts[0] };
    };

    // 1) 예시 메일 (Outlook 이 만든 것과 같은 형태의 HTML)
    const a = run(S.requestHtml, ['10000001', '800000001']);
    const settings = { to: config.CFG_TO, cc: config.CFG_CC, engineers: { '홍길동': { phone: '010-0000-0000', email: 'Hong, Gildong' } } };
    const js = C.createRequest(C.parseEmail({ html: S.requestHtml, subject: S.subject }), settings);
    const out = C.renderEmail(Object.assign(js, { wo: '10000001', caseNo: '800000001' }), settings);

    // 2) 스크립트·이벤트·외부 이미지·레이아웃용 바깥 표가 섞인 메일
    window.__pwned = 0;
    const hostile = '<html><head><title>x</title><style>td{color:red}</style><script>window.__pwned++</script></head><body>' +
      '<!--[if gte mso 9]><xml><o:shapedefaults/></xml><![endif]-->' +
      '<img src="http://tracker.test/pixel.gif" onerror="window.__pwned++">' +
      '<table background="http://tracker.test/bg.gif"><tr><td>머리말</td><td>' + S.requestHtml.replace(/^[\s\S]*?<body[^>]*>|<\/body>[\s\S]*$/g, '') + '</td></tr></table>' +
      '<p style="background:url(http://tracker.test/css.gif)" onmouseover="window.__pwned++">끝</p>' +
      '<script defer>window.__pwned++</script><svg><image href="http://tracker.test/svg.gif"/></svg></body></html>';
    const b = run(hostile, ['10000001', '800000001']);

    return {
      fieldsVba: a.fields,
      fieldsJs: C.parseEmail({ html: S.requestHtml }).fields,
      subject: a.draft && a.draft.Subject,
      expectedSubject: out.subject,
      bodyHasTable: !!a.draft && a.draft.HTMLBody.includes(out.html),
      to: a.draft && a.draft.to,
      cc: a.draft && a.draft.cc,
      hostileFields: b.fields,
      hostileSameBody: !!b.draft && b.draft.HTMLBody === a.draft.HTMLBody,
      pwned: window.__pwned,
    };
  }, { sources, config });

  await page.waitForTimeout(300);
  assert.deepEqual(result.fieldsVba, result.fieldsJs, 'htmlfile 로 읽은 항목 = converter.js');
  assert.equal(Object.keys(result.fieldsVba).length, 17);
  assert.equal(result.subject, result.expectedSubject);
  assert.equal(result.subject, 'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개', '제목 = 받은 메일 제목');
  assert.ok(result.bodyHasTable, '초안 본문에 converter.js 와 같은 표');
  assert.deepEqual(result.to, ['ups-team@example.com']);
  assert.deepEqual(result.cc, ['Hong, Gildong']);
  assert.deepEqual(result.hostileFields, result.fieldsJs, '바깥 표·스크립트가 섞여도 같은 항목');
  assert.ok(result.hostileSameBody, '같은 초안');
  assert.equal(result.pwned, 0, '메일 HTML 의 스크립트·이벤트가 실행되지 않음');
  assert.deepEqual(requests.filter((u) => u.includes('tracker.test')), [], '외부 이미지를 불러오지 않음');
  assert.deepEqual(errors, []);
  console.log('vba.browser: ok (htmlfile 경로 = converter.js, 스크립트·외부 이미지 차단)');
} finally {
  await browser.close();
}
