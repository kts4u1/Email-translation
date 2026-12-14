'use strict';
// 실행 파일(desktop/, C#) 변환 규칙 = 브라우저 변환기(converter.js) 인지 확인
//   npm run test:desktop  (.NET SDK 필요: desktop/tests 를 빌드한 뒤 이 테스트를 실행)
//   같은 입력을 C# 쪽(dotnet DnRequest.Tests.dll parity)과 converter.js 에 넣고 결과를 비교한다.
//   초안용 빈 값 처리(Work order 는 WO- 만)는 converter.js 에 없으므로 Outlook 매크로(outlook/*.bas) 결과와 비교한다.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const C = require('../../converter.js');
const S = require('../../samples.js');
const VBA = require('../vba/vba.js');
const Outlook = require('../vba/outlook.js');

const ROOT = path.join(__dirname, '..', '..');
const DLL = path.join(ROOT, 'desktop', 'tests', 'bin', 'Release', 'net8.0', 'DnRequest.Tests.dll');

function cs(requests) {
  if (!fs.existsSync(DLL)) throw new Error('먼저 빌드하세요: dotnet build desktop/tests/DnRequest.Tests.csproj -c Release');
  const out = execFileSync('dotnet', [DLL, 'parity'], { input: JSON.stringify(requests), encoding: 'utf8', maxBuffer: 64 << 20 });
  const res = JSON.parse(out);
  assert.equal(res.length, requests.length);
  return res;
}

// JSON 왕복 (undefined 제거 등) 후 비교
const norm = (v) => JSON.parse(JSON.stringify(v));

// ---------------------------------------------------------------------------
// 입력 모음 (가상의 값)
// ---------------------------------------------------------------------------
const ROWS = C.htmlToRows(S.requestHtml);
const HTML2 = S.requestHtml.replace('홍길동', '김철수 010.1234.5678')
  .replace(/(요청사항[\s\S]*?<td[^>]*>)([\s\S]*?)(<\/td>)/, '$1<p>빠른 배송 &amp; "확인" 부탁드립니다<br>&lt;2층&gt;</p>$3');
const HTML_ORDER_ONLY = S.requestHtml.replace(/(DN 12NC &#8211; Qty[\s\S]*?<td[^>]*><p[^>]*><b><span[^>]*>)[^<]*/, '$1X');
const HTML_NESTED = '<table><tr><td>머리말</td><td>' +
  '<table><tr><td>Engineer</td><td>홍길동</td></tr><tr><td>DN type</td><td>2H</td></tr></table>' +
  '</td></tr></table>';
const HTML_ODD = '<!-- <td>주석</td> --><script>var x = "<td>스크립트</td>";</script><style>td{}</style>' +
  '<TABLE><TR><TH>Engineer</TH><TD>홍&nbsp;길동&#x20;&#44032;&amp;amp;&unknown;</TD></TR>' +
  '<tr><td colspan=2>DN&#160;12NC – Qty</td></tr><tr><td>A&#8211;453530335876 2개<br/>B — 4535 600 00001&nbsp;x3</td></tr>' +
  '<tr><td>DN location<td>본관 B1 층  CT 실 (입구)</tr><tr><td>Order Q\'ty<td>N/A</table>';

const ROW_CASES = [
  ROWS,
  C.textToRows(ROWS.map((r) => r.join('\t')).join('\r\n')),
  C.textToRows(C.htmlToText(S.requestHtml)),
  C.textToRows(ROWS.map((r) => r.join(' ')).join('\n')),
  [['Engineer', '홍길동'], ['DN 12NC – Qty', 'FRU A – 453530335876 1 개'], ['', 'FRU B – 453560000001 2 개'], ['Order – Qty', 'X']],
  [['Engineer'], ['홍길동 010-9999-8888'], ['DN 12NC - Qty'], ['FRU A 453530335876 1개'], ['FRU B 4535 600 00001 x2'], ['요청사항'], ['빠른 배송 부탁드립니다']],
  [['Priority (1-Critical need / 2-System Down / 3-Intermittent Problem / 4-Scheduled)', ''], ['', '2-System Down'], ['Hospital', '한빛대병원 Achieva']],
  [['Priority'], ['(1-Critical need / 2-System Down /'], ['3-Intermittent / 4-Scheduled Activity) 2-System Down'], ['DN type', 'NDAM']],
  [['customer@example.com'], ['Customer E-mail', 'customer@example.com'], ['Customer / contact number', '김고객 010-0000-0000']],
  [['DN location', '한빛대병원 7 동 1 층 MRI 실'], ['기타 메모', '무시'], ['', '이 줄도 무시'], ['요청 사항', '첫 줄'], ['', '둘째 줄']],
  [['Engineer: 홍길동'], ['DN type = 2H'], ['견적서 요청 or X', 'X'], ['Order Qty', '453599999999 FRU C coil 2 EA']],
  [['  Engineer  ', ' 홍길동　'], ['DN TYPE', 'ndpm'], ['dn location：', '3 병동 앞'], ['Main/SN/Equip', '12345 / ABC'], ['Software Version', 'R5.6']],
  [],
  [[''], ['', ''], ['Engineer']],
];

const SUBJECTS = [
  S.subject,
  'RE: MR / CM / 한빛대병원 / DN 2개 / Part Order 1개',
  'RE: FW: 회신: MR / CM / 한빛대병원 / DN 2개',
  '제목: CT / CA / 서울 한빛병원 / DN 1개',
  'Subject：IGT / nemo / 한빛 대학교 병원 / order 3 / dn 10',
  'MR/NEMO/한빛대병원/Part Order 3개',
  'Main / SN / Equip / 1234',
  'Main / SN / Equip',
  '[DN Request] WO-10000001 + 한빛대병원 + 800000001',
  'mr / cm / 한빛대병원 / DN 1개',
  'MR / CM / 한빛/대병원 / DN 1개',
  'MR / CM /  / DN 1개',
  '',
];

const PARTS = [
  'FRU, DS HEAD 32 CH 3.0T – 453530335876  1 개',
  'FRU A – 4535 303 35876 x2\nFRU B - 453560000001 (3개)\n453599999999 FRU C coil 2 EA',
  'FRU A – 453530335876 1개, FRU B – 453560000001 2개',
  '453530335876 32CH HEAD',
  'HEAD COIL 2개',
  '', '-', 'X', '없음', 'N/A', '해당 없음', 'n/a', '—',
  '1. FRU A (P/N: 453530335876) qty: 3',
  'FRU A\n453530335876 2 pcs',
  '453530335876-1, 453560000001-2',
  'FRU A 4535.303.35876 × 4 sets',
  'coil 12345678901234 2개',
  '453530335876 FRU C coil x3',
  'HEAD COIL x2',
  '• FRU A – 453530335876 – 10 EA\n• FRU B – 453560000001 – 1 ea',
  'FRU A (453530335876) 수량 2',
  'FRU A 453530335876 0개',
  'FRU A 453530335876 1,000개',
  '12NC: 453530335876 / 2EA',
  'P/N 453530335876 1 EA',
  '12NC: 453530335876 FRU, DS HEAD 1개',
  'Part No. 453530335876 - 1',
  '– 453530335876  1 개',
  '453530335876',
  'Partial coil – 453530335876 1개',
];

const VALUES = {
  normalizeLocation: ['한빛대병원 7 동 1 층 MRI 실', '본관 B1 층  CT 실 (입구)', '3 병동 앞', '실내', 'MRI 실,  2 층', '', '7동1층', 'A 동 지하 2 층 기계 실'],
  shortHospital: ['한빛대병원 Ingenia 3.0T CX', '서울 한빛병원 Achieva 1.5T', 'Ingenia', '', '한빛대학교병원', '한빛 대병원 (본원) Ingenia'],
  normalizeWO: ['10000001', ' wo10000001 ', 'WO-10000001', 'wo_123', 'abc', '', 'WO 123', 'wo-0001'],
  formatPhone: ['01000000000', '010.1234.5678', '02-123-4567', '없음', '', '+82 10 1234 5678', '010 1234 5678', '0101234567'],
  splitNamePhone: ['홍길동 (010.1234.5678)', '홍길동', '010-1111-2222 김철수', '', '홍길동 / 01012345678', 'Hong, Gildong 010 1111 2222'],
  mapDnLevel: ['ndam', 'NDAM', 'NDPM', '4H', '', ' ndam ', 'NDAM (명일 오전)'],
  cleanText: ['', ' a   b ', 'a\r\n\r\n\r\nb', '​가　나\t', 'x\n \n y'],
  htmlToText: [S.requestHtml, HTML_NESTED, HTML_ODD, '', '<p>a<br>b</p><div>c</div>', 'a &lt;b&gt; &#x1F600; &#99999999; &#x110000; &AMP;'],
};

// 결정적 난수: 실행할 때마다 같은 입력
function rng(seed) {
  let x = seed >>> 0;
  return () => {
    x ^= x << 13; x >>>= 0;
    x ^= x >>> 17;
    x ^= x << 5; x >>>= 0;
    return x / 4294967296;
  };
}

function fuzzParts(n) {
  const r = rng(20261212);
  const pick = (a) => a[Math.floor(r() * a.length)];
  const nc = () => pick(['453530335876', '4535 303 35876', '4535-303-35876', '4535.303.35876', '459800012345', '12345678901', '']);
  const desc = () => pick(['FRU, DS HEAD 32 CH 3.0T', 'FRU A', 'HEAD COIL', 'coil', '(P/N:', 'Cable, 2m', '', '부품']);
  const qty = () => pick(['1 개', '2개', 'x3', '× 4', '(5개)', '2 EA', '3 pcs', 'qty: 2', '수량 2', '', '-1', '1 set']);
  const sep = () => pick([' – ', ' - ', ' ', '  ', ' — ', ': ', ', ', '\t']);
  const joiner = () => pick(['\n', ', ', ' / ', '\n\n', '; ']);
  const out = [];
  for (let i = 0; i < n; i++) {
    const k = 1 + Math.floor(r() * 3);
    const items = [];
    for (let j = 0; j < k; j++) {
      const parts = r() < 0.5 ? [desc(), nc(), qty()] : [nc(), desc(), qty()];
      items.push((r() < 0.2 ? pick(['1. ', '• ', '- ']) : '') + parts.filter((x) => r() < 0.9 || x).join(sep()));
    }
    out.push(items.join(joiner()));
  }
  return out;
}

function fuzzRows(n) {
  const r = rng(77);
  const pick = (a) => a[Math.floor(r() * a.length)];
  const labels = ROWS.map((x) => x[0]).concat(['Engineer:', 'DN type =', 'Order Qty', '요청 사항', 'Customer / contact number', '', '기타']);
  const values = ROWS.map((x) => x[1] || '').concat(['', 'X', '홍길동 010-1111-2222', 'FRU A 453530335876 1개', '한빛대병원 7 동 1 층 MRI 실']);
  const out = [];
  for (let i = 0; i < n; i++) {
    const rows = [];
    const k = Math.floor(r() * 12);
    for (let j = 0; j < k; j++) {
      const shape = r();
      if (shape < 0.6) rows.push([pick(labels), pick(values)]);
      else if (shape < 0.8) rows.push([pick(labels)]);
      else if (shape < 0.9) rows.push([pick(values)]);
      else rows.push([pick(labels) + ' ' + pick(values)]);
    }
    out.push(rows);
  }
  return out;
}

// ---------------------------------------------------------------------------
// 비교
// ---------------------------------------------------------------------------
test('항목 인식·HTML 읽기 = converter.js (표 / 텍스트 / 이상한 HTML / 무작위 200개)', () => {
  const rowCases = ROW_CASES.concat(fuzzRows(200));
  const htmls = [S.requestHtml, HTML2, HTML_ORDER_ONLY, HTML_NESTED, HTML_ODD, '', '<table></table>', '<td>Engineer</td><td>홍길동'];
  const res = cs(rowCases.map((rows) => ({ op: 'parseRows', rows })).concat(htmls.map((html) => ({ op: 'htmlToRows', html }))));
  rowCases.forEach((rows, i) => assert.deepEqual(res[i], norm(C.parseRows(rows)), 'parseRows ' + JSON.stringify(rows)));
  htmls.forEach((html, i) => assert.deepEqual(res[rowCases.length + i], C.htmlToRows(html), 'htmlToRows ' + html.slice(0, 80)));
});

test('제목·부품 칸 인식 = converter.js (무작위 부품 칸 500개 포함)', () => {
  const parts = PARTS.concat(fuzzParts(500));
  const res = cs(SUBJECTS.map((s) => ({ op: 'parseSubject', s })).concat(parts.map((s) => ({ op: 'parseParts', s }))));
  SUBJECTS.forEach((s, i) => {
    const j = C.parseSubject(s);
    assert.deepEqual(res[i], j && { modality: j.modality, callType: j.callType, hospital: j.hospital, dnCount: j.dnCount, orderCount: j.orderCount }, s);
  });
  parts.forEach((s, i) => assert.deepEqual(res[SUBJECTS.length + i], C.parseParts(s), JSON.stringify(s)));
});

test('값 정리 함수 = converter.js', () => {
  const reqs = [];
  for (const [op, inputs] of Object.entries(VALUES)) for (const s of inputs) reqs.push({ op, s });
  const res = cs(reqs);
  reqs.forEach((q, i) => {
    let js;
    if (q.op === 'mapDnLevel') js = C.mapDnLevel(q.s, C.DEFAULT_SETTINGS.dnLevelMap);
    else js = C[q.op](q.s);
    assert.deepEqual(res[i], norm(js), q.op + ' ' + JSON.stringify(q.s));
  });
});

const SETTINGS = {
  to: 'ups-team@example.com; Lastname, Firstname',
  cc: '{engineerEmail}; scm-dl@example.com',
  engineers: { '홍길동': { phone: '01000000000', email: 'Hong, Gildong' }, '김 철수': { phone: '010-1111-2222', email: 'Kim, Cheolsu' } },
};
const VARIANTS = [
  { name: '기본 설정', settings: {} },
  { name: '받는 사람·엔지니어 목록', settings: SETTINGS },
  { name: '표 분리', settings: Object.assign({ splitTables: true }, SETTINGS) },
  { name: '인사말·양식 변경', settings: Object.assign({ intro: '안녕하세요, {engineer} 요청 건입니다. <확인>', headingTemplate: '{modality} {caseNo} / {hospital}', subjectTemplate: '{wo}|{caseNo}|{modality}|{engineer}' }, SETTINGS) },
  { name: '보내는곳 정리 끄기·Order 규칙 변경', settings: { normalizeLocation: false, orderDnLevel: '{modality} 입고', orderLocationSuffix: '', defaultModality: 'ct' } },
  { name: 'DN Level·부품 공식 명칭', settings: { dnLevelMap: { NDAM: '익일 오전', '2H': '2시간' }, partCatalog: { 453530335876: 'FRU, ds HEAD 32 CH 3.0T' } } },
  { name: '예전 제목 양식·본문 글 없음', settings: Object.assign({ subjectTemplate: '[DN Request] {wo} + {hospital} + {caseNo}', intro: '' }, SETTINGS) },
  { name: '본문 글 여러 줄·{표}·보낸 사람', settings: Object.assign({}, SETTINGS, {
    cc: '{senderEmail}; Svc.Desk (Team) <svc@example.com>; {engineerEmail}',
    subjectTemplate: '{subject} / {wo}',
    intro: '\r\n{hospital} 건\r\n\r\n요청 드립니다 & "확인" <b>\r\n {표} \n\n감사합니다.\r{subject}\n{표}\n{senderEmail}\n\n',
  }) },
  { name: '{table} 만', settings: { intro: '{TABLE}\n감사합니다.' } },
];
const MAILS = [
  { name: '표 (Outlook HTML)', html: S.requestHtml, subject: S.subject },
  { name: '엔지니어 휴대폰·요청사항 특수문자', html: HTML2, subject: S.subject },
  { name: 'Order 만', html: HTML_ORDER_ONLY, subject: 'MR / CM / 한빛대병원 / Part Order 1개' },
  { name: '텍스트만 (탭)', text: ROWS.map((r) => r.join('\t')).join('\r\n'), subject: 'CT / CA / 서울 한빛병원 / DN 1개' },
  { name: '텍스트 안의 제목', text: 'RE: MR / CM / 한빛대병원 / DN 2개 / Part Order 1개\n' + ROWS.map((r) => r.join('\t')).join('\n'), subject: '' },
  { name: '본문 텍스트가 더 많음', html: HTML_NESTED, text: ROWS.map((r) => r.join('\t')).join('\n'), subject: '' },
  { name: '이상한 HTML', html: HTML_ODD, subject: '' },
  { name: '빈 메일', html: '', text: '', subject: '' },
];
const NUMBERS = [
  { wo: '10000001', caseNo: '800000001' },
  { wo: ' wo-123 ', caseNo: ' 8000\n0001 ' },
  { wo: '', caseNo: '' },
  { wo: 'WO-1', caseNo: '2', phone: '01099998888' },
  { wo: '3', caseNo: '', senderEmail: 'Sender.Name@example.com' },
];

test('변환 결과(제목·받는 사람·참조·본문 HTML)가 converter.js 와 글자 하나까지 같다', () => {
  const reqs = [];
  for (const v of VARIANTS) {
    for (const m of MAILS) {
      for (const n of NUMBERS) reqs.push({ v, m, n, q: Object.assign({ op: 'convert', html: m.html || '', text: m.text || '', subject: m.subject, settings: v.settings }, n) });
    }
  }
  const res = cs(reqs.map((r) => r.q));
  reqs.forEach(({ v, m, n }, i) => {
    const label = v.name + ' / ' + m.name + ' / ' + JSON.stringify(n);
    const parsed = C.parseEmail({ html: m.html, text: m.text, subject: m.subject });
    const model = C.createRequest(parsed, v.settings);
    Object.assign(model, { wo: n.wo, caseNo: n.caseNo });
    if (n.phone !== undefined) model.phone = n.phone;
    if (n.senderEmail !== undefined) model.senderEmail = n.senderEmail;
    const out = C.renderEmail(model, v.settings);
    const got = res[i];
    assert.equal(got.source, parsed.source, label + ' source');
    assert.deepEqual(got.fields, norm(parsed.fields), label + ' fields');
    const s = parsed.subject;
    assert.deepEqual(got.subject, s && { modality: s.modality, callType: s.callType, hospital: s.hospital, dnCount: s.dnCount, orderCount: s.orderCount }, label + ' subject');
    assert.deepEqual(got.model, norm({
      subject: model.subject, modality: model.modality, hospital: model.hospital, engineer: model.engineer, phone: model.phone,
      engineerEmail: model.engineerEmail, note: model.note, rows: model.rows,
    }), label + ' model');
    assert.deepEqual(got.out, { subject: out.subject, heading: out.heading, to: out.to, cc: out.cc, html: out.html }, label + ' out');
  });
  assert.ok(res.some((r) => r.model.rows.length >= 2) && res.some((r) => r.model.rows.length === 0), '부품이 있는 경우와 없는 경우 모두 확인');
});

test('빈 Work order·MR 번호·연락처 (초안용) = Outlook 매크로와 같다', () => {
  const vm = Outlook.setup({
    sources: ['DNRequestConfig', 'DNRequestAuto'].map((name) => ({ name, source: fs.readFileSync(path.join(ROOT, 'outlook', name + '.bas'), 'utf8') })),
    config: { CFG_TO: SETTINGS.to, CFG_CC: SETTINGS.cc, CFG_ENGINEERS: '' },
  }).vm;
  const cases = [{ wo: '', caseNo: '' }, { wo: '10000001', caseNo: '' }, { wo: '', caseNo: '800000001' }];
  const res = cs(cases.map((n) => Object.assign({ op: 'convert', html: S.requestHtml, text: '', subject: S.subject, settings: { to: SETTINGS.to, cc: SETTINGS.cc }, placeholders: true }, n)));
  cases.forEach((n, i) => {
    const model = vm.call('BuildModel', VBA.list(ROWS.map((r) => r.slice())), S.subject);
    model.__set('wo', n.wo);
    model.__set('caseNo', n.caseNo);
    assert.equal(res[i].out.subject, vm.call('RenderSubject', model), JSON.stringify(n) + ' 제목');
    assert.equal(res[i].out.html, vm.call('RenderHtml', model), JSON.stringify(n) + ' 본문');
  });
  assert.equal(res[0].out.subject, S.subject, '제목은 받은 메일 제목');
  assert.ok(!res[0].out.html.includes('FFFF00') && !res[0].out.html.includes('__') && res[0].out.html.includes('감사합니다.<o:p></o:p></span></p><table'), '노란 표시·밑줄·빈 MR 줄 없음');
  assert.ok(res[2].out.html.includes('>MR 800000001<o:p>'), 'MR 번호가 있으면 첫 줄');
});

test('주소록(기록·자주 쓴 순서·기본값 변환) = converter.js', () => {
  const records = [
    { to: 'UPS@example.com; Lastname, Firstname', cc: 'Hong, Gildong; scm-dl@example.com', day: '2026-12-01' },
    { to: ['ups@example.com'], cc: 'Kim, Cheolsu; scm-dl@example.com;; ', day: '2026-12-02' },
    { to: 'ups@example.com; Park, Younghee', cc: 'SCM-DL@example.com; Park, Younghee', day: '2026-12-03' },
    { to: '', cc: 'service@example.com', day: '2026-12-03' },
    { to: 'Lastname, Firstname', cc: '', day: '2026-11-30' },
  ];
  const suggest = [
    { field: 'to' }, { field: 'cc' }, { field: 'to', exclude: 'ups@example.com; Lastname, Firstname' },
    { field: 'cc', exclude: ['SCM-dl@example.com'], limit: 2 }, { field: 'cc', limit: 0 },
  ];
  const template = [
    { list: ['Hong, Gildong', 'scm-dl@example.com'], engineerEmail: 'hong, gildong', previous: '{engineerEmail}; scm-dl@example.com' },
    { list: 'scm-dl@example.com; Park, Younghee', engineerEmail: '', previous: '{engineerEmail}; scm-dl@example.com' },
    { list: 'scm-dl@example.com', engineerEmail: 'Hong, Gildong', previous: '{engineerEmail}; scm-dl@example.com' },
    { list: 'a@example.com; b@example.com', engineerEmail: '', previous: 'x@example.com; y@example.com; {engineerEmail}' },
    { list: '', engineerEmail: '', previous: '{engineerEmail}' },
    { list: 'A@example.com; a@example.com', engineerEmail: '', previous: '' },
    { list: 'hong@example.com; svc@example.com', engineerEmail: 'Hong, Gildong', previous: '{senderEmail}; svc@example.com', senderEmail: 'Hong@example.com' },
    { list: 'Hong, Gildong; svc@example.com', engineerEmail: 'Hong, Gildong', previous: '{senderEmail}; svc@example.com', senderEmail: '' },
    { list: 'svc@example.com', engineerEmail: '', previous: 'a@x.com; {senderEmail}', senderEmail: '' },
    { list: ['hong@example.com', 'Hong, Gildong'], engineerEmail: 'Hong, Gildong', previous: '{engineerEmail}; {senderEmail}', senderEmail: 'hong@example.com' },
    { list: 'x@example.com', engineerEmail: '', previous: '{senderEmail}; {engineerEmail}', senderEmail: '' },
  ];
  const [res] = cs([{ op: 'addressBook', records, suggest, template }]);
  let book = {};
  for (const r of records) book = C.recordAddresses(book, r.to, r.cc, r.day);
  assert.deepEqual(res.book, Object.values(book));
  assert.deepEqual(res.suggest, suggest.map((q) => C.suggestAddresses(book, q.field, q.exclude, q.limit)));
  assert.deepEqual(res.template, template.map((t) => C.recipientsToTemplate(t.list, t.engineerEmail, t.previous, t.senderEmail)));
  assert.deepEqual(res.suggest[0].slice(0, 2), ['ups@example.com', 'Lastname, Firstname'], '받는 사람으로 많이 쓴 순서');
  assert.equal(res.suggest[1][0], 'scm-dl@example.com'.replace('scm-dl', 'SCM-DL'), '참조로 많이 쓴 주소 (마지막에 쓴 표기)');
});
