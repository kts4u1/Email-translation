'use strict';
// Outlook 매크로(outlook/*.bas) 테스트
//   Outlook 이 없는 환경에서 tests/vba 의 번역기로 매크로를 실행해
//   1) 브라우저 변환기(converter.js)와 같은 결과를 내는지
//   2) 새 메일 도착 → 초안 띄우기까지의 흐름이 맞는지 확인한다.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const C = require('../converter.js');
const S = require('../samples.js');
const VBA = require('./vba/vba.js');
const Outlook = require('./vba/outlook.js');

const DIR = path.join(__dirname, '..', 'outlook');
const SOURCES = ['DNRequestConfig', 'DNRequestAuto'].map((name) => ({
  name,
  source: fs.readFileSync(path.join(DIR, name + '.bas'), 'utf8'),
}));

// 같은 설정을 두 변환기 형식으로
const CONFIG = {
  CFG_TO: 'ups-team@example.com; Lastname, Firstname',
  CFG_CC: '{engineerEmail}; scm-dl@example.com',
  CFG_ENGINEERS: '홍길동|01000000000|Hong, Gildong;김철수|010-1111-2222|Kim, Cheolsu',
};
const SETTINGS = {
  to: CONFIG.CFG_TO,
  cc: CONFIG.CFG_CC,
  engineers: { '홍길동': { phone: '01000000000', email: 'Hong, Gildong' }, '김철수': { phone: '010-1111-2222', email: 'Kim, Cheolsu' } },
};

const ROWS = C.htmlToRows(S.requestHtml);
const TAB_TEXT = ROWS.map((r) => r.join('\t')).join('\r\n');

function macro(config, opts) {
  return Outlook.setup(Object.assign({ sources: SOURCES, config: Object.assign({}, CONFIG, config) }, opts));
}
const plain = VBA.toPlain;

// VBA 쪽 결과 (Dictionary) → 비교용 객체
function vbaFields(vm, rows) {
  return plain(vm.call('ParseRows', VBA.list(rows.map((r) => r.slice()))));
}
function vbaModel(vm, rows, subject) {
  return vm.call('BuildModel', VBA.list(rows.map((r) => r.slice())), subject);
}

// ---------------------------------------------------------------------------
// 1. 번역기 자체가 VBA 의 흔한 실수를 잡아내는지
// ---------------------------------------------------------------------------
test('테스트용 VBA 번역기: VBA 에서 오류가 나는 코드는 여기서도 오류', () => {
  const run = (body, decl) => VBA.load([{ name: 'T', source: (decl || '') + '\nPublic Function F() As Variant\n' + body + '\nEnd Function' }], {
    host: { createHtmlFile: null },
  }).call('F');
  assert.throws(() => run('Dim d As Object\nd = CreateObject("Scripting.Dictionary")'), /without Set/);
  assert.throws(() => run('Dim d As Object\nF = d.Count'), /Object variable not set/);
  assert.throws(() => run('F = undeclared + 1'), /Variable not defined/);
  assert.throws(() => run('Dim d As Object\nSet d = Nothing\nIf Not (d Is Nothing) And d.Count > 0 Then F = 1'), /Object variable not set/, 'And 는 단락 평가를 하지 않음');
  assert.throws(() => run('Dim n As Long\nn = ""'), /Type mismatch/);
  assert.throws(() => run('F = Mid("abc", 0, 1)'), /Mid/);
  assert.throws(() => run('Dim a As Variant\na = Array(1)\nF = a(1)'), /Subscript out of range/);
  assert.throws(() => run('Dim d As Object\nSet d = CreateObject("Scripting.Dictionary")\nd.Add "k", 1\nd.Add "k", 2'), /already associated/);
  assert.throws(() => run('F = CreateObject("VBScript.RegExp").Test("x")\nDim re As Object\nSet re = CreateObject("VBScript.RegExp")\nre.Pattern = "(?<!a)b"\nF = re.Test("b")'), /lookbehind/);
  assert.throws(() => run('Dim s As String\ns = "a" + 1'), /Use &/);
  assert.throws(() => run('G 1, 2', 'Private Sub G(ByVal a As Long)\nEnd Sub'), /wrong number of arguments/i);
  assert.throws(() => run('G(1, 2)', 'Private Sub G(ByVal a As Long, ByVal b As Long)\nEnd Sub'), /needs Call/);
  assert.throws(() => run('F = 1', 'Private Sub G(a As Long)\nEnd Sub'), /ByVal or ByRef/);
  assert.equal(run('F = Trim(vbTab & " a ")'), '\t a', 'Trim 은 공백만 지운다');
  assert.equal(run('Dim d As Object\nSet d = CreateObject("Scripting.Dictionary")\nF = d("x") & d.Count'), '1', '없는 키를 읽으면 추가됨');
  assert.equal(run('On Error Resume Next\nDim d As Object\nF = 0\nIf d.Count > 0 Then F = 2'), 2, 'Resume Next 에서 If 조건 오류 → Then 실행');
});

// ---------------------------------------------------------------------------
// 2. 브라우저 변환기(converter.js)와 같은 결과
// ---------------------------------------------------------------------------
test('항목 인식(ParseRows) = converter.js parseRows: 표 / 탭 / 한 줄씩 / 공백 구분', () => {
  const m = macro();
  const variants = {
    html: ROWS,
    tab: C.textToRows(TAB_TEXT),
    lines: C.textToRows(C.htmlToText(S.requestHtml)),
    spaces: C.textToRows(ROWS.map((r) => r.join(' ')).join('\n')),
  };
  for (const [name, rows] of Object.entries(variants)) {
    assert.deepEqual(vbaFields(m.vm, rows), C.parseRows(rows), name);
  }
  assert.equal(Object.keys(vbaFields(m.vm, ROWS)).length, 17);
});

test('항목 인식: 병합된 칸, 여러 줄 부품, 범례, 라벨만 있는 칸', () => {
  const m = macro();
  const cases = [
    [['Engineer', '홍길동'], ['DN 12NC – Qty', 'FRU A – 453530335876 1 개'], ['', 'FRU B – 453560000001 2 개'], ['Order – Qty', 'X']],
    [['Engineer'], ['홍길동 010-9999-8888'], ['DN 12NC - Qty'], ['FRU A 453530335876 1개'], ['FRU B 4535 600 00001 x2'], ['요청사항'], ['빠른 배송 부탁드립니다']],
    [['Priority (1-Critical need / 2-System Down / 3-Intermittent Problem / 4-Scheduled)', ''], ['', '2-System Down'], ['Hospital', '한빛대병원 Achieva']],
    [['Priority'], ['(1-Critical need / 2-System Down /'], ['3-Intermittent / 4-Scheduled Activity) 2-System Down'], ['DN type', 'NDAM']],
    [['customer@example.com'], ['Customer E-mail', 'customer@example.com'], ['Customer / contact number', '김고객 010-0000-0000']],
    [['DN location', '한빛대병원 7 동 1 층 MRI 실'], ['기타 메모', '무시'], ['', '이 줄도 무시'], ['요청 사항', '첫 줄'], ['', '둘째 줄']],
    [['Engineer: 홍길동'], ['DN type = 2H'], ['견적서 요청 or X', 'X'], ['Order Qty', '453599999999 FRU C coil 2 EA']],
  ];
  cases.forEach((rows, i) => assert.deepEqual(vbaFields(m.vm, rows), C.parseRows(rows), 'case ' + i));
});

test('제목 인식(ParseSubject) = converter.js parseSubject', () => {
  const m = macro();
  const subjects = [
    S.subject,
    'RE: MR / CM / 한빛대병원 / DN 2개 / Part Order 1개',
    '제목: CT / CA / 서울 한빛병원 / DN 1개',
    'MR/NEMO/한빛대병원/Part Order 3개',
    'Main / SN / Equip / 1234',
    'Main / SN / Equip',
    '[DN Request] WO-10000001 + 한빛대병원 + 800000001',
    '',
  ];
  for (const s of subjects) {
    const v = m.call('ParseSubject', s);
    const j = C.parseSubject(s);
    if (!j) {
      assert.equal(v, null, s);
      continue;
    }
    const n = (x) => (x == null ? '' : String(x));
    assert.deepEqual(plain(v), {
      modality: j.modality, callType: j.callType, hospital: j.hospital, dnCount: n(j.dnCount), orderCount: n(j.orderCount),
    }, s);
  }
});

test('부품 칸(ParseParts) = converter.js parseParts', () => {
  const m = macro();
  const inputs = [
    'FRU, DS HEAD 32 CH 3.0T – 453530335876  1 개',
    'FRU A – 4535 303 35876 x2\nFRU B - 453560000001 (3개)\n453599999999 FRU C coil 2 EA',
    'FRU A – 453530335876 1개, FRU B – 453560000001 2개',
    '453530335876 32CH HEAD',
    'HEAD COIL 2개',
    '', '-', 'X', '없음', 'N/A', '해당 없음',
    '1. FRU A (P/N: 453530335876) qty: 3',
    'FRU A\n453530335876 2 pcs',
    '453530335876-1, 453560000001-2',
    'FRU A 4535.303.35876 × 4 sets',
    'coil 12345678901234 2개',
    '453530335876 FRU C coil x3',
    'HEAD COIL x2',
    '12NC: 453530335876 / 2EA',
    'P/N 453530335876 1 EA',
    '12NC: 453530335876 FRU, DS HEAD 1개',
    'Part No. 453530335876 - 1',
    '– 453530335876  1 개',
    '453530335876',
    'Partial coil – 453530335876 1개',
  ];
  for (const s of inputs) assert.deepEqual(plain(m.call('ParseParts', s)), C.parseParts(s), JSON.stringify(s));
});

test('값 정리 함수 = converter.js', () => {
  const m = macro();
  const same = (fn, jsFn, inputs) => inputs.forEach((s) => assert.deepEqual(m.call(fn, s), jsFn(s), fn + ' ' + JSON.stringify(s)));
  same('NormalizeLocation', C.normalizeLocation, ['한빛대병원 7 동 1 층 MRI 실', '본관 B1 층  CT 실 (입구)', '3 병동 앞', '실내', 'MRI 실,  2 층', '']);
  same('ShortHospital', C.shortHospital, ['한빛대병원 Ingenia 3.0T CX', '서울 한빛병원 Achieva 1.5T', 'Ingenia', '']);
  same('NormalizeWO', C.normalizeWO, ['10000001', ' wo10000001 ', 'WO-10000001', 'wo_123', 'abc', '']);
  same('FormatPhone', C.formatPhone, ['01000000000', '010.1234.5678', '02-123-4567', '없음', '']);
  for (const s of ['홍길동 (010.1234.5678)', '홍길동', '010-1111-2222 김철수', '']) {
    const j = C.splitNamePhone(s);
    assert.deepEqual(m.call('SplitNamePhone', s), [j.name, j.phone], s);
  }
  for (const s of ['ndam', 'NDAM', 'NDPM', '4H', '']) assert.equal(m.call('MapDnLevel', s), C.mapDnLevel(s, C.DEFAULT_SETTINGS.dnLevelMap), s);
});

test('변환 결과(제목·받는 사람·참조·본문 HTML)가 converter.js 와 글자 하나까지 같다', () => {
  const variants = [
    { name: '기본', config: {}, settings: {} },
    { name: '표 분리', config: { CFG_SPLIT_TABLES: true }, settings: { splitTables: true } },
    { name: '인사말·양식 변경', config: { CFG_INTRO: '안녕하세요, {engineer} 요청 건입니다.', CFG_HEADING: '{modality} {caseNo} / {hospital}' },
      settings: { intro: '안녕하세요, {engineer} 요청 건입니다.', headingTemplate: '{modality} {caseNo} / {hospital}' } },
    { name: '예전 제목 양식·인사말 없음', config: { CFG_SUBJECT: '[DN Request] {wo} + {hospital} + {caseNo}', CFG_INTRO: '' },
      settings: { subjectTemplate: '[DN Request] {wo} + {hospital} + {caseNo}', intro: '' } },
    // 매크로 설정의 \n 은 줄바꿈. "{표}" 아래 줄은 표 밑으로, 앞뒤 빈 줄은 뺌
    { name: '본문 글 여러 줄·{표}', config: { CFG_INTRO: '\\n{hospital} 건\\n\\n요청 드립니다 & "확인"\\n {표} \\n\\n감사합니다.\\n{subject}\\n', CFG_SUBJECT: '{subject} / {wo}' },
      settings: { intro: '\n{hospital} 건\n\n요청 드립니다 & "확인"\n {표} \n\n감사합니다.\n{subject}\n', subjectTemplate: '{subject} / {wo}' } },
    { name: '{table} 만', config: { CFG_INTRO: '{TABLE}\\n감사합니다.' }, settings: { intro: '{TABLE}\n감사합니다.' } },
    { name: '보내는곳 정리 끄기', config: { CFG_NORMALIZE_LOCATION: false }, settings: { normalizeLocation: false } },
    { name: '부품 공식 명칭', config: { CFG_CATALOG: '453530335876|FRU, ds HEAD 32 CH 3.0T' }, settings: { partCatalog: { 453530335876: 'FRU, ds HEAD 32 CH 3.0T' } } },
  ];
  const html = S.requestHtml.replace('홍길동', '김철수').replace(/(요청사항[\s\S]*?<td[^>]*>)([\s\S]*?)(<\/td>)/, '$1<p>빠른 배송 &amp; "확인" 부탁드립니다<br>&lt;2층&gt;</p>$3');
  for (const v of variants) {
    for (const src of [S.requestHtml, html]) {
      const m = macro(v.config);
      const settings = Object.assign({}, SETTINGS, v.settings);
      const rows = C.htmlToRows(src);
      const js = C.createRequest(C.parseEmail({ html: src, subject: S.subject }), settings);
      const vm = vbaModel(m.vm, rows, S.subject);
      vm.__set('wo', '10000001');
      vm.__set('caseNo', '800000001');
      Object.assign(js, { wo: '10000001', caseNo: '800000001' });

      const pm = plain(vm);
      assert.deepEqual(
        { modality: pm.modality, hospital: pm.hospital, engineer: pm.engineer, phone: pm.phone, engineerEmail: pm.engineerEmail, note: pm.note, rows: pm.rows },
        { modality: js.modality, hospital: js.hospital, engineer: js.engineer, phone: C.formatPhone(js.phone), engineerEmail: js.engineerEmail, note: js.note, rows: js.rows },
        v.name + ' model',
      );
      const out = C.renderEmail(js, settings);
      assert.equal(m.call('RenderSubject', vm), out.subject, v.name + ' subject');
      assert.deepEqual(plain(m.call('RenderRecipients', CONFIG.CFG_TO, vm)), out.to, v.name + ' to');
      assert.deepEqual(plain(m.call('RenderRecipients', CONFIG.CFG_CC, vm)), out.cc, v.name + ' cc');
      assert.equal(m.call('RenderHtml', vm), out.html, v.name + ' html');
    }
  }
});

test('원본에 없는 값: Work order 는 WO- 만, MR 번호·연락처는 비우고 MR 첫 줄은 넣지 않는다 (노란 표시 없음)', () => {
  const m = macro({ CFG_ENGINEERS: '' });
  const model = vbaModel(m.vm, ROWS, S.subject);
  assert.equal(m.call('RenderSubject', model), 'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개', '제목은 받은 메일 제목');
  const html = m.call('RenderHtml', model);
  assert.ok(!html.includes('FFFF00') && !html.includes('__'), '노란 표시·밑줄 없음');
  assert.ok(html.startsWith('<div style="font-family:') && html.includes('감사합니다.<o:p></o:p></span></p><table'), '본문 글 다음 MR 줄 없이 표\n' + html.slice(0, 200));
  const bare = macro({ CFG_ENGINEERS: '', CFG_INTRO: '', CFG_SUBJECT: '[DN Request] {wo} + {hospital} + {caseNo}' });
  const bareModel = vbaModel(bare.vm, ROWS, S.subject);
  assert.equal(bare.call('RenderSubject', bareModel), '[DN Request] WO- + 한빛대병원 +');
  assert.ok(bare.call('RenderHtml', bareModel).includes('color:#000000;"><table'), '본문 글이 없으면 표로 시작');
  assert.equal(html.split('>WO-<o:p></o:p></span></p></td>').length - 1, 2, 'Work order 칸 2개: WO- 만');
  assert.deepEqual(plain(m.call('RenderRecipients', '{engineerEmail}', model)), [], '모르는 엔지니어 메일은 비움');
});

// ---------------------------------------------------------------------------
// 3. Outlook 에서의 동작 (가짜 Outlook)
// ---------------------------------------------------------------------------
function requestMail(o, props) {
  return o.mail(Object.assign({
    Subject: S.subject, HTMLBody: S.requestHtml, Body: TAB_TEXT, SenderName: 'Hong, Gildong', exchangeAddress: 'gildong.hong@example.com',
  }, props));
}

test('요청 메일이 오면 DN Request 초안을 띄운다 (보내지는 않음)', () => {
  const o = macro({}, { inputs: ['10000001'] });
  const src = requestMail(o);
  o.newMail(src);
  assert.equal(o.drafts.length, 1);
  const d = o.drafts[0];
  assert.equal(d.displayed, true, '창을 띄움');
  assert.equal(typeof d.Send, 'undefined');
  assert.equal(d.Subject, 'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개', '제목은 받은 메일 제목 그대로');
  assert.deepEqual(d.to, ['ups-team@example.com', 'Lastname, Firstname']);
  assert.deepEqual(d.cc, ['Hong, Gildong', 'scm-dl@example.com']);
  assert.ok(d.Recipients.list.every((r) => r.Resolved), '주소록 확인');

  // 본문: converter.js 결과와 같은 표가 서명 위에 들어감
  const js = C.createRequest(C.parseEmail({ html: S.requestHtml, subject: S.subject }), SETTINGS);
  const out = C.renderEmail(Object.assign(js, { wo: '10000001', caseNo: '' }), SETTINGS);
  assert.ok(d.HTMLBody.startsWith('<html><head><style>p{margin:0}</style></head><body lang=KO link="#0563C1">' + out.html + '<br><div class=WordSection1>'));
  assert.ok(d.HTMLBody.includes('-- 서명 --'));
  assert.ok(!d.HTMLBody.includes('____'));

  // 원본 메일은 분류를 붙여 다시 변환하지 않음
  assert.equal(src.Categories, 'DN 변환');
  assert.equal(src.saved, 1);
  o.newMail(src);
  assert.equal(o.drafts.length, 1);

  // 물어본 것: WO 만 (MR 번호는 묻지 않음, 연락처는 엔지니어 목록에 있음)
  assert.equal(o.prompts.length, 1);
  assert.match(o.prompts[0], /^\[한빛대병원\] 홍길동 \/ 부품 2건\n\nWork order/);
  assert.ok(!o.prompts.some((p) => /MR 번호/.test(p)), 'MR 번호는 묻지 않음');
});

test('Node 에는 htmlfile 이 없으므로 텍스트 본문으로 대신 읽는다 (HTML 을 못 읽을 때의 대체 경로)', () => {
  const o = macro({}, { inputs: ['WO10000001'] });
  o.newMail(requestMail(o, { HTMLBody: S.requestHtml }));
  assert.equal(o.drafts.length, 1);
  assert.match(o.drafts[0].HTMLBody, /명일 NDAM/);
  // HTML 정리(정규식)까지는 오류 없이 가고, htmlfile 을 만드는 곳에서만 실패해야 함
  assert.throws(() => o.call('AddHtmlRows', VBA.list([]), S.requestHtml), (e) => e.number === 429);
});

test('제목·본문에 WO 번호가 있으면 묻지 않는다 (MR 번호는 묻지 않고 MR 줄도 넣지 않음)', () => {
  const o = macro({ CFG_SUBJECT: '[DN Request] {wo} + {hospital} + {caseNo}' });
  o.newMail(requestMail(o, { Body: TAB_TEXT + '\r\n요청사항\tWO 10000002 건' }));
  const d = o.drafts[0];
  assert.equal(o.prompts.length, 0, '아무것도 묻지 않음');
  assert.equal(d.Subject, '[DN Request] WO-10000002 + 한빛대병원 +');
  assert.ok(d.HTMLBody.includes('감사합니다.<o:p></o:p></span></p><table') && !d.HTMLBody.includes('FFFF00'), 'MR 줄 없음');
  assert.ok(d.HTMLBody.includes('>WO-10000002<o:p>'));
});

test('목록에 없는 엔지니어: 휴대폰을 물어보고 기억해서 다음부터 자동으로 쓴다', () => {
  const o = macro({ CFG_ENGINEERS: '' }, { inputs: ['WO-1', '01012345678', 'WO-2'] });
  o.newMail(requestMail(o, { exchangeAddress: '' , SenderEmailAddress: 'gildong.hong@example.com' }));
  assert.equal(o.prompts.length, 2);
  assert.match(o.prompts[1], /홍길동 님의 휴대폰/);
  assert.ok(o.drafts[0].HTMLBody.includes('>010-1234-5678<o:p></o:p></span></p></td>'));
  assert.deepEqual(o.drafts[0].cc, ['gildong.hong@example.com', 'scm-dl@example.com'], '참조: 요청 메일을 보낸 사람');

  o.newMail(requestMail(o));
  assert.equal(o.prompts.length, 3, '두 번째 메일은 휴대폰을 묻지 않음');
  assert.ok(o.drafts[1].HTMLBody.includes('>010-1234-5678<o:p></o:p></span></p></td>'));
  assert.deepEqual(o.drafts[1].cc, ['gildong.hong@example.com', 'scm-dl@example.com'], 'Exchange 사용자 주소');
});

test('변환하지 않는 메일: 회신·전달, 다른 제목, 부품 표 없음, 오래된 메일, 일정, 자동 변환 끔', () => {
  const o = macro();
  const skipped = [
    requestMail(o, { Subject: 'RE: ' + S.subject }),
    requestMail(o, { Subject: '전달: ' + S.subject }),
    requestMail(o, { Subject: '[DN Request] WO-10000001 + 한빛대병원 + 800000001' }),
    requestMail(o, { Subject: '주간 회의 안내' }),
    requestMail(o, { Body: 'Engineer\t홍길동', HTMLBody: '' }),
    requestMail(o, { ReceivedTime: Outlook.NOW - 2 }),
    requestMail(o, { Class: 53 }),
  ];
  o.newMail(...skipped);
  assert.equal(o.drafts.length, 0);
  assert.ok(skipped.every((m) => m.Categories === ''));

  const off = macro({ CFG_AUTO_ENABLED: false });
  off.newMail(requestMail(off));
  assert.equal(off.drafts.length, 0);
});

test('여러 통이 한꺼번에 와도 각각 초안을 띄우고, 없는 메일 ID 는 건너뛴다', () => {
  const o = macro({ CFG_ASK_NUMBERS: false });
  const a = requestMail(o);
  const b = requestMail(o, { Subject: 'CT / CA / 서울 한빛병원 / DN 1개' });
  o.vm.call('DNRequest_OnNewMail', [a.EntryID, 'missing', b.EntryID].join(','));
  assert.deepEqual(o.drafts.map((d) => d.Subject), [
    'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개',
    'CT / CA / 서울 한빛병원 / DN 1개',
  ]);
  assert.equal(o.prompts.length, 0, 'CFG_ASK_NUMBERS = False 면 묻지 않음');
});

test('처리 중 오류가 나도 Outlook 으로 오류를 넘기지 않는다', () => {
  const o = macro({}, { inputs: ['1'] });
  o.app.CreateItem = () => { throw new VBA.VbaError(-2147467259, '창을 열 수 없음'); };
  o.newMail(requestMail(o));
  assert.deepEqual(o.vm.debugLog, ['DN Request 자동 변환: 창을 열 수 없음']);
});

test('보내기 전 확인: 표의 Work order 가 비어 있으면(WO- 만) 한 번 더 묻는다', () => {
  const o = macro({ CFG_ASK_NUMBERS: false }, { msgAnswers: [7, 6, 7, 7, 7] });
  o.newMail(requestMail(o));
  const d = o.drafts[0];
  assert.equal(d.Subject, 'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개', '제목에는 WO 가 없음 → 본문 표로 확인');
  assert.equal(o.send(d), true, '아니요 → 보내기 취소');
  assert.match(o.messages[0].prompt, /Work order 번호가 비어 있습니다/);
  assert.equal(o.messages[0].buttons, 4 + 48 + 256);
  assert.equal(o.send(d), false, '예 → 보냄');
  // 초안에서 표의 WO 를 한 칸만 채운 경우
  d.HTMLBody = d.HTMLBody.replace('>WO-<', '>WO-12345678<');
  assert.equal(o.send(d), true, '다른 칸이 아직 WO-');
  // 예전 제목 양식: 제목의 번호도 확인
  assert.equal(o.send(new Outlook.MailItem({ Subject: '[DN Request] WO-12345678 + 한빛대병원 +' })), true, 'MR 번호 없음');
  assert.equal(o.send(new Outlook.MailItem({ Subject: '[DN Request] WO- + 한빛대병원 + 800000001' })), true, 'Work order 없음');
  assert.equal(o.messages.length, 5);

  const filled = macro({}, { inputs: ['1'] });
  filled.newMail(requestMail(filled));
  assert.equal(filled.send(filled.drafts[0]), false);
  assert.equal(filled.messages.length, 0, '번호가 다 있으면 묻지 않음');
  assert.equal(filled.send(new Outlook.MailItem({ Subject: '[DN Request] WO-12345678 + 한빛대병원 + 800000001' })), false);
  assert.equal(filled.send(new Outlook.MailItem({ Subject: '일반 메일 WO- +' })), false, 'DN Request 가 아니면 묻지 않음');
  assert.equal(filled.send(new Outlook.MailItem({ Subject: 'MR / CM / 병원', Body: '안녕하세요 WO- 건 문의' })), false, '표가 없으면 묻지 않음');
  assert.equal(filled.messages.length, 0);
});

test('선택한 메일 변환 / 열어 둔 메일 변환', () => {
  const o = macro({ CFG_ASK_NUMBERS: false });
  const a = requestMail(o, { Subject: 'RE: ' + S.subject });
  const b = requestMail(o, { Categories: 'DN 변환' });
  o.app.ActiveWindow = { Class: 34, Selection: [a, b, { Class: 26 }] };
  o.call('DNRequest_ConvertSelected');
  assert.equal(o.drafts.length, 2, '수동 변환은 회신·이미 변환한 메일도 변환');
  assert.equal(o.messages.length, 0);

  o.app.ActiveWindow = { Class: 35, CurrentItem: requestMail(o) };
  o.call('DNRequest_ConvertSelected');
  assert.equal(o.drafts.length, 3);

  o.app.ActiveWindow = { Class: 34, Selection: [requestMail(o, { Body: '부품 없음', HTMLBody: '' })] };
  o.call('DNRequest_ConvertSelected');
  assert.equal(o.drafts.length, 3);
  assert.match(o.messages[0].prompt, /부품\(DN 12NC \/ Order\) 정보를 찾지 못했습니다/);

  o.app.ActiveWindow = { Class: 34, Selection: [] };
  o.call('DNRequest_ConvertSelected');
  assert.match(o.messages[1].prompt, /변환할 요청 메일을 선택하세요/);
});

test('설치 확인(SelfTest): 받는 사람 없이 예시 초안을 띄우고, 실제 수신자를 알려준다', () => {
  const o = macro();
  o.call('DNRequest_SelfTest');
  const d = o.drafts[0];
  assert.equal(d.Subject, '[테스트] MR / CM / 한빛대병원 / DN 1개 / Part Order 1개');
  assert.equal(d.Recipients.Count, 0);
  assert.ok(d.HTMLBody.includes('>한빛대병원 7동 1층 MRI실 (입고시 요청)<o:p></o:p></span></p></td>'));
  assert.ok(d.HTMLBody.includes('>010-0000-0000<o:p></o:p></span></p></td>'));
  assert.match(o.messages[0].prompt, /실제 메일의 받는 사람: ups-team@example\.com; Lastname, Firstname\n실제 메일의 참조: Hong, Gildong; scm-dl@example\.com$/);
});

test('공유 사서함 감시: 설정한 사서함의 받은 편지함 항목을 돌려준다', () => {
  assert.equal(macro().call('DNRequest_SharedInboxItems'), null, '설정이 없으면 Nothing');
  const o = macro({ CFG_SHARED_MAILBOX: 'Team.Service' }, { sharedMailbox: 'Team.Service' });
  assert.equal(o.call('DNRequest_SharedInboxItems').kind, 'shared-inbox-items');
  const wrong = macro({ CFG_SHARED_MAILBOX: '없는 사서함' }, { sharedMailbox: 'Team.Service' });
  assert.equal(wrong.call('DNRequest_SharedInboxItems'), null);
});

test('ThisOutlookSession 코드는 매크로의 Public 프로시저만 부른다', () => {
  const session = fs.readFileSync(path.join(DIR, 'ThisOutlookSession.txt'), 'utf8');
  const called = [...session.matchAll(/\b(DNRequest_\w+)/g)].map((x) => x[1]);
  assert.deepEqual([...new Set(called)].sort(), ['DNRequest_CheckBeforeSend', 'DNRequest_HandleIncoming', 'DNRequest_OnNewMail', 'DNRequest_SharedInboxItems']);
  for (const name of called) assert.match(SOURCES[1].source, new RegExp('^Public (Sub|Function) ' + name + '\\(', 'm'));
  assert.match(session, /Private Sub Application_ItemSend\(ByVal Item As Object, Cancel As Boolean\)/);
  assert.match(session, /Private Sub Application_NewMailEx\(ByVal EntryIDCollection As String\)/);
});

test('기본 설정: 제목은 받은 메일 제목, 참조는 보낸 사람, "표시 이름 <주소>" 는 주소로 넣는다', () => {
  const o = macro({ CFG_TO: 'SCM Team <scm-team@example.com>', CFG_CC: '{senderEmail}; Svc.Desk (Team) <svc@example.com>', CFG_ENGINEERS: '홍길동|01000000000|Hong, Gildong' },
    { inputs: ['10000001'] });
  o.newMail(requestMail(o, { Subject: 'FW: ' + S.subject, exchangeAddress: 'gildong.hong@example.com' }));
  assert.equal(o.drafts.length, 0, '전달 메일은 자동 변환 안 함');
  o.newMail(requestMail(o, { exchangeAddress: 'gildong.hong@example.com' }));
  const d = o.drafts[0];
  assert.equal(d.Subject, 'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개');
  assert.deepEqual(d.to, ['scm-team@example.com']);
  assert.deepEqual(d.cc, ['gildong.hong@example.com', 'svc@example.com'], '보낸 사람(엔지니어 목록의 이름이 아니라 실제 주소)');
  const text = d.Body;
  assert.match(text, /^(?:p\{margin:0\})?안녕하세요\.\r\n업무에 노고 많으십니다\.\r\n해당 파트 요청 드립니다\.\r\n감사합니다\.\r\nOrder\/DN/, '본문 글 4줄 다음 표');
  assert.equal(o.call('RecipientAddress', '  plain name  '), 'plain name');
  assert.equal(o.call('RecipientAddress', 'a <b>'), 'a <b>', '주소 모양이 아니면 그대로');
});
