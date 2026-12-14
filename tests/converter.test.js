'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../converter.js');
const S = require('../samples.js');

const SETTINGS = {
  to: 'ups-team@example.com; Lastname, Firstname',
  cc: '{engineerEmail}; scm-dl@example.com',
  engineers: { '홍길동': { phone: '01000000000', email: 'Hong, Gildong' } },
};

function convertSample(extra) {
  const parsed = C.parseEmail({ html: S.requestHtml, subject: S.subject });
  const model = C.createRequest(parsed, SETTINGS);
  Object.assign(model, { wo: '10000001', caseNo: '800000001' }, extra);
  return { parsed, model, out: C.renderEmail(model, SETTINGS) };
}

test('Outlook HTML 표에서 모든 원본 항목을 인식한다', () => {
  const { parsed } = convertSample();
  assert.equal(parsed.source, 'html');
  assert.deepEqual(parsed.fields, {
    engineer: '홍길동',
    hospital: '한빛대병원 Ingenia 3.0T CX',
    equipment: '12345',
    swVersion: 'R5.6.1.3',
    callType: 'CM',
    description: '32ch head coil problem',
    diagnosis: '32ch side flat problem',
    priority: '4-Intermittent Problem',
    dispatch: '2026-12-18 12:00',
    customerContact: '김고객 010-0000-0000',
    customerEmail: 'customer@example.com',
    quote: '',
    dnType: 'NDAM',
    dnLocation: '한빛대병원 7 동 1 층 MRI 실',
    dnParts: 'FRU, DS HEAD 32 CH 3.0T – 453530335876 1 개',
    orderParts: 'FRU, DS HEAD 32 CH 3.0T – 453530335876 1 개',
    requests: '',
  });
  assert.deepEqual(parsed.subject, {
    raw: S.subject, modality: 'MR', callType: 'CM', hospital: '한빛대병원', dnCount: 1, orderCount: 1,
  });
});

test('DN Request 양식으로 변환한다 (원본 제목·본문 글·MR 번호·표 9개 칸)', () => {
  const { out } = convertSample();
  assert.equal(out.subject, 'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개', '제목은 받은 메일 제목 그대로');
  assert.equal(out.heading, 'MR 800000001');
  assert.deepEqual(out.text.split('\n').slice(0, 6),
    ['안녕하세요.', '업무에 노고 많으십니다.', '해당 파트 요청 드립니다.', '감사합니다.', 'MR 800000001', out.text.split('\n')[5]]);
  assert.deepEqual(out.to, ['ups-team@example.com', 'Lastname, Firstname']);
  assert.deepEqual(out.cc, ['Hong, Gildong', 'scm-dl@example.com']);
  assert.deepEqual(out.rows, [
    { type: 'DN', partNo: '453530335876', desc: 'FRU, DS HEAD 32 CH 3.0T', qty: '1', wo: 'WO-10000001', dnLevel: '명일 NDAM', location: '한빛대병원 7동 1층 MRI실', receiver: '홍길동', phone: '010-0000-0000' },
    { type: 'Order', partNo: '453530335876', desc: 'FRU, DS HEAD 32 CH 3.0T', qty: '1', wo: 'WO-10000001', dnLevel: 'MR', location: '한빛대병원 7동 1층 MRI실 (입고시 요청)', receiver: '홍길동', phone: '010-0000-0000' },
  ]);
  assert.deepEqual(out.warnings, []);
  assert.equal(out.text.split('\n')[5], 'Order/DN\tPart#\tPart Desc.\tQty\tWork order\tDN Level\t보내는곳\t받는사람\t연락처');
  for (const title of ['Order/DN', 'Part#', 'Part Desc.', 'Qty', 'Work order', 'DN Level', '보내는곳', '받는사람', '연락처']) {
    assert.ok(out.html.includes('>' + C.escapeHtml(title) + '<o:p></o:p></span></p></th>'), title);
  }
});

test('고객 연락처를 받는사람 연락처로 쓰지 않는다', () => {
  const parsed = C.parseEmail({ html: S.requestHtml });
  const model = C.createRequest(parsed, {});
  assert.equal(model.phone, '');
  const out = C.renderEmail(Object.assign(model, { wo: '1234567' }), {});
  assert.ok(!out.html.includes('010-0000-0000'));
  assert.ok(out.warnings.some((w) => w.level === 'error' && w.msg.includes('연락처')));
});

test('원본에 없는 값(Work order, 수신자)은 경고로 알려준다. MR 번호는 선택이라 경고하지 않음', () => {
  const { out } = convertSample({ wo: '', caseNo: '' });
  const msgs = out.warnings.map((w) => w.level + ':' + w.msg).join('\n');
  assert.match(msgs, /error:Work order/);
  assert.doesNotMatch(msgs, /MR 번호/);
  const noTo = C.renderEmail(convertSample().model, {});
  assert.ok(noTo.warnings.some((w) => w.msg.includes('받는 사람')));
});

test('복사한 텍스트(탭 구분 / 한 칸씩 줄바꿈 / 공백 구분)도 HTML 과 같은 결과', () => {
  const ref = C.parseEmail({ html: S.requestHtml }).fields;
  const rows = C.htmlToRows(S.requestHtml);
  const variants = {
    tab: rows.map((r) => r.join('\t')).join('\n'),
    lines: C.htmlToText(S.requestHtml),
    spaces: rows.map((r) => r.join(' ')).join('\n'),
    crlf: rows.map((r) => r.join('\t')).join('\r\n'),
  };
  for (const [name, text] of Object.entries(variants)) {
    assert.deepEqual(C.parseEmail({ text }).fields, ref, name);
  }
});

test('레이아웃용 바깥 표가 있어도 안쪽 표만 읽는다', () => {
  const html = '<table><tr><td>머리말</td><td>' +
    '<table><tr><td>Engineer</td><td>홍길동</td></tr><tr><td>DN type</td><td>2H</td></tr></table>' +
    '</td></tr></table>';
  const p = C.parseEmail({ html });
  assert.deepEqual(p.fields, { engineer: '홍길동', dnType: '2H' });
});

test('본문 텍스트 안의 제목 줄을 찾고, 비슷한 항목 라벨은 제목으로 오인하지 않는다', () => {
  const text = 'RE: MR / CM / 한빛대병원 / DN 2개 / Part Order 1개\nMain / SN / Equip\t12345';
  assert.equal(C.parseEmail({ text }).subject.dnCount, 2);
  assert.equal(C.parseSubject('Main / SN / Equip / 1234'), null);
  assert.equal(C.parseSubject('Main / SN / Equip'), null);
});

test('부품 칸 파싱: 여러 부품, 12NC 띄어쓰기, 수량 표기 변형', () => {
  assert.deepEqual(C.parseParts('FRU, DS HEAD 32 CH 3.0T – 453530335876  1 개'), [
    { partNo: '453530335876', desc: 'FRU, DS HEAD 32 CH 3.0T', qty: 1 },
  ]);
  assert.deepEqual(C.parseParts('FRU A – 4535 303 35876 x2\nFRU B - 453560000001 (3개)\n453599999999 FRU C coil 2 EA'), [
    { partNo: '453530335876', desc: 'FRU A', qty: 2 },
    { partNo: '453560000001', desc: 'FRU B', qty: 3 },
    { partNo: '453599999999', desc: 'FRU C coil', qty: 2 },
  ]);
  assert.deepEqual(C.parseParts('FRU A – 453530335876 1개, FRU B – 453560000001 2개'), [
    { partNo: '453530335876', desc: 'FRU A', qty: 1 },
    { partNo: '453560000001', desc: 'FRU B', qty: 2 },
  ]);
  assert.deepEqual(C.parseParts('453530335876 32CH HEAD'), [{ partNo: '453530335876', desc: '32CH HEAD', qty: 1 }]);
  assert.deepEqual(C.parseParts('HEAD COIL 2개'), [{ partNo: '', desc: 'HEAD COIL', qty: 2 }]);
  for (const none of ['', '-', 'X', '없음', 'N/A']) assert.deepEqual(C.parseParts(none), [], none);
});

test('부품 이름 없이 12NC·수량만 있으면 Part Desc. 를 비워 두고 넘어간다', () => {
  const only = { partNo: '453530335876', desc: '', qty: 1 };
  for (const s of ['453530335876  1 개', '– 453530335876  1 개', '453530335876 – 1개', '453530335876', 'P/N 453530335876 1 EA', 'Part No. 453530335876 - 1', '4535 303 35876 (1개)']) {
    assert.deepEqual(C.parseParts(s), [only], s);
  }
  assert.deepEqual(C.parseParts('12NC: 453530335876 / 2EA'), [{ partNo: '453530335876', desc: '', qty: 2 }]);
  assert.deepEqual(C.parseParts('12NC: 453530335876 FRU, DS HEAD 1개'), [{ partNo: '453530335876', desc: 'FRU, DS HEAD', qty: 1 }]);
  assert.deepEqual(C.parseParts('Partial coil – 453530335876 1개'), [{ partNo: '453530335876', desc: 'Partial coil', qty: 1 }]);
  assert.deepEqual(C.parseParts('453530335876 1개\nFRU B – 453560000001 2개'), [
    only,
    { partNo: '453560000001', desc: 'FRU B', qty: 2 },
  ]);

  // 메일 전체: 이름 칸만 비고 나머지(행 수·수량·DN Level·보내는곳)는 그대로, 경고도 없음
  const html = S.requestHtml.replace(/FRU, DS HEAD 32 CH 3\.0T &#8211; /g, '');
  const m = C.createRequest(C.parseEmail({ html, subject: S.subject }), {});
  m.wo = 'WO-10000001';
  m.phone = '010-0000-0000';
  const out = C.renderEmail(m, {});
  assert.deepEqual(out.rows.map((r) => [r.type, r.partNo, r.desc, r.qty]), [['DN', '453530335876', '', '1'], ['Order', '453530335876', '', '1']]);
  assert.ok(!/FRU|undefined|null/.test(out.html));
  assert.doesNotMatch(out.text, /undefined|null/);
  assert.ok(!out.warnings.some((w) => /Desc|부품 이름/.test(w.msg)), JSON.stringify(out.warnings));
});

test('DN 부품만 있거나 Order 부품만 있는 요청', () => {
  const html = S.requestHtml.replace(/(Order &#8211; Qty[\s\S]*?<td[^>]*><p[^>]*><b><span[^>]*>)[^<]*/, '$1X');
  const p = C.parseEmail({ html });
  const m = C.createRequest(p, SETTINGS);
  assert.deepEqual(m.rows.map((r) => r.type), ['DN']);
});

test('값 정리 함수', () => {
  assert.equal(C.normalizeLocation('한빛대병원 7 동 1 층 MRI 실'), '한빛대병원 7동 1층 MRI실');
  assert.equal(C.normalizeLocation('본관 B1 층  CT 실 (입구)'), '본관 B1층 CT실 (입구)');
  assert.equal(C.shortHospital('한빛대병원 Ingenia 3.0T CX'), '한빛대병원');
  assert.equal(C.shortHospital('서울 한빛병원 Achieva 1.5T'), '서울 한빛병원');
  assert.equal(C.normalizeWO('10000001'), 'WO-10000001');
  assert.equal(C.normalizeWO(' wo10000001 '), 'WO-10000001');
  assert.equal(C.normalizeWO('WO-10000001'), 'WO-10000001');
  assert.deepEqual(C.splitNamePhone('홍길동 (010.1234.5678)'), { name: '홍길동', phone: '010-1234-5678' });
  assert.equal(C.mapDnLevel('ndam', C.DEFAULT_SETTINGS.dnLevelMap), '명일 NDAM');
  assert.equal(C.mapDnLevel('4H', C.DEFAULT_SETTINGS.dnLevelMap), '4H');
});

test('Engineer 칸에 휴대폰이 같이 적혀 있으면 그 번호를 쓴다', () => {
  const html = S.requestHtml.replace('홍길동', '홍길동 010-9999-8888');
  const m = C.createRequest(C.parseEmail({ html }), SETTINGS);
  assert.equal(m.engineer, '홍길동');
  assert.equal(m.phone, '010-9999-8888');
});

test('부품 공식 명칭(12NC 목록)이 있으면 Part Desc. 를 바꾼다', () => {
  const m = C.createRequest(C.parseEmail({ html: S.requestHtml }), { partCatalog: { 453530335876: 'FRU, ds HEAD 32 CH 3.0T' } });
  assert.deepEqual(m.rows.map((r) => r.desc), ['FRU, ds HEAD 32 CH 3.0T', 'FRU, ds HEAD 32 CH 3.0T']);
});

test('DN / Order 표 분리 옵션', () => {
  const { model } = convertSample();
  const out = C.renderEmail(model, Object.assign({}, SETTINGS, { splitTables: true }));
  assert.equal((out.html.match(/<table/g) || []).length, 2);
  assert.equal((C.renderEmail(model, SETTINGS).html.match(/<table/g) || []).length, 1);
});

test('Outlook(Word) 에 붙여 넣어도 글꼴·간격이 바뀌지 않는 형태로 만든다', () => {
  // Outlook 메일 편집기는 Word 라서, 서식을 직접 붙이지 않은 글자는 Word 기본 서식(한국어 Office 의 붙여넣기 스타일은 굴림)을 따른다.
  // 그래서 모든 글자가 <p class="MsoNormal" 간격·줄 간격 지정><span 글꼴·크기·한글 글꼴 지정> 안에 있어야 한다.
  const { model } = convertSample({ note: '빠른 배송\n부탁드립니다' });
  const settings = Object.assign({}, SETTINGS, { intro: '안녕하세요', splitTables: true });
  const html = C.renderEmail(model, settings).html;
  const stack = [];
  let texts = 0;
  for (const m of html.matchAll(/<(\/?)([a-zA-Z][\w:]*)([^>]*)>|([^<]+)/g)) {
    if (m[4] !== undefined) {
      const text = C.cleanText(m[4]);
      if (!text) continue;
      texts++;
      const span = stack.filter((e) => e.tag === 'span').map((e) => e.attrs).join(' ');
      const para = stack.find((e) => e.tag === 'p');
      assert.ok(para && /class="MsoNormal"/.test(para.attrs) && /margin:[^;"]+;line-height:normal;/.test(para.attrs), '단락 서식: ' + text);
      for (const need of ['font-size:10.0pt', "font-family:'맑은 고딕'", "mso-ascii-font-family:'맑은 고딕'", "mso-fareast-font-family:'맑은 고딕'", "mso-hansi-font-family:'맑은 고딕'"]) {
        assert.ok(span.includes(need), need + ': ' + text);
      }
      assert.ok(!stack.some((e) => e.tag === 'td' || e.tag === 'th') || /text-align:center/.test(para.attrs), '표 안은 가운데 정렬: ' + text);
      continue;
    }
    const [, close, tag, attrs] = m;
    const t = tag.toLowerCase();
    if (t === 'br') continue;
    if (close) {
      assert.equal(stack.pop().tag, t, '태그 짝: ' + t);
    } else {
      if (t === 'th') assert.match(attrs, /\snowrap\s/, '머리글 줄바꿈 방지 (Word 는 nowrap 속성만 따름)');
      if (t === 'p') assert.match(attrs, /class="MsoNormal"/);
      stack.push({ tag: t, attrs });
    }
  }
  assert.equal(stack.length, 0);
  assert.equal(texts, 1 + 1 + 9 * 2 + 9 * 2 + 2, '인사말 + 첫 줄 + 머리글·행 (표 2개) + 요청사항 2줄');
  assert.ok(html.includes('<o:p></o:p></span></p>'), '단락 기호 크기 (Word 표기)');
});

test('값의 HTML 특수문자는 이스케이프한다', () => {
  const { model } = convertSample();
  model.rows[0].desc = '<script>alert(1)</script>';
  const out = C.renderEmail(model, SETTINGS);
  assert.ok(!out.html.includes('<script>'));
  assert.ok(out.html.includes('&lt;script&gt;'));
});

test('.eml: 보내기 전 메일(X-Unsent), 한글 제목 인코딩, 본문 base64', () => {
  const { out } = convertSample();
  const eml = C.buildEml(out);
  const [head, body] = eml.split('\r\n\r\n');
  assert.match(head, /^X-Unsent: 1\r\n/);
  assert.match(head, /\r\nTo: ups-team@example\.com,\r\n "Lastname, Firstname"\r\n/);
  assert.match(head, /\r\nCc: "Hong, Gildong",\r\n scm-dl@example\.com\r\n/);
  const subject = head.match(/Subject: ([\s\S]*?)\r\nMIME/)[1]
    .split(/\r\n /)
    .map((w) => Buffer.from(w.match(/=\?UTF-8\?B\?(.*)\?=/)[1], 'base64').toString('utf8'))
    .join('');
  assert.equal(subject, out.subject);
  for (const line of head.split('\r\n')) assert.ok(line.length <= 78, line);
  const html = Buffer.from(body.replace(/\r\n/g, ''), 'base64').toString('utf8');
  assert.ok(html.includes(out.html));
  assert.equal(C.emlFileName(out), 'MR CM 한빛대병원 DN 1개 Part Order 1개.eml');
  assert.equal(C.emlFileName({ subject: '[DN Request] WO-10000001 + 한빛대병원 + 800000001' }), '[DN Request] WO-10000001 + 한빛대병원 + 800000001.eml');
});

test('mailto 링크: 받는 사람·참조·제목', () => {
  const { out } = convertSample();
  const url = C.buildMailto(out);
  assert.ok(url.startsWith('mailto:ups-team@example.com%3BLastname%2C%20Firstname?cc='));
  assert.equal(decodeURIComponent(url.split('subject=')[1]), out.subject);
});

test('설정 병합: 목록은 합치고 값은 덮어쓴다', () => {
  const s = C.mergeSettings({ to: 'a@x.com', dnLevelMap: { '2H': '당일 2H' } }, { to: 'b@x.com' });
  assert.equal(s.to, 'b@x.com');
  assert.equal(s.dnLevelMap.NDAM, '명일 NDAM');
  assert.equal(s.dnLevelMap['2H'], '당일 2H');
  assert.equal(C.DEFAULT_SETTINGS.to, '', '기본값은 변하지 않아야 함');
});

test('주소록: 받는 사람·참조로 쓴 횟수와 마지막 날을 주소별(대소문자 무시)로 센다', () => {
  const empty = {};
  let book = C.recordAddresses(empty, 'ups-team@example.com; Lastname, Firstname', ['Hong, Gildong', 'scm-dl@example.com'], '2026-01-02');
  assert.deepEqual(empty, {}, '원래 주소록은 바꾸지 않음');
  book = C.recordAddresses(book, ['UPS-TEAM@example.com'], 'scm-dl@example.com; ups-team@example.com', '2026-01-05');
  assert.deepEqual(book['ups-team@example.com'], { addr: 'ups-team@example.com', to: 2, cc: 1, last: '2026-01-05' });
  assert.deepEqual(book['scm-dl@example.com'], { addr: 'scm-dl@example.com', to: 0, cc: 2, last: '2026-01-05' });
  assert.deepEqual(book['lastname, firstname'], { addr: 'Lastname, Firstname', to: 1, cc: 0, last: '2026-01-02' });
  assert.equal(Object.keys(book).length, 4);
});

test('주소록: 그 칸에 많이 쓴 주소부터, 이미 들어 있는 주소는 빼고 보여 준다', () => {
  const book = {
    a: { addr: 'a@x.com', to: 1, cc: 0, last: '2026-01-01' },
    b: { addr: 'b@x.com', to: 3, cc: 0, last: '2026-01-01' },
    c: { addr: 'c@x.com', to: 0, cc: 5, last: '2026-01-01' },
    d: { addr: 'D@x.com', to: 1, cc: 0, last: '2026-02-01' },
    e: { addr: 'e@x.com', to: 1, cc: 0, last: '2026-01-01' },
  };
  assert.deepEqual(C.suggestAddresses(book, 'to', []), ['b@x.com', 'D@x.com', 'a@x.com', 'e@x.com', 'c@x.com'],
    '받는 사람 횟수 → 최근에 쓴 날 → 가나다·ABC 순, 참조로만 쓴 주소는 뒤에');
  assert.deepEqual(C.suggestAddresses(book, 'cc', 'B@X.com; c@x.com', 2), ['D@x.com', 'a@x.com']);
  assert.deepEqual(C.suggestAddresses(undefined, 'to', []), []);
});

test('기본으로 저장: 보낸 사람·요청 엔지니어 주소는 {senderEmail}·{engineerEmail} 로 되돌린다', () => {
  // 보낸 사람 주소 → {senderEmail}
  assert.equal(C.recipientsToTemplate(['hong@example.com', 'svc@example.com'], 'Hong, Gildong', '{senderEmail}; svc@example.com', 'Hong@example.com'),
    '{senderEmail}; svc@example.com');
  // 보낸 사람을 모르면(브라우저) 엔지니어 주소가 {senderEmail} 자리 — 이전 기본값이 {senderEmail} 이면 그대로
  assert.equal(C.recipientsToTemplate(['Hong, Gildong', 'svc@example.com'], 'Hong, Gildong', '{senderEmail}; svc@example.com', ''),
    '{senderEmail}; svc@example.com');
  // 보낸 사람 주소를 몰라 칸에 없었으면 이전 기본값의 {senderEmail} 자리를 그대로 둔다
  assert.equal(C.recipientsToTemplate('svc@example.com', '', 'a@x.com; {senderEmail}', ''), 'svc@example.com; {senderEmail}');
  // 둘 다 쓰는 기본값
  assert.equal(C.recipientsToTemplate(['hong@example.com', 'Hong, Gildong'], 'Hong, Gildong', '{engineerEmail}; {senderEmail}', 'hong@example.com'),
    '{senderEmail}; {engineerEmail}');
  assert.equal(C.recipientsToTemplate(['Hong, Gildong', 'scm-dl@example.com'], 'hong, gildong', '{engineerEmail}; old@x.com'),
    '{engineerEmail}; scm-dl@example.com');
  // 엔지니어 주소를 몰라 칸에 없었으면 이전 기본값의 {engineerEmail} 자리를 그대로 둔다
  assert.equal(C.recipientsToTemplate('scm-dl@example.com; new@x.com', '', '{engineerEmail}; scm-dl@example.com'),
    '{engineerEmail}; scm-dl@example.com; new@x.com');
  assert.equal(C.recipientsToTemplate('a@x.com', '', 'b@x.com'), 'a@x.com');
  assert.equal(C.recipientsToTemplate([], 'Hong, Gildong', ''), '');
});

test('MR 번호가 비어 있으면 표 위 MR 번호 줄을 넣지 않는다', () => {
  const { out } = convertSample({ caseNo: '' });
  assert.equal(out.heading, '');
  assert.ok(!out.html.includes('MR 800000001'));
  assert.ok(out.html.includes('감사합니다.<o:p></o:p></span></p><table'), '본문 글 다음 바로 표');
  assert.ok(out.text.startsWith('안녕하세요.\n업무에 노고 많으십니다.\n해당 파트 요청 드립니다.\n감사합니다.\nOrder/DN\t'), '텍스트도');
  const bare = Object.assign({}, SETTINGS, { intro: '' });
  const parsed0 = C.parseEmail({ html: S.requestHtml, subject: S.subject });
  const plain = C.renderEmail(C.createRequest(parsed0, bare), bare);
  assert.ok(plain.html.includes('color:#000000;"><table'), '본문 글이 없으면 표로 바로 시작');
  assert.ok(plain.text.startsWith('Order/DN\t'));
  assert.equal(convertSample().out.heading, 'MR 800000001');
  // 첫 줄 양식에 MR 번호 자리가 없으면 그대로
  const s = Object.assign({}, SETTINGS, { headingTemplate: '{hospital} 요청' });
  const parsed = C.parseEmail({ html: S.requestHtml, subject: S.subject });
  assert.equal(C.renderEmail(C.createRequest(parsed, s), s).heading, '한빛대병원 요청');
});

test('제목: {subject} 는 받은 메일 제목 그대로 (RE:/FW: 는 뗌, 양식에 안 맞아도 씀). 예전 양식도 설정으로 쓸 수 있다', () => {
  const parse = (subject) => C.createRequest(C.parseEmail({ html: S.requestHtml, subject }), SETTINGS);
  assert.equal(parse('RE: FW: MR / CM / 한빛대병원 / DN 1개').subject, 'MR / CM / 한빛대병원 / DN 1개');
  assert.equal(parse('  부품 요청드립니다  ').subject, '부품 요청드립니다');
  // 제목 칸이 비어 있으면 본문에서 찾은 제목 줄
  const fromBody = C.createRequest(C.parseEmail({ text: '제목: MR / CM / 한빛대병원 / DN 1개\n' + C.htmlToText(S.requestHtml) }), SETTINGS);
  assert.equal(fromBody.subject, 'MR / CM / 한빛대병원 / DN 1개');
  const empty = C.createRequest(C.parseEmail({ text: C.htmlToText(S.requestHtml) }), SETTINGS);
  assert.equal(empty.subject, '');
  const out = C.renderEmail(Object.assign(empty, { wo: '1', caseNo: '2' }), SETTINGS);
  assert.equal(out.subject, '');
  assert.ok(out.warnings.some((w) => w.msg.startsWith('제목이 비어 있습니다')));
  const old = Object.assign({}, SETTINGS, { subjectTemplate: '[DN Request] {wo} + {hospital} + {caseNo}' });
  const { model } = convertSample();
  assert.equal(C.renderEmail(model, old).subject, '[DN Request] WO-10000001 + 한빛대병원 + 800000001');
});

test('참조: {senderEmail} 는 요청 메일을 보낸 사람, 모르면 요청 엔지니어', () => {
  const s = Object.assign({}, SETTINGS, { to: 'scm-dl@example.com', cc: '{senderEmail}; Svc.Desk (Team) <svc@example.com>' });
  const { model } = convertSample();
  assert.deepEqual(C.renderEmail(model, s).cc, ['Hong, Gildong', 'Svc.Desk (Team) <svc@example.com>']);
  assert.deepEqual(C.renderEmail(Object.assign({}, model, { senderEmail: 'hong@example.com' }), s).cc,
    ['hong@example.com', 'Svc.Desk (Team) <svc@example.com>']);
  assert.equal(C.mergeSettings().cc, '{senderEmail}');
  assert.equal(C.mergeSettings().subjectTemplate, '{subject}');
});

test('본문 글: 여러 줄, 빈 줄, "{표}" 줄로 표 위·아래 나누기', () => {
  const { model } = convertSample();
  const render = (intro) => C.renderEmail(model, Object.assign({}, SETTINGS, { intro }));
  // 기본 4줄: 줄마다 단락, 마지막 줄 아래만 간격
  const def = C.renderEmail(model, SETTINGS);
  const P = (t, margin) => '<p class="MsoNormal" style="margin:' + margin + ';line-height:normal;"><span style="';
  assert.ok(def.html.includes(P('안녕하세요.', '0') ) && def.html.indexOf('안녕하세요.') < def.html.indexOf('<table'));
  const marginsBefore = [...def.html.split('<table')[0].matchAll(/margin:([^;]+);line-height/g)].map((m) => m[1]);
  assert.deepEqual(marginsBefore, ['0', '0', '0', '0 0 8px 0', '0 0 8px 0'], '4줄 + MR 번호 줄');
  // {표} 아래 줄은 표 밑으로, 앞뒤 빈 줄은 뺀다. 중간 빈 줄은 빈 단락
  const r = render('\n안녕하세요.\n\n요청 드립니다.\n\n {표} \n\n감사합니다.\n{wo} / {subject}\n');
  const [above, below] = r.html.split('</table>');
  assert.ok(above.includes('안녕하세요.') && above.includes('&nbsp;') && above.includes('요청 드립니다.'));
  assert.ok(!above.includes('감사합니다.') && !r.html.includes('{표}'));
  assert.ok(below.includes('margin:10px 0 0 0;line-height:normal;"><span style="' ) && below.indexOf('감사합니다.') < below.indexOf('WO-10000001 / MR / CM / 한빛대병원'));
  assert.equal(r.text.split('\n').slice(0, 4).join('|'), '안녕하세요.||요청 드립니다.|MR 800000001');
  assert.ok(r.text.endsWith('\n\n감사합니다.\nWO-10000001 / MR / CM / 한빛대병원 / DN 1개 / Part Order 1개'));
  // {table} 도 같고, 표 아래만 있어도 된다
  const t = render('{TABLE}\n감사합니다.');
  assert.ok(t.html.split('</table>')[1].includes('감사합니다.') && !t.html.split('<table')[0].includes('감사합니다.'));
  assert.ok(t.text.startsWith('MR 800000001\nOrder/DN'));
  // 한 줄짜리 예전 인사말은 예전과 같은 모양
  const one = render('안녕하세요, 아래와 같이 DN 요청드립니다.');
  assert.ok(one.html.includes('margin:0 0 8px 0;line-height:normal;"><span style="' + one.html.split('<span style="')[1].split('"')[0] + '">안녕하세요, 아래와 같이 DN 요청드립니다.'));
  assert.equal(C.bodyLines('', {}).before.length, 0);
});
