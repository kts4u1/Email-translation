'use strict';
// Outlook 가져오기용 파일(outlook/import/) 확인
//   - 원본(outlook/*.bas, UTF-8)을 고친 뒤 npm run build 를 다시 했는지
//   - VBA 편집기가 읽을 수 있는 형태인지 (CP949, CRLF, 줄 길이·줄 잇기 제한)
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { FILES, encodeCp949, importFiles } = require('../scripts/outlook-files.js');

const ROOT = path.join(__dirname, '..');

test('outlook/import 의 파일이 원본과 같다 (다르면 npm run build)', () => {
  for (const f of importFiles(ROOT)) {
    const committed = fs.readFileSync(path.join(ROOT, 'outlook', 'import', f.name));
    assert.ok(committed.equals(f.bytes), f.name + ' 이(가) 원본과 다릅니다. npm run build 를 실행하세요.');
  }
});

test('CP949 변환: 확장 완성형 한글과 기호', () => {
  const hex = (s) => encodeCp949(s).toString('hex');
  assert.equal(hex('가힣똠쓔햏뷁'), 'b0a1c6528c639d6fc16494ee');
  assert.equal(hex('·×：→ A~'), 'a1a4a1bfa3baa1e62041' + '7e');
  assert.throws(() => encodeCp949('a\nb–c', 'x.bas'), /x\.bas:2: .*U\+2013/);
});

test('VBA 편집기 제한: 첫 줄 모듈 이름, CRLF, 줄 길이 1023자, 줄 잇기 24번', () => {
  for (const name of FILES.filter((n) => n.endsWith('.bas'))) {
    const text = fs.readFileSync(path.join(ROOT, 'outlook', name), 'utf8');
    assert.match(text, new RegExp('^Attribute VB_Name = "' + name.replace('.bas', '') + '"\\n'), name);
    const lines = text.split('\n');
    let run = 0;
    lines.forEach((line, i) => {
      assert.ok(encodeCp949(line).length <= 1023, `${name}:${i + 1} 줄이 너무 깁니다`);
      run = / _$/.test(line) ? run + 1 : 0;
      assert.ok(run <= 24, `${name}:${i + 1} 줄 잇기( _)가 너무 많습니다`);
    });
  }
  for (const name of FILES) {
    const bytes = fs.readFileSync(path.join(ROOT, 'outlook', 'import', name));
    assert.ok(!bytes.toString('latin1').replace(/\r\n/g, '').includes('\n'), name + ': LF 만 있는 줄');
  }
  const session = fs.readFileSync(path.join(ROOT, 'outlook', 'ThisOutlookSession.txt'), 'utf8');
  assert.match(session, /^[\x00-\x7f]*$/, 'ThisOutlookSession.txt 는 영문만 (붙여 넣을 때 글자가 깨지지 않도록)');
});
