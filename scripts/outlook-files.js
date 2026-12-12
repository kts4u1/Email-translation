'use strict';
// Outlook 매크로 파일을 VBA 편집기에서 바로 [파일 가져오기] 할 수 있는 형태로 만든다.
//   - 한국어 Windows 의 VBA 편집기는 .bas 를 CP949(ANSI)로 읽으므로 UTF-8 → CP949
//   - 줄바꿈은 CRLF (LF 만 있으면 모듈 이름 줄을 인식하지 못함)
// 원본(UTF-8): outlook/*.bas, ThisOutlookSession.txt → 결과: outlook/import/
const fs = require('node:fs');
const path = require('node:path');

const FILES = ['DNRequestConfig.bas', 'DNRequestAuto.bas', 'ThisOutlookSession.txt'];

// CP949 = EUC-KR(KS X 1001) + 확장 완성형(나머지 한글 음절 8,822자)
//   EUC-KR 부분은 Node 의 디코더로 표를 만들고, 확장 부분은 규칙대로 계산한다:
//   KS X 1001 에 없는 음절을 유니코드 순서대로 0x8141 부터 아래 칸에 차례로 넣는다.
let table = null;
function cp949Table() {
  if (table) return table;
  const dec = new TextDecoder('euc-kr', { fatal: true });
  table = new Map();
  for (let lead = 0xa1; lead <= 0xfe; lead++) {
    for (let trail = 0xa1; trail <= 0xfe; trail++) {
      let ch;
      try {
        ch = dec.decode(new Uint8Array([lead, trail]));
      } catch {
        continue;
      }
      if (ch.length === 1 && !table.has(ch)) table.set(ch, [lead, trail]);
    }
  }
  const slots = [];
  const trails = (max) => {
    const t = [];
    for (let b = 0x41; b <= 0x5a; b++) t.push(b);
    for (let b = 0x61; b <= 0x7a; b++) t.push(b);
    for (let b = 0x81; b <= max; b++) t.push(b);
    return t;
  };
  for (let lead = 0x81; lead <= 0xa0; lead++) for (const t of trails(0xfe)) slots.push([lead, t]);
  for (let lead = 0xa1; lead <= 0xc6; lead++) for (const t of trails(0xa0)) slots.push([lead, t]);
  let i = 0;
  for (let c = 0xac00; c <= 0xd7a3; c++) {
    const ch = String.fromCharCode(c);
    if (!table.has(ch)) table.set(ch, slots[i++]);
  }
  if (i !== 8822) throw new Error('CP949 표 만들기 실패 (' + i + ')');
  return table;
}

/** 문자열 → CP949 바이트. CP949 에 없는 글자는 위치와 함께 오류 */
function encodeCp949(text, fileName) {
  const map = cp949Table();
  const out = [];
  let line = 1;
  for (const ch of text) {
    const code = ch.codePointAt(0);
    if (ch === '\n') line++;
    if (code < 0x80) {
      out.push(code);
      continue;
    }
    const bytes = map.get(ch);
    if (!bytes) {
      throw new Error(`${fileName || ''}:${line}: CP949 로 바꿀 수 없는 글자 '${ch}' (U+${code.toString(16).toUpperCase().padStart(4, '0')}) — 정규식이면 \\u${code.toString(16).toUpperCase().padStart(4, '0')} 로 쓰세요`);
    }
    out.push(bytes[0], bytes[1]);
  }
  return Buffer.from(out);
}

/** 가져오기용 파일 목록: [{ name, source(UTF-8 원본 경로), bytes }] */
function importFiles(root) {
  return FILES.map((name) => {
    const source = path.join(root, 'outlook', name);
    const text = fs.readFileSync(source, 'utf8').replace(/^﻿/, '').replace(/\r\n?/g, '\n').replace(/\n/g, '\r\n');
    return { name, source, bytes: encodeCp949(text, name) };
  });
}

function writeImportFiles(root) {
  const dir = path.join(root, 'outlook', 'import');
  fs.mkdirSync(dir, { recursive: true });
  return importFiles(root).map((f) => {
    const target = path.join(dir, f.name);
    fs.writeFileSync(target, f.bytes);
    return target;
  });
}

module.exports = { FILES, encodeCp949, importFiles, writeImportFiles };
