/*!
 * DN Request 변환기 — 핵심 로직 (브라우저 / Node.js 공용, 외부 의존성 없음)
 *
 * 엔지니어가 보내는 "파트 배송(DN) / 파트 오더 요청" 메일 양식을
 * UPS·SCM 팀에 보내는 "[DN Request]" 메일 양식으로 변환한다.
 *
 *   parseEmail({ html, text, subject })  → 원본 메일의 항목 인식
 *   createRequest(parsed, settings)      → 편집 가능한 요청 데이터 생성
 *   renderEmail(model, settings)         → 제목 / 받는 사람 / 참조 / 본문(HTML·텍스트) / 경고
 *   buildEml(rendered)                   → Outlook 에서 바로 열리는 .eml (작성 중 메일)
 */
(function (root, factory) {
  'use strict';
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.DNConverter = factory();
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // ---------------------------------------------------------------------------
  // 기본 설정 (실제 수신자·연락처는 화면의 [설정] 또는 config.local.js 에서 입력)
  // ---------------------------------------------------------------------------
  const DEFAULT_SETTINGS = {
    to: '',                                   // 받는 사람 (세미콜론 구분)
    cc: '{senderEmail}',                      // 참조 — {senderEmail} = 요청 메일을 보낸 사람 (모르면 요청 엔지니어)
    subjectTemplate: '{subject}',             // {subject} = 받은 요청 메일의 제목 (예: "MR / CM / 병원 / DN 1개 / Part Order 1개")
    headingTemplate: '{modality} {caseNo}',   // 표 위 한 줄 (예: "MR 800000001") — MR 번호가 없으면 넣지 않음
    // 본문 글 (여러 줄). 기본은 모두 표 위. "{표}" 만 있는 줄을 넣으면 그 자리에 표가 들어가고 아래 줄은 표 밑으로
    intro: '안녕하세요.\n업무에 노고 많으십니다.\n해당 파트 요청 드립니다.\n감사합니다.',
    defaultModality: 'MR',
    dnLevelMap: { NDAM: '명일 NDAM', NDPM: '명일 NDPM' },
    orderDnLevel: '{modality}',               // Order 행의 DN Level 칸
    orderLocationSuffix: ' (입고시 요청)',      // Order 행의 보내는곳 뒤에 붙는 말
    normalizeLocation: true,                  // "7 동 1 층 MRI 실" → "7동 1층 MRI실"
    splitTables: false,                       // DN / Order 표 분리
    engineers: {},                            // { "이름": { phone: "010-...", email: "메일 또는 Outlook 표시 이름" } }
    partCatalog: {},                          // { "12NC": "공식 Part Desc." }
  };

  const MAP_KEYS = ['dnLevelMap', 'engineers', 'partCatalog'];

  function mergeSettings() {
    const out = JSON.parse(JSON.stringify(DEFAULT_SETTINGS));
    for (const layer of arguments) {
      if (!layer || typeof layer !== 'object') continue;
      for (const k of Object.keys(layer)) {
        const v = layer[k];
        if (v === undefined || v === null) continue;
        if (MAP_KEYS.includes(k) && typeof v === 'object') out[k] = Object.assign({}, out[k], v);
        else out[k] = v;
      }
    }
    return out;
  }

  // ---------------------------------------------------------------------------
  // 원본(엔지니어 요청 메일) 항목 정의
  //   re   : 라벨 인식용 정규식 (줄/칸의 맨 앞에서 검사)
  //   use  : 변환 결과에서 쓰이는 곳 (null = 사용 안 함)
  // ---------------------------------------------------------------------------
  const SOURCE_FIELDS = [
    { key: 'engineer', label: 'Engineer', re: /^engineer\b/i, use: '받는사람 · 연락처/참조 조회' },
    { key: 'hospital', label: 'Hospital', re: /^hospital\b/i, use: '제목의 병원명 (장비 모델명 제외)' },
    { key: 'equipment', label: 'Main / SN / Equip', re: /^main\s*\/?\s*sn(\s*\/?\s*equip)?\b/i, use: null },
    { key: 'swVersion', label: 'Software version', re: /^(software|s\/?w)\s*ver(sion)?\b/i, use: null },
    { key: 'callType', label: 'Call type', re: /^call\s*type\b(\s*\([^)\t]*\)?)?/i, use: null },
    { key: 'description', label: 'Description', re: /^description\b/i, use: null },
    { key: 'diagnosis', label: 'Diagnosis', re: /^diagnosis\b/i, use: null },
    { key: 'priority', label: 'Priority', re: /^priority\b(\s*\([^)\t]*\)?)?/i, use: null },
    { key: 'dispatch', label: 'Dispatch date/time', re: /^dispatch(\s*date)?(\s*\/?\s*time)?\b(\s*\([^)\t]*\)?)?/i, use: null },
    { key: 'customerEmail', label: 'Customer E-mail', re: /^customer\s*e-?\s*mail(\s*address)?/i, use: null },
    { key: 'customerContact', label: 'Customer/contact number', re: /^customer\s*(\/\s*)?(contact|phone|tel)(\s*(number|no\.?))?/i, use: null },
    { key: 'quote', label: '견적서 요청 or X', re: /^견적서(\s*요청)?(\s*(or|\/)\s*x\b)?/i, use: null },
    { key: 'dnType', label: 'DN type', re: /^dn\s*type\b(\s*\([^)\t]*\)?)?/i, use: 'DN Level (NDAM → 명일 NDAM)' },
    { key: 'dnLocation', label: 'DN location', re: /^dn\s*location\b/i, use: '보내는곳 (Order 행은 "(입고시 요청)" 추가)' },
    { key: 'dnParts', label: 'DN 12NC – Qty', re: /^dn\s*12\s*nc\b(\s*[-–—~]?\s*q'?ty\b)?/i, multiline: true, use: 'DN 행: Part# · Part Desc. · Qty' },
    { key: 'orderParts', label: 'Order – Qty', re: /^(part\s*)?order\s*[-–—~]?\s*q'?ty\b/i, multiline: true, use: 'Order 행: Part# · Part Desc. · Qty' },
    { key: 'requests', label: '요청사항', re: /^요청\s*사항/, multiline: true, use: '본문 하단 요청사항' },
  ];

  // 원본 메일에 없어서 자동 변환이 불가능한 값
  const MISSING_INFO = [
    { name: 'Work order (WO-xxxxxxxx)', how: '요청 접수 후 서비스 시스템에서 발행되는 번호 → 직접 입력' },
    { name: 'MR 번호 (선택, 표 위 한 줄)', how: '원본 양식에 해당 칸 없음 → 필요하면 직접 입력' },
    { name: '연락처 (받는 엔지니어 휴대폰)', how: '원본에는 고객 연락처만 있음 → 엔지니어 목록에서 자동 조회' },
    { name: '받는 사람 / 참조', how: '고정 수신자 → 설정에 한 번 입력 (요청 엔지니어는 참조에 자동 추가)' },
    { name: 'Part Desc. 공식 표기', how: '원본 표기를 그대로 사용, 필요 시 부품 목록(12NC)으로 교체' },
  ];

  // ---------------------------------------------------------------------------
  // 텍스트 유틸
  // ---------------------------------------------------------------------------
  function cleanText(s) {
    return String(s == null ? '' : s)
      .replace(/ /g, ' ')
      .replace(/[​‌‍﻿]/g, '')
      .split(/\r\n|\r|\n/)
      .map((l) => l.replace(/[ \t]+/g, ' ').trim())
      .filter(Boolean)
      .join('\n');
  }

  const oneLine = (s) => cleanText(s).replace(/\n/g, ' ');

  const ENTITIES = { nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", ndash: '–', mdash: '—', middot: '·', hellip: '…', times: '×' };

  function decodeEntities(s) {
    return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e) => {
      if (e[0] === '#') {
        const code = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
        return Number.isFinite(code) && code <= 0x10ffff ? String.fromCodePoint(code) : m;
      }
      const v = ENTITIES[e.toLowerCase()];
      return v === undefined ? m : v;
    });
  }

  function escapeHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  // ---------------------------------------------------------------------------
  // HTML(Outlook 에서 복사한 표) → 행/칸 배열
  //   중첩 표(레이아웃용)는 안쪽 표의 행만 사용한다.
  // ---------------------------------------------------------------------------
  const BLOCK_TAGS = new Set(['p', 'div', 'li', 'ul', 'ol', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'blockquote', 'pre']);

  function stripNonContent(html) {
    return String(html || '')
      .replace(/<!--[\s\S]*?-->/g, '')
      .replace(/<(script|style|head|title|xml)\b[\s\S]*?<\/\1\s*>/gi, '');
  }

  function htmlToRows(html) {
    const src = stripNonContent(html);
    const tokenRe = /<(\/?)([a-zA-Z][\w:-]*)\b[^>]*>|([^<]+)|(<)/g;
    const rows = [];
    const stack = []; // 열린 표: { row: [] | null, cell: { text, hasTable } | null }

    function closeCell(t) {
      if (!t.cell) return;
      if (!t.row) t.row = [];
      t.row.push(t.cell);
      t.cell = null;
    }
    function closeRow(t) {
      closeCell(t);
      if (t.row) {
        if (!t.row.some((c) => c.hasTable)) rows.push(t.row.map((c) => cleanText(c.text)));
        t.row = null;
      }
    }

    let m;
    while ((m = tokenRe.exec(src))) {
      const t = stack[stack.length - 1];
      if (m[3] != null || m[4] != null) {
        if (t && t.cell) t.cell.text += decodeEntities((m[3] != null ? m[3] : m[4]).replace(/[ \t\r\n\f]+/g, ' '));
        continue;
      }
      const closing = m[1] === '/';
      const tag = m[2].toLowerCase();
      if (tag === 'table') {
        if (!closing) {
          if (t && t.cell) t.cell.hasTable = true;
          stack.push({ row: null, cell: null });
        } else if (stack.length) {
          closeRow(stack.pop());
        }
        continue;
      }
      if (!t) continue;
      if (tag === 'tr') {
        closeRow(t);
        if (!closing) t.row = [];
      } else if (tag === 'td' || tag === 'th') {
        closeCell(t);
        if (!closing) {
          if (!t.row) t.row = [];
          t.cell = { text: '', hasTable: false };
        }
      } else if (t.cell && (tag === 'br' || BLOCK_TAGS.has(tag))) {
        t.cell.text += '\n';
      }
    }
    while (stack.length) closeRow(stack.pop());
    return rows;
  }

  function htmlToText(html) {
    const s = stripNonContent(html)
      .replace(/<br\b[^>]*>/gi, '\n')
      .replace(/<\/(p|div|li|tr|h[1-6]|table)\s*>/gi, '\n')
      .replace(/<(p|div|li|tr|h[1-6]|table)\b[^>]*>/gi, '\n')
      .replace(/<\/t[dh]\s*>/gi, '\t')
      .replace(/<[^>]+>/g, '')
      .replace(/[ \r\f]+/g, ' ');
    return decodeEntities(s)
      .split('\n')
      .map((l) => l.replace(/[  ]+/g, ' ').replace(/^[\t ]+|[\t ]+$/g, ''))
      .filter((l) => l.trim())
      .join('\n');
  }

  function textToRows(text) {
    return String(text || '')
      .split(/\r\n|\r|\n/)
      .map((line) => line.split('\t'));
  }

  // ---------------------------------------------------------------------------
  // 행 → 항목 인식
  // ---------------------------------------------------------------------------
  function matchField(text) {
    const t = String(text || '').trim();
    for (const f of SOURCE_FIELDS) {
      const m = t.match(f.re);
      // 라벨 바로 뒤가 글자·숫자·@ 로 이어지면 라벨이 아님 (예: "customer@example.com")
      if (m && !/^[A-Za-z0-9@._]/.test(t.slice(m[0].length))) return { field: f, rest: t.slice(m[0].length).replace(/^[\s:：|=]+/, '').trim() };
    }
    return null;
  }

  // Priority 칸의 범례 "(1-Critical need / 2-System Down / ...)" 판별
  function isLegend(text) {
    const n = (String(text).match(/[1-5]\s*-\s*(critical|system|intermittent|scheduled)/gi) || []).length;
    return n >= 2 || (n >= 1 && /[()\/]/.test(text));
  }

  const NC_TEST = /(?<!\d)\d{4}[ \-.]?\d{3}[ \-.]?\d{5}(?!\d)/;

  function parseRows(rows) {
    const fields = {};
    let current = null;   // 마지막으로 인식한 항목
    let awaiting = false; // 라벨만 있고 값이 다음 줄에 오는 경우

    const put = (f, v) => {
      if (!v) { if (!(f.key in fields)) fields[f.key] = ''; return; }
      fields[f.key] = fields[f.key] && f.multiline ? fields[f.key] + '\n' + v : v;
    };

    for (const raw of rows) {
      const cells = raw.map(cleanText);
      if (!cells.some(Boolean)) continue;
      const first = cells[0];
      const rest = cells.slice(1).filter(Boolean).join(' ');
      const hit = first ? matchField(first) : null;

      if (hit) {
        let v = rest;
        if (!v && hit.rest && !isLegend(hit.rest)) v = hit.rest;
        put(hit.field, v);
        current = hit.field;
        awaiting = !v && cells.length === 1;
        continue;
      }
      if (cells.length >= 2) {
        if (!first || isLegend(first)) {
          // 병합된 칸(rowspan)의 이어지는 값
          if (current && (!fields[current.key] || current.multiline)) put(current, rest);
          awaiting = false;
        } else {
          current = null;
          awaiting = false;
        }
        continue;
      }
      // 칸 구분 없는 한 줄
      if (isLegend(first)) {
        // "5-Scheduled Activity) 4-Intermittent Problem" 처럼 범례 끝에 값이 붙은 경우
        const tail = first.split(')').pop().trim();
        if (current && current.key === 'priority' && !fields.priority && tail && !isLegend(tail)) put(current, tail);
        continue;
      }
      if (current && awaiting) {
        put(current, first);
        awaiting = false;
        continue;
      }
      if (current && (current.key === 'dnParts' || current.key === 'orderParts') && NC_TEST.test(first)) {
        put(current, first);
        continue;
      }
      current = null;
    }
    return fields;
  }

  // 원본 제목: "MR / CM / 한빛대병원 / DN 1개 / Part Order 1개"
  const SUBJECT_RE = /^([A-Z]{2,4})\s*\/\s*([A-Za-z]{2,6})\s*\/\s*([^\/\t]+?)\s*\/(.*)$/;

  // 메일 제목 한 줄: "제목:" 과 앞의 RE: / FW: 따위를 뗀다
  function cleanSubject(line) {
    return oneLine(line)
      .replace(/^(제목|subject)\s*[:：]\s*/i, '')
      .replace(/^(?:(?:re|fw|fwd|회신|전달)\s*[:：]\s*)+/i, '');
  }

  function parseSubject(line) {
    const s = cleanSubject(line);
    const m = s.match(SUBJECT_RE);
    if (!m || matchField(s)) return null;
    const tail = m[4];
    const dn = tail.match(/\bDN\s*(\d+)/i);
    const order = tail.match(/order\s*(\d+)/i);
    return {
      raw: s,
      modality: m[1].toUpperCase(),
      callType: m[2].toUpperCase(),
      hospital: m[3].trim(),
      dnCount: dn ? parseInt(dn[1], 10) : null,
      orderCount: order ? parseInt(order[1], 10) : null,
    };
  }

  function findSubject(text) {
    for (const line of String(text || '').split(/\r\n|\r|\n/)) {
      const s = parseSubject(line);
      if (s) return s;
    }
    return null;
  }

  function parseEmail(input) {
    const opts = typeof input === 'string' ? { text: input } : input || {};
    const html = opts.html || '';
    const text = opts.text || '';
    const candidates = [];
    if (/<t[dh]\b/i.test(html)) candidates.push({ source: 'html', fields: parseRows(htmlToRows(html)) });
    if (text.trim()) candidates.push({ source: 'text', fields: parseRows(textToRows(text)) });
    let best = { source: 'none', fields: {} };
    for (const c of candidates) {
      if (Object.keys(c.fields).length > Object.keys(best.fields).length) best = c;
    }
    const subject =
      (opts.subject && parseSubject(opts.subject)) ||
      findSubject(text) ||
      (html ? findSubject(htmlToText(html)) : null);
    // 원본 제목 그대로 ({subject}). 양식에 맞지 않는 제목이어도 쓴다
    const subjectText = cleanSubject(opts.subject) || (subject ? subject.raw : '');
    return { source: best.source, fields: best.fields, subject, subjectText };
  }

  // ---------------------------------------------------------------------------
  // 값 변환
  // ---------------------------------------------------------------------------
  const NC_RE = /(?<!\d)(\d{4})[ \-.]?(\d{3})[ \-.]?(\d{5})(?!\d)/g;
  const QTY_START_RE = /^[ \t]*(?:[-–—:,][ \t]*)?[(\[]?[ \t]*(?:q'?ty[ \t]*[:=]?[ \t]*)?(?:[x×*][ \t]*)?(\d{1,3})(?:[ \t]*(?:개|ea|pcs?|sets?|units?)(?![A-Za-z])\.?|(?=[ \t]*(?:$|[)\],;\/])))[ \t]*[)\]]?/i;
  const QTY_END_RE = /(?:^|[ \t,(\[])(?:[x×*][ \t]*(\d{1,3})|(\d{1,3})[ \t]*(?:개|ea|pcs?|sets?|units?)(?![A-Za-z])\.?)[ \t]*[)\]]?[ \t]*$/i;
  const NONE_RE = /^(?:-+|x|n\/?a|none|없음|해당\s*없음|무)$/i;

  function cleanDesc(s) {
    return oneLine(s)
      .replace(/^[\s,;\/|•·\-–—]+/, '')
      .replace(/^\d{1,2}[.)]\s+/, '')
      .replace(/[\s,;:\/|\-–—(\[]+$/, '')
      .replace(/^(12\s*nc|p\/?n|part\s*(no\.?|#))(?![a-z])\s*[:=]?\s*/i, '')
      .replace(/[(\[]?\s*(12\s*nc|p\/?n|part\s*(no\.?|#))\s*[:=]?\s*$/i, '')
      .replace(/[\s,;:\/|\-–—(\[]+$/, '')
      .trim();
  }

  /** "FRU, DS HEAD 32 CH 3.0T – 453530335876 1 개" → [{ partNo, desc, qty }] */
  function parseParts(text) {
    const s = cleanText(text);
    if (!s || NONE_RE.test(s)) return [];
    const parts = [];
    let carry = '';
    for (const line of s.split('\n')) {
      const found = [...line.matchAll(NC_RE)];
      if (!found.length) {
        carry = carry ? carry + ' ' + line : line;
        continue;
      }
      if (found.length === 1) {
        const m = found[0];
        const before = line.slice(0, m.index);
        let after = line.slice(m.index + m[0].length);
        let qty = null;
        const q = after.match(QTY_START_RE);
        if (q) {
          qty = parseInt(q[1], 10);
          after = after.slice(q[0].length);
        } else {
          const e = after.match(QTY_END_RE);
          if (e) {
            qty = parseInt(e[1] || e[2], 10);
            after = after.slice(0, e.index);
          }
        }
        parts.push({ partNo: m[1] + m[2] + m[3], desc: cleanDesc([carry, before, after].join(' ')), qty: qty || 1 });
      } else {
        let last = 0;
        found.forEach((m, i) => {
          const desc = cleanDesc((i === 0 ? carry + ' ' : '') + line.slice(last, m.index));
          const end = m.index + m[0].length;
          const q = line.slice(end).match(QTY_START_RE);
          parts.push({ partNo: m[1] + m[2] + m[3], desc, qty: q ? parseInt(q[1], 10) : 1 });
          last = end + (q ? q[0].length : 0);
        });
      }
      carry = '';
    }
    if (!parts.length && carry) {
      const e = carry.match(QTY_END_RE);
      parts.push({
        partNo: '',
        desc: cleanDesc(e ? carry.slice(0, e.index) : carry),
        qty: e ? parseInt(e[1] || e[2], 10) : 1,
      });
    }
    return parts;
  }

  /** "한빛대병원 7 동 1 층 MRI 실" → "한빛대병원 7동 1층 MRI실" */
  function normalizeLocation(s) {
    return oneLine(s)
      .replace(/(\d)\s+(동|층|호|관|병동)(?![가-힣])/g, '$1$2')
      .replace(/([A-Za-z0-9가-힣])\s+실(?=$|[\s(,])/g, '$1실')
      .replace(/\s{2,}/g, ' ')
      .trim();
  }

  /** "한빛대병원 Ingenia 3.0T CX" → "한빛대병원" (장비 모델명 앞까지) */
  function shortHospital(s) {
    const full = oneLine(s);
    const tokens = full.split(' ');
    const out = [];
    for (const tok of tokens) {
      if (/^[A-Za-z0-9]/.test(tok)) break;
      out.push(tok);
    }
    return out.length ? out.join(' ') : full;
  }

  /** "10000001" / "wo10000001" / "WO-10000001" → "WO-10000001" */
  function normalizeWO(s) {
    const v = oneLine(s).toUpperCase().replace(/\s+/g, '');
    const m = v.match(/^(?:WO)?[-_#]?(\d{4,})$/);
    return m ? 'WO-' + m[1] : v;
  }

  const PHONE_RE = /(0\d{1,2})[-.\s]?(\d{3,4})[-.\s]?(\d{4})(?!\d)/;

  function formatPhone(s) {
    const m = oneLine(s).match(PHONE_RE);
    return m ? m[1] + '-' + m[2] + '-' + m[3] : oneLine(s);
  }

  /** "홍길동 010-1234-5678" → { name: "홍길동", phone: "010-1234-5678" } */
  function splitNamePhone(s) {
    const v = oneLine(s);
    const m = v.match(PHONE_RE);
    if (!m) return { name: v, phone: '' };
    const name = (v.slice(0, m.index) + ' ' + v.slice(m.index + m[0].length))
      .replace(/[()\[\]\/,|:]/g, ' ').replace(/\s+/g, ' ').trim();
    return { name, phone: m[1] + '-' + m[2] + '-' + m[3] };
  }

  const keyOf = (s) => oneLine(s).replace(/\s+/g, '').toLowerCase();

  function lookupEngineer(engineers, name) {
    const k = keyOf(name);
    if (!k || !engineers) return {};
    for (const [n, info] of Object.entries(engineers)) {
      if (keyOf(n) === k || (info && info.email && keyOf(info.email) === k)) return Object.assign({ name: n }, info);
    }
    return {};
  }

  function mapDnLevel(dnType, map) {
    const t = oneLine(dnType);
    if (!t) return '';
    const k = t.replace(/\s+/g, '').toUpperCase();
    for (const [from, to] of Object.entries(map || {})) {
      if (from.replace(/\s+/g, '').toUpperCase() === k) return to;
    }
    return t;
  }

  function fillTemplate(tpl, vars) {
    return String(tpl || '')
      .replace(/\{(\w+)\}/g, (m, k) => (vars[k] == null ? '' : String(vars[k])))
      .replace(/[ \t]+/g, ' ')
      .trim();
  }

  function lookupDesc(catalog, partNo, fallback) {
    return (catalog && partNo && catalog[partNo]) || fallback;
  }

  // ---------------------------------------------------------------------------
  // 인식 결과 → 편집 가능한 요청 데이터
  // ---------------------------------------------------------------------------
  function createRequest(parsed, settings) {
    const s = mergeSettings(settings);
    const f = (parsed && parsed.fields) || {};
    const subj = (parsed && parsed.subject) || {};
    const modality = (subj.modality || s.defaultModality || 'MR').toUpperCase();
    const hospital = subj.hospital || shortHospital(f.hospital);
    const eng = splitNamePhone(f.engineer);
    const known = lookupEngineer(s.engineers, eng.name);
    const dnLevel = mapDnLevel(f.dnType, s.dnLevelMap);
    const location = s.normalizeLocation ? normalizeLocation(f.dnLocation) : oneLine(f.dnLocation);
    const orderLevel = fillTemplate(s.orderDnLevel, { modality });
    const orderLocation = location ? location + (s.orderLocationSuffix || '') : '';

    const rows = [];
    for (const p of parseParts(f.dnParts)) {
      rows.push({ type: 'DN', partNo: p.partNo, desc: lookupDesc(s.partCatalog, p.partNo, p.desc), qty: String(p.qty), dnLevel, location });
    }
    for (const p of parseParts(f.orderParts)) {
      rows.push({ type: 'Order', partNo: p.partNo, desc: lookupDesc(s.partCatalog, p.partNo, p.desc), qty: String(p.qty), dnLevel: orderLevel, location: orderLocation });
    }

    return {
      wo: '',
      caseNo: '',
      subject: (parsed && parsed.subjectText) || '',
      senderEmail: '',
      modality,
      hospital,
      engineer: eng.name,
      phone: eng.phone || known.phone || '',
      engineerEmail: known.email || '',
      rows,
      note: cleanText(f.requests),
      expected: { dn: subj.dnCount == null ? null : subj.dnCount, order: subj.orderCount == null ? null : subj.orderCount },
    };
  }

  // ---------------------------------------------------------------------------
  // 출력 (UPS / SCM 팀 DN Request 양식)
  // ---------------------------------------------------------------------------
  const COLUMNS = [
    { key: 'type', title: 'Order/DN', group: 'green' },
    { key: 'partNo', title: 'Part#', group: 'navy' },
    { key: 'desc', title: 'Part Desc.', group: 'navy' },
    { key: 'qty', title: 'Qty', group: 'navy' },
    { key: 'wo', title: 'Work order', group: 'green' },
    { key: 'dnLevel', title: 'DN Level', group: 'green' },
    { key: 'location', title: '보내는곳', group: 'navy', bold: true },
    { key: 'receiver', title: '받는사람', group: 'navy' },
    { key: 'phone', title: '연락처', group: 'navy' },
  ];
  const PALETTE = {
    green: { head: '#548235', body: '#E2EFDA' },
    navy: { head: '#203864', body: '#DDEBF7' },
  };
  // Outlook 메일 편집기(Word)에 붙여 넣어도 모양이 바뀌지 않도록 Word 가 쓰는 방식으로 적는다.
  //  - 글자는 모두 <p class="MsoNormal"><span> 안에 두고 글꼴·크기를 span 에 지정 (Word 의 기본 단락 서식·"표준(웹)" 스타일 대신)
  //  - 한글은 Word 에서 따로 정하는 글꼴(mso-fareast-font-family)까지 맑은 고딕으로 고정 (안 하면 굴림 등으로 바뀜)
  //  - 줄 간격은 1줄(line-height:normal), 단락 간격은 margin 으로 직접 지정
  //  - <o:p></o:p>: 단락 기호에도 같은 글자 크기를 주는 Word 표기 (없으면 메일 기본 크기로 줄 높이가 커짐). 브라우저는 무시
  //  - 머리글 줄바꿈 방지는 nowrap 속성 (Word 는 CSS white-space 를 무시)
  const FONT = "'맑은 고딕','Malgun Gothic',Arial,sans-serif";
  const FONT_KO = "'맑은 고딕'";
  const RUN = 'font-size:10.0pt;font-family:' + FONT + ';mso-ascii-font-family:' + FONT_KO + ';mso-fareast-font-family:' + FONT_KO +
    ';mso-hansi-font-family:' + FONT_KO + ';mso-bidi-font-family:' + FONT_KO + ';';
  const CELL = 'border:1px solid #000000;padding:4px 10px;vertical-align:middle;';

  // 단락 하나: margin = 단락 위·오른쪽·아래·왼쪽 간격, extra = 글자 서식(색·굵게)
  function para(content, margin, center, extra) {
    return '<p class="MsoNormal"' + (center ? ' align="center"' : '') + ' style="margin:' + margin + ';line-height:normal;' +
      (center ? 'text-align:center;' : '') + '"><span style="' + RUN + (extra || '') + '">' + content + '<o:p></o:p></span></p>';
  }

  function splitRecipients(s) {
    const seen = new Set();
    const out = [];
    for (const part of String(s || '').split(/[;\n]+/)) {
      const v = part.trim();
      if (!v || seen.has(v.toLowerCase())) continue;
      seen.add(v.toLowerCase());
      out.push(v);
    }
    return out;
  }

  function renderTableHtml(rows) {
    const head = COLUMNS.map((c) => {
      const bg = PALETTE[c.group].head;
      return '<th bgcolor="' + bg + '" nowrap style="' + CELL + 'background:' + bg + ';white-space:nowrap;">' +
        para(escapeHtml(c.title), '0', true, 'color:#FFFFFF;font-weight:bold;') + '</th>';
    }).join('');
    const body = rows.map((r) =>
      '<tr>' + COLUMNS.map((c) => {
        const bg = PALETTE[c.group].body;
        return '<td bgcolor="' + bg + '" style="' + CELL + 'background:' + bg + ';">' +
          para(escapeHtml(r[c.key]), '0', true, 'color:#000000;' + (c.bold ? 'font-weight:bold;' : '')) + '</td>';
      }).join('') + '</tr>'
    ).join('');
    return '<table class="MsoNormalTable" border="1" cellspacing="0" cellpadding="0" style="border-collapse:collapse;border:1px solid #000000;">' +
      '<tr>' + head + '</tr>' + body + '</table>';
  }

  // ---------------------------------------------------------------------------
  // 주소록: 보낸 적 있는 받는 사람·참조를 기억해 자주 쓴 순서로 다시 넣을 수 있게
  //   book = { "소문자 주소": { addr, to: 받는 사람으로 쓴 횟수, cc: 참조로 쓴 횟수, last: 마지막으로 쓴 날 } }
  // ---------------------------------------------------------------------------
  const toList = (v) => splitRecipients(Array.isArray(v) ? v.join(';') : v);

  function recordAddresses(book, to, cc, day) {
    const out = {};
    for (const k of Object.keys(book || {})) out[k] = Object.assign({}, book[k]);
    const stamp = day || new Date().toISOString().slice(0, 10);
    const add = (list, field) => {
      for (const addr of toList(list)) {
        const k = addr.toLowerCase();
        const e = Object.assign({ addr, to: 0, cc: 0, last: '' }, out[k]);
        e.addr = addr;
        e[field] = (e[field] || 0) + 1;
        e.last = stamp;
        out[k] = e;
      }
    };
    add(to, 'to');
    add(cc, 'cc');
    return out;
  }

  // field('to' | 'cc') 로 많이 쓴 주소부터. exclude 에 이미 있는 주소는 뺌
  function suggestAddresses(book, field, exclude, limit) {
    const skip = new Set(toList(exclude).map((a) => a.toLowerCase()));
    const other = field === 'to' ? 'cc' : 'to';
    const lower = (e) => e.addr.toLowerCase();
    return Object.values(book || {})
      .filter((e) => e && e.addr && !skip.has(lower(e)))
      .sort((a, b) => ((b[field] || 0) - (a[field] || 0)) || ((b[other] || 0) - (a[other] || 0)) ||
        (a.last < b.last ? 1 : a.last > b.last ? -1 : 0) || (lower(a) < lower(b) ? -1 : lower(a) > lower(b) ? 1 : 0))
      .slice(0, limit == null ? 8 : limit)
      .map((e) => e.addr);
  }

  // 지금 받는 사람·참조 → 설정에 저장할 기본값. 보낸 사람·요청 엔지니어 주소는 {senderEmail}·{engineerEmail} 로 되돌린다
  // (둘이 같은 주소면 이전 기본값에 있던 쪽. 주소를 몰라 빠져 있었으면 이전 기본값의 그 자리를 그대로 둔다)
  function recipientsToTemplate(list, engineerEmail, previous, senderEmail) {
    const prev = toList(previous);
    const eng = oneLine(engineerEmail).toLowerCase();
    const pairs = [['{engineerEmail}', eng], ['{senderEmail}', oneLine(senderEmail).toLowerCase() || eng]];
    if (prev.includes('{senderEmail}') && !prev.includes('{engineerEmail}')) pairs.reverse();
    const out = toList(list).map((a) => {
      const hit = pairs.find((p) => p[1] && a.toLowerCase() === p[1]);
      return hit ? hit[0] : a;
    });
    for (const [token, addr] of pairs) {
      const at = prev.indexOf(token);
      if (!addr && at >= 0 && !out.includes(token)) out.splice(Math.min(at, out.length), 0, token);
    }
    return toList(out).join('; ');
  }

  function renderTableText(rows) {
    return [COLUMNS.map((c) => c.title).join('\t')]
      .concat(rows.map((r) => COLUMNS.map((c) => oneLine(r[c.key])).join('\t')))
      .join('\n');
  }

  // 본문 글(여러 줄) → 표 위 줄 / 표 아래 줄. "{표}" 만 있는 줄이 표 자리. 앞뒤 빈 줄은 뺀다
  const BODY_MARK_RE = /^[ \t]*\{(?:표|table)\}[ \t]*$/i;
  function bodyLines(tpl, vars) {
    const before = [];
    const after = [];
    let target = before;
    for (const line of String(tpl || '').split(/\r\n|\r|\n/)) {
      if (target === before && BODY_MARK_RE.test(line)) {
        target = after;
        continue;
      }
      target.push(fillTemplate(line, vars));
    }
    const trim = (a) => {
      while (a.length && !a[0]) a.shift();
      while (a.length && !a[a.length - 1]) a.pop();
      return a;
    };
    return { before: trim(before), after: trim(after) };
  }

  function renderEmail(model, settings) {
    const s = mergeSettings(settings);
    const m = model || {};
    const wo = normalizeWO(m.wo);
    const caseNo = oneLine(m.caseNo);
    const engineerEmail = oneLine(m.engineerEmail);
    const vars = {
      wo, caseNo,
      subject: oneLine(m.subject),
      hospital: oneLine(m.hospital),
      modality: oneLine(m.modality),
      engineer: oneLine(m.engineer),
      engineerEmail,
      senderEmail: oneLine(m.senderEmail) || engineerEmail,
    };
    const subject = fillTemplate(s.subjectTemplate, vars);
    // 표 위 한 줄(예: "MR 800000001")은 MR 번호가 비어 있으면 넣지 않는다
    const heading = !caseNo && /\{caseNo\}/.test(s.headingTemplate || '') ? '' : fillTemplate(s.headingTemplate, vars);
    const body = bodyLines(s.intro, vars);
    const to = splitRecipients(fillTemplate(s.to, vars));
    const cc = splitRecipients(fillTemplate(s.cc, vars));

    const rows = (m.rows || []).map((r) => ({
      type: oneLine(r.type),
      partNo: oneLine(r.partNo).replace(/\s+/g, ''),
      desc: oneLine(r.desc),
      qty: oneLine(r.qty),
      wo,
      dnLevel: oneLine(r.dnLevel),
      location: oneLine(r.location),
      receiver: vars.engineer,
      phone: formatPhone(m.phone),
    }));
    const groups = s.splitTables
      ? [rows.filter((r) => r.type.toUpperCase() !== 'ORDER'), rows.filter((r) => r.type.toUpperCase() === 'ORDER')].filter((g) => g.length)
      : [rows];
    const note = cleanText(m.note);

    // 빈 줄은 &nbsp; 단락. 표 위 마지막 줄 아래, 표 아래 첫 줄 위에만 간격
    const lineHtml = (t, margin) => para(t ? escapeHtml(t) : '&nbsp;', margin);
    let html = '<div style="font-family:' + FONT + ';font-size:10pt;color:#000000;">';
    html += body.before.map((t, i) => lineHtml(t, i === body.before.length - 1 ? '0 0 8px 0' : '0')).join('');
    if (heading) html += para(escapeHtml(heading), '0 0 8px 0');
    html += groups.map(renderTableHtml).join('<br>');
    if (note) html += para('요청사항: ' + escapeHtml(note).replace(/\n/g, '<br>'), '10px 0 0 0');
    html += body.after.map((t, i) => lineHtml(t, i === 0 ? '10px 0 0 0' : '0')).join('');
    html += '</div>';

    const text = body.before.concat(heading ? [heading] : [])
      .concat(groups.map(renderTableText).join('\n\n'))
      .concat(note ? ['', '요청사항: ' + note] : [])
      .concat(body.after.length ? [''].concat(body.after) : [])
      .join('\n');

    return {
      subject, to, cc, heading, html, text, rows,
      warnings: validate(m, { wo, caseNo, rows, to, cc, subject, engineerEmail }),
    };
  }

  function validate(m, r) {
    const w = [];
    const add = (level, msg) => w.push({ level, msg });
    if (!r.wo) add('error', 'Work order 번호가 없습니다. 원본 메일에 없는 값이므로 직접 입력하세요.');
    else if (!/^WO-\d+$/.test(r.wo)) add('warn', 'Work order 형식을 확인하세요: ' + r.wo);
    if (!r.subject) add('warn', '제목이 비어 있습니다. 원본 메일 제목을 1번 칸에 넣거나 설정의 제목 양식을 확인하세요.');
    if (!oneLine(m.hospital)) add('warn', '병원명을 찾지 못했습니다.');
    if (!oneLine(m.engineer)) add('error', 'Engineer(받는사람)를 찾지 못했습니다.');
    if (!oneLine(m.phone)) add('error', '받는사람 연락처가 없습니다. 원본에는 고객 연락처만 있으므로 엔지니어 휴대폰을 입력하거나 설정의 엔지니어 목록에 등록하세요.');
    if (!r.rows.length) add('error', '부품(DN 12NC / Order) 행이 없습니다.');
    r.rows.forEach((row, i) => {
      const n = i + 1 + '행';
      if (!/^\d{12}$/.test(row.partNo)) add('warn', n + ': Part#(12NC)가 12자리 숫자가 아닙니다' + (row.partNo ? ' (' + row.partNo + ')' : '') + '.');
      if (!/^[1-9]\d*$/.test(row.qty)) add('warn', n + ': 수량을 확인하세요.');
      if (!row.location) add('warn', n + ': 보내는곳이 비어 있습니다.');
      if (!row.dnLevel) add('warn', n + ': DN Level 이 비어 있습니다.');
    });
    const exp = m.expected || {};
    const count = (type) => r.rows.filter((x) => x.type.toUpperCase() === type);
    const check = (type, label, n) => {
      if (n == null) return;
      const list = count(type);
      const qty = list.reduce((a, x) => a + (parseInt(x.qty, 10) || 0), 0);
      if (list.length !== n && qty !== n) add('warn', '원본 제목은 ' + label + ' ' + n + '개인데 변환된 ' + label + ' 행은 ' + list.length + '개입니다.');
    };
    check('DN', 'DN', exp.dn);
    check('ORDER', 'Order', exp.order);
    if (!r.to.length) add('warn', '받는 사람(To)이 비어 있습니다. [설정]에서 입력하세요.');
    if (!r.engineerEmail) add('info', '참조(CC)에 넣을 엔지니어 메일이 설정되어 있지 않습니다. (설정 → 엔지니어 목록)');
    return w;
  }

  // ---------------------------------------------------------------------------
  // .eml (X-Unsent: 1 → Outlook 에서 "보내기 전 메일"로 열림)
  // ---------------------------------------------------------------------------
  function base64Utf8(str) {
    const bytes = new TextEncoder().encode(str);
    let bin = '';
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }

  function encodeWords(s) {
    // eslint-disable-next-line no-control-regex
    if (/^[\x20-\x7e]*$/.test(s)) return s;
    const words = [];
    let chunk = '';
    for (const ch of s) {
      if (new TextEncoder().encode(chunk + ch).length > 42) {
        words.push(chunk);
        chunk = '';
      }
      chunk += ch;
    }
    if (chunk) words.push(chunk);
    return words.map((w) => '=?UTF-8?B?' + base64Utf8(w) + '?=').join('\r\n ');
  }

  function formatAddress(entry) {
    const e = entry.trim();
    const angle = e.match(/^(.*)<([^<>@\s]+@[^<>\s]+)>$/);
    if (angle) {
      const name = angle[1].trim().replace(/^"|"$/g, '');
      // 괄호·점 같은 특수문자가 있는 이름은 따옴표로 (예: "Svc.Desk (Team)")
      return name ? encodeWords(/[()<>[\]:;@\\,."]/.test(name) && /^[\x20-\x7e]*$/.test(name) ? '"' + name.replace(/"/g, '') + '"' : name) + ' <' + angle[2] + '>' : angle[2];
    }
    if (/^[^\s@]+@[^\s@]+$/.test(e)) return e;
    // 이름만 있는 경우 (Outlook 이 주소록에서 확인)
    return /^[\x20-\x7e]*$/.test(e) ? '"' + e.replace(/"/g, '') + '"' : encodeWords(e);
  }

  function buildEml(rendered) {
    // xmlns:o: 본문의 <o:p> (Word 단락 표기) 이름공간
    const doc = '<!DOCTYPE html><html xmlns:o="urn:schemas-microsoft-com:office:office"><head><meta charset="utf-8"></head><body>' + rendered.html + '</body></html>';
    const headers = ['X-Unsent: 1'];
    if (rendered.to && rendered.to.length) headers.push('To: ' + rendered.to.map(formatAddress).join(',\r\n '));
    if (rendered.cc && rendered.cc.length) headers.push('Cc: ' + rendered.cc.map(formatAddress).join(',\r\n '));
    headers.push(
      'Subject: ' + encodeWords(rendered.subject || ''),
      'MIME-Version: 1.0',
      'Content-Type: text/html; charset="utf-8"',
      'Content-Transfer-Encoding: base64'
    );
    const body = base64Utf8(doc).replace(/.{1,76}/g, '$&\r\n');
    return headers.join('\r\n') + '\r\n\r\n' + body;
  }

  function emlFileName(rendered) {
    const base = (rendered.subject || 'DN Request').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
    return base + '.eml';
  }

  function buildMailto(rendered) {
    const q = [];
    if (rendered.cc.length) q.push('cc=' + encodeURIComponent(rendered.cc.join(';')));
    q.push('subject=' + encodeURIComponent(rendered.subject));
    return 'mailto:' + encodeURIComponent(rendered.to.join(';')).replace(/%40/g, '@') + '?' + q.join('&');
  }

  return {
    DEFAULT_SETTINGS, SOURCE_FIELDS, MISSING_INFO, COLUMNS,
    mergeSettings, parseEmail, parseRows, htmlToRows, htmlToText, textToRows, parseSubject,
    parseParts, normalizeLocation, shortHospital, normalizeWO, splitNamePhone, formatPhone,
    lookupEngineer, mapDnLevel, fillTemplate, splitRecipients, recordAddresses, suggestAddresses, recipientsToTemplate, cleanSubject, bodyLines,
    createRequest, renderEmail, buildEml, emlFileName, buildMailto, escapeHtml, cleanText,
  };
});
