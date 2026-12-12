/*
 * 테스트 전용: Outlook 매크로(VBA)를 JavaScript 로 옮겨 실행하는 작은 번역기·런타임.
 *
 * Outlook 이 없는 환경에서도 매크로의 로직을 실제로 돌려 보기 위한 것이다.
 * 매크로에서 쓰는 문법만 지원하고, 그 밖의 문법을 만나면 오류를 낸다.
 * 실수하기 쉬운 VBA 동작을 흉내 내서 잡아낸다:
 *   - Option Explicit (선언하지 않은 변수), 중복 선언, 다른 모듈의 Private 참조
 *   - Nothing 의 속성 사용(오류 91), 객체 대입 시 Set 누락(오류 450), Set 에 객체가 아닌 값(오류 424)
 *   - And / Or 는 단락 평가를 하지 않음, If 조건의 형식 불일치(오류 13)
 *   - Mid / InStr 의 1부터 시작하는 위치, 배열 범위(오류 9), Dictionary 키 중복(오류 457)
 *   - Trim 은 공백(스페이스)만 제거, 없는 Dictionary 키를 읽으면 빈 값으로 추가됨
 *   - VBScript.RegExp 가 지원하지 않는 lookbehind 등, \s 는 ASCII 공백만
 *   - 형식이 있는 변수·매개변수의 형 변환 ("" → Long 은 오류 13)
 *   - On Error Resume Next / On Error GoTo 레이블
 */
(function (root, factory) {
  'use strict';
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.VBA = factory();
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // ===========================================================================
  // 런타임 (Empty = undefined, Nothing = null)
  // ===========================================================================
  class VbaError extends Error {
    constructor(number, message) {
      super(message);
      this.number = number;
    }
  }
  const fail = (n, msg) => { throw new VbaError(n, msg); };
  const isObj = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);

  class Dict {
    constructor() { this._m = new Map(); }
    get count() { return this._m.size; }
    add(k, v) {
      if (this._m.has(k)) fail(457, 'This key is already associated with an element of this collection: ' + k);
      this._m.set(k, v);
    }
    exists(k) { return this._m.has(k); }
    item(k) {
      if (!this._m.has(k)) this._m.set(k, undefined);
      return this._m.get(k);
    }
    keys() { return [...this._m.keys()]; }
    items() { return [...this._m.values()]; }
    remove(k) {
      if (!this._m.has(k)) fail(32811, 'Element not found');
      this._m.delete(k);
    }
    removeall() { this._m.clear(); }
    __default(k) { return this.item(k); }
    __set(k, v) { this._m.set(k, v); }
    __each() { return this.keys(); }
  }

  // 컬렉션. base: 첫 항목 번호 (정규식 Matches 는 0, Outlook 컬렉션은 1)
  class Coll {
    constructor(arr, sizeName, base) {
      this._a = arr;
      this._base = base || 0;
      Object.defineProperty(this, sizeName, { get: () => this._a.length, enumerable: true });
    }
    item(i) {
      i = toLong(i) - this._base;
      if (i < 0 || i >= this._a.length) fail(5, 'Invalid procedure call or argument (index ' + (i + this._base) + ')');
      return this._a[i];
    }
    __default(i) { return this.item(i); }
    __each() { return this._a.slice(); }
  }

  // VBScript.RegExp 패턴 → JS. \s 는 VBScript 처럼 ASCII 공백만
  function convertPattern(p) {
    if (/\(\?<[=!]/.test(p)) fail(5017, 'VBScript RegExp does not support lookbehind: ' + p);
    if (/\(\?<[A-Za-z]/.test(p)) fail(5017, 'VBScript RegExp does not support named groups: ' + p);
    if (/\\[pPk]/.test(p)) fail(5017, 'VBScript RegExp does not support \\p / \\k: ' + p);
    let out = '';
    let inClass = false;
    for (let i = 0; i < p.length; i++) {
      const c = p[i];
      if (c === '\\') {
        const n = p[i + 1];
        if (n === undefined) fail(5017, 'Pattern ends with a backslash');
        // VBScript 의 공백 문자는 \t \n \v \f \r 과 스페이스뿐 (JS 의 \s 는 유니코드 공백도 포함)
        if (n === 's') { out += inClass ? '\\t-\\r ' : '[\\t-\\r ]'; i++; continue; }
        if (n === 'S') { out += inClass ? '\\0-\\x08\\x0e-\\x1f!-\\uffff' : '[\\0-\\x08\\x0e-\\x1f!-\\uffff]'; i++; continue; }
        out += c + n;
        i++;
        continue;
      }
      if (c === '[' && !inClass) inClass = true;
      else if (c === ']' && inClass) inClass = false;
      out += c;
    }
    return out;
  }

  class RegExpObj {
    constructor() {
      this.pattern = '';
      this.ignorecase = false;
      this.global = false;
      this.multiline = false;
    }
    _re(g) {
      return new RegExp(convertPattern(toStr(this.pattern)), (this.ignorecase ? 'i' : '') + (this.multiline ? 'm' : '') + (g ? 'g' : ''));
    }
    test(s) { return this._re(false).test(toStr(s)); }
    execute(s) {
      s = toStr(s);
      const re = this._re(true);
      const out = [];
      let m;
      while ((m = re.exec(s))) {
        out.push(new MatchObj(m));
        if (!this.global) break;
        if (m[0] === '') re.lastIndex++;
      }
      return new Coll(out, 'count');
    }
    replace(s, r) { return toStr(s).replace(this._re(this.global), toStr(r)); }
  }

  class MatchObj {
    constructor(m) {
      this.firstindex = m.index;
      this.length = m[0].length;
      this.value = m[0];
      this._subs = m.slice(1);
    }
    submatches(i) {
      const c = new Coll(this._subs, 'count');
      return i === undefined ? c : c.item(i);
    }
    __default() { return this.value; }
  }

  function toStr(v) {
    if (v === undefined) return '';
    if (typeof v === 'string') return v;
    if (typeof v === 'number') return String(v);
    if (typeof v === 'boolean') return v ? 'True' : 'False';
    if (v === null) fail(91, 'Object variable not set (Nothing used as a value)');
    fail(13, 'Type mismatch (object or array used as a string)');
  }
  function toNum(v) {
    if (v === undefined) return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? -1 : 0;
    if (typeof v === 'string' && /^\s*[+-]?(\d+\.?\d*|\.\d+)\s*$/.test(v)) return Number(v);
    fail(13, 'Type mismatch (' + JSON.stringify(v) + ' is not a number)');
  }
  const toLong = (v) => Math.round(toNum(v));
  function toBool(v) {
    if (typeof v === 'boolean') return v;
    if (v === undefined) return false;
    if (typeof v === 'number') return v !== 0;
    if (typeof v === 'string') {
      if (/^true$/i.test(v)) return true;
      if (/^false$/i.test(v)) return false;
      return toNum(v) !== 0;
    }
    fail(13, 'Type mismatch (not a Boolean)');
  }

  const R = {
    VbaError, Dict, Coll,
    init(type) {
      return { string: '', long: 0, integer: 0, double: 0, date: 0, boolean: false, object: null }[type];
    },
    coerce(v, type) {
      switch (type) {
        case 'string': return toStr(v);
        case 'long': case 'integer': return toLong(v);
        case 'double': case 'date': return toNum(v);
        case 'boolean': return toBool(v);
        case 'object':
          if (v === null || isObj(v)) return v;
          return fail(424, 'Object required');
        default: return Array.isArray(v) ? v.slice() : v;
      }
    },
    let(v) {
      if (isObj(v)) fail(450, 'Object assigned without Set');
      return Array.isArray(v) ? v.slice() : v;
    },
    setobj(v) {
      if (v === null || isObj(v)) return v;
      return fail(424, 'Object required (Set with a non-object value)');
    },
    bool: toBool,
    num: toNum,
    str: toStr,
    cmp(op, a, b) {
      if (a === undefined) a = typeof b === 'number' ? 0 : '';
      if (b === undefined) b = typeof a === 'number' ? 0 : '';
      if (typeof a === 'boolean') a = a ? -1 : 0;
      if (typeof b === 'boolean') b = b ? -1 : 0;
      if (a === null || b === null || isObj(a) || isObj(b) || Array.isArray(a) || Array.isArray(b)) {
        fail(13, 'Type mismatch (object compared with ' + op + ', use Is)');
      }
      if (typeof a !== typeof b) {
        if (typeof a === 'number') b = toNum(b);
        else a = toNum(a);
      }
      switch (op) {
        case '=': return a === b;
        case '<>': return a !== b;
        case '<': return a < b;
        case '>': return a > b;
        case '<=': return a <= b;
        case '>=': return a >= b;
      }
      return fail(5, 'bad operator ' + op);
    },
    is(a, b) {
      if (!(a === null || isObj(a)) || !(b === null || isObj(b))) fail(424, 'Object required (Is)');
      return a === b;
    },
    cat: (a, b) => toStr(a) + toStr(b),
    add(a, b) {
      if (typeof a === 'string' || typeof b === 'string') fail(13, 'Use & to join strings (+ with a string)');
      return toNum(a) + toNum(b);
    },
    sub: (a, b) => toNum(a) - toNum(b),
    mul: (a, b) => toNum(a) * toNum(b),
    div: (a, b) => toNum(a) / toNum(b),
    mod: (a, b) => toLong(a) % toLong(b),
    neg: (a) => -toNum(a),
    and(a, b) {
      if (typeof a === 'boolean' && typeof b === 'boolean') return a && b;
      return toLong(a) & toLong(b);
    },
    or(a, b) {
      if (typeof a === 'boolean' && typeof b === 'boolean') return a || b;
      return toLong(a) | toLong(b);
    },
    not(a) { return typeof a === 'boolean' ? !a : ~toLong(a); },
    call(t, args) {
      if (Array.isArray(t)) {
        if (args.length !== 1) fail(9, 'Subscript out of range');
        const i = toLong(args[0]);
        if (i < 0 || i >= t.length) fail(9, 'Subscript out of range (' + i + ')');
        return t[i];
      }
      if (t === null) fail(91, 'Object variable not set');
      if (isObj(t) && typeof t.__default === 'function') return t.__default(...args);
      return fail(13, 'Type mismatch (value is not indexable)');
    },
    get(o, name) {
      R.checkObj(o, name);
      if (!(name in o)) fail(438, "Object doesn't support this property or method: " + name);
      const v = o[name];
      return typeof v === 'function' ? v.call(o) : v;
    },
    invoke(o, name, args) {
      R.checkObj(o, name);
      if (!(name in o)) fail(438, "Object doesn't support this property or method: " + name);
      const v = o[name];
      if (typeof v === 'function') return v.apply(o, args);
      return args.length ? R.call(v, args) : v;
    },
    setprop(o, name, v, isSet) {
      R.checkObj(o, name);
      v = isSet ? R.setobj(v) : R.let(v);
      if (!(name in o)) fail(438, "Object doesn't support this property or method: " + name);
      o[name] = v;
    },
    setindex(t, args, v, isSet) {
      v = isSet ? R.setobj(v) : R.let(v);
      if (Array.isArray(t)) {
        const i = toLong(args[0]);
        if (args.length !== 1 || i < 0 || i >= t.length) fail(9, 'Subscript out of range');
        t[i] = v;
        return;
      }
      if (t instanceof Dict) {
        t.__set(args[0], v);
        return;
      }
      if (t === null) fail(91, 'Object variable not set');
      fail(13, 'Type mismatch (cannot assign by index)');
    },
    checkObj(o, name) {
      if (o === null || o === undefined) fail(91, 'Object variable not set (.' + name + ')');
      if (!isObj(o)) fail(424, 'Object required (.' + name + ')');
    },
    each(x) {
      if (Array.isArray(x)) return x.slice();
      if (x === null) fail(91, 'Object variable not set (For Each)');
      if (isObj(x) && typeof x.__each === 'function') return x.__each();
      if (isObj(x) && typeof x[Symbol.iterator] === 'function') return [...x];
      return fail(451, 'Object not a collection (For Each)');
    },
    redim(lo, hi) {
      if (toLong(lo) !== 0) fail(5, 'Only 0-based ReDim is supported');
      return new Array(toLong(hi) + 1).fill(undefined);
    },
    arity(name, n, req, total) {
      if (n < req || n > total) fail(450, 'Wrong number of arguments: ' + name + ' (' + n + ')');
    },
  };

  // ===========================================================================
  // 번역기
  // ===========================================================================
  const KEYWORDS = new Set(('if then elseif else end for each in to next do loop while exit function sub dim redim preserve ' +
    'set call as byval byref optional private public const option explicit on error resume goto and or not is mod ' +
    'true false nothing empty me new with select case step withevents attribute').split(' '));

  const BUILTIN_FUNCS = new Set(('mid left right len instr instrrev replace split join trim ltrim rtrim lcase ucase chrw ascw ' +
    'cstr clng cbool ubound lbound array isarray createobject now msgbox inputbox savesetting getsetting').split(' '));
  const ZERO_ARG_BUILTINS = new Set(['now']);
  const BUILTIN_CONSTS = {
    vbcrlf: '"\\r\\n"', vbcr: '"\\r"', vblf: '"\\n"', vbtab: '"\\t"', vbnullstring: '""',
    vbbinarycompare: '0', vbtextcompare: '1',
    vbokonly: '0', vbyesno: '4', vbcritical: '16', vbquestion: '32', vbexclamation: '48', vbinformation: '64',
    vbdefaultbutton2: '256', vbok: '1', vbcancel: '2', vbyes: '6', vbno: '7',
  };
  const HOST_OBJECTS = new Set(['application', 'debug', 'err']);

  class CompileError extends Error {}

  function stripComment(line, where) {
    let inStr = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (c === '"') inStr = !inStr;
      else if (c === "'" && !inStr) return line.slice(0, i).replace(/\s+$/, '');
    }
    if (inStr) throw new CompileError(where + ': unterminated string');
    return line.replace(/\s+$/, '');
  }

  function logicalLines(src, file) {
    const raw = src.replace(/\r\n?/g, '\n').split('\n');
    const out = [];
    let buf = '';
    let start = 0;
    raw.forEach((line, idx) => {
      const where = file + ':' + (idx + 1);
      const code = stripComment(line, where);
      if (!buf) start = idx + 1;
      if (/\s_$/.test(code)) {
        buf += code.slice(0, -1) + ' ';
        return;
      }
      buf += code;
      const text = buf.trim();
      buf = '';
      if (text && !/^Attribute\s/i.test(text)) out.push({ text, where: file + ':' + start });
    });
    return out;
  }

  function tokenize(text, where) {
    const toks = [];
    let i = 0;
    while (i < text.length) {
      const c = text[i];
      if (c === ' ' || c === '\t') { i++; continue; }
      if (c === '"') {
        let s = '';
        i++;
        for (;;) {
          if (i >= text.length) throw new CompileError(where + ': unterminated string');
          if (text[i] === '"') {
            if (text[i + 1] === '"') { s += '"'; i += 2; continue; }
            i++;
            break;
          }
          s += text[i++];
        }
        toks.push({ t: 'str', v: s });
        continue;
      }
      if (c === '&' && /[hH]/.test(text[i + 1] || '') && /[0-9A-Fa-f]/.test(text[i + 2] || '')) {
        let j = i + 2;
        while (j < text.length && /[0-9A-Fa-f]/.test(text[j])) j++;
        toks.push({ t: 'num', v: parseInt(text.slice(i + 2, j), 16) });
        i = j;
        continue;
      }
      if (/[0-9]/.test(c)) {
        let j = i;
        while (j < text.length && /[0-9.]/.test(text[j])) j++;
        toks.push({ t: 'num', v: Number(text.slice(i, j)) });
        i = j;
        continue;
      }
      if (/[A-Za-z_]/.test(c)) {
        let j = i;
        while (j < text.length && /[A-Za-z0-9_]/.test(text[j])) j++;
        const v = text.slice(i, j);
        if (text[j] === '$') throw new CompileError(where + ': type-suffix functions ($) are not supported: ' + v);
        toks.push({ t: 'id', v, lc: v.toLowerCase() });
        i = j;
        continue;
      }
      const two = text.slice(i, i + 2);
      if (two === '<>' || two === '<=' || two === '>=') { toks.push({ t: 'op', v: two }); i += 2; continue; }
      if ('=<>&+-*/\\(),.:'.includes(c)) { toks.push({ t: 'op', v: c }); i++; continue; }
      throw new CompileError(where + ': unexpected character ' + JSON.stringify(c));
    }
    return toks;
  }

  const isKw = (tok, kw) => !!tok && tok.t === 'id' && tok.lc === kw;
  const isOp = (tok, op) => !!tok && tok.t === 'op' && tok.v === op;

  // "As Type" → 형식 이름 (없으면 variant)
  function typeName(tok) {
    const t = tok ? tok.lc : 'variant';
    if (['string', 'long', 'integer', 'double', 'date', 'boolean', 'object', 'variant'].includes(t)) return t;
    return 'object';
  }

  class Program {
    constructor(overrides) {
      this.symbols = new Map(); // lc → { kind: 'const'|'var'|'proc', module, private, ... }
      this.procs = [];
      this.globals = [];
      this.overrides = overrides || {};
    }

    addSymbol(lc, sym, where) {
      if (KEYWORDS.has(lc)) throw new CompileError(where + ': reserved word used as a name: ' + lc);
      if (this.symbols.has(lc)) throw new CompileError(where + ': duplicate declaration: ' + lc);
      this.symbols.set(lc, sym);
    }

    parseModule(src, file) {
      const lines = logicalLines(src, file);
      for (let i = 0; i < lines.length; i++) {
        const { text, where } = lines[i];
        const toks = tokenize(text, where);
        let k = 0;
        let isPrivate = false;
        if (isKw(toks[0], 'option')) continue;
        if (isKw(toks[k], 'private') || isKw(toks[k], 'public')) { isPrivate = toks[k].lc === 'private'; k++; }
        if (isKw(toks[k], 'const')) {
          const name = toks[k + 1];
          let j = k + 2;
          let type = 'variant';
          if (isKw(toks[j], 'as')) { type = typeName(toks[j + 1]); j += 2; }
          if (!isOp(toks[j], '=')) throw new CompileError(where + ': Const needs a value');
          this.addSymbol(name.lc, { kind: 'const', module: file, private: isPrivate, type }, where);
          this.globals.push({ name: name.lc, type, tokens: toks.slice(j + 1), where, module: file });
          continue;
        }
        if (isKw(toks[k], 'function') || isKw(toks[k], 'sub')) {
          const body = [];
          const endKw = toks[k].lc;
          let j = i + 1;
          for (; j < lines.length; j++) {
            if (new RegExp('^end\\s+' + endKw + '$', 'i').test(lines[j].text)) break;
            body.push(lines[j]);
          }
          if (j >= lines.length) throw new CompileError(where + ': missing End ' + endKw);
          const proc = this.parseSignature(toks.slice(k), where, file, isPrivate);
          proc.body = body;
          this.addSymbol(proc.name, Object.assign({ kind: 'proc' }, proc), where);
          this.procs.push(proc);
          i = j;
          continue;
        }
        if (isKw(toks[0], 'dim') || (k > 0 && toks[k] && toks[k].t === 'id')) {
          // 모듈 수준 변수
          const start = isKw(toks[0], 'dim') ? 1 : k;
          const name = toks[start];
          const type = isKw(toks[start + 1], 'as') ? typeName(toks[start + 2]) : 'variant';
          this.addSymbol(name.lc, { kind: 'var', module: file, private: isPrivate, type }, where);
          this.globals.push({ name: name.lc, type, tokens: null, where, module: file });
          continue;
        }
        throw new CompileError(where + ': unsupported module-level statement: ' + text);
      }
    }

    parseSignature(toks, where, file, isPrivate) {
      const isFunction = toks[0].lc === 'function';
      const name = toks[1].lc;
      if (!isOp(toks[2], '(')) throw new CompileError(where + ': expected (');
      let j = 3;
      const params = [];
      while (!isOp(toks[j], ')')) {
        const p = { optional: false, byref: true, explicit: false, type: 'variant', def: null };
        if (isKw(toks[j], 'optional')) { p.optional = true; j++; }
        if (isKw(toks[j], 'byval')) { p.byref = false; p.explicit = true; j++; }
        else if (isKw(toks[j], 'byref')) { p.byref = true; p.explicit = true; j++; }
        if (!p.explicit) throw new CompileError(where + ': write ByVal or ByRef explicitly for ' + toks[j].v + ' (VBA default is ByRef)');
        p.name = toks[j].lc;
        j++;
        if (isKw(toks[j], 'as')) { p.type = typeName(toks[j + 1]); j += 2; }
        if (isOp(toks[j], '=')) {
          const defToks = [];
          j++;
          while (!isOp(toks[j], ',') && !isOp(toks[j], ')')) defToks.push(toks[j++]);
          p.defTokens = defToks;
        }
        if (p.optional && !p.defTokens) throw new CompileError(where + ': Optional parameter needs a default here');
        params.push(p);
        if (isOp(toks[j], ',')) j++;
      }
      j++;
      let returnType = 'variant';
      if (isKw(toks[j], 'as')) returnType = typeName(toks[j + 1]);
      return { name, isFunction, params, returnType, where, module: file, private: isPrivate };
    }

    compile() {
      let code = '"use strict";\nconst P = {};\n';
      for (const g of this.globals) {
        if (g.tokens) {
          const ctx = { program: this, module: g.module, locals: new Map(), where: g.where, proc: null };
          const expr = new ExprParser(g.tokens, ctx).fullExpr();
          code += `var $_${g.name} = $R.coerce(Object.prototype.hasOwnProperty.call($ov, ${JSON.stringify(g.name)}) ? $ov[${JSON.stringify(g.name)}] : (${expr}), ${JSON.stringify(g.type)});\n`;
        } else {
          code += `var $_${g.name} = $R.init(${JSON.stringify(g.type)});\n`;
        }
      }
      for (const p of this.procs) code += new ProcCompiler(this, p).compile() + '\n';
      code += 'return P;';
      return code;
    }
  }

  class ExprParser {
    constructor(toks, ctx) {
      this.t = toks;
      this.i = 0;
      this.ctx = ctx;
    }
    err(msg) { throw new CompileError(this.ctx.where + ': ' + msg); }
    peek(o) { return this.t[this.i + (o || 0)]; }
    next() { return this.t[this.i++]; }
    atEnd() { return this.i >= this.t.length; }
    fullExpr() {
      const e = this.expr();
      if (!this.atEnd()) this.err('unexpected ' + JSON.stringify(this.peek().v));
      return e;
    }
    expr() { return this.or(); }
    or() {
      let l = this.and();
      while (isKw(this.peek(), 'or')) { this.next(); l = `$R.or(${l}, ${this.and()})`; }
      return l;
    }
    and() {
      let l = this.not();
      while (isKw(this.peek(), 'and')) { this.next(); l = `$R.and(${l}, ${this.not()})`; }
      return l;
    }
    not() {
      if (isKw(this.peek(), 'not')) { this.next(); return `$R.not(${this.not()})`; }
      return this.cmp();
    }
    cmp() {
      let l = this.cat();
      for (;;) {
        const t = this.peek();
        if (t && t.t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(t.v)) {
          this.next();
          l = `$R.cmp(${JSON.stringify(t.v)}, ${l}, ${this.cat()})`;
        } else if (isKw(t, 'is')) {
          this.next();
          l = `$R.is(${l}, ${this.cat()})`;
        } else return l;
      }
    }
    cat() {
      let l = this.add();
      while (isOp(this.peek(), '&')) { this.next(); l = `$R.cat(${l}, ${this.add()})`; }
      return l;
    }
    add() {
      let l = this.mul();
      for (;;) {
        if (isOp(this.peek(), '+')) { this.next(); l = `$R.add(${l}, ${this.mul()})`; }
        else if (isOp(this.peek(), '-')) { this.next(); l = `$R.sub(${l}, ${this.mul()})`; }
        else return l;
      }
    }
    mul() {
      let l = this.unary();
      for (;;) {
        if (isOp(this.peek(), '*')) { this.next(); l = `$R.mul(${l}, ${this.unary()})`; }
        else if (isOp(this.peek(), '/')) { this.next(); l = `$R.div(${l}, ${this.unary()})`; }
        else if (isKw(this.peek(), 'mod')) { this.next(); l = `$R.mod(${l}, ${this.unary()})`; }
        else return l;
      }
    }
    unary() {
      if (isOp(this.peek(), '-')) { this.next(); return `$R.neg(${this.unary()})`; }
      return this.postfix().code;
    }
    args() {
      if (!isOp(this.next(), '(')) this.err('expected (');
      const out = [];
      if (isOp(this.peek(), ')')) { this.next(); return out; }
      for (;;) {
        if (isOp(this.peek(), ',')) this.err('omitted arguments are not supported');
        out.push(this.expr());
        const t = this.next();
        if (isOp(t, ')')) return out;
        if (!isOp(t, ',')) this.err('expected , or )');
      }
    }
    argList() {
      const out = [];
      if (this.atEnd()) return out;
      for (;;) {
        out.push(this.expr());
        if (this.atEnd()) return out;
        if (!isOp(this.next(), ',')) this.err('expected ,');
      }
    }
    postfix(lvalue) {
      let cur = this.primary(lvalue);
      for (;;) {
        const t = this.peek();
        if (isOp(t, '.')) {
          this.next();
          const name = this.next();
          if (!name || name.t !== 'id') this.err('expected a member name');
          if (isOp(this.peek(), '(')) {
            const a = this.args();
            cur = { code: `$R.invoke(${cur.code}, ${JSON.stringify(name.lc)}, [${a.join(', ')}])`, member: { base: cur.code, name: name.lc, args: a } };
          } else {
            cur = { code: `$R.get(${cur.code}, ${JSON.stringify(name.lc)})`, member: { base: cur.code, name: name.lc, args: null } };
          }
        } else if (isOp(t, '(') && cur.indexable) {
          const a = this.args();
          cur = { code: `$R.call(${cur.code}, [${a.join(', ')}])`, index: { base: cur.code, args: a }, indexable: true };
        } else {
          return cur;
        }
        cur.indexable = true;
      }
    }
    primary(lvalue) {
      const t = this.next();
      if (!t) this.err('unexpected end of expression');
      if (t.t === 'num') return { code: String(t.v) };
      if (t.t === 'str') return { code: JSON.stringify(t.v) };
      if (isOp(t, '(')) {
        const e = this.expr();
        if (!isOp(this.next(), ')')) this.err('expected )');
        return { code: `(${e})` };
      }
      if (t.t !== 'id') this.err('unexpected ' + JSON.stringify(t.v));
      switch (t.lc) {
        case 'true': return { code: 'true' };
        case 'false': return { code: 'false' };
        case 'nothing': return { code: 'null' };
        case 'empty': return { code: 'undefined' };
      }
      if (KEYWORDS.has(t.lc)) this.err('unexpected keyword ' + t.v);
      return this.ident(t, lvalue);
    }
    ident(t, lvalue) {
      const ctx = this.ctx;
      const lc = t.lc;
      const local = ctx.locals.get(lc);
      if (local) {
        const code = local.byref ? `$_${lc}.v` : `$_${lc}`;
        return { code, variable: { name: lc, type: local.type, byref: local.byref }, indexable: true };
      }
      if (ctx.proc && lc === ctx.proc.name && lvalue) return { code: '$ret', retval: true };
      const sym = ctx.program.symbols.get(lc);
      if (sym) {
        if (sym.private && sym.module !== ctx.module) this.err(`${t.v} is Private in ${sym.module}`);
        if (sym.kind === 'const') return { code: `$_${lc}`, constant: true, indexable: true };
        if (sym.kind === 'var') return { code: `$_${lc}`, variable: { name: lc, type: sym.type }, indexable: true };
        if (sym.kind === 'proc') {
          const a = isOp(this.peek(), '(') ? this.args() : [];
          return { code: this.procCall(sym, a), indexable: true, proc: sym };
        }
      }
      if (BUILTIN_CONSTS[lc] !== undefined) return { code: BUILTIN_CONSTS[lc] };
      if (BUILTIN_FUNCS.has(lc)) {
        if (isOp(this.peek(), '(')) return { code: `B.${lc}(${this.args().join(', ')})`, indexable: true };
        if (ZERO_ARG_BUILTINS.has(lc)) return { code: `B.${lc}()` };
        this.err(`${t.v} needs arguments`);
      }
      if (HOST_OBJECTS.has(lc)) return { code: `H.${lc}`, indexable: true };
      return this.err('Variable not defined: ' + t.v);
    }
    procCall(sym, a) {
      const req = sym.params.filter((p) => !p.optional).length;
      if (a.length < req || a.length > sym.params.length) this.err(`wrong number of arguments for ${sym.name}: ${a.length}`);
      sym.params.forEach((p, i) => {
        if (p.byref && i < a.length) this.err(`ByRef parameter ${p.name} of ${sym.name} cannot be passed in this test runtime`);
      });
      return `P.${sym.name}(${a.join(', ')})`;
    }
  }

  class ProcCompiler {
    constructor(program, proc) {
      this.program = program;
      this.proc = proc;
      this.locals = new Map();
      for (const p of proc.params) {
        if (this.locals.has(p.name)) throw new CompileError(proc.where + ': duplicate parameter ' + p.name);
        this.locals.set(p.name, { type: p.type, byref: p.byref });
      }
      this.out = [];
      this.blocks = [];
      this.resume = false;
      this.errLabel = null;
      this.inHandler = false;
      this.loopId = 0;
    }
    ctx(where) {
      return { program: this.program, module: this.proc.module, locals: this.locals, where, proc: this.proc };
    }
    expr(toks, where) { return new ExprParser(toks, this.ctx(where)).fullExpr(); }
    emit(s) { this.out.push(s); }
    wrap(code) { return this.resume ? `try { ${code} } catch ($e) { $R.seterr($e); }` : code; }
    cond(toks, where) {
      const c = this.expr(toks, where);
      return this.resume ? `$R.tryCond(() => ${c})` : `$R.bool(${c})`;
    }

    compile() {
      const p = this.proc;
      for (const line of p.body) this.line(line);
      if (this.blocks.length) throw new CompileError(p.where + ': unclosed block ' + this.blocks[this.blocks.length - 1].kind + ' in ' + p.name);
      if (this.errLabel && !this.inHandler) throw new CompileError(p.where + ': error label ' + this.errLabel + ' not found');
      const req = p.params.filter((x) => !x.optional).length;
      const head = [`P.${p.name} = function (...$a) {`, `$R.arity(${JSON.stringify(p.name)}, $a.length, ${req}, ${p.params.length});`];
      p.params.forEach((x, i) => {
        if (x.byref) {
          head.push(`var $_${x.name} = $a[${i}];`);
          head.push(`if (!$_${x.name} || typeof $_${x.name} !== 'object' || !('v' in $_${x.name})) throw new Error('ByRef ${x.name}: pass { v: value }');`);
        } else {
          const def = x.defTokens ? this.expr(x.defTokens, p.where) : 'undefined';
          head.push(`var $_${x.name} = $R.coerce($a[${i}] === undefined ? ${def} : $a[${i}], ${JSON.stringify(x.type)});`);
        }
      });
      for (const [name, info] of this.locals) {
        if (info.isLocal) head.push(`var $_${name} = $R.init(${JSON.stringify(info.type)});`);
      }
      const rt = JSON.stringify(p.returnType);
      head.push(p.isFunction ? `var $ret = $R.init(${rt}); const $fin = () => $R.coerce($ret, ${rt});` : 'const $fin = () => undefined;');
      const tail = this.errLabel ? ['}'] : [];
      return head.concat(this.out, tail, ['return $fin();', '};']).join('\n');
    }

    line({ text, where }) {
      const label = text.match(/^([A-Za-z_]\w*):$/);
      if (label) {
        if (!this.errLabel || label[1].toLowerCase() !== this.errLabel) throw new CompileError(where + ': only an On Error GoTo label is supported');
        if (this.blocks.length) throw new CompileError(where + ': error label inside a block');
        this.emit('} catch ($e) { $R.seterr($e);');
        this.inHandler = true;
        this.resume = false;
        return;
      }
      if (/:/.test(text.replace(/"([^"]|"")*"/g, ''))) throw new CompileError(where + ': multiple statements on one line (:) are not supported');
      const toks = tokenize(text, where);
      const kw = toks[0].t === 'id' ? toks[0].lc : '';
      if (kw === 'if') return this.ifLine(toks, where);
      if (kw === 'elseif') {
        this.expectBlock('if', where);
        const thenAt = this.findThen(toks, where);
        if (thenAt !== toks.length - 1) throw new CompileError(where + ': ElseIf must end with Then');
        return this.emit(`} else if (${this.cond(toks.slice(1, thenAt), where)}) {`);
      }
      if (kw === 'else' && toks.length === 1) { this.expectBlock('if', where); return this.emit('} else {'); }
      if (kw === 'end') {
        if (isKw(toks[1], 'if') && toks.length === 2) { this.pop('if', where); return this.emit('}'); }
        throw new CompileError(where + ': unexpected ' + text);
      }
      if (kw === 'for') return this.forLine(toks, where);
      if (kw === 'next') {
        const b = this.pop('for', where);
        return this.emit(b.close);
      }
      if (kw === 'do') {
        if (!isKw(toks[1], 'while')) throw new CompileError(where + ': only Do While is supported');
        this.blocks.push({ kind: 'do', where });
        return this.emit(`while (${this.cond(toks.slice(2), where)}) {`);
      }
      if (kw === 'loop') { this.pop('do', where); return this.emit('}'); }
      if (kw === 'dim') return this.dim(toks, where);
      if (kw === 'on') return this.onError(toks, where);
      return this.emit(this.simple(toks, where));
    }

    findThen(toks, where) {
      const i = toks.findIndex((t) => isKw(t, 'then'));
      if (i < 0) throw new CompileError(where + ': If without Then');
      return i;
    }
    ifLine(toks, where) {
      const thenAt = this.findThen(toks, where);
      const cond = this.cond(toks.slice(1, thenAt), where);
      const rest = toks.slice(thenAt + 1);
      if (!rest.length) {
        this.blocks.push({ kind: 'if', where });
        return this.emit(`if (${cond}) {`);
      }
      if (rest.some((t) => isKw(t, 'else'))) throw new CompileError(where + ': single-line If ... Else is not supported');
      return this.emit(`if (${cond}) { ${this.simple(rest, where)} }`);
    }
    forLine(toks, where) {
      const id = ++this.loopId;
      if (isKw(toks[1], 'each')) {
        const v = toks[2].lc;
        if (!isKw(toks[3], 'in')) throw new CompileError(where + ': expected In');
        const info = this.locals.get(v);
        if (!info) throw new CompileError(where + ': Variable not defined: ' + v);
        const coll = this.expr(toks.slice(4), where);
        this.blocks.push({ kind: 'for', where, close: '}' });
        return this.emit(`for (const $it${id} of $R.each(${coll})) { $_${v} = $R.coerce($it${id}, ${JSON.stringify(info.type)});`);
      }
      const v = toks[1].lc;
      const info = this.locals.get(v);
      if (!info) throw new CompileError(where + ': Variable not defined: ' + v);
      if (!isOp(toks[2], '=')) throw new CompileError(where + ': expected =');
      const toAt = toks.findIndex((t) => isKw(t, 'to'));
      if (toks.some((t) => isKw(t, 'step'))) throw new CompileError(where + ': Step is not supported');
      const from = this.expr(toks.slice(3, toAt), where);
      const to = this.expr(toks.slice(toAt + 1), where);
      this.blocks.push({ kind: 'for', where, close: '}}' });
      return this.emit(`{ const $hi${id} = $R.num(${to}); for ($_${v} = $R.coerce(${from}, ${JSON.stringify(info.type)}); $_${v} <= $hi${id}; $_${v} = $_${v} + 1) {`);
    }
    expectBlock(kind, where) {
      const b = this.blocks[this.blocks.length - 1];
      if (!b || b.kind !== kind) throw new CompileError(where + ': unexpected statement outside ' + kind);
    }
    pop(kind, where) {
      const b = this.blocks.pop();
      if (!b || b.kind !== kind) throw new CompileError(where + ': block mismatch, expected end of ' + kind);
      return b;
    }
    dim(toks, where) {
      let j = 1;
      while (j < toks.length) {
        const name = toks[j];
        if (!name || name.t !== 'id') throw new CompileError(where + ': bad Dim');
        if (KEYWORDS.has(name.lc)) throw new CompileError(where + ': reserved word used as a name: ' + name.v);
        j++;
        if (isOp(toks[j], '(')) {
          if (!isOp(toks[j + 1], ')')) throw new CompileError(where + ': fixed-size arrays are not supported');
          j += 2;
        }
        let type = 'variant';
        if (isKw(toks[j], 'as')) {
          if (isKw(toks[j + 1], 'new')) throw new CompileError(where + ': As New is not supported');
          type = typeName(toks[j + 1]);
          j += 2;
        }
        if (this.locals.has(name.lc)) throw new CompileError(where + ': Duplicate declaration in current scope: ' + name.v);
        const sym = this.program.symbols.get(name.lc);
        if (sym && sym.kind === 'proc') throw new CompileError(where + ': local variable hides procedure ' + name.v);
        this.locals.set(name.lc, { type, isLocal: true });
        if (j < toks.length) {
          if (!isOp(toks[j], ',')) throw new CompileError(where + ': expected , in Dim');
          j++;
        }
      }
    }
    onError(toks, where) {
      const words = toks.map((t) => t.lc || t.v).join(' ');
      this.emit('$R.clearerr();'); // VBA: On Error 문은 Err 를 지운다
      if (words === 'on error resume next') { this.resume = true; return; }
      if (words === 'on error goto 0') { this.resume = false; return; }
      const m = words.match(/^on error goto ([a-z_]\w*)$/);
      if (m) {
        if (this.errLabel || this.blocks.length) throw new CompileError(where + ': only one top-level On Error GoTo label is supported');
        this.errLabel = m[1];
        this.emit('try {');
        return;
      }
      throw new CompileError(where + ': unsupported ' + words);
    }

    simple(toks, where) {
      const kw = toks[0].t === 'id' ? toks[0].lc : '';
      if (kw === 'exit') {
        const what = toks[1] && toks[1].lc;
        if (what === 'for' || what === 'do') {
          if (!this.blocks.some((b) => b.kind === (what === 'do' ? 'do' : 'for'))) throw new CompileError(where + ': Exit ' + what + ' outside a loop');
          return 'break;';
        }
        if (what === 'function' && this.proc.isFunction) return 'return $fin();';
        if (what === 'sub' && !this.proc.isFunction) return 'return $fin();';
        throw new CompileError(where + ': bad Exit');
      }
      if (kw === 'redim') {
        if (isKw(toks[1], 'preserve')) throw new CompileError(where + ': ReDim Preserve is not supported');
        const name = toks[1].lc;
        if (!this.locals.has(name)) throw new CompileError(where + ': Variable not defined: ' + name);
        if (!isOp(toks[2], '(') || !isOp(toks[toks.length - 1], ')')) throw new CompileError(where + ': bad ReDim');
        const inner = toks.slice(3, -1);
        const toAt = inner.findIndex((t) => isKw(t, 'to'));
        const lo = toAt < 0 ? '0' : this.expr(inner.slice(0, toAt), where);
        const hi = this.expr(toAt < 0 ? inner : inner.slice(toAt + 1), where);
        return this.wrap(`$_${name} = $R.redim(${lo}, ${hi});`);
      }
      if (kw === 'call') {
        const p = new ExprParser(toks.slice(1), this.ctx(where));
        const target = p.postfix();
        if (!p.atEnd()) p.err('unexpected tokens after Call');
        return this.wrap(target.code + ';');
      }
      let isSet = false;
      let body = toks;
      if (kw === 'set') { isSet = true; body = toks.slice(1); }

      // 함수 이름 = 값  (반환값)
      if (body[0].t === 'id' && body[0].lc === this.proc.name && isOp(body[1], '=')) {
        if (!this.proc.isFunction) throw new CompileError(where + ': cannot assign to Sub name');
        const rhs = this.expr(body.slice(2), where);
        return this.wrap(`$ret = ${isSet ? `$R.setobj(${rhs})` : `$R.let(${rhs})`};`);
      }

      // Sub/함수 호출문: Name a, b  /  Name(a)
      const head = body[0];
      if (!isSet && head.t === 'id' && !isOp(body[1], '=') && !isOp(body[1], '.')) {
        const sym = this.program.symbols.get(head.lc);
        const isProc = sym && sym.kind === 'proc' && !this.locals.has(head.lc);
        const isBuiltin = !sym && !this.locals.has(head.lc) && BUILTIN_FUNCS.has(head.lc);
        if (isProc || isBuiltin) {
          const p = new ExprParser(body.slice(1), this.ctx(where));
          let args;
          if (isOp(body[1], '(') && this.closesAtEnd(body, 1)) {
            args = p.args();
            if (args.length >= 2) p.err(`calling ${head.v} with parentheses needs Call (or remove the parentheses)`);
          } else {
            args = p.argList();
          }
          if (isProc && sym.private && sym.module !== this.proc.module) p.err(`${head.v} is Private in ${sym.module}`);
          const code = isProc ? new ExprParser([], this.ctx(where)).procCall(sym, args) : `B.${head.lc}(${args.join(', ')})`;
          return this.wrap(code + ';');
        }
      }

      const p = new ExprParser(body, this.ctx(where));
      const target = p.postfix(true);
      if (isOp(p.peek(), '=')) {
        p.next();
        const rhs = p.expr();
        if (!p.atEnd()) p.err('unexpected ' + JSON.stringify(p.peek().v));
        return this.wrap(this.assign(target, rhs, isSet, where) + ';');
      }
      if (isSet) p.err('Set needs =');
      // obj.Method a, b  /  obj.Method
      if (target.member) {
        const args = target.member.args || p.argList();
        if (!p.atEnd()) p.err('unexpected tokens');
        return this.wrap(`$R.invoke(${target.member.base}, ${JSON.stringify(target.member.name)}, [${args.join(', ')}]);`);
      }
      return p.err('not a statement: ' + body.map((t) => t.v).join(' '));
    }

    closesAtEnd(toks, openAt) {
      let depth = 0;
      for (let i = openAt; i < toks.length; i++) {
        if (isOp(toks[i], '(')) depth++;
        if (isOp(toks[i], ')')) {
          depth--;
          if (depth === 0) return i === toks.length - 1;
        }
      }
      return false;
    }

    assign(target, rhs, isSet, where) {
      const val = isSet ? `$R.setobj(${rhs})` : `$R.let(${rhs})`;
      if (target.retval) return `$ret = ${val}`;
      if (target.constant) throw new CompileError(where + ': cannot assign to a constant');
      if (target.variable && !target.member && !target.index) {
        return `${target.code} = $R.coerce(${val}, ${JSON.stringify(target.variable.type)})`;
      }
      if (target.member && !target.member.args) {
        return `$R.setprop(${target.member.base}, ${JSON.stringify(target.member.name)}, ${rhs}, ${isSet})`;
      }
      if (target.index) return `$R.setindex(${target.index.base}, [${target.index.args.join(', ')}], ${rhs}, ${isSet})`;
      throw new CompileError(where + ': cannot assign to this expression');
    }
  }

  // ===========================================================================
  // 불러오기
  // ===========================================================================
  function load(modules, options) {
    const opts = options || {};
    const program = new Program(opts.overrides);
    for (const m of modules) program.parseModule(m.source, m.name);
    const code = program.compile();
    const store = new Map();
    const host = opts.host || {};
    const err = { number: 0, description: '', clear() { this.number = 0; this.description = ''; } };
    const debugLog = [];
    const H = {
      application: host.application ? hostObject(host.application) : null,
      debug: { print(...a) { debugLog.push(a.map(toStr).join(' ')); } },
      err,
    };
    const runtime = Object.assign({}, R, {
      seterr(e) {
        if (!(e instanceof VbaError) && !(e && typeof e.number === 'number')) throw e; // JS 버그는 그대로 드러낸다
        err.number = e.number;
        err.description = e.message;
      },
      clearerr() { err.clear(); },
      tryCond(fn) {
        try { return toBool(fn()); } catch (e) { runtime.seterr(e); return true; }
      },
    });
    const B = {
      mid(s, start, len) {
        s = toStr(s);
        start = toLong(start);
        if (start < 1) fail(5, 'Mid: start must be >= 1');
        if (len === undefined) return s.slice(start - 1);
        len = toLong(len);
        if (len < 0) fail(5, 'Mid: length must be >= 0');
        return s.substr(start - 1, len);
      },
      left(s, n) {
        n = toLong(n);
        if (n < 0) fail(5, 'Left: length must be >= 0');
        return toStr(s).slice(0, n);
      },
      right(s, n) {
        n = toLong(n);
        if (n < 0) fail(5, 'Right: length must be >= 0');
        s = toStr(s);
        return n === 0 ? '' : s.slice(-n);
      },
      len(s) {
        if (s !== undefined && typeof s !== 'string') fail(13, 'Len: expected a string');
        return toStr(s).length;
      },
      instr(...a) {
        let start = 1;
        let s1;
        let s2;
        let mode = 0;
        if (a.length >= 3) {
          start = toLong(a[0]);
          s1 = a[1];
          s2 = a[2];
          if (a.length > 3) mode = toLong(a[3]);
        } else {
          s1 = a[0];
          s2 = a[1];
        }
        if (start < 1) fail(5, 'InStr: start must be >= 1');
        s1 = toStr(s1);
        s2 = toStr(s2);
        if (mode === 1) { s1 = s1.toLowerCase(); s2 = s2.toLowerCase(); }
        if (s2 === '') return start <= s1.length ? start : 0;
        return s1.indexOf(s2, start - 1) + 1;
      },
      instrrev(s, f) { return toStr(s).lastIndexOf(toStr(f)) + 1; },
      replace(s, f, r) {
        s = toStr(s);
        f = toStr(f);
        return f === '' ? s : s.split(f).join(toStr(r));
      },
      split(s, d) {
        s = toStr(s);
        return s === '' ? [] : s.split(d === undefined ? ' ' : toStr(d));
      },
      join(a, d) {
        if (!Array.isArray(a)) fail(13, 'Join: expected an array');
        return a.map(toStr).join(d === undefined ? ' ' : toStr(d));
      },
      trim: (s) => toStr(s).replace(/^ +| +$/g, ''),
      ltrim: (s) => toStr(s).replace(/^ +/, ''),
      rtrim: (s) => toStr(s).replace(/ +$/, ''),
      lcase: (s) => toStr(s).toLowerCase(),
      ucase: (s) => toStr(s).toUpperCase(),
      chrw: (n) => String.fromCharCode(toLong(n) & 0xffff),
      ascw(s) {
        s = toStr(s);
        if (!s) fail(5, 'AscW: empty string');
        return s.charCodeAt(0);
      },
      cstr: (v) => toStr(v),
      clng: (v) => toLong(v),
      cbool: (v) => toBool(v),
      ubound(a) {
        if (!Array.isArray(a)) fail(13, 'UBound: expected an array');
        return a.length - 1;
      },
      lbound(a) {
        if (!Array.isArray(a)) fail(13, 'LBound: expected an array');
        return 0;
      },
      array: (...a) => a,
      isarray: (v) => Array.isArray(v),
      createobject(name) {
        switch (toStr(name).toLowerCase()) {
          case 'scripting.dictionary': return new Dict();
          case 'vbscript.regexp': return new RegExpObj();
          case 'htmlfile':
            if (host.createHtmlFile) return hostObject(host.createHtmlFile());
            return fail(429, 'htmlfile is not available in this test host');
          default: return fail(429, "ActiveX component can't create object: " + name);
        }
      },
      now: () => (host.now ? host.now() : 0),
      msgbox(prompt, buttons, title) {
        const r = host.msgbox ? host.msgbox(toStr(prompt), buttons === undefined ? 0 : toLong(buttons), toStr(title)) : undefined;
        return r === undefined ? 1 : r;
      },
      inputbox(prompt, title, def) {
        return host.inputbox ? toStr(host.inputbox(toStr(prompt), toStr(title), toStr(def))) : '';
      },
      savesetting(app, section, key, value) { store.set([app, section, key].map(toStr).join('\u0000'), toStr(value)); },
      getsetting(app, section, key, def) {
        const k = [app, section, key].map(toStr).join('\u0000');
        return store.has(k) ? store.get(k) : toStr(def);
      },
    };
    let P;
    try {
      P = new Function('$R', 'B', 'H', '$ov', code)(runtime, B, H, opts.overrides || {});
    } catch (e) {
      e.message += '\n--- generated code ---\n' + code;
      throw e;
    }
    return {
      P,
      code,
      err,
      debugLog,
      settings: store,
      call(name, ...args) {
        const fn = P[String(name).toLowerCase()];
        if (!fn) throw new Error('no procedure ' + name);
        return fn(...args);
      },
    };
  }

  // ===========================================================================
  // 호스트 객체 (Outlook 흉내, 브라우저 DOM): VBA 처럼 이름의 대소문자를 가리지 않게 감싼다
  // ===========================================================================
  const proxies = new WeakMap();
  const targets = new WeakMap();
  function unwrapHost(v) { return v !== null && typeof v === 'object' && targets.has(v) ? targets.get(v) : v; }
  function hostObject(target) {
    if (target === null || typeof target !== 'object') return target;
    if (Array.isArray(target)) return new Coll(target.map(hostObject), 'count', 1);
    if (targets.has(target)) return target;
    if (target instanceof Dict || target instanceof Coll || target instanceof RegExpObj || target instanceof MatchObj) return target;
    if (proxies.has(target)) return proxies.get(target);
    const names = new Map();
    const find = (name) => {
      const lc = String(name).toLowerCase();
      if (names.has(lc)) return names.get(lc);
      let found = null;
      for (let o = target; o && found === null; o = Object.getPrototypeOf(o)) {
        for (const k of Object.getOwnPropertyNames(o)) {
          if (k.toLowerCase() === lc && k !== 'constructor') { found = k; break; }
        }
      }
      names.set(lc, found);
      return found;
    };
    const proxy = new Proxy(target, {
      has: (t, name) => typeof name === 'string' && find(name) !== null,
      get(t, name) {
        if (typeof name !== 'string') return t[name];
        const k = find(name);
        if (k === null) return undefined;
        const v = t[k];
        if (typeof v === 'function') return (...args) => hostObject(v.apply(t, args.map(unwrapHost)));
        return hostObject(v);
      },
      set(t, name, v) {
        t[find(name) || name] = unwrapHost(v);
        return true;
      },
    });
    proxies.set(target, proxy);
    targets.set(proxy, target);
    return proxy;
  }

  // Dictionary / 배열 → 일반 JS 값 (테스트 비교용)
  function toPlain(v) {
    if (v instanceof Dict) {
      const keys = v.keys();
      if (keys.every((k, i) => k === i)) return keys.map((k) => toPlain(v.item(k)));
      const o = {};
      for (const k of keys) o[k] = toPlain(v.item(k));
      return o;
    }
    if (Array.isArray(v)) return v.map(toPlain);
    return v;
  }

  // 일반 JS 값 → VBA 값 (배열의 배열 → 목록 Dictionary 등, 테스트 입력용)
  function list(items) {
    const d = new Dict();
    items.forEach((v, i) => d.add(i, v));
    return d;
  }

  return { load, toPlain, list, hostObject, Dict, Coll, VbaError, CompileError, convertPattern };
});
