/*
 * 테스트 전용: Outlook 매크로를 불러와 가짜 Outlook(메일, 새 메일 창, 입력 창) 위에서 실행한다.
 * Node 와 브라우저(Playwright) 테스트에서 함께 쓴다.
 */
(function (root, factory) {
  'use strict';
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vba.js'));
  else root.OutlookMock = factory(root.VBA);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (VBA) {
  'use strict';

  const NOW = 46000.5; // VBA 날짜(일 단위). 값 자체는 의미 없음
  const SIGNATURE = '<html><head><style>p{margin:0}</style></head><body lang=KO link="#0563C1"><div class=WordSection1><p class=MsoNormal>-- 서명 --</p></div></body></html>';

  class Recipient {
    constructor(name) {
      this.Name = name;
      this.Type = 1;
      this.Resolved = false;
    }
    Resolve() { this.Resolved = true; return true; }
  }

  class Recipients {
    constructor() { this.list = []; }
    get Count() { return this.list.length; }
    Add(name) {
      const r = new Recipient(String(name));
      this.list.push(r);
      return r;
    }
    ResolveAll() { this.list.forEach((r) => r.Resolve()); return true; }
  }

  // 실제 Outlook 의 Body 처럼 HTML 본문을 글자만 남긴 것 (표 칸은 탭, 단락은 줄바꿈)
  function htmlText(html) {
    return String(html || '')
      .replace(/<\/t[dh]>/gi, '\t').replace(/<\/(?:tr|p|div)>|<br\s*\/?>/gi, '\r\n')
      .replace(/<[^>]*>/g, '')
      .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
  }

  class MailItem {
    constructor(props) {
      this._body = null;
      Object.assign(this, {
        Class: 43, Subject: '', HTMLBody: '', Categories: '', ReceivedTime: NOW - 0.01,
        SenderName: '', SenderEmailAddress: '', EntryID: '', exchangeAddress: '',
      }, props);
      this.saved = 0;
      this.displayed = false;
      this.Recipients = new Recipients();
    }
    // 직접 넣은 Body 가 없으면 HTMLBody 에서 (초안의 Body)
    get Body() { return this._body != null ? this._body : htmlText(this.HTMLBody); }
    set Body(v) { this._body = v; }
    get Sender() {
      const addr = this.exchangeAddress;
      return { GetExchangeUser: () => (addr ? { PrimarySmtpAddress: addr } : null) };
    }
    Save() { this.saved++; }
    Display() {
      // 실제 Outlook 처럼 창을 띄울 때 기본 서명이 들어간다
      if (!this.HTMLBody) this.HTMLBody = SIGNATURE;
      this.displayed = true;
    }
    get to() { return this.Recipients.list.filter((r) => r.Type === 1).map((r) => r.Name); }
    get cc() { return this.Recipients.list.filter((r) => r.Type === 2).map((r) => r.Name); }
  }

  /**
   * @param {object} opts
   *   sources     : { name, source } 모듈 목록 (DNRequestConfig, DNRequestAuto)
   *   config      : 설정 상수 덮어쓰기 (예: { CFG_TO: '...' })
   *   inputs      : InputBox 에 차례로 돌려줄 답 (모자라면 "")
   *   msgAnswers  : MsgBox 에 차례로 돌려줄 답 (모자라면 vbOK=1)
   *   createHtmlFile : CreateObject("htmlfile") 대신 쓸 함수 (없으면 오류 429 → 텍스트 본문으로 대체)
   */
  function setup(opts) {
    const o = opts || {};
    const items = new Map();
    const drafts = [];
    const prompts = [];
    const messages = [];
    const inputs = (o.inputs || []).slice();
    const msgAnswers = (o.msgAnswers || []).slice();
    const shared = { name: o.sharedMailbox || '', items: { Count: 0, kind: 'shared-inbox-items' } };
    const app = {
      ActiveWindow: null,
      CreateItem(type) {
        if (type !== 0) throw new VBA.VbaError(5, 'CreateItem: unexpected type ' + type);
        const m = new MailItem();
        drafts.push(m);
        return m;
      },
      Session: {
        GetItemFromID(id) {
          if (!items.has(id)) throw new VBA.VbaError(-2147221233, 'The message interface has returned an unknown error');
          return items.get(id);
        },
        CreateRecipient(name) {
          const r = new Recipient(name);
          r.Resolve = function () { this.Resolved = !!shared.name && this.Name === shared.name; return this.Resolved; };
          return r;
        },
        GetSharedDefaultFolder(rcp, folderType) {
          if (folderType !== 6 || rcp.Name !== shared.name) throw new VBA.VbaError(-2147221219, 'Cannot open the folder');
          return { Items: shared.items };
        },
      },
    };
    const vm = VBA.load(o.sources, {
      overrides: Object.fromEntries(Object.entries(o.config || {}).map(([k, v]) => [k.toLowerCase(), v])),
      host: {
        application: app,
        now: () => NOW,
        inputbox(prompt, title, def) {
          prompts.push(prompt);
          return inputs.length ? inputs.shift() : def;
        },
        msgbox(prompt, buttons) {
          messages.push({ prompt, buttons });
          return msgAnswers.length ? msgAnswers.shift() : 1;
        },
        createHtmlFile: o.createHtmlFile,
      },
    });
    let seq = 0;
    return {
      vm, app, drafts, prompts, messages, shared, NOW, SIGNATURE,
      call: (name, ...args) => vm.call(name, ...args),
      host: (obj) => VBA.hostObject(obj),
      /** 받은 메일 한 통을 만들어 둔다 (EntryID 로 찾을 수 있게) */
      mail(props) {
        const m = new MailItem(Object.assign({ EntryID: 'id' + (++seq) }, props));
        items.set(m.EntryID, m);
        return m;
      },
      /** Application_NewMailEx 이벤트 */
      newMail(...mails) {
        vm.call('DNRequest_OnNewMail', mails.map((m) => m.EntryID).join(','));
      },
      /** Application_ItemSend 이벤트 → Cancel 값 */
      send(mail) {
        const cancel = { v: false };
        vm.call('DNRequest_CheckBeforeSend', VBA.hostObject(mail), cancel);
        return cancel.v;
      },
    };
  }

  return { setup, MailItem, NOW, SIGNATURE };
});
