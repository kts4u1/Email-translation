# DN Request 변환기

엔지니어가 보내는 **파트 배송(DN)·파트 오더 요청 메일**을 UPS·SCM 팀에 보내는
**`[DN Request]` 메일 양식**으로 바꿔 주는 브라우저 도구입니다.

- 설치 없이 HTML 파일을 크롬·엣지에서 열어 사용합니다.
- 붙여넣은 메일 내용은 **PC 브라우저 안에서만 처리**되고 외부로 전송되지 않습니다.

```
[요청 메일]  MR / CM / 병원 / DN 1개 / Part Order 1개        [변환 결과]  [DN Request] WO-xxxxxxxx + 병원 + MR번호
 Engineer · Hospital · DN type · DN location ·        ──▶      MR xxxxxxxxx
 DN 12NC – Qty · Order – Qty ...                               Order/DN | Part# | Part Desc. | Qty | Work order | DN Level | 보내는곳 | 받는사람 | 연락처
```

---

## 1. 데이터 호환성 검토

두 양식의 항목을 하나씩 대응시켜 본 결과입니다. 결과 표 **9개 칸 중 7개는 원본에서 자동 변환**되고,
**Work order 와 연락처**, 그리고 제목·본문의 **MR 번호**, **수신자**는 원본 양식에 없어 따로 입력하거나 설정해야 합니다.

### DN Request 항목별 대응

| DN Request 항목 | 원본 요청 메일의 출처 | 변환 규칙 | 호환 |
|---|---|---|---|
| **Order/DN** | `DN 12NC – Qty` 칸 / `Order – Qty` 칸 | 어느 칸에 있었는지로 DN·Order 구분 | ✅ 자동 |
| **Part#** | 〃 | 12자리 12NC 추출 (`4535 303 35876` 처럼 띄어 써도 인식) | ✅ 자동 |
| **Part Desc.** | 〃 | 12NC 앞의 설명 | ✅ 자동 ※1 |
| **Qty** | 〃 | `1 개`, `x2`, `(3개)`, `2 EA` → 숫자 | ✅ 자동 |
| **Work order** | — 없음 | 직접 입력 (`10000001` 만 써도 `WO-10000001` 로 정리) | ❌ 입력 |
| **DN Level** | `DN type` | DN 행: `NDAM` → `명일 NDAM` / Order 행: 모달리티(`MR`) | ✅ 규칙 |
| **보내는곳** | `DN location` | 띄어쓰기 정리(`7 동 1 층 MRI 실` → `7동 1층 MRI실`), Order 행은 뒤에 `(입고시 요청)` | ✅ 규칙 |
| **받는사람** | `Engineer` | 그대로 | ✅ 자동 |
| **연락처** | — 없음 ※2 | 엔지니어 목록(설정)에서 이름으로 조회 | ❌ 설정 |
| 제목 `[DN Request] {WO} + {병원} + {MR번호}` | 원본 제목의 병원명, 없으면 `Hospital` | 장비 모델명 제거 (`한빛대병원 Ingenia 3.0T CX` → `한빛대병원`) | 🔶 일부 |
| 본문 첫 줄 `MR {MR번호}` | 원본 제목의 모달리티 | MR 번호는 직접 입력 | 🔶 일부 |
| 받는 사람 / 참조 | — 없음 | 설정에 한 번 저장, 요청 엔지니어는 참조에 자동 추가 | ❌ 설정 |

- ※1 원본은 `FRU, DS HEAD …`, 회신 메일은 `FRU, ds HEAD …` 처럼 대소문자 표기가 다를 수 있습니다(부품 마스터 표기).
  그대로 써도 되고, 설정의 **부품 공식 명칭(12NC | Part Desc.)** 에 등록하면 자동으로 바뀝니다.
- ※2 원본의 `Customer/contact number` 는 **고객** 번호입니다. DN Request 의 연락처는 부품을 **받는 엔지니어**의
  휴대폰이므로 고객 번호를 쓰지 않도록 했습니다.

### DN Request 에 쓰이지 않는 원본 항목

`Main / SN / Equip`, `Software version`, `Call type`, `Description`, `diagnosis`, `Priority`,
`Dispatch date/time`, `Customer/contact number`, `Customer E-mail address`, `견적서 요청 or X`
— DN Request 양식에 해당 칸이 없습니다. (`요청사항`은 적혀 있으면 표 아래에 붙입니다.)

원본 제목의 `DN 1개 / Part Order 1개` 는 변환된 행 수와 비교해, 다르면 경고합니다.

---

## 2. 사용 방법

1. `index.html` 을 더블클릭해 크롬·엣지로 엽니다. (단일 파일 버전은 아래 3번 참고)
2. **처음 한 번만** 오른쪽 위 **⚙ 설정**에서 입력하고 저장합니다.
   - 받는 사람(To), 참조(Cc) — 세미콜론(`;`)으로 구분. `{engineerEmail}` 자리에 요청 엔지니어가 들어갑니다.
   - 엔지니어 목록 — 한 줄에 한 명: `이름 | 휴대폰 | 메일 또는 Outlook 표시 이름`
3. Outlook 에서 요청 메일을 열고 본문을 **Ctrl+A → Ctrl+C**, 변환기의 붙여넣기 칸에 **Ctrl+V**.
   (제목도 복사해 제목 칸에 넣으면 모달리티·병원명·개수까지 확인합니다.)
4. **Work order**, **MR 번호**를 입력합니다. 빨간색(필수)·노란색(확인) 안내가 남아 있지 않은지 봅니다.
5. 보내는 방법 중 하나를 고릅니다.
   - **본문 복사 (표 서식 유지)** → Outlook 새 메일 본문에 Ctrl+V. 받는 사람·참조·제목은 옆의 **복사** 버튼으로.
   - **본문 복사 + 새 메일 창 열기** → 받는 사람·참조·제목이 채워진 새 메일 창이 열리면 본문에 Ctrl+V.
   - **.eml 파일 저장** → 파일을 열면 Outlook 에서 *보내기 전* 새 메일로 열립니다.

> 새 메일 창 열기·.eml 은 수신자를 **메일 주소**로 설정해야 정확합니다.
> `성, 이름` 형태의 표시 이름은 Outlook 의 받는 사람 칸에 **붙여넣을 때** 주소록에서 확인됩니다.

---

## 3. 설정 공유 · 팀 배포

- 설정은 각 PC 브라우저에 저장됩니다. 설정 창의 **내보내기(.json) / 가져오기**로 동료와 공유할 수 있습니다.
- 팀 공용 기본값을 넣은 **단일 HTML 파일**을 만들려면:
  ```bash
  cp config.local.example.js config.local.js   # 실제 수신자·엔지니어 목록 입력
  npm run build                                 # → dist/dn-request-converter.html
  ```
  `dist/dn-request-converter.html` 하나만 전달하면 더블클릭으로 바로 씁니다.

> ⚠ **이 저장소는 공개(public) 저장소입니다.** 실제 이름·전화번호·메일 주소·WO 번호는 커밋하지 마세요.
> `config.local.js`, `dist/`, `*.eml` 은 `.gitignore` 로 제외되어 있습니다.

---

## 4. 파일 구성

| 파일 | 내용 |
|---|---|
| `index.html` | 화면 (붙여넣기 → 인식 결과·호환 확인 → 추가 입력 → 부품 행 수정 → 결과·복사) |
| `converter.js` | 변환 로직 (브라우저·Node 공용, 의존성 없음) — 항목 인식 규칙 `SOURCE_FIELDS`, 기본 설정 `DEFAULT_SETTINGS` |
| `samples.js` | 예시 데이터 (가상의 값, Outlook 복사 HTML 형태) |
| `config.local.example.js` | 팀 공용 기본 설정 예시 |
| `scripts/build.mjs` | 단일 HTML 파일 생성 |
| `tests/` | 단위 테스트(`node --test`), 브라우저 테스트(Playwright) |

요청 양식의 항목 이름이 바뀌면 `converter.js` 의 `SOURCE_FIELDS` 정규식을, DN Level 표기·제목 양식 등은
화면의 설정(또는 `DEFAULT_SETTINGS`)을 고치면 됩니다.

## 5. 개발

```bash
npm test            # 단위 테스트 (Node 18 이상)
npm run test:e2e    # 브라우저 테스트 (Playwright + Chromium 필요)
npm run build       # dist/dn-request-converter.html
```
