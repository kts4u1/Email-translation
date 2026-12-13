# DN Request 변환기

엔지니어가 보내는 **파트 배송(DN)·파트 오더 요청 메일**을 UPS·SCM 팀에 보내는
**`[DN Request]` 메일 양식**으로 바꿔 줍니다. 세 가지 방법이 있고 변환 규칙은 같습니다.

| | 방법 | 설명 |
|---|---|---|
| **자동 변환 (추천)** | 실행 파일 `DNRequestAuto.exe` ([3장](#3-실행-파일로-자동-변환-dnrequestautoexe)) | **켜 둔 동안만** 요청 메일이 오면 `[DN Request]` 새 메일 창을 띄웁니다. 퇴근할 때 끕니다. 보내기는 직접 누릅니다. |
| 자동 변환 (매크로) | Outlook 매크로 ([4장](#4-outlook-자동-변환-매크로)) | Outlook 안에 설치해 항상 동작합니다. 실행 파일을 쓸 수 없을 때. |
| **브라우저 변환기** | `index.html` ([2장](#2-사용-방법-브라우저-변환기)) | 설치 없이 크롬·엣지에서 열어 메일 본문을 붙여 넣습니다. |

- 메일 내용은 **PC 안에서만 처리**되고 외부로 전송되지 않습니다.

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
| 받는 사람 / 참조 | — 없음 | 기본값을 한 번 저장(요청 엔지니어는 참조에 자동 추가) + 보낸 주소를 기억해 다시 불러옴 | ❌ 설정·주소록 |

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

## 2. 사용 방법 (브라우저 변환기)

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

### 받는 사람·참조 (주소록)

- 받는 사람·참조 칸은 **기본값(설정)으로 채워진 채** 시작합니다. 이번 메일만 바꾸려면 칸에서 바로 고칩니다 (세미콜론 `;` 구분).
- 본문 복사·새 메일 창·.eml 저장·받는 사람/참조 복사를 하면 그때의 받는 사람·참조를 **주소록에 자동으로 기억**합니다
  (같은 메일은 한 번만 셉니다).
- 칸 아래 **자주 쓴 주소** 버튼에 그 칸에 많이 쓴 주소부터 나옵니다. **+ 주소**를 누르면 칸에 추가, **×** 는 주소록에서 지우기.
- **이 받는 사람·참조를 기본으로 저장**을 누르면 다음 메일부터 그 주소들이 처음부터 들어갑니다.
  요청 엔지니어 주소는 `{engineerEmail}` 로 저장되어, 다른 엔지니어의 메일에서는 그 엔지니어로 바뀝니다.
- 주소록은 이 PC 의 브라우저에 저장됩니다. 설정 **내보내기(.json)** 에 함께 들어가고, **가져오기**하면 지금 주소록과 합칩니다.

> **붙여 넣었더니 글꼴·간격이 달라지면**: Outlook **파일 → 옵션 → 메일 → 편집기 옵션 → 고급 → 잘라내기, 복사, 붙여넣기**에서
> **다른 프로그램에서 붙여넣기**가 **원본 서식 유지**인지 확인하세요. (서식 병합·텍스트만 유지면 표 서식이 바뀝니다.)
> 붙여 넣은 뒤 나오는 **붙여넣기 옵션** 단추에서 고른 것도 같은 영향을 줍니다.
> 변환 결과는 Outlook 편집기(Word) 방식으로 글꼴(한글 글꼴 포함)·간격을 글자마다 지정해 두었으므로, 원본 서식 유지면 그대로 들어갑니다.

> 새 메일 창 열기·.eml 은 수신자를 **메일 주소**로 설정해야 정확합니다.
> `성, 이름` 형태의 표시 이름은 Outlook 의 받는 사람 칸에 **붙여넣을 때** 주소록에서 확인됩니다.

---

## 3. 실행 파일로 자동 변환 (DNRequestAuto.exe)

**실행해 둔 동안만** 받은 편지함을 확인해, 요청 메일이 오면 `[DN Request]` 새 메일 창을 **보내기 직전 상태로** 띄웁니다.
받는 사람·참조·제목·표가 채워져 있고, **보내기는 직접 누릅니다** (자동으로 보내지 않음).
퇴근할 때 끄면 그 뒤로는 아무것도 하지 않습니다.

```
DNRequestAuto.exe 실행 → (켜 둔 동안) 요청 메일 도착 → Work order·MR 번호 입력 창 → [DN Request] 새 메일 창 → 확인 후 직접 보내기
                     → 퇴근: 알림 영역 아이콘 오른쪽 클릭 → 종료
```

- 필요: Windows 10/11 (기본으로 들어 있는 .NET Framework 4.8), Windows 용 **클래식 Outlook**. 설치·관리자 권한은 필요 없습니다.
- 폴더에 `DNRequestAuto.exe` 와 설정 파일 `DNRequest.ini` 를 **같이** 둡니다. 설정 파일이 없으면 처음 실행할 때 만들고 메모장으로 엽니다.
- 변환 결과는 브라우저 변환기와 같습니다 (테스트에서 두 결과를 글자 단위로 비교).

### 사용

1. 폴더를 원하는 곳(예: 문서)에 두고 **`DNRequestAuto.exe` 를 더블클릭**합니다. Outlook 은 먼저 켜도, 나중에 켜도 됩니다.
2. 화면 오른쪽 아래 시계 옆(안 보이면 **^** 안쪽)에 **DN 아이콘**이 생기고 "자동 변환을 켰습니다" 알림이 뜹니다.
   - 남색 = 켜짐 · 회색 = 일시 중지 · 주황 = Outlook 을 기다리는 중 / 연결 문제
3. 켜 둔 동안 요청 메일이 오면 입력 창이 뜹니다. Work order·MR 번호를 넣고 **초안 만들기** → 새 메일 창을 확인하고 **보내기**.
   (**건너뛰기**를 누르면 그 메일은 넘어갑니다.)
   - 입력 창의 **받는 사람·참조**는 기본값(설정 파일의 `To`·`Cc`)으로 채워져 있고, 이번 메일만 바꾸려면 그 칸에서 고칩니다.
   - 칸 아래 **자주 쓴 주소**는 초안을 만들 때 쓴 주소를 기억해 둔 것으로, 많이 쓴 주소부터 나옵니다. 누르면 칸에 추가됩니다.
   - **이 받는 사람·참조를 기본으로 저장**에 체크하면 다음 메일부터 그 주소들이 처음부터 들어갑니다.
     요청 엔지니어 주소는 `{engineerEmail}` 로 저장됩니다.
4. **퇴근할 때: 아이콘 오른쪽 클릭 → 종료 (자동 변환 끄기)**.
   매일 같은 시각에 자동으로 끄려면 설정 파일의 `[Program]` 에 `StopAt = 18:30` 처럼 적습니다.

| 아이콘 오른쪽 클릭 메뉴 | 내용 |
|---|---|
| 자동 변환 일시 중지 / 다시 시작 | 잠시 끄기. 일시 중지 중에 온 메일은 다시 시작해도 변환하지 않습니다. |
| 선택한 메일 변환 | Outlook 에서 선택하거나 열어 둔 메일을 지금 변환 (꺼져 있을 때 온 메일·회신 메일도 가능) |
| 예시로 시험해 보기 | 가상의 예시로 `[테스트]` 초안을 띄우고, 실제 메일의 받는 사람·참조를 보여 줍니다 (보내지 말고 닫으세요). |
| 설정 파일 열기 / 기록 보기 | `DNRequest.ini` / `DNRequest.log` 를 메모장으로 엽니다. |
| 종료 (자동 변환 끄기) | 프로그램을 끕니다. |

### 설정 (DNRequest.ini)

메모장으로 고치고 저장하면 다음 메일부터 바로 적용됩니다 (프로그램을 다시 켤 필요 없음).

| 구역 | 설정 | 내용 |
|---|---|---|
| `[Mail]` | `To`, `Cc` | 받는 사람·참조. `;` 로 구분, 메일 주소 또는 Outlook 주소록 표시 이름. `{engineerEmail}` = 요청한 엔지니어 |
| | `Subject`, `Heading`, `Intro` | 제목·본문 첫 줄·인사말 양식 (`{wo}` `{caseNo}` `{hospital}` `{modality}` `{engineer}`) |
| `[Engineers]` | `이름 = 휴대폰 \| 메일 또는 표시 이름` | 엔지니어 목록. 목록에 없는 엔지니어는 처음 한 번 휴대폰을 묻고 여기에 자동으로 추가합니다. |
| `[DnLevel]` | `NDAM = 명일 NDAM` | 요청 메일의 DN type → DN Level 표기 |
| `[PartCatalog]` | `12NC = 공식 명칭` | (선택) Part Desc. 를 공식 명칭으로 바꿈 |
| `[Rules]` | `OrderDnLevel`, `OrderLocationSuffix`, `NormalizeLocation`, `SplitTables`, `DefaultModality` | Order 행 표기, 보내는곳 띄어쓰기 정리, 표 분리 |
| `[AddressBook]` | `주소 = 받는 사람 횟수, 참조 횟수, 마지막 날` | 초안을 만들 때 쓴 주소를 프로그램이 자동으로 적습니다. 목록에서 빼려면 그 줄을 지웁니다. |
| `[Program]` | `StopAt` | 이 시각에 자동으로 종료 (예: `18:30`). 비워 두면 직접 끌 때까지 |
| | `PollSeconds` | 받은 편지함 확인 간격 (초, 기본 10) |
| | `AskNumbers` | Work order·MR 번호·휴대폰·받는 사람 입력 창을 띄울지 (`false`: 빈칸으로 표시, 받는 사람·참조는 기본값) |
| | `SkipReplies`, `MaxAgeHours`, `MarkCategory` | 회신·전달 메일 제외, 오래된 메일 제외 (시간), 변환한 메일에 붙일 분류 |

- 입력 창을 비워 두면 초안에 노란색 빈칸(`WO-________` 등)으로 남습니다. 제목·본문에 `WO-…` 번호가 있으면 입력 창에 미리 채웁니다.
- 실행 파일 폴더에 쓸 수 없으면 설정·기록 파일은 `%APPDATA%\DNRequestAuto` 에 둡니다.

### 동작 규칙

- **켜 둔 동안 받은 메일만** 변환합니다. 켜기 전이나 일시 중지 중에 받은 메일은, Outlook 이 나중에 동기화해 보여 줘도 변환하지 않습니다.
  그런 메일은 선택하고 **선택한 메일 변환**.
- **자동 변환 대상**: 제목이 `MR / CM / 병원 / …` 형식이고 본문에 `DN 12NC` 또는 `Order – Qty` 가 있는 메일.
- **제외**: `RE:`·`FW:`·`회신`·`전달` 메일, 이미 변환한 메일 (원본에 분류 **`DN 변환`** 이 붙음).
- 프로그램은 Outlook 을 직접 켜지 않고, 켜져 있는 Outlook 에 연결합니다. Outlook 을 껐다 켜도 자동으로 다시 연결합니다.
- **Outlook 매크로(4장)를 설치했다면** 둘 중 하나만 쓰세요. 둘 다 켜 두면 초안이 두 번 뜹니다.
  매크로를 지우거나 `DNRequestConfig` 의 `CFG_AUTO_ENABLED` 를 `False` 로 바꿉니다.

### 문제 해결

| 증상 | 해결 |
|---|---|
| "Windows 의 PC 보호" 창 | 서명하지 않은 프로그램이라 처음에 뜰 수 있습니다. **추가 정보 → 실행**. 회사 정책으로 막혀 있으면 IT 담당자에게 문의 |
| 압축을 푼 뒤 실행이 안 됨 | 받은 zip 파일을 **오른쪽 클릭 → 속성 → 차단 해제** 후 다시 압축 풀기 |
| "프로그램이 Outlook 에 액세스하려고 합니다" 경고 | 백신 상태에 따라 Outlook 이 묻습니다. **허용**을 누르거나 IT 담당자에게 문의 |
| 아이콘이 계속 주황색 | Outlook 이 꺼져 있거나, Outlook 을 **관리자 권한으로** 실행했거나, **새 Outlook** 을 쓰는 경우 (클래식 Outlook 필요) |
| 초안이 안 뜸 | **기록 보기**로 `DNRequest.log` 확인. 제목 형식이 다르면 **선택한 메일 변환** |

### 빌드

```bash
npm run build:desktop   # .NET SDK 8 → desktop/bin/Release/net48/DNRequestAuto.exe (Linux 에서도 빌드됨)
```

---

## 4. Outlook 자동 변환 (매크로)

요청 메일이 도착하면 Outlook 이 `[DN Request]` 새 메일 창을 **보내기 직전 상태로** 띄웁니다.
받는 사람·참조·제목·표가 채워져 있고, **보내기는 직접 누릅니다** (자동으로 보내지 않음).
받는 사람·참조는 설정(`CFG_TO`·`CFG_CC`)의 고정값입니다. 보낸 주소를 기억해 다시 불러오는 주소록은 실행 파일(3장)과 브라우저 변환기에만 있습니다.

```
요청 메일 도착 → 요청 메일인지 확인 → Work order·MR 번호 입력 창 → [DN Request] 새 메일 창 (확인 후 직접 보내기)
```

- 필요: Windows 용 **클래식 Outlook**(새 Outlook·웹 Outlook 은 매크로를 지원하지 않음), 한국어 Windows.
- 매크로의 변환 결과는 브라우저 변환기와 같습니다 (테스트에서 두 결과를 글자 단위로 비교).

### 설치 (한 번만)

1. **매크로 허용**: Outlook **파일 → 옵션 → 보안 센터 → 보안 센터 설정 → 매크로 설정 → "모든 매크로에 대해 알림"**.
   회사 정책으로 바꿀 수 없으면 IT 담당자에게 문의하세요.
2. **Alt+F11** 로 VBA 편집기를 엽니다.
3. **파일 → 파일 가져오기**로 `outlook/import/` 폴더의 `DNRequestConfig.bas`, `DNRequestAuto.bas` 를 차례로 가져옵니다.
   - 꼭 `outlook/import/` 의 파일을 쓰세요. `outlook/` 바로 아래의 `.bas` 는 UTF-8 원본이라 가져오면 한글이 깨집니다.
4. 왼쪽 **Project1 → Microsoft Outlook Objects → ThisOutlookSession** 을 더블클릭하고
   `outlook/import/ThisOutlookSession.txt` 내용을 붙여 넣습니다.
   - 이미 `Application_Startup` 같은 같은 이름의 프로시저가 있으면 새로 만들지 말고, 그 안에 해당 줄만 합칩니다.
5. **DNRequestConfig** 모듈에서 받는 사람·참조·엔지니어 목록을 입력합니다 (아래 표).
6. **Ctrl+S** 로 저장하고 Outlook 을 다시 시작합니다. 매크로 사용 여부를 물으면 **매크로 사용**.
7. 확인: Outlook 에서 **Alt+F8 → `DNRequest_SelfTest` → 실행**. 예시 데이터로 `[테스트]` 초안이 뜨고,
   실제 메일에 들어갈 받는 사람·참조가 안내 창에 나오면 설치 완료입니다. (초안은 보내지 말고 닫으세요.)

### 설정 (DNRequestConfig 모듈)

| 설정 | 내용 | 예 |
|---|---|---|
| `CFG_TO` | 받는 사람. `;` 로 구분, 메일 주소 또는 주소록 표시 이름 | `"ups-team@example.com; Lastname, Firstname"` |
| `CFG_CC` | 참조. `{engineerEmail}` = 요청한 엔지니어 | `"{engineerEmail}; scm-dl@example.com"` |
| `CFG_ENGINEERS` | 엔지니어 목록 `이름\|휴대폰\|메일 또는 표시 이름` 을 `;` 로 연결 | `"홍길동\|010-0000-0000\|Hong, Gildong"` |
| `CFG_SHARED_MAILBOX` | 요청 메일이 내 받은 편지함이 아니라 **공유 사서함**(팀 공용 계정)으로 오면 그 표시 이름 | `"Team.Service"` |
| `CFG_ASK_NUMBERS` | Work order·MR 번호·휴대폰을 입력 창으로 물어볼지 (`False`: 빈칸으로 표시만) | `True` |
| `CFG_AUTO_ENABLED` | `False` 면 자동 변환을 끄고 수동 변환만 | `True` |
| 그 밖 | 제목·DN Level 표기·Order 행 문구·부품 공식 명칭·표 분리 | 브라우저 변환기 설정과 같음 |

- 목록에 없는 엔지니어는 처음 한 번 휴대폰 번호를 묻고, 그 PC 에 기억해 다음부터 자동으로 씁니다.
- 참조의 `{engineerEmail}` 은 엔지니어 목록의 메일, 없으면 요청 메일을 보낸 사람입니다.
- 제목·본문에 `WO-…` 번호가 있으면 Work order 는 묻지 않습니다.
- 입력 창을 비워 두면 초안에 노란색 빈칸(`WO-________` 등)으로 남고, 빈칸이 남은 채 **보내기**를 누르면 한 번 더 확인합니다.

### 동작 규칙

- **자동 변환 대상**: 제목이 `MR / CM / 병원 / …` 형식이고 본문에 `DN 12NC` 또는 `Order – Qty` 가 있는 메일.
- **제외**: `RE:`·`FW:`·`회신`·`전달` 메일, 받은 지 24시간이 지난 메일(`CFG_MAX_AGE_HOURS`), 이미 변환한 메일.
- 변환한 원본 메일에는 분류 **`DN 변환`** 이 붙어, 같은 메일을 두 번 변환하지 않습니다.
- **수동 변환**: 메일을 선택하거나 열어 둔 상태에서 **Alt+F8 → `DNRequest_ConvertSelected`**.
  **파일 → 옵션 → 빠른 실행 도구 모음 → 명령 선택: 매크로**에서 추가해 두면 버튼 하나로 씁니다.
  수동 변환은 회신 메일·이미 변환한 메일도 변환합니다.
- 본문의 표는 HTML 로 읽고(스크립트·이미지 주소 등은 지운 뒤 읽음), 읽지 못하면 텍스트 본문으로 읽습니다.

### 매크로 수정

`outlook/*.bas`(UTF-8 원본)를 고친 뒤 `npm run build` 로 `outlook/import/`(CP949·CRLF)를 다시 만듭니다.
`npm test` 가 가져오기용 파일이 원본과 같은지, 매크로 결과가 브라우저 변환기와 같은지 확인합니다.

---

## 5. 설정 공유 · 팀 배포

- 설정은 각 PC 브라우저에 저장됩니다. 설정 창의 **내보내기(.json) / 가져오기**로 동료와 공유할 수 있습니다 (주소록 포함).
- 팀 공용 기본값을 넣은 **단일 HTML 파일**을 만들려면:
  ```bash
  cp config.local.example.js config.local.js   # 실제 수신자·엔지니어 목록 입력
  npm run build                                 # → dist/dn-request-converter.html
  ```
  `dist/dn-request-converter.html` 하나만 전달하면 더블클릭으로 바로 씁니다.

> ⚠ **이 저장소는 공개(public) 저장소입니다.** 실제 이름·전화번호·메일 주소·WO 번호는 커밋하지 마세요.
> `config.local.js`, `dist/`, `*.eml` 은 `.gitignore` 로 제외되어 있습니다.

---

## 6. 파일 구성

| 파일 | 내용 |
|---|---|
| `index.html` | 화면 (붙여넣기 → 인식 결과·호환 확인 → 추가 입력 → 부품 행 수정 → 결과·복사) |
| `converter.js` | 변환 로직 (브라우저·Node 공용, 의존성 없음) — 항목 인식 규칙 `SOURCE_FIELDS`, 기본 설정 `DEFAULT_SETTINGS` |
| `samples.js` | 예시 데이터 (가상의 값, Outlook 복사 HTML 형태) |
| `config.local.example.js` | 팀 공용 기본 설정 예시 |
| `desktop/Core/` | 실행 파일의 변환 로직 (`converter.js` 를 C# 로 옮긴 것), 받은 편지함 확인(`MailWatcher`), 설정 파일(`AppSettings`) |
| `desktop/App/` | 실행 파일의 화면 — 알림 영역 아이콘·메뉴, 입력 창 |
| `desktop/tests/` | 테스트 전용: 가짜 Outlook 으로 `MailWatcher` 확인, `converter.js` 비교용 입출력 |
| `outlook/DNRequestAuto.bas` | Outlook 매크로 원본 (UTF-8) — 요청 메일 판별·변환·새 메일 창 |
| `outlook/DNRequestConfig.bas` | Outlook 매크로 설정 원본 (UTF-8) |
| `outlook/ThisOutlookSession.txt` | Outlook 이벤트 연결 코드 |
| `outlook/import/` | **VBA 편집기로 가져올 파일** (CP949·CRLF, `npm run build` 로 생성) |
| `scripts/build.mjs` | 단일 HTML 파일, `outlook/import/` 생성 |
| `tests/` | 단위 테스트(`node --test`), 브라우저 테스트(Playwright) |
| `tests/vba/` | 테스트 전용: Outlook 없이 매크로를 실행하는 VBA 번역기와 가짜 Outlook |
| `tests/desktop/` | 실행 파일 변환 결과 = `converter.js` 비교 테스트 |
| `scripts/make-icon.py` | 실행 파일 아이콘(`desktop/App/app.ico`) 생성 |

요청 양식의 항목 이름이 바뀌면 `converter.js` 의 `SOURCE_FIELDS` 정규식을, DN Level 표기·제목 양식 등은
화면의 설정(또는 `DEFAULT_SETTINGS`)을 고치면 됩니다.

## 7. 개발

```bash
npm test            # 단위 테스트 + Outlook 매크로 테스트 (Node 18 이상)
npm run test:e2e    # 브라우저 테스트 (Playwright + Chromium 필요)
npm run test:desktop  # 실행 파일 테스트 (.NET SDK 8 필요): 가짜 Outlook + converter.js 와 결과 비교
npm run build       # dist/dn-request-converter.html, outlook/import/
```

Outlook 매크로 테스트는 `tests/vba/vba.js` 가 VBA 코드를 JavaScript 로 옮겨 가짜 Outlook 위에서 실행합니다.
VBA 에서 자주 틀리는 부분(Set 누락, Nothing 참조, 단락 평가 없는 And, 1부터 세는 문자열 위치,
VBScript 정규식이 지원하지 않는 문법 등)은 오류로 잡지만, **실제 Outlook 에서의 확인을 대신하지는 않습니다.**

실행 파일 테스트도 같습니다. `desktop/tests` 는 Outlook 개체와 같은 이름의 가짜 객체로 `MailWatcher` 를 실행하고,
`tests/desktop/parity.test.js` 는 같은 입력(무작위 입력 포함)을 C# 과 `converter.js` 에 넣어 결과를 비교합니다.
알림 영역 아이콘·입력 창과 실제 Outlook 연결은 Windows 에서 직접 확인해야 합니다.
