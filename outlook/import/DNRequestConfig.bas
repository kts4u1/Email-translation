Attribute VB_Name = "DNRequestConfig"
'===============================================================================
' DN Request 자동 변환 - 설정
'
' 이 모듈의 값만 고쳐서 쓰세요. (DNRequestAuto 모듈을 새 버전으로 바꿔도 설정은 유지됩니다)
' 목록 형식 설정은 "항목|값|값" 을 세미콜론(;)으로 이어 씁니다.
' 줄이 길어지면 " & _" 로 다음 줄에 이어 쓸 수 있습니다.
'===============================================================================
Option Explicit

' 요청 메일이 오면 자동으로 변환할지 (False: [선택한 메일 변환] 매크로로만 동작)
Public Const CFG_AUTO_ENABLED As Boolean = True

' 받는 사람 / 참조 - 세미콜론(;)으로 구분. 메일 주소, "표시 이름 <메일 주소>" 또는 Outlook 주소록의 표시 이름
'   {senderEmail}   = 요청 메일을 보낸 사람
'   {engineerEmail} = 요청한 엔지니어 (엔지니어 목록의 메일, 없으면 요청 메일을 보낸 사람)
'   예) CFG_TO = "SCM Team <scm-team@example.com>"
Public Const CFG_TO As String = ""
Public Const CFG_CC As String = "{senderEmail}"

' 엔지니어 목록 - "이름|휴대폰|메일 또는 Outlook 표시 이름"
'   예) "홍길동|010-0000-0000|Hong, Gildong;김철수|010-1111-2222|Kim, Cheolsu"
'   목록에 없는 엔지니어는 처음 한 번 휴대폰 번호를 물어보고 이 PC 에 기억합니다.
Public Const CFG_ENGINEERS As String = ""

' 요청 메일이 공유 사서함(팀 공용 계정)으로 온다면 그 사서함의 표시 이름. 비워 두면 내 받은 편지함만 감시
Public Const CFG_SHARED_MAILBOX As String = ""

' 제목 / 표 위 한 줄 / 본문 글 양식
'   {subject} = 받은 요청 메일의 제목, {wo} {caseNo} {hospital} {modality} {engineer} {engineerEmail} {senderEmail}
'   예전 제목 양식: "[DN Request] {wo} + {hospital} + {caseNo}"
'   표 위 한 줄은 MR 번호({caseNo})가 비어 있으면 넣지 않습니다.
'   본문 글은 \n 으로 줄을 나눕니다. "{표}" 만 있는 줄을 넣으면 그 아래 줄은 표 밑에 들어갑니다.
'     예) "안녕하세요.\n해당 파트 요청 드립니다.\n{표}\n감사합니다."
Public Const CFG_SUBJECT As String = "{subject}"
Public Const CFG_HEADING As String = "{modality} {caseNo}"
Public Const CFG_INTRO As String = "안녕하세요.\n업무에 노고 많으십니다.\n해당 파트 요청 드립니다.\n감사합니다."

' 원본 제목에서 모달리티를 못 찾을 때 쓸 값
Public Const CFG_DEFAULT_MODALITY As String = "MR"

' DN type 표기 - "DN type|DN Level 표기"
Public Const CFG_DNLEVEL As String = "NDAM|명일 NDAM;NDPM|명일 NDPM"

' Order 행의 DN Level, 보내는곳 뒤에 붙일 말
Public Const CFG_ORDER_DNLEVEL As String = "{modality}"
Public Const CFG_ORDER_SUFFIX As String = " (입고시 요청)"

' 부품 공식 명칭 (선택) - "12NC|Part Desc."
Public Const CFG_CATALOG As String = ""

' 보내는곳 띄어쓰기 정리 (7 동 1 층 MRI 실 -> 7동 1층 MRI실)
Public Const CFG_NORMALIZE_LOCATION As Boolean = True

' DN 표와 Order 표를 나눠서 표시
Public Const CFG_SPLIT_TABLES As Boolean = False

' 원본에 없는 Work order / MR 번호 / 휴대폰을 창을 띄워 물어볼지 (False: 묻지 않고 비워 둠, Work order 는 WO- 만)
Public Const CFG_ASK_NUMBERS As Boolean = True

' RE: / FW: 로 시작하는 회신·전달 메일은 자동 변환하지 않음
Public Const CFG_SKIP_REPLIES As Boolean = True

' 받은 지 이 시간(시간 단위)이 지난 메일은 자동 변환하지 않음 (0: 제한 없음)
Public Const CFG_MAX_AGE_HOURS As Long = 24

' 변환한 원본 메일에 붙일 분류 이름 (같은 메일을 두 번 변환하지 않도록). 비워 두면 붙이지 않음
Public Const CFG_MARK_CATEGORY As String = "DN 변환"
