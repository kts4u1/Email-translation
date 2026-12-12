/*
 * 팀 공용 기본 설정 예시
 *
 * 이 파일을 config.local.js 로 복사한 뒤 실제 값을 넣으면,
 * index.html 을 처음 여는 사람에게 이 값이 기본 설정으로 적용됩니다.
 * (화면의 [설정]에서 저장한 값이 있으면 그 값이 우선합니다.)
 *
 * config.local.js 는 .gitignore 에 포함되어 저장소에 올라가지 않습니다.
 * `npm run build` 를 하면 이 설정까지 포함된 단일 HTML 파일(dist/)이 만들어집니다.
 */
window.DN_LOCAL_SETTINGS = {
  to: 'ups-team@example.com; Lastname, Firstname',
  cc: '{engineerEmail}; scm-dl@example.com; service-mailbox@example.com',
  engineers: {
    '홍길동': { phone: '010-0000-0000', email: 'Hong, Gildong' },
  },
  partCatalog: {
    // '453500000000': 'FRU, ds EXAMPLE PART',
  },
};
