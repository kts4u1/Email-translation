/*!
 * 예시 데이터 (가상의 값) — Outlook 에서 요청 메일 본문을 복사했을 때와 같은 형태의 HTML
 * 실제 고객·직원 정보는 넣지 마세요 (이 저장소는 공개 저장소입니다).
 */
(function (root, factory) {
  'use strict';
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.DNSamples = factory();
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const L = '<td width=420 style="width:315pt;border:solid windowtext 1.0pt;background:#DEEAF6;padding:0cm 5.4pt 0cm 5.4pt"><p class=MsoNormal><b><span lang=EN-US style="font-size:10.0pt">';
  const V = '<td width=480 style="width:360pt;border:solid windowtext 1.0pt;border-left:none;padding:0cm 5.4pt 0cm 5.4pt"><p class=MsoNormal align=center style="text-align:center"><b><span style="font-size:10.0pt">';
  const E = '</span></b></p></td>';
  const row = (label, value) => '<tr>' + L + label + E + V + (value || '<o:p>&nbsp;</o:p>') + E + '</tr>\r\n';

  const requestHtml =
    '<html xmlns:o="urn:schemas-microsoft-com:office:office"><head><meta charset="utf-8">' +
    '<style><!-- p.MsoNormal {margin:0cm;font-size:11.0pt;font-family:"맑은 고딕";} --></style></head>' +
    '<body lang=KO><div class=WordSection1>' +
    '<table class=MsoNormalTable border=0 cellspacing=0 cellpadding=0 style="border-collapse:collapse">\r\n' +
    row('', '') +
    row('Engineer', '홍길동') +
    row('Hospital', '한빛대병원 Ingenia 3.0T CX') +
    row('Main / SN / Equip', '12345') +
    row('Software version', 'R5.6.1.3') +
    row('Call type (CM/CA/NEMO)', 'CM') +
    row('Description', '32ch head coil problem') +
    row('diagnosis', '32ch side flat problem') +
    '<tr>' + L.replace('<td ', '<td rowspan=3 ') + 'Priority</span></b></p><p class=MsoNormal><b><span lang=EN-US style="font-size:10.0pt">(1-Critical need / 2-System Down /</span></b></p>' +
    '<p class=MsoNormal><b><span lang=EN-US style="font-size:10.0pt">3-System Restricted / 4-Intermittent Problem /</span></b></p>' +
    '<p class=MsoNormal><b><span lang=EN-US style="font-size:10.0pt">5-Scheduled Activity)' + E +
    V + '4-Intermittent Problem' + E + '</tr>\r\n' +
    '<tr>' + V + '<o:p>&nbsp;</o:p>' + E + '</tr>\r\n' +
    '<tr>' + V + '<o:p>&nbsp;</o:p>' + E + '</tr>\r\n' +
    row('Dispatch date/time (YYYY-MM-DD / HH:MM)', '2026-12-18 12:00') +
    row('Customer/contact number', '김고객 010-0000-0000') +
    row('Customer E-mail address', '<a href="mailto:customer@example.com">customer@example.com</a>') +
    row('견적서 요청 or X', '') +
    row('DN type (2H/4H/NDAM...)', 'NDAM') +
    row('DN location', '한빛대병원 7 동 1 층 MRI 실') +
    row('DN 12NC &#8211; Qty', 'FRU, DS HEAD 32 CH 3.0T &#8211; 453530335876&nbsp; 1 개') +
    row('Order &#8211; Qty', 'FRU, DS HEAD 32 CH 3.0T &#8211; 453530335876&nbsp; 1 개') +
    row('요청사항', '') +
    '</table></div></body></html>';

  return {
    subject: 'MR / CM / 한빛대병원 / DN 1개 / Part Order 1개',
    requestHtml,
  };
});
