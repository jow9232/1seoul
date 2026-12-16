// 서울 황금 라인 월드컵 → 구글 시트 기록용 Apps Script
// 구글 시트의 [확장 프로그램 → Apps Script]에 이 내용을 그대로 붙여 넣고,
// [배포 → 새 배포 → 웹 앱]으로 배포해요. (실행: 나 / 액세스: 모든 사용자)

// 탭 이름과 첫 줄 제목. 탭이 없으면 처음 기록할 때 자동으로 만들어요.
const SHEETS = {
  wait: ['신청 시각', '라인 이름', '연락처', '원하는 형태', '이사 시기'],
  tip:  ['제보 시각', '동네', '골목·라인', '좋은 이유'],
  vote: ['투표 시각', '1위', '2위', '4강']
};

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return reply(true);          // 봇이 숨은 칸을 채우면 조용히 무시
    const cols = SHEETS[d.kind];
    if (!cols) return reply(false);

    const clean = v => String(v == null ? '' : v)
      .slice(0, 500)                              // 너무 긴 글은 자름
      .replace(/^[=+\-@]/, "'$&");                // 수식으로 실행되지 않게 막음

    let row;
    if (d.kind === 'wait') row = [d.spotName, d.contact, d.type, d.when];
    else if (d.kind === 'tip') row = [d.dong, d.line, d.why];
    else row = [d.winner, d.runner, [].concat(d.semis || []).join(', ')];

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      let sh = ss.getSheetByName(d.kind);
      if (!sh) {
        sh = ss.insertSheet(d.kind);
        sh.appendRow(cols);
        sh.setFrozenRows(1);
      }
      sh.appendRow([new Date()].concat(row.map(clean)));
    } finally {
      lock.releaseLock();
    }
    return reply(true);
  } catch (err) {
    return reply(false);
  }
}

// 주소를 브라우저로 열었을 때 연결 확인용
function doGet() {
  return reply(true);
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok }))
    .setMimeType(ContentService.MimeType.JSON);
}
