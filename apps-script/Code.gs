// 서울 황금 라인 월드컵 → 구글 시트·드라이브 기록용 Apps Script
// 구글 시트의 [확장 프로그램 → Apps Script]에 이 내용을 그대로 붙여 넣고 저장한 뒤,
// [배포 → 배포 관리 → 수정(연필) → 버전: 새 버전 → 배포]로 다시 배포해요. (주소는 그대로예요)
// 처음 배포할 때는 [배포 → 새 배포 → 웹 앱] (실행: 나 / 액세스: 모든 사용자)

// 탭 이름과 첫 줄 제목. 탭이 없으면 처음 기록할 때 자동으로 만들어요.
const SHEETS = {
  wait:  ['신청 시각', '라인 이름', '연락처', '원하는 형태', '이사 시기'],
  tip:   ['제보 시각', '동네', '골목·라인', '좋은 이유'],
  // 대진: 이긴 곳>진 곳 을 쉼표로 이은 기록 (순위 계산에 써요)
  vote:  ['투표 시각', '1위', '2위', '4강', '대진'],
  // 동네 제출: '승인' 칸에 체크하면 월드컵 후보로 공개돼요.
  spots: ['제출 시각', '승인', 'ID', '라인 이름', '동네', '한 줄 매력', '사진 파일 ID', '올린 사람', '사진 공개됨']
};
const PHOTO_FOLDER = '황금 라인 제출 사진';
const MAX_PHOTOS = 3;
const MAX_PHOTO_CHARS = 4 * 1024 * 1024; // 사진 한 장당 base64 글자 수 상한 (약 3MB)

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return reply({ ok: true });   // 봇이 숨은 칸을 채우면 조용히 무시
    if (!SHEETS[d.kind]) return reply({ ok: false });

    if (d.kind === 'spots') return saveSpot(d);

    let row;
    if (d.kind === 'wait') row = [d.spotName, d.contact, d.type, d.when];
    else if (d.kind === 'tip') row = [d.dong, d.line, d.why];
    else {
      // 대진 기록은 ID만 허용 (영문·숫자·_·-), 최대 15판
      const m = String(d.m || '').split(',').filter(x => /^[\w-]{1,40}>[\w-]{1,40}$/.test(x)).slice(0, 15).join(',');
      row = [d.winner, d.runner, [].concat(d.semis || []).join(', '), m];
    }
    append(d.kind, [new Date()].concat(row.map(v => clean(v, 1500))));
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false });
  }
}

// 동네 제출: 사진은 드라이브 폴더에 비공개로 저장하고, 시트에 한 줄 기록해요.
function saveSpot(d) {
  const photos = [].concat(d.photos || []).slice(0, MAX_PHOTOS);
  if (!d.name || !d.dong || !d.one || !photos.length) return reply({ ok: false });
  if (photos.some(p => typeof p !== 'string' || p.length > MAX_PHOTO_CHARS)) return reply({ ok: false });

  const id = Utilities.getUuid().slice(0, 8);
  const folder = photoFolder();
  const ids = photos.map((b64, i) => {
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', id + '-' + (i + 1) + '.jpg');
    return folder.createFile(blob).getId();
  });
  append('spots', [new Date(), false, id, clean(d.name, 40), clean(d.dong, 40), clean(d.one, 120), ids.join(','), clean(d.by, 40), '']);
  return reply({ ok: true, id: id });
}

function photoFolder() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('folderId');
  if (saved) {
    try { return DriveApp.getFolderById(saved); } catch (e) {}
  }
  const folder = DriveApp.createFolder(PHOTO_FOLDER);
  props.setProperty('folderId', folder.getId());
  return folder;
}

// 승인된 제출 목록. 승인된 사진은 이때 '링크가 있는 사람 보기'로 공개해요.
function approvedSpots() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('spots');
  const out = [];
  if (!sh || sh.getLastRow() < 2) return out;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, SHEETS.spots.length).getValues();
  rows.forEach((r, i) => {
    if (r[1] !== true) return;
    const ids = String(r[6]).split(',').filter(Boolean);
    if (!r[8]) {
      ids.forEach(fid => {
        try { DriveApp.getFileById(fid).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}
      });
      sh.getRange(i + 2, 9).setValue('예');
    }
    out.push({ id: String(r[2]), name: String(r[3]), dong: String(r[4]), one: String(r[5]), photos: ids, by: String(r[7]) });
  });
  return out;
}

// 대진 기록으로 후보별 [이긴 판, 치른 판, 우승 횟수]를 세요.
function rankStats() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('vote');
  const stats = {};
  let total = 0;
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 5) return { total: 0, stats: stats };
  sh.getRange(2, 5, sh.getLastRow() - 1, 1).getValues().forEach(r => {
    const ms = String(r[0] || '').split(',').filter(Boolean);
    if (!ms.length) return;
    total++;
    ms.forEach(x => {
      const p = x.split('>');
      if (p.length !== 2) return;
      (stats[p[0]] = stats[p[0]] || [0, 0, 0]);
      (stats[p[1]] = stats[p[1]] || [0, 0, 0]);
      stats[p[0]][0]++; stats[p[0]][1]++; stats[p[1]][1]++;
    });
    const champ = ms[ms.length - 1].split('>')[0];   // 마지막 판(결승)에서 이긴 곳
    if (stats[champ]) stats[champ][2]++;
  });
  return { total: total, stats: stats };
}

// ?list=spots → 승인된 제출 / ?list=rank → 순위 / ?img=파일ID → 승인된 사진(공유 이미지용)
function doGet(e) {
  const p = (e && e.parameter) || {};
  const cache = CacheService.getScriptCache();
  const cached = key => { const hit = cache.get(key); return hit ? ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON) : null; };
  const save = (key, obj, sec) => { const json = JSON.stringify(obj); try { cache.put(key, json, sec); } catch (err) {} return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON); };

  if (p.list === 'spots') return cached('spots') || save('spots', { ok: true, spots: approvedSpots() }, 120);
  if (p.list === 'rank') return cached('rank') || save('rank', Object.assign({ ok: true }, rankStats()), 300);
  if (p.img) {
    const fid = String(p.img);
    const ok = approvedSpots().some(s => s.photos.indexOf(fid) >= 0);   // 승인된 사진만 돌려줘요
    if (!ok) return reply({ ok: false });
    const blob = DriveApp.getFileById(fid).getBlob();
    return reply({ ok: true, b64: Utilities.base64Encode(blob.getBytes()) });
  }
  return reply({ ok: true });
}

function append(kind, row) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(kind);
    if (!sh) {
      sh = ss.insertSheet(kind);
      sh.appendRow(SHEETS[kind]);
      sh.setFrozenRows(1);
    } else if (sh.getRange(1, SHEETS[kind].length).getValue() === '') {
      sh.getRange(1, 1, 1, SHEETS[kind].length).setValues([SHEETS[kind]]);   // 새로 생긴 열 제목 채우기
    }
    sh.appendRow(row);
    if (kind === 'spots') sh.getRange(sh.getLastRow(), 2).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }
}

// 너무 긴 글은 자르고, 수식으로 실행되지 않게 막아요.
function clean(v, max) {
  return String(v == null ? '' : v).slice(0, max || 500).replace(/^[=+\-@]/, "'$&");
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
