/**
 * 솔개 ver.1 — 운동·식단 기록 웹 앱 (Google Apps Script 서버 코드)
 *
 * - 운동 기록  → 구글 시트 '운동기록' 탭
 * - 식단 기록  → 구글 시트 '식단기록' 탭
 * - 식단 사진  → 구글 드라이브 '솔개 식단 사진' 폴더
 * - 다이어리   → 구글 시트 '다이어리' 탭 + 드라이브 '솔개 다이어리' 폴더(신체 사진·포징 영상)
 *
 * 여러 사람이 쓸 수 있어요: 접속한 사람마다 자기 드라이브에 자기 시트·폴더가 따로 만들어지고,
 * 어디에 만들었는지는 사람별 저장소(UserProperties)에 기억해서 서로의 기록이 섞이지 않습니다.
 * (배포 설정: 실행 = 웹 앱을 액세스하는 사용자 / 액세스 = Google 계정이 있는 모든 사용자)
 *
 * 처음 한 번 setup()을 실행하면 시트와 폴더가 자동으로 만들어집니다.
 * (이미 있는 시트에 붙여 쓰려면, 그 시트의 [확장 프로그램 > Apps Script]에서 이 코드를 넣으세요.)
 */

const APP_NAME = '솔개';
const PHOTO_FOLDER_NAME = '솔개 식단 사진';
const DIARY_FOLDER_NAME = '솔개 다이어리';
const MAX_DIARY_PHOTOS = 6;
const MAX_VIDEO_BYTES = 500 * 1024 * 1024; // 500MB
const UPLOAD_PREFIX = 'https://www.googleapis.com/upload/drive/v3/files';
const EQUIPS = ['프리웨이트', '머신'];

const SHEETS = {
  workout: {
    name: '운동기록',
    headers: ['ID', '날짜', '운동부위', '종목', '세트요약', '세트상세(JSON)', '운동시간(분)', '총운동량(kg)', '메모', '작성시각', '총휴식시간(초)', '장비'],
  },
  diary: {
    name: '다이어리',
    headers: ['ID', '날짜', '체중(kg)', '골격근량(kg)', '체지방량(kg)', '체지방률(%)', '느낀점·각오', '사진파일ID', '영상파일ID', '작성시각', '수정시각'],
  },
  review: {
    name: '월간리뷰',
    headers: ['월', '베스트컷사진ID', '피드백', '수정시각'],
  },
  meal: {
    name: '식단기록',
    headers: ['ID', '날짜', '식사종류', '음식이름', '메모', '탄수화물(g)', '단백질(g)', '지방(g)', '칼로리(kcal)', '사진파일ID', '작성시각'],
  },
};

/* ───────────────────────── 웹 앱 진입점 ───────────────────────── */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('솔개 · 운동 & 식단 기록')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

/** 처음 한 번 실행: 시트·폴더를 만들고 주소를 로그에 남깁니다. */
function setup() {
  const ss = getSpreadsheet_();
  getSheet_('workout');
  getSheet_('meal');
  getSheet_('diary');
  getSheet_('review');
  Logger.log('기록 시트: ' + ss.getUrl());
  Logger.log('식단 사진 폴더: ' + getPhotoFolder_().getUrl());
  Logger.log('다이어리 폴더: ' + getDiaryFolder_().getUrl());
}

/* ───────────────────────── 클라이언트에서 부르는 함수 ───────────────────────── */

/** 지금 접속한 계정 (화면 위에 누구 기록인지 표시용) */
function getMe() {
  return Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
}

/**
 * 여러 종목 한 번에 저장
 * input = { date: 'yyyy-MM-dd', items: [{ part, name, sets:[{weight,reps}], duration, memo }, ...] }
 */
function saveWorkouts(input) {
  const date = checkDate_(input.date);
  const items = input.items || [];
  if (!items.length) throw new Error('저장할 종목이 없어요.');

  // 하나라도 잘못되면 아무것도 저장하지 않도록 먼저 전부 검사
  const recs = items.map((it, i) => {
    try {
      return buildWorkout_(it, date);
    } catch (e) {
      throw new Error((items.length > 1 ? '종목 ' + (i + 1) + ': ' : '') + e.message);
    }
  });

  const now = new Date();
  withLock_(() => {
    const sh = getSheet_('workout');
    const rows = recs.map(r => workoutRow_(r, now));
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  });
  return annotatePR_(recs, readRows_('workout').map(toWorkout_));
}

/** 종목 하나 저장 (예전 방식 호환용) */
function saveWorkout(input) {
  return saveWorkouts({ date: input.date, items: [input] })[0];
}

/** 운동 기록 수정 — 같은 행을 덮어씀 (ID·작성시각 유지) */
function updateWorkout(id, input) {
  const date = checkDate_(input.date);
  const rec = buildWorkout_(input, date);
  rec.id = String(id);
  withLock_(() => {
    const row = findRow_('workout', id);
    if (!row) throw new Error('수정할 기록을 찾지 못했어요. 이미 삭제됐을 수 있어요.');
    const sh = getSheet_('workout');
    const created = sh.getRange(row, 10).getValue() || new Date();
    sh.getRange(row, 1, 1, SHEETS.workout.headers.length).setValues([workoutRow_(rec, created)]);
  });
  return annotatePR_([rec], readRows_('workout').map(toWorkout_))[0];
}

/** 식단 기록 저장 (사진은 base64로 받아 드라이브에 저장) */
function saveMeal(input) {
  const date = checkDate_(input.date);
  const type = text_(input.type);
  const name = text_(input.name);
  if (!type) throw new Error('식사 종류를 선택해 주세요.');
  if (!name) throw new Error('음식 이름을 입력해 주세요.');

  const carbs = round1_(num_(input.carbs));
  const protein = round1_(num_(input.protein));
  const fat = round1_(num_(input.fat));
  const kcal = Math.round(carbs * 4 + protein * 4 + fat * 9);

  let photoId = '';
  if (input.photo && input.photo.data) {
    const fileName = (date + '_' + type + '_' + name).replace(/[\\/:*?"<>|]/g, '_') + '.jpg';
    const blob = Utilities.newBlob(
      Utilities.base64Decode(input.photo.data),
      input.photo.mimeType || 'image/jpeg',
      fileName
    );
    photoId = getPhotoFolder_().createFile(blob).getId();
  }

  const rec = { id: Utilities.getUuid(), date, type, name, memo: text_(input.memo), carbs, protein, fat, kcal, photoId };
  withLock_(() => {
    getSheet_('meal').appendRow([
      rec.id, rec.date, type, safe_(name), safe_(rec.memo), carbs, protein, fat, kcal, photoId, new Date(),
    ]);
  });
  return rec;
}

/**
 * 한 달 요약 → { 'yyyy-MM-dd': { workout: 종목 수, meal: 식단 수, duration: 분, volume: kg, rest: 초 } }
 */
function getMonthSummary(year, month) {
  const prefix = year + '-' + ('0' + month).slice(-2);
  const out = {};
  const day = d => out[d] || (out[d] = { workout: 0, meal: 0, diary: 0, duration: 0, volume: 0, rest: 0 });
  readRows_('workout').map(toWorkout_).forEach(w => {
    if (w.date.indexOf(prefix) !== 0) return;
    const o = day(w.date);
    o.workout++;
    o.duration += w.duration;
    o.volume = round1_(o.volume + w.volume);
    o.rest += w.rest;
  });
  readDates_('meal').forEach(d => {
    if (d.indexOf(prefix) === 0) day(d).meal++;
  });
  readDates_('diary').forEach(d => {
    if (d.indexOf(prefix) === 0) day(d).diary = 1;
  });
  return out;
}

/** 특정 날짜의 운동·식단 기록 */
function getDayRecords(date) {
  date = checkDate_(date);
  return {
    workouts: (all => annotatePR_(all.filter(r => r.date === date), all))(readRows_('workout').map(toWorkout_)),
    meals: readRows_('meal').map(toMeal_).filter(r => r.date === date),
    diary: getDiary(date),
  };
}

/** 식단·신체 사진을 data URL로 돌려줌 (사진을 공개 공유하지 않아도 앱에서 보이도록) */
function getPhoto(fileId) {
  if (!fileId) return null;
  const file = DriveApp.getFileById(fileId);
  if (!inFolders_(file, [getPhotoFolder_().getId(), getDiaryFolder_().getId()])) {
    throw new Error('앱 폴더 밖의 파일은 열 수 없어요.');
  }
  const blob = file.getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}
function getMealPhoto(fileId) { return getPhoto(fileId); } // 예전 이름 호환

/* ───────── 다이어리 ───────── */

/** 그 날짜의 다이어리 (없으면 null). 다이어리는 날짜당 하나 */
function getDiary(date) {
  date = checkDate_(date);
  const rows = readRows_('diary');
  for (let i = 0; i < rows.length; i++) {
    if (normDate_(rows[i][1]) === date) return toDiary_(rows[i]);
  }
  return null;
}

/**
 * 다이어리 저장 (같은 날짜에 이미 있으면 덮어씀)
 * input = { date, weight, muscle, fat, memo,
 *           keepPhotoIds: [남길 기존 사진 ID], newPhotos: [{data(base64), mimeType}],
 *           videoId: 남길 기존 영상 ID 또는 새로 올린 영상 ID ('' 이면 영상 없음) }
 */
function saveDiary(input) {
  const date = checkDate_(input.date);
  const weight = round1_(num_(input.weight));
  const muscle = round1_(num_(input.muscle));
  const fat = round1_(num_(input.fat));
  const fatPct = weight && fat ? round1_(fat / weight * 100) : 0;
  const memo = String(input.memo == null ? '' : input.memo).trim().slice(0, 5000);
  const folder = getDiaryFolder_();

  return withLock_(() => {
    const sh = getSheet_('diary');
    const rows = readRows_('diary');
    let rowNo = 0, old = null;
    for (let i = 0; i < rows.length; i++) {
      if (normDate_(rows[i][1]) === date) { rowNo = i + 2; old = toDiary_(rows[i]); break; }
    }

    const oldPhotos = old ? old.photoIds : [];
    const keep = (input.keepPhotoIds || []).map(String).filter(id => oldPhotos.indexOf(id) >= 0);
    const newPhotos = (input.newPhotos || []).slice(0, Math.max(0, MAX_DIARY_PHOTOS - keep.length));
    const videoId = String(input.videoId || '');
    if (videoId && videoId !== (old && old.videoId) && !inFolders_(DriveApp.getFileById(videoId), [folder.getId()])) {
      throw new Error('영상 파일을 확인할 수 없어요.');
    }
    if (!weight && !muscle && !fat && !memo && !keep.length && !newPhotos.length && !videoId) {
      throw new Error('체중, 사진, 메모 중 하나는 입력해 주세요.');
    }

    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HHmmss');
    const newIds = newPhotos.map((p, i) => folder.createFile(Utilities.newBlob(
      Utilities.base64Decode(p.data), p.mimeType || 'image/jpeg', date + '_신체사진_' + stamp + '_' + (i + 1) + '.jpg'
    )).getId());
    const photoIds = keep.concat(newIds);

    // 빠진 사진·바뀐 영상은 휴지통으로
    oldPhotos.filter(id => photoIds.indexOf(id) < 0).forEach(trash_);
    if (old && old.videoId && old.videoId !== videoId) trash_(old.videoId);

    const now = new Date();
    const row = [
      old ? old.id : Utilities.getUuid(), date, weight || '', muscle || '', fat || '', fatPct || '',
      safe_(memo), photoIds.join(','), videoId, old ? (sh.getRange(rowNo, 10).getValue() || now) : now, now,
    ];
    if (rowNo) sh.getRange(rowNo, 1, 1, row.length).setValues([row]);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    return toDiary_(row);
  });
}

/** 기간 안의 운동 기록 (날짜순) — 월별보기의 프리웨이트 중량 분석용 */
function getWorkouts(startDate, endDate) {
  startDate = checkDate_(startDate);
  endDate = checkDate_(endDate);
  return readRows_('workout').map(toWorkout_)
    .filter(w => w.date >= startDate && w.date <= endDate)
    .sort((a, b) => (a.date < b.date ? -1 : 1));
}

/** 기간 안의 다이어리 목록 (날짜순) — 주간·월별 보기용 */
function getDiaries(startDate, endDate) {
  startDate = checkDate_(startDate);
  endDate = checkDate_(endDate);
  return readRows_('diary').map(toDiary_)
    .filter(d => d.date >= startDate && d.date <= endDate)
    .sort((a, b) => (a.date < b.date ? -1 : 1));
}

/** 월간 리뷰 (베스트컷 + 피드백). month = 'yyyy-MM' */
function getMonthReview(month) {
  month = checkMonth_(month);
  const sh = getSheet_('review');
  const row = findMonthRow_(sh, month);
  if (!row) return { month, bestPhotoId: '', feedback: '' };
  const v = sh.getRange(row, 1, 1, 3).getValues()[0];
  return { month, bestPhotoId: String(v[1] || ''), feedback: String(v[2] || '') };
}

/** 월간 리뷰 저장 (그 달에 이미 있으면 덮어씀) */
function saveMonthReview(month, input) {
  month = checkMonth_(month);
  const bestPhotoId = String(input.bestPhotoId || '');
  const feedback = String(input.feedback == null ? '' : input.feedback).trim().slice(0, 5000);
  if (bestPhotoId) {
    // 베스트컷은 그 달 다이어리에 올린 사진 중에서만 고를 수 있음
    const monthPhotos = [];
    readRows_('diary').map(toDiary_).forEach(d => {
      if (d.date.indexOf(month) === 0) monthPhotos.push.apply(monthPhotos, d.photoIds);
    });
    if (monthPhotos.indexOf(bestPhotoId) < 0) throw new Error('이 달 다이어리 사진 중에서 골라 주세요.');
  }
  return withLock_(() => {
    const sh = getSheet_('review');
    const row = findMonthRow_(sh, month);
    const values = [["'" + month, bestPhotoId, safe_(feedback), new Date()]];
    if (row) sh.getRange(row, 1, 1, 4).setValues(values);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, 4).setValues(values);
    return { month, bestPhotoId, feedback };
  });
}

/**
 * 포징 영상 업로드 1단계 — 드라이브 '이어 올리기' 주소를 만듦.
 * 영상은 용량이 커서 브라우저가 조각(8MB)으로 나눠 uploadVideoChunk로 보냅니다.
 */
function startVideoUpload(fileName, mimeType, size) {
  size = Number(size);
  mimeType = String(mimeType || '');
  if (!(size > 0)) throw new Error('영상 파일이 비어 있어요.');
  if (size > MAX_VIDEO_BYTES) throw new Error('영상이 너무 커요. 500MB 이하로 올려 주세요.');
  if (!/^video\//.test(mimeType)) throw new Error('영상 파일만 올릴 수 있어요.');
  const name = String(fileName || '포징영상').replace(/[\\/:*?"<>|]/g, '_').slice(0, 150);
  const res = UrlFetchApp.fetch(UPLOAD_PREFIX + '?uploadType=resumable', {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Upload-Content-Type': mimeType,
      'X-Upload-Content-Length': String(size),
    },
    payload: JSON.stringify({ name: name, parents: [getDiaryFolder_().getId()] }),
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('영상 업로드를 시작하지 못했어요 (' + res.getResponseCode() + ')');
  }
  const h = res.getAllHeaders();
  const url = h.Location || h.location;
  if (!url) throw new Error('영상 업로드 주소를 받지 못했어요.');
  return url;
}

/** 포징 영상 업로드 2단계 — 조각 하나 보내기. 마지막 조각이면 { done: true, id } */
function uploadVideoChunk(sessionUrl, b64, start, total) {
  if (String(sessionUrl).indexOf(UPLOAD_PREFIX) !== 0) throw new Error('잘못된 업로드 주소예요.');
  const bytes = Utilities.base64Decode(b64);
  const end = start + bytes.length - 1;
  const res = UrlFetchApp.fetch(sessionUrl, {
    method: 'put',
    contentType: 'application/octet-stream',
    payload: bytes,
    headers: { 'Content-Range': 'bytes ' + start + '-' + end + '/' + total },
    muteHttpExceptions: true,
  });
  const code = res.getResponseCode();
  if (code === 308) return { done: false };
  if (code === 200 || code === 201) return { done: true, id: JSON.parse(res.getContentText()).id };
  throw new Error('영상 업로드 중 오류가 났어요 (' + code + ')');
}

/** 기록 삭제 (식단·다이어리면 사진·영상도 휴지통으로) */
function deleteRecord(type, id) {
  if (!SHEETS[type]) throw new Error('알 수 없는 기록 종류예요.');
  return withLock_(() => {
    const row = findRow_(type, id);
    if (!row) return false;
    const sh = getSheet_(type);
    if (type === 'meal') {
      const photoId = sh.getRange(row, 10).getValue();
      if (photoId) trash_(photoId);
    }
    if (type === 'diary') {
      const v = sh.getRange(row, 8, 1, 2).getValues()[0];
      String(v[0] || '').split(',').filter(String).forEach(trash_);
      if (v[1]) trash_(v[1]);
    }
    sh.deleteRow(row);
    return true;
  });
}

/* ───────────────────────── 내부 도우미 ───────────────────────── */

/** 입력값 검사 + 세트 요약·총 운동량 계산 */
function buildWorkout_(it, date) {
  const part = text_(it.part);
  const name = text_(it.name);
  if (!part) throw new Error('운동 부위를 선택해 주세요.');
  if (!name) throw new Error('운동 종목을 입력해 주세요.');
  const equip = text_(it.equip);
  if (EQUIPS.indexOf(equip) < 0) throw new Error('프리웨이트인지 머신인지 골라 주세요.');

  const sets = (it.sets || [])
    .map(s => ({ weight: num_(s.weight), reps: Math.round(num_(s.reps)), rest: Math.round(num_(s.rest)) }))
    .filter(s => s.reps > 0);
  const duration = num_(it.duration);
  if (!sets.length && !duration) throw new Error('세트(횟수) 또는 운동 시간을 입력해 주세요.');

  return {
    id: Utilities.getUuid(), date, part, name, equip,
    summary: sets.map(s => s.weight + 'kg×' + s.reps + (s.rest ? '(휴식 ' + s.rest + '초)' : '')).join(', '),
    sets, duration,
    volume: round1_(sets.reduce((sum, s) => sum + s.weight * s.reps, 0)),
    rest: sets.reduce((sum, s) => sum + s.rest, 0), // 초
    memo: text_(it.memo),
  };
}

function workoutRow_(r, created) {
  return [r.id, r.date, safe_(r.part), safe_(r.name), r.summary, JSON.stringify(r.sets),
    r.duration, r.volume, safe_(r.memo), created, r.rest, r.equip];
}

/** 같은 종목 판단용 이름 (띄어쓰기·대소문자 무시) */
function exKey_(name) { return String(name).replace(/\s+/g, '').toLowerCase(); }
function topWeight_(w) { return (w.sets || []).reduce((m, s) => Math.max(m, num_(s.weight)), 0); }

/**
 * 개인 최고 기록(PR) 표시: 이 기록의 최고 무게가 그 이전 날짜의 같은 종목 기록보다 무거우면 isPR = true.
 * 처음 하는 종목은 비교 대상이 없어서 PR로 치지 않음. prevBest = 이전 최고 무게(kg)
 */
function annotatePR_(targets, all) {
  targets.forEach(t => {
    const key = exKey_(t.name), mine = topWeight_(t);
    let prev = 0, sameDayHigher = false;
    all.forEach(o => {
      if (o.id === t.id || exKey_(o.name) !== key) return;
      const w = topWeight_(o);
      if (o.date < t.date) prev = Math.max(prev, w);
      else if (o.date === t.date && w > mine) sameDayHigher = true;
    });
    t.prevBest = prev;
    t.isPR = prev > 0 && mine > prev && !sameDayHigher;
  });
  return targets;
}

/** ID로 행 번호 찾기 (없으면 0) */
function findRow_(type, id) {
  const sh = getSheet_(type);
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return 0;
}

/** 접속한 사람의 기록 시트 (없으면 그 사람 드라이브에 새로 만듦) */
function getSpreadsheet_() {
  const up = PropertiesService.getUserProperties();
  const ss = openSheet_(up.getProperty('SPREADSHEET_ID'));
  if (ss) return ss;
  return withInitLock_(() => {
    const again = openSheet_(up.getProperty('SPREADSHEET_ID')); // 동시에 들어온 다른 요청이 먼저 만들었을 수 있음
    if (again) return again;
    // 예전 버전(한 칸에 공용으로 기억)에서 쓰던 시트가 내 것이면 그대로 이어서 사용
    let found = openSheet_(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'));
    if (found && !ownedByMe_(DriveApp.getFileById(found.getId()))) found = null;
    if (!found) {
      try {
        const active = SpreadsheetApp.getActiveSpreadsheet(); // 시트에 붙인 스크립트인 경우
        if (active && ownedByMe_(DriveApp.getFileById(active.getId()))) found = active;
      } catch (e) { /* 독립 스크립트 */ }
    }
    if (!found) found = SpreadsheetApp.create(APP_NAME + ' 운동·식단 기록');
    up.setProperty('SPREADSHEET_ID', found.getId());
    return found;
  });
}

function openSheet_(id) {
  if (!id) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; } // 지워졌거나 남의 시트
}

function getSheet_(type) {
  const def = SHEETS[type];
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.headers.length)
      .setValues([def.headers])
      .setFontWeight('bold')
      .setBackground('#EFEDE6');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@'); // 날짜를 글자로 저장 (자동 변환 방지)
    ['Sheet1', '시트1'].forEach(n => {
      const s = ss.getSheetByName(n);
      if (s && ss.getSheets().length > 1 && s.getLastRow() === 0) ss.deleteSheet(s);
    });
  } else if (sh.getLastColumn() < def.headers.length) {
    // 예전 버전 시트에 새로 생긴 열(예: 총휴식시간) 제목 추가
    sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers])
      .setFontWeight('bold').setBackground('#EFEDE6');
  }
  return sh;
}

function getPhotoFolder_() { return getFolder_('PHOTO_FOLDER_ID', PHOTO_FOLDER_NAME); }
function getDiaryFolder_() { return getFolder_('DIARY_FOLDER_ID', DIARY_FOLDER_NAME); }

/** 접속한 사람의 사진·영상 폴더 (없으면 그 사람 드라이브에 새로 만듦) */
function getFolder_(key, folderName) {
  const up = PropertiesService.getUserProperties();
  const f = openFolder_(up.getProperty(key));
  if (f) return f;
  return withInitLock_(() => {
    const again = openFolder_(up.getProperty(key));
    if (again) return again;
    let found = openFolder_(PropertiesService.getScriptProperties().getProperty(key)); // 예전 버전 호환
    if (found && !ownedByMe_(found)) found = null;
    if (!found) {
      const it = DriveApp.getFoldersByName(folderName);
      while (it.hasNext()) { const c = it.next(); if (!c.isTrashed() && ownedByMe_(c)) { found = c; break; } }
    }
    if (!found) found = DriveApp.createFolder(folderName);
    up.setProperty(key, found.getId());
    return found;
  });
}

function openFolder_(id) {
  if (!id) return null;
  try { const f = DriveApp.getFolderById(id); return f.isTrashed() ? null : f; } catch (e) { return null; }
}

/** 파일·폴더 주인이 지금 접속한 사람인지 */
function ownedByMe_(item) {
  try {
    const o = item.getOwner();
    return !!o && o.getEmail() === Session.getEffectiveUser().getEmail();
  } catch (e) { return false; }
}

/** 시트·폴더를 처음 만들 때만 쓰는 잠금 (두 개가 동시에 만들어지는 것 방지) */
function withInitLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function toDiary_(r) {
  const videoId = String(r[8] || '');
  return {
    id: String(r[0]), date: normDate_(r[1]),
    weight: num_(r[2]), muscle: num_(r[3]), fat: num_(r[4]), fatPct: num_(r[5]),
    memo: String(r[6] || ''),
    photoIds: String(r[7] || '').split(',').filter(String),
    videoId,
    videoUrl: videoId ? 'https://drive.google.com/file/d/' + videoId + '/view' : '',
  };
}

function checkMonth_(m) {
  m = String(m || '').trim();
  if (!/^\d{4}-\d{2}$/.test(m)) throw new Error('월 형식이 올바르지 않아요.');
  return m;
}

/** '월간리뷰' 시트에서 그 달의 행 번호 (없으면 0). 월은 글자('2026-12')로 저장 */
function findMonthRow_(sh, month) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const vals = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    const v = vals[i][0];
    const m = v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM') : String(v).trim();
    if (m === month) return i + 2;
  }
  return 0;
}

function inFolders_(file, folderIds) {
  const it = file.getParents();
  while (it.hasNext()) if (folderIds.indexOf(it.next().getId()) >= 0) return true;
  return false;
}

function trash_(fileId) {
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { /* 이미 지워진 파일 */ }
}

function readRows_(type) {
  const sh = getSheet_(type);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SHEETS[type].headers.length).getValues();
}

function readDates_(type) {
  const sh = getSheet_(type);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 2, last - 1, 1).getValues().map(r => normDate_(r[0]));
}

function toWorkout_(r) {
  let sets = [];
  try { sets = JSON.parse(r[5] || '[]'); } catch (e) { /* 손으로 고친 행 */ }
  const rest = (r[10] !== '' && r[10] != null)
    ? num_(r[10])
    : sets.reduce((sum, s) => sum + num_(s.rest), 0); // 예전 행은 세트에서 계산
  return {
    id: String(r[0]), date: normDate_(r[1]), part: String(r[2]), name: String(r[3]),
    summary: String(r[4] || ''), sets, duration: num_(r[6]), volume: num_(r[7]), memo: String(r[8] || ''), rest,
    equip: String(r[11] || ''), // '프리웨이트' | '머신' | '' (예전 기록)
  };
}

function toMeal_(r) {
  return {
    id: String(r[0]), date: normDate_(r[1]), type: String(r[2]), name: String(r[3]), memo: String(r[4] || ''),
    carbs: num_(r[5]), protein: num_(r[6]), fat: num_(r[7]), kcal: num_(r[8]), photoId: String(r[9] || ''),
  };
}

function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v).trim();
}

function checkDate_(d) {
  d = String(d || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) throw new Error('날짜 형식이 올바르지 않아요.');
  return d;
}

/** 기록 쓰기 잠금 — 사람마다 따로 (다른 사람 저장을 기다리지 않음) */
function withLock_(fn) {
  const lock = LockService.getUserLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function num_(v) { const n = Number(v); return isFinite(n) && n > 0 ? n : 0; }
function round1_(n) { return Math.round(n * 10) / 10; }
function text_(v) { return String(v == null ? '' : v).trim().slice(0, 500); }
/** '='로 시작하는 글자가 수식으로 해석되지 않게 막음 */
function safe_(s) { return /^[=+]/.test(s) ? "'" + s : s; }
