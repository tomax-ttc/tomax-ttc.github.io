// TOMAX Rating アプリ（サーバー側）
const P = 'シングルス', R = '試合記録';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('TOMAX Rating')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function check_(name, value) {
  const v = PropertiesService.getScriptProperties().getProperty(name);
  if (!v || String(value) !== v) throw new Error(name === 'ADMIN' ? 'コーチ用暗証番号が違います' : '合言葉が違います');
}

const roster_ = mode => SpreadsheetApp.getActive().getSheetByName(mode === 'D' ? 'ダブルス' : P);

function players_(mode) {
  return roster_(mode).getDataRange().getValues().slice(1)
    .map((r, i) => ({ row: i + 2, no: Number(r[0]), name: r[1], team: r[2], rating: Number(r[4]) }))
    .filter(p => p.no && p.name);
}

function getPlayers(key, mode) {
  check_('KEY', key);
  return players_(mode);
}

// diff = 勝者Rating − 敗者Rating
function points_(diff, games) {
  const a = Math.abs(diff);
  const limits = [12, 37, 62, 87, 112, 137, 162, 187, 212, 237];
  let i = limits.findIndex(x => a <= x);
  if (i < 0) i = 10;
  let pt;
  if (diff >= 0) {
    pt = a <= 137 ? [8, 7, 6, 5, 4, 3][i] : a <= 187 ? 2 : a <= 237 ? 1 : 0;
  } else {
    pt = [8, 10, 13, 16, 20, 25, 30, 35, 40, 45, 50][i];
  }
  return games === 1 ? Math.round(pt * 85 / 100) : pt; // 1ゲームマッチは15%減（四捨五入）
}

function judge_(games, scores) {
  if (![1, 3, 5].includes(games)) throw new Error('形式を選んでください');
  const need = (games + 1) / 2;
  let a = 0, b = 0;
  scores.forEach((s, i) => {
    const x = s[0], y = s[1], hi = Math.max(x, y), lo = Math.min(x, y);
    const ok = Number.isInteger(x) && Number.isInteger(y) && lo >= 0 &&
      ((hi === 11 && lo <= 9) || (hi > 11 && hi - lo === 2));
    if (!ok) throw new Error('第' + (i + 1) + 'ゲームの点数を確認してください');
    if (a === need || b === need) throw new Error('勝敗が決まった後のゲームが入力されています');
    x > y ? a++ : b++;
  });
  if (a !== need && b !== need) throw new Error('ゲーム数が足りません');
  return { aWon: a > b, sets: a + '-' + b };
}

// save=false は確認のみ、true で記録
function submitMatch(key, m, save) {
  check_('KEY', key);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const list = players_(m.mode);
    const A = list.find(p => p.no === Number(m.a)), B = list.find(p => p.no === Number(m.b));
    if (!A || !B || A.no === B.no) throw new Error('選手番号を確認してください');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(m.date)) throw new Error('試合日を入力してください');
    const games = Number(m.games);
    const j = judge_(games, m.scores);
    const w = j.aWon ? A : B, l = j.aWon ? B : A;
    const pt = points_(w.rating - l.rating, games);
    const result = { winner: w.name, loser: l.name, sets: j.sets, pt: pt,
      wBefore: w.rating, lBefore: l.rating, saved: !!save };
    if (save) {
      const pos = transcribe_(m.mode, m.date, A, B, m.scores, j.sets);
      const ss = SpreadsheetApp.getActive(), sh = roster_(m.mode);
      sh.getRange(w.row, 5).setValue(w.rating + pt);
      sh.getRange(l.row, 5).setValue(l.rating - pt);
      ss.getSheetByName(R).appendRow([m.date, games + 'ゲームマッチ', A.no, A.name, B.no, B.name,
        m.scores.map(s => s[0] + ':' + s[1]).join(' / '), w.no, l.no, pt, '', new Date(), m.mode, pos.file, pos.sheet, pos.slot]);
    }
    return result;
  } finally {
    lock.releaseLock();
  }
}

// 直前の1件を取り消す（コーチ用）
function undoLast(key, pin, mode) {
  check_('KEY', key);
  check_('ADMIN', pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive(), log = ss.getSheetByName(R), sh = roster_(mode);
    const v = log.getDataRange().getValues();
    for (let i = v.length - 1; i > 0; i--) {
      if (v[i][10] || v[i][12] !== mode) continue;
      const list = players_(mode);
      const w = list.find(p => p.no === v[i][7]), l = list.find(p => p.no === v[i][8]);
      if (!w || !l) throw new Error('名簿に選手がいません');
      clearSlot_(v[i][13], v[i][14], v[i][15]);
      sh.getRange(w.row, 5).setValue(w.rating - v[i][9]);
      sh.getRange(l.row, 5).setValue(l.rating + v[i][9]);
      log.getRange(i + 1, 11).setValue('取消');
      return v[i][3] + ' 対 ' + v[i][5] + ' を取り消しました';
    }
    throw new Error('取り消せる記録がありません');
  } finally {
    lock.releaseLock();
  }
}
