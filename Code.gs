/**
 * 桜台自治会 会員確認システム 第1.2版
 * ------------------------------------------------------------
 * Googleスプレッドシートに紐づけて使う Google Apps Script です。
 * 作り方はイベント申込システムと同じで、別のスプレッドシート・別のミニアプリとして動きます。
 *
 * 【スクリプト プロパティ】（Apps Script の「プロジェクトの設定」→「スクリプト プロパティ」）
 *   LINE_CHANNEL_ID      : 会員確認用 LINEミニアプリ チャネルのチャネルID
 *                          （開発用・審査用・本番用で違う場合はカンマ区切りで複数指定）
 *   LINE_MESSAGING_TOKEN : 自治会公式LINE（Messaging API チャネル）の
 *                          チャネルアクセストークン（長期）。予約・イベント申込と同じものでよい
 *
 * 【会員確認の流れ】
 *   1. 会員が公式LINEのリッチメニューから会員確認の画面を開き、氏名・班などを入れて送る（状態＝確認待ち）
 *   2. 担当者に公式LINEで「新しい申し込みがあります」と届く
 *   3. 担当者が名簿と照らして、担当者タブで「確認済みにする」か「お断り」を押す
 *   4. 本人に公式LINEで結果が届く
 *   1人のLINEにつき、確認待ち・確認済みの登録は1件だけです。
 */

const TZ = 'Asia/Tokyo';
const SH = { MEMBER: '会員', STAFF: '担当者', CHOICE: '選択肢', CONF: '設定' };

// 「会員」シートの列（1行＝1件の申し込み）
const MEMBER_HEADERS = ['受付ID', '受付日時', 'LINEユーザーID', 'LINEの表示名', '氏名', '氏名ふりがな', '世帯代表者名',
  '班名', '地区PTA班名', 'コメント', '状態', '処理日時', '処理した担当者', '本人に伝えた理由', '担当メモ'];
const MB = { ID: 0, CREATED: 1, USER: 2, LINE_NAME: 3, NAME: 4, KANA: 5, HEAD: 6,
  HAN: 7, PTA: 8, COMMENT: 9, STATUS: 10, UPDATED: 11, BY: 12, REASON: 13, MEMO: 14 };

// 状態。「確認待ち」「確認済み」が今の登録。「お断り」「取り消し」は履歴として残る
const ST = { WAIT: '確認待ち', OK: '確認済み', NG: 'お断り', CANCEL: '取り消し' };
const LIVE = [ST.WAIT, ST.OK];

// 「選択肢」シートの初期値（シートで足したり消したりできる）
const CHOICE_HEADERS = ['班名', '地区PTA班名'];
const HAN_DEFAULTS = ['1-1', '2-1', '2-2', '2-3', '3-1', '3-2', '3-3', '4-1', '4-2', '5-1', '5-2', '5-3', '5-4',
  '6-1', '6-2', '6-3', '7-1', '7-2', '7-3', '8-1', '9-1', '10-1', '10-2', 'その他', '地区PTAのみ'];
const PTA_DEFAULTS = ['1~2', '3', '4', '5', '6~7', '8~9~10'];
// 班名でこれを選んだときは、地区PTA班名を必ず選んでもらう
const PTA_ONLY = '地区PTAのみ';

// 「担当者」シートの列（担当をやめた人は行を削除する）
const STAFF_HEADERS = ['LINEユーザーID', '氏名', '登録日時'];
const SF = { USER: 0, NAME: 1, CREATED: 2 };

// 「設定」シートの項目と初期値（合言葉は setup で自動作成）
const CONF_DEFAULTS = [
  ['問い合わせ先', '（要変更）桜台自治会 総務部', 'LINEのお知らせと画面に表示します'],
  ['担当者の合言葉', '', '画面の「担当者の方はこちら」で入れると担当者になります。担当者以外には教えないでください'],
  ['担当者への新着通知', 'する', '「する」にすると、申し込み・変更・取り消しのたびに担当者全員へLINEで知らせます'],
];

// 入力できる文字数
const MAX = { NAME: 40, COMMENT: 500, REASON: 200 };

/* ============================================================
 * 初期設定（最初に1回、版を上げたときにもう1回実行）
 * ============================================================ */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 班名「1-1」などが日付に変わらないよう、文字列の書式にしておく
  const mb = ensureSheet_(ss, SH.MEMBER, MEMBER_HEADERS);
  [MB.HAN, MB.PTA].forEach(c => mb.getRange(2, c + 1, mb.getMaxRows() - 1, 1).setNumberFormat('@'));
  mb.getRange(2, MB.CREATED + 1, mb.getMaxRows() - 1, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  mb.getRange(2, MB.UPDATED + 1, mb.getMaxRows() - 1, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  setListValidation_(mb, MB.STATUS, Object.values(ST));

  ensureSheet_(ss, SH.STAFF, STAFF_HEADERS);

  const ch = ensureSheet_(ss, SH.CHOICE, CHOICE_HEADERS);
  ch.getRange(2, 1, ch.getMaxRows() - 1, 2).setNumberFormat('@');
  if (ch.getLastRow() < 2) {
    const rows = Math.max(HAN_DEFAULTS.length, PTA_DEFAULTS.length);
    const values = [];
    for (let i = 0; i < rows; i++) values.push([HAN_DEFAULTS[i] || '', PTA_DEFAULTS[i] || '']);
    ch.getRange(2, 1, rows, 2).setValues(values);
  }
  ch.autoResizeColumns(1, 2);

  const conf = ensureSheet_(ss, SH.CONF, ['項目', '値', '説明']);
  const existing = dataRows_(conf, 1).map(r => String(r[0]).trim());
  CONF_DEFAULTS.forEach(([key, value, note]) => {
    if (existing.indexOf(key) < 0) conf.appendRow([key, value, note]);
  });
  // 合言葉が空なら作る
  dataRows_(conf, 2).forEach((r, i) => {
    if (String(r[0]).trim() === '担当者の合言葉') {
      const cell = conf.getRange(i + 2, 2);
      cell.setNumberFormat('@');
      if (!String(r[1]).trim()) cell.setValue(randomCode_(8));
      console.log('担当者の合言葉：' + cell.getValue());
    }
  });
  conf.autoResizeColumns(1, 3);

  // 最初からある空のシートを消す
  ['シート1', 'Sheet1'].forEach(name => {
    const s = ss.getSheetByName(name);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}

// シートがなければ作り、見出しが足りなければ右に書き足す（既存の見出しとデータは変えない）
function ensureSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const width = Math.max(sh.getLastColumn(), headers.length);
  const current = sh.getLastRow() > 0 ? sh.getRange(1, 1, 1, width).getValues()[0] : [];
  headers.forEach((h, i) => {
    if (!String(current[i] == null ? '' : current[i]).trim()) sh.getRange(1, i + 1).setValue(h).setFontWeight('bold');
  });
  if (sh.getFrozenRows() === 0) sh.setFrozenRows(1);
  return sh;
}

function setListValidation_(sh, col, list) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build();
  sh.getRange(2, col + 1, sh.getMaxRows() - 1, 1).setDataValidation(rule);
}

/* ============================================================
 * スプレッドシートのメニュー（担当者がシートから処理するとき）
 * ============================================================ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('会員確認')
    .addItem('選んだ行を「確認済み」にして知らせる', 'menuApprove')
    .addItem('選んだ行を「お断り」にして知らせる', 'menuReject')
    .addSeparator()
    .addItem('班ごとの人数を見る', 'menuCount')
    .addToUi();
}

function menuApprove() { decideFromMenu_(ST.OK); }
function menuReject() { decideFromMenu_(ST.NG); }

function decideFromMenu_(status) {
  changed_();
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== SH.MEMBER) { ui.alert('「会員」シートで、処理する行を選んでから実行してください。'); return; }
  const rows = {};
  sh.getActiveRangeList().getRanges().forEach(r => {
    for (let i = r.getRow(); i < r.getRow() + r.getNumRows(); i++) if (i >= 2) rows[i] = true;
  });
  const targets = readMembers_().filter(m => rows[m.row]);
  if (!targets.length) { ui.alert('処理する行を選んでください（2行目から下）。'); return; }
  const waiting = targets.filter(m => m.status === ST.WAIT);
  if (!waiting.length) { ui.alert('選んだ行に「確認待ち」の申し込みがありません。'); return; }
  let reason = '';
  if (status === ST.NG) {
    const res = ui.prompt('お断りの理由', '本人に伝える理由を入れてください（例：名簿で確認できませんでした）', ui.ButtonSet.OK_CANCEL);
    if (res.getSelectedButton() !== ui.Button.OK) return;
    reason = clean_(res.getResponseText(), MAX.REASON);
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let sent = 0;
  try {
    const messages = waiting.map(m => decide_(m, status, 'シート', reason));
    flush_();
    sent = pushAll_(messages);
  } finally {
    lock.releaseLock();
  }
  ui.alert(`${waiting.length}件を「${status}」にしました。LINEのお知らせ：${sent}件送信` +
    (targets.length > waiting.length ? `\n（確認待ちでない${targets.length - waiting.length}件はそのままです）` : ''));
}

function menuCount() {
  changed_();
  const c = countByHan_(readMembers_().filter(m => m.status === ST.OK));
  const lines = c.han.map(x => `${x.name}：${x.count}人`);
  if (c.pta.length) lines.push('', '地区PTA班', ...c.pta.map(x => `${x.name}：${x.count}人`));
  SpreadsheetApp.getUi().alert(`確認済み ${c.total}人\n\n` + (lines.join('\n') || '（まだいません）'));
}

/* ============================================================
 * 画面からの呼び出し（POST）
 * ============================================================ */
const ACTIONS = {
  init: actInit_,
  submit: actSubmit_,
  cancel: actCancel_,
  staffRegister: actStaffRegister_,
  staffList: actStaffList_,
  staffApprove: actStaffApprove_,
  staffReject: actStaffReject_,
  staffCancel: actStaffCancel_,
};

function doPost(e) {
  changed_();
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'リクエストの形式が正しくありません。' });
  }
  try {
    if (!Object.prototype.hasOwnProperty.call(ACTIONS, req.action)) fail_('不明な操作です。');
    const user = verifyIdToken_(req.idToken);
    return json_(Object.assign({ ok: true }, ACTIONS[req.action](user, req)));
  } catch (err) {
    if (err && err.userMessage) return json_(Object.assign({ ok: false, error: err.userMessage }, err.extra || {}));
    console.error(err && err.stack ? err.stack : err);
    return json_({ ok: false, error: 'サーバーでエラーが起きました。時間をおいてもう一度お試しください。' });
  }
}

function doGet() {
  return json_({ ok: true, message: '桜台自治会 会員確認システムは動いています。' });
}

/* ============================================================
 * 会員向けの操作
 * ============================================================ */

// 画面を開いたときの最初の1回：自分の登録・選択肢・担当者かどうか
function actInit_(user) {
  fillLineName_(user);
  const conf = getSettings_();
  const staff = findStaff_(user.userId);
  return {
    me: myView_(user.userId),
    choices: readChoices_(),
    ptaOnly: PTA_ONLY,
    contact: conf.contact,
    isStaff: !!staff,
    staffName: staff ? staff.name : '',
  };
}

// 今の登録の「LINEの表示名」が空欄なら書き入れる（第1.1版までに登録した人の分を埋めるため）
function fillLineName_(user) {
  if (!user.displayName) return;
  const live = readMembers_().find(m => m.userId === user.userId && LIVE.indexOf(m.status) >= 0);
  if (!live || live.lineName) return;
  sheet_(SH.MEMBER).getRange(live.row, MB.LINE_NAME + 1).setValue(cellText_(user.displayName));
  changed_();
}

// 自分のいちばん新しい申し込み（今の登録がなければ、お断り・取り消しの最後の1件）
function myView_(userId) {
  const mine = readMembers_().filter(m => m.userId === userId);
  if (!mine.length) return null;
  const live = mine.find(m => LIVE.indexOf(m.status) >= 0);
  const m = live || mine.sort((a, b) => b.createdMs - a.createdMs)[0];
  return publicMember_(m, false);
}

// 申し込み、または今の登録の変更
function actSubmit_(user, req) {
  const input = parseInput_(req);
  const conf = getSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let userText, staffText, result;
  try {
    const sh = sheet_(SH.MEMBER);
    const live = readMembers_().find(m => m.userId === user.userId && LIVE.indexOf(m.status) >= 0);
    if (!live) {
      const id = newId_('K', readMembers_().map(m => m.id));
      const row = Array(MEMBER_HEADERS.length).fill('');
      row[MB.ID] = id;
      row[MB.CREATED] = new Date();
      row[MB.USER] = user.userId;
      row[MB.LINE_NAME] = cellText_(user.displayName);
      row[MB.NAME] = cellText_(input.name);
      row[MB.KANA] = cellText_(input.kana);
      row[MB.HEAD] = cellText_(input.head);
      row[MB.HAN] = input.han;
      row[MB.PTA] = input.pta;
      row[MB.COMMENT] = cellText_(input.comment);
      row[MB.STATUS] = ST.WAIT;
      const at = sh.getLastRow() + 1;
      sh.getRange(at, MB.HAN + 1, 1, 2).setNumberFormat('@'); // 「1-1」が日付にならないように
      sh.getRange(at, 1, 1, row.length).setValues([row]);
      flush_();
      result = { isNew: true, backToWait: false };
      userText = `会員確認のお申し込みを受け付けました。\n担当者が確認したら、公式LINEでお知らせします。\n\n${detailText_(input)}\n\n受付番号：${id}` + contactLine_(conf);
      staffText = `【会員確認】新しいお申し込みがあります。\n\n${detailText_(input)}\nLINEの表示名：${user.displayName || '（不明）'}\n\n会員確認の画面の「担当者」タブから確認してください。`;
    } else {
      const changes = diffText_(live, input);
      if (!changes.length) fail_('変わった項目がありません。');
      // コメント以外を変えたときは、もう一度担当者が確認する
      const backToWait = live.status === ST.OK && changes.some(c => c.key !== 'comment');
      const set = (col, v) => sh.getRange(live.row, col + 1).setValue(v);
      sh.getRange(live.row, MB.HAN + 1, 1, 2).setNumberFormat('@');
      set(MB.NAME, cellText_(input.name));
      set(MB.KANA, cellText_(input.kana));
      set(MB.HEAD, cellText_(input.head));
      set(MB.HAN, input.han);
      set(MB.PTA, input.pta);
      set(MB.COMMENT, cellText_(input.comment));
      if (user.displayName) set(MB.LINE_NAME, cellText_(user.displayName));
      if (backToWait) {
        set(MB.STATUS, ST.WAIT);
        set(MB.UPDATED, new Date());
      }
      appendMemo_(sh, live, `本人が変更（前：${changes.map(c => c.before).join('・')}）`);
      flush_();
      result = { isNew: false, backToWait };
      userText = `会員確認の登録内容を変更しました。\n` +
        (backToWait ? '内容が変わったので、担当者がもう一度確認します。確認が済んだら、公式LINEでお知らせします。\n' : '') +
        `\n${detailText_(input)}\n\n受付番号：${live.id}` + contactLine_(conf);
      staffText = `【会員確認】登録内容の変更がありました。\n\n${detailText_(input)}\n\n変わった項目：\n` +
        changes.map(c => `${c.label}：${c.before} → ${c.after}`).join('\n') +
        (backToWait ? '\n\n「確認待ち」に戻りました。担当者タブから確認してください。' : '');
    }
  } finally {
    lock.releaseLock();
  }
  const messages = [{ to: user.userId, text: userText }];
  if (conf.notifyStaff) staffIds_().filter(id => id !== user.userId).forEach(id => messages.push({ to: id, text: staffText }));
  const results = pushResults_(messages);
  return Object.assign(result, { me: myView_(user.userId), notified: results[0] });
}

// 本人が登録を取り消す
function actCancel_(user) {
  const conf = getSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let live;
  try {
    live = readMembers_().find(m => m.userId === user.userId && LIVE.indexOf(m.status) >= 0);
    if (!live) fail_('取り消す登録がありません。画面を開き直してください。');
    const sh = sheet_(SH.MEMBER);
    sh.getRange(live.row, MB.STATUS + 1).setValue(ST.CANCEL);
    sh.getRange(live.row, MB.UPDATED + 1).setValue(new Date());
    sh.getRange(live.row, MB.BY + 1).setValue('本人');
    flush_();
  } finally {
    lock.releaseLock();
  }
  if (conf.notifyStaff) {
    pushAll_(staffIds_().filter(id => id !== user.userId).map(id => ({
      to: id, text: `【会員確認】本人が登録を取り消しました。\n\n${detailText_(live)}\n（取り消す前の状態：${live.status}）`,
    })));
  }
  return { me: myView_(user.userId) };
}

// 画面から来た入力を確かめる
function parseInput_(req) {
  const choices = readChoices_();
  const o = {
    name: clean_(req.name, MAX.NAME).replace(/\s+/g, ' '),
    kana: clean_(req.kana, MAX.NAME).replace(/\s+/g, ' '),
    head: clean_(req.head, MAX.NAME).replace(/\s+/g, ' '),
    han: clean_(req.han, 20),
    pta: clean_(req.pta, 20),
    comment: clean_(req.comment, MAX.COMMENT),
  };
  if (!o.name) fail_('氏名を入力してください。');
  if (!o.kana) fail_('氏名のふりがなを入力してください。');
  if (!o.head) fail_('世帯代表者名を入力してください。');
  if (!o.han) fail_('班名を選んでください。');
  if (choices.han.indexOf(o.han) < 0) fail_('班名の選択肢が変わりました。画面を開き直して、もう一度選んでください。');
  if (o.pta && choices.pta.indexOf(o.pta) < 0) fail_('地区PTA班名の選択肢が変わりました。画面を開き直して、もう一度選んでください。');
  if (o.han === PTA_ONLY && !o.pta) fail_(`班名で「${PTA_ONLY}」を選んだときは、地区PTA班名も選んでください。`);
  return o;
}

const FIELDS = [
  { key: 'name', label: '氏名' },
  { key: 'kana', label: 'ふりがな' },
  { key: 'head', label: '世帯代表者' },
  { key: 'han', label: '班名' },
  { key: 'pta', label: '地区PTA班名' },
  { key: 'comment', label: 'コメント' },
];

// 変わった項目の一覧
function diffText_(before, after) {
  return FIELDS.filter(f => String(before[f.key] || '') !== String(after[f.key] || ''))
    .map(f => ({ key: f.key, label: f.label, before: short_(before[f.key]), after: short_(after[f.key]) }));
}
function short_(v) {
  const s = String(v || '').replace(/\s+/g, ' ');
  return s ? (s.length > 30 ? s.slice(0, 30) + '…' : s) : '（なし）';
}

// お知らせに載せる登録内容
function detailText_(o) {
  return [
    `氏名：${o.name}（${o.kana}）`,
    `世帯代表者：${o.head}`,
    `班名：${o.han}`,
    `地区PTA班名：${o.pta || '（なし）'}`,
  ].concat(o.comment ? [`コメント：${o.comment}`] : []).join('\n');
}

function contactLine_(conf) {
  return conf.contact ? `\n\nお問い合わせ：${conf.contact}` : '';
}

/* ============================================================
 * 担当者の操作
 * ============================================================ */

// 合言葉で担当者になる。続けて5回間違えると1時間入れられない
function actStaffRegister_(user, req) {
  const name = clean_(req.name, MAX.NAME);
  if (!name) fail_('お名前を入力してください。');
  const cache = CacheService.getScriptCache();
  const failKey = 'stafffail:' + user.userId;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= 5) fail_('合言葉を続けて間違えたため、しばらく登録できません。1時間ほどたってからお試しください。');
  const code = String(req.code || '').trim();
  const right = getSettings_().staffCode;
  if (!right || code !== right) {
    cache.put(failKey, String(fails + 1), 3600);
    fail_('合言葉が違います。');
  }
  cache.remove(failKey);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SH.STAFF);
    const found = findStaff_(user.userId);
    if (found) sh.getRange(found.row, SF.NAME + 1).setValue(cellText_(name));
    else sh.appendRow([user.userId, cellText_(name), new Date()]);
    flush_();
  } finally {
    lock.releaseLock();
  }
  return { isStaff: true, staffName: name };
}

// 担当者用の一覧（確認待ち・確認済み・お断り・取り消し）と班ごとの人数
function actStaffList_(user) {
  requireStaff_(user.userId);
  return staffListResult_();
}

function staffListResult_() {
  const all = readMembers_();
  // 確認待ちは古い順（先に来た人から）、それ以外は処理した日の新しい順
  all.sort((a, b) => {
    const wa = a.status === ST.WAIT, wb = b.status === ST.WAIT;
    if (wa !== wb) return wa ? -1 : 1;
    return wa ? a.createdMs - b.createdMs : b.updatedOrCreatedMs - a.updatedOrCreatedMs;
  });
  return {
    members: all.map(m => publicMember_(m, true)),
    counts: countByHan_(all.filter(m => m.status === ST.OK)),
    choices: readChoices_(),
  };
}

function actStaffApprove_(user, req) {
  return staffDecide_(user, req, ST.OK);
}

function actStaffReject_(user, req) {
  return staffDecide_(user, req, ST.NG);
}

// 確認待ちを「確認済み」か「お断り」にして、本人に知らせる
function staffDecide_(user, req, status) {
  const staff = requireStaff_(user.userId);
  const reason = clean_(req.reason, MAX.REASON);
  if (status === ST.NG && !reason) fail_('本人に伝える理由を入れてください。');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let message, m;
  try {
    m = findMember_(req.id);
    if (m.status !== ST.WAIT) fail_(`この申し込みは、すでに「${m.status}」になっています。一覧を読み直しました。`, staffListResult_());
    message = decide_(m, status, staff.name, reason);
    flush_();
  } finally {
    lock.releaseLock();
  }
  const notified = pushAll_([message]) === 1;
  return Object.assign({ notified, name: m.name }, staffListResult_());
}

// 確認済みの登録を、担当者が取り消す（転居・退会など）
function actStaffCancel_(user, req) {
  const staff = requireStaff_(user.userId);
  const reason = clean_(req.reason, MAX.REASON);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let m;
  try {
    m = findMember_(req.id);
    if (LIVE.indexOf(m.status) < 0) fail_(`この登録は、すでに「${m.status}」になっています。一覧を読み直しました。`, staffListResult_());
    const sh = sheet_(SH.MEMBER);
    sh.getRange(m.row, MB.STATUS + 1).setValue(ST.CANCEL);
    sh.getRange(m.row, MB.UPDATED + 1).setValue(new Date());
    sh.getRange(m.row, MB.BY + 1).setValue(cellText_(staff.name));
    sh.getRange(m.row, MB.REASON + 1).setValue(cellText_(reason));
    flush_();
  } finally {
    lock.releaseLock();
  }
  const notified = req.notify ? pushAll_([{
    to: m.userId,
    text: `会員確認の登録を取り消しました。\n\n${detailText_(m)}` + (reason ? `\n\n理由：${reason}` : '') + contactLine_(getSettings_()),
  }]) === 1 : false;
  return Object.assign({ notified, name: m.name }, staffListResult_());
}

// 状態を書き換え、本人へのお知らせを返す（送るのは呼び出し側）
function decide_(m, status, byName, reason) {
  const sh = sheet_(SH.MEMBER);
  sh.getRange(m.row, MB.STATUS + 1).setValue(status);
  sh.getRange(m.row, MB.UPDATED + 1).setValue(new Date());
  sh.getRange(m.row, MB.BY + 1).setValue(cellText_(byName));
  sh.getRange(m.row, MB.REASON + 1).setValue(status === ST.NG ? cellText_(reason) : '');
  const conf = getSettings_();
  const text = status === ST.OK
    ? `会員確認が済みました。ありがとうございます。\n\n${detailText_(m)}` + contactLine_(conf)
    : `会員確認ができませんでした。\n\n理由：${reason || '（なし）'}\n\n内容を確かめて、会員確認の画面からもう一度お申し込みください。` + contactLine_(conf);
  return { to: m.userId, text };
}

function requireStaff_(userId) {
  const staff = findStaff_(userId);
  if (!staff) fail_('担当者として登録されていません。');
  return staff;
}

/* ============================================================
 * 1回の処理の中で、同じシートを何度も読まないための覚え書き
 * ============================================================ */
let MEMO = {};
function memo_(key, fn) {
  if (!(key in MEMO)) MEMO[key] = fn();
  return MEMO[key];
}
function changed_() { MEMO = {}; }
function flush_() { SpreadsheetApp.flush(); changed_(); }
function readMembers_() { return memo_('members', readMembersRaw_).slice(); }
function readStaff_() { return memo_('staff', readStaffRaw_).slice(); }
function readChoices_() { return memo_('choices', readChoicesRaw_); }
function getSettings_() { return memo_('settings', getSettingsRaw_); }

/* ============================================================
 * シートの読み書き
 * ============================================================ */
function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error(`シート「${name}」がありません。setup を実行してください。`);
  return sh;
}

function dataRows_(sh, width) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, width).getValues();
}

function readMembersRaw_() {
  return dataRows_(sheet_(SH.MEMBER), MEMBER_HEADERS.length)
    .map((r, i) => {
      const created = r[MB.CREATED] instanceof Date ? r[MB.CREATED].getTime() : 0;
      const updated = r[MB.UPDATED] instanceof Date ? r[MB.UPDATED].getTime() : 0;
      return {
        row: i + 2,
        id: String(r[MB.ID]).trim(),
        createdMs: created,
        updatedOrCreatedMs: Math.max(created, updated),
        created: fmt_(r[MB.CREATED]),
        updated: fmt_(r[MB.UPDATED]),
        userId: String(r[MB.USER]).trim(),
        lineName: String(r[MB.LINE_NAME]),
        name: String(r[MB.NAME]).trim(),
        kana: String(r[MB.KANA]).trim(),
        head: String(r[MB.HEAD]).trim(),
        han: choiceStr_(r[MB.HAN]),
        pta: choiceStr_(r[MB.PTA]),
        comment: String(r[MB.COMMENT]),
        status: String(r[MB.STATUS]).trim() || ST.WAIT,
        by: String(r[MB.BY]),
        reason: String(r[MB.REASON]),
        memo: String(r[MB.MEMO]),
      };
    })
    .filter(m => m.id || m.name);
}

function readStaffRaw_() {
  return dataRows_(sheet_(SH.STAFF), STAFF_HEADERS.length)
    .map((r, i) => ({ row: i + 2, userId: String(r[SF.USER]).trim(), name: String(r[SF.NAME]).trim() }))
    .filter(s => s.userId);
}

// 「選択肢」シートがない・空のときは、プログラムに書いてある初期値を使う
function readChoicesRaw_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.CHOICE);
  const rows = sh ? dataRows_(sh, 2) : [];
  const pick = col => rows.map(r => choiceStr_(r[col])).filter(Boolean);
  const han = pick(0), pta = pick(1);
  if (!han.length) console.warn('「選択肢」シートに班名がないため、初期値を使います。setup を実行してください。');
  return { han: han.length ? han : HAN_DEFAULTS.slice(), pta: pta.length ? pta : PTA_DEFAULTS.slice() };
}

function getSettingsRaw_() {
  const map = {};
  dataRows_(sheet_(SH.CONF), 2).forEach(r => { map[String(r[0]).trim()] = r[1]; });
  return {
    contact: String(map['問い合わせ先'] || '').trim(),
    staffCode: String(map['担当者の合言葉'] == null ? '' : map['担当者の合言葉']).trim(),
    notifyStaff: String(map['担当者への新着通知'] == null ? 'する' : map['担当者への新着通知']).trim() !== 'しない',
  };
}

function findStaff_(userId) {
  return readStaff_().find(s => s.userId === userId) || null;
}

function staffIds_() {
  return readStaff_().map(s => s.userId);
}

function findMember_(id) {
  const m = readMembers_().find(x => x.id && x.id === String(id || ''));
  if (!m) fail_('申し込みが見つかりません。一覧を読み直してください。');
  return m;
}

function appendMemo_(sh, m, text) {
  const stamp = Utilities.formatDate(new Date(), TZ, 'M/d HH:mm');
  sh.getRange(m.row, MB.MEMO + 1).setValue(cellText_((m.memo ? m.memo + '\n' : '') + `${stamp} ${text}`));
}

// 画面に返す形。forStaff のときだけ、担当者用の項目を足す
function publicMember_(m, forStaff) {
  const o = {
    id: m.id, created: m.created, name: m.name, kana: m.kana, head: m.head, han: m.han, pta: m.pta,
    comment: m.comment, status: m.status, reason: m.reason,
  };
  if (forStaff) Object.assign(o, { lineName: m.lineName, updated: m.updated, by: m.by, memo: m.memo, viaLine: !!m.userId });
  return o;
}

// 班ごとの人数（選択肢シートの順。選択肢にない班名は後ろに）
function countByHan_(list) {
  const choices = readChoices_();
  const tally = (key, order) => {
    const map = {};
    list.forEach(m => { if (m[key]) map[m[key]] = (map[m[key]] || 0) + 1; });
    const names = order.filter(n => map[n]).concat(Object.keys(map).filter(n => order.indexOf(n) < 0));
    return names.map(name => ({ name, count: map[name] }));
  };
  return { total: list.length, han: tally('han', choices.han), pta: tally('pta', choices.pta) };
}

/* ============================================================
 * LINE
 * ============================================================ */

// LINEのIDトークンを確かめて、ユーザーIDと表示名を返す。
// 確かめた結果は最長10分（トークンの期限まで）覚えておき、その間はLINEへの問い合わせを省く
function verifyIdToken_(idToken) {
  if (!idToken) fail_('LINEのログイン情報がありません。画面を閉じて開き直してください。');
  const cache = CacheService.getScriptCache();
  const key = 'idt:' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(idToken), Utilities.Charset.UTF_8));
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const ids = String(prop_('LINE_CHANNEL_ID')).split(',').map(s => s.trim()).filter(Boolean);
  for (const id of ids) {
    const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
      method: 'post',
      payload: { id_token: idToken, client_id: id },
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() === 200) {
      const body = JSON.parse(res.getContentText());
      if (body.sub) {
        // 表示名はIDトークンに入っていればそれを使い、なければ公式LINEのプロフィールから取る
        const user = { userId: body.sub, displayName: clean_(body.name, 60) || profileName_(body.sub) };
        const ttl = Math.min(600, Math.floor(Number(body.exp || 0) - Date.now() / 1000) - 30);
        if (ttl > 10) cache.put(key, JSON.stringify(user), ttl);
        return user;
      }
    }
  }
  fail_('LINEのログインを確認できませんでした。画面を閉じて開き直してください。');
}

// 公式LINEのプロフィールから表示名を取る（公式LINEを友だち追加している人だけ取れる）。取れなければ空文字
function profileName_(userId) {
  try {
    const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/profile/' + encodeURIComponent(userId), {
      headers: { Authorization: 'Bearer ' + prop_('LINE_MESSAGING_TOKEN') },
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() !== 200) {
      console.warn('プロフィール取得失敗 ' + res.getResponseCode() + ' ' + res.getContentText());
      return '';
    }
    return clean_(JSON.parse(res.getContentText()).displayName, 60);
  } catch (err) {
    console.warn('プロフィール取得失敗 ' + err);
    return '';
  }
}

// 何人かにまとめて送る（LINEへの問い合わせを同時に行うので速い）。成功した数を返す
function pushAll_(messages) {
  return pushResults_(messages).filter(Boolean).length;
}

// まとめて送り、1通ずつ成功したかどうか（true／false）を返す
function pushResults_(messages) {
  const list = messages.filter(m => m && m.to);
  if (!list.length) return messages.map(() => false);
  let ok = [];
  try {
    const token = prop_('LINE_MESSAGING_TOKEN');
    const res = UrlFetchApp.fetchAll(list.map(m => ({
      url: 'https://api.line.me/v2/bot/message/push',
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ to: m.to, messages: [{ type: 'text', text: m.text.slice(0, 5000) }] }),
      muteHttpExceptions: true,
    })));
    ok = res.map(r => {
      if (r.getResponseCode() !== 200) console.warn('LINE送信失敗 ' + r.getResponseCode() + ' ' + r.getContentText());
      return r.getResponseCode() === 200;
    });
  } catch (err) {
    console.warn('LINE送信失敗 ' + err);
  }
  let i = 0;
  return messages.map(m => (m && m.to ? !!ok[i++] : false));
}

/* ============================================================
 * 共通の小さな道具
 * ============================================================ */
function prop_(key) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (!v) throw new Error(`スクリプト プロパティ ${key} が設定されていません。`);
  return v;
}

// 画面に見せるエラー。extra は返す JSON に加える項目
function fail_(message, extra) {
  const err = new Error(message);
  err.userMessage = message;
  err.extra = extra;
  throw err;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function fmt_(v) {
  return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy/MM/dd HH:mm') : String(v || '');
}

// 班名を文字にする。シートに手で「1-1」と入れて日付になってしまった場合も「1-1」に戻す
function choiceStr_(v) {
  if (v instanceof Date) return `${Number(Utilities.formatDate(v, TZ, 'M'))}-${Number(Utilities.formatDate(v, TZ, 'd'))}`;
  return String(v == null ? '' : v).trim();
}

// 前後の空白を取り、改行以外の制御文字を除き、長さを制限する
function clean_(v, max) {
  return String(v == null ? '' : v)
    .replace(/[\u0000-\u0009\u000B-\u001F\u007F]/g, '')
    .trim()
    .slice(0, max);
}

// 「=」「+」「@」で始まる文字が計算式として扱われないよう、先頭に ' を付けてシートに書く
// （' はシートには表示されず、読み出すときも付かない）
function cellText_(v) {
  const s = String(v == null ? '' : v);
  return /^[=+@]/.test(s) ? "'" + s : s;
}

function newId_(prefix, used) {
  const taken = {};
  (used || []).forEach(x => { taken[x] = true; });
  let id;
  do {
    id = prefix + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + randomCode_(4);
  } while (taken[id]);
  return id;
}

function randomCode_(n) {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i = 0; i < n; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}
