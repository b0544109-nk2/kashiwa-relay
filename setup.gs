/**
 * KASHIWAリレーマラソン しおり｜ラップ記録のセットアップ用 Apps Script
 *
 * 使い方（1回だけ）:
 *   1. https://script.google.com/ で「新しいプロジェクト」を作り、このファイルの中身を全部貼る
 *   2. 関数の選択で setup を選んで「実行」→ Googleの許可画面で許可する
 *   3. 実行ログに出た「シートID」を Claude に伝える（config.js を作ってサイトにつなぎます）
 *
 * 作られるもの:
 *   - スプレッドシート「KASHIWAリレー記録（データ）」… タブ「記録」「設定」
 *   - フォーム1つ … しおりの記録係モードが裏で送信する内部用。人が直接開くものではありません
 *   - スプレッドシートの共有を「リンクを知っている全員が閲覧可」に設定
 *
 * 注意:
 *   - タブの名前とフォームの質問の文言は変えないでください（サイトが名前で探しています）
 *   - シートは誰でも読める設定です。記録（周回・時刻・走った人のニックネーム）以外は書かないでください
 *   - 2回実行すると、シートとフォームがもう1組できます（古いほうは消してOK）
 */

const SETUP = {
  title: 'KASHIWAリレー記録',
  pageUrl: 'https://b0544109-nk2.github.io/kashiwa-relay/',
};

// フォームの質問（この順番でシートの B〜D 列になる。A列はフォームの送信時刻）
const RECORD_Q = { kind: '種類', id: 'ID', body: '内容' };

function setup() {
  const ss = SpreadsheetApp.create(SETUP.title + '（データ）');
  const ssId = ss.getId();

  const built = buildForm_(SETUP.title + '｜記録（内部用・直接開かない）', RECORD_Q, 'body');
  built.form.setDestination(FormApp.DestinationType.SPREADSHEET, ssId);
  SpreadsheetApp.flush();

  const book = SpreadsheetApp.openById(ssId);
  const recSheet = findResponseSheet_(ssId, built.form).setName('記録');

  const config = {
    sheetId: ssId,
    base: SETUP.pageUrl,
    form: entries_(built),
  };

  const settings = book.getSheets().filter(s => !s.getFormUrl())[0] || book.insertSheet();
  settings.setName('設定');
  settings.getRange(1, 1, 5, 2).setValues([
    ['項目', '値'],
    ['シートID', ssId],
    ['公開ページ', SETUP.pageUrl],
    ['config', JSON.stringify(config)],
    ['メモ', 'このスプシは「リンクを知っている全員が閲覧可」です。タブ名とフォームの質問は変えないでください。記録をやり直したいときは「記録」タブの2行目以降を消せば空に戻ります。'],
  ]);
  settings.setColumnWidth(1, 160).setColumnWidth(2, 720).setFrozenRows(1);

  try { [settings, recSheet].forEach((s, i) => { book.setActiveSheet(s); book.moveActiveSheet(i + 1); }); } catch (e) {}

  shareAndLog_(book, config);
}

// setup が途中で止まったとき用：できているシートから config を出し直す
function finish() {
  const files = DriveApp.getFilesByName(SETUP.title + '（データ）');
  let newest = null;
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    if (!newest || f.getDateCreated() > newest.getDateCreated()) newest = f;
  }
  if (!newest) throw new Error('「' + SETUP.title + '（データ）」が見つかりません。setup をもう一度実行してください。');
  const book = SpreadsheetApp.openById(newest.getId());
  const settings = book.getSheetByName('設定');
  const row = settings && settings.getDataRange().getValues().find(r => r[0] === 'config');
  if (!row) throw new Error('設定タブに config がありません。このスプレッドシートとフォームをゴミ箱に入れて、setup をもう一度実行してください。');
  shareAndLog_(book, JSON.parse(row[1]));
}

function shareAndLog_(book, config) {
  let shared = true;
  try {
    DriveApp.getFileById(book.getId()).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    shared = false;
  }
  Logger.log([
    '✅ セットアップ完了',
    'シートID: ' + book.getId(),
    'スプレッドシート: ' + book.getUrl(),
    shared ? '共有設定: リンクを知っている全員が閲覧可にしました'
           : '⚠ 共有設定を変更できませんでした。スプシの「共有」→「リンクを知っている全員」→「閲覧者」にしてください',
    '',
    '↓ config.js の中身（Claude に「シートID」だけ伝えればOK）',
    'window.KRM_CONFIG = ' + JSON.stringify(config, null, 2) + ';',
  ].join('\n'));
}

function buildForm_(title, questions, paragraphKey) {
  const f = FormApp.create(title);
  f.setDescription('KASHIWAリレーマラソンのしおりから自動で送られる内部用のフォームです。直接回答しないでください。');
  try { f.setCollectEmail(false); } catch (e) {}
  try { f.setLimitOneResponsePerUser(false); } catch (e) {}
  try { f.setShowLinkToRespondAgain(false); } catch (e) {}
  publish_(f);
  // 選択肢の不一致で送信が弾かれないよう、すべて自由記述にする
  const items = {};
  Object.keys(questions).forEach(k => {
    items[k] = k === paragraphKey ? f.addParagraphTextItem().setTitle(questions[k])
                                  : f.addTextItem().setTitle(questions[k]);
  });
  return { form: f, items: items };
}

function publish_(f) {
  try { if (typeof f.setPublished === 'function') f.setPublished(true); } catch (e) {}
  f.setAcceptingResponses(true);
}

// 送信先URLと entry 番号（公開ページのHTMLにある本当の番号。item.getId() とは別物）
function entries_(built) {
  const publishedUrl = built.form.getPublishedUrl();
  const idMap = extractAnswerIds_(publishedUrl);
  const out = { action: publishedUrl.replace(/\/viewform.*$/, '/formResponse'), entries: {} };
  Object.keys(built.items).forEach(k => {
    const id = idMap[built.items[k].getId()];
    if (!id) throw new Error('entry番号を特定できませんでした: ' + built.items[k].getTitle());
    out.entries[k] = 'entry.' + id;
  });
  return out;
}

function extractAnswerIds_(publishedUrl) {
  const html = UrlFetchApp.fetch(publishedUrl, { followRedirects: true, muteHttpExceptions: true }).getContentText();
  const m = html.match(/FB_PUBLIC_LOAD_DATA_ = ([\s\S]*?);\s*<\/script>/);
  if (!m) throw new Error('フォームの構造を読み取れませんでした（FB_PUBLIC_LOAD_DATA_ が見つかりません）');
  const map = {};
  JSON.parse(m[1])[1][1].forEach(it => { if (it[4] && it[4][0]) map[it[0]] = it[4][0][0]; });
  return map;
}

function findResponseSheet_(ssId, form) {
  const formId = form.getId();
  for (let i = 0; i < 10; i++) {
    const hit = SpreadsheetApp.openById(ssId).getSheets().find(s => {
      const url = s.getFormUrl();
      if (!url) return false;
      if (url.indexOf(formId) >= 0) return true;
      try { return FormApp.openByUrl(url).getId() === formId; } catch (e) { return false; }
    });
    if (hit) return hit;
    Utilities.sleep(1500);
  }
  throw new Error('フォームの回答シートが見つかりませんでした：' + form.getTitle());
}
