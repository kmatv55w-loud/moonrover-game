/**
 * 命令を送って氷を探せ！月面ローバー「コマンド送信」ミッション
 * Google Apps Script バックエンド
 *
 * 【機能】
 * - Webアプリとして index.html を配信
 * - 「ステージ設定」シートからステージを読み込み（中学生がシート上でステージ作成可能！）
 * - 「クリア記録」シートにスコアを保存し、トップ10ランキングを返す
 */

const STAGE_SHEET_NAME = 'ステージ設定';
const SCORE_SHEET_NAME = 'クリア記録';

// ステージ作成エディターを開くための数字パスワード（好きな数字に変更できます）
const EDITOR_PASSCODE = '1234';

/**
 * Webアプリ＆JSON API（GitHub Pages連携用）のエントリポイント
 * - ?action=ranking : トップ10ランキングをJSONで返す
 * - ?action=stages  : ステージ一覧をJSONで返す
 * - パラメータなし  : GAS単体Webアプリとして index.html を表示
 */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';
  if (action === 'ranking') {
    return jsonResponse_({ ok: true, ranking: getRanking() });
  }
  if (action === 'stages') {
    return jsonResponse_({ ok: true, stages: getStages() });
  }

  const template = HtmlService.createTemplateFromFile('index');
  template.editorPasscode = EDITOR_PASSCODE;
  return template.evaluate()
    .setTitle('月面ローバー コマンド送信ミッション')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * GitHub PagesからのPOSTリクエストを受け取るAPI（CORSプリフライト回避のため text/plain JSON を受理）
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';

    if (action === 'saveScore') {
      const ranking = saveClearRecord(body.payload || {});
      return jsonResponse_({ ok: true, ranking: ranking });
    }
    if (action === 'saveStage') {
      const stages = saveStage(body.payload || {});
      return jsonResponse_({ ok: true, stages: stages });
    }
    if (action === 'deleteStage') {
      const stages = deleteStage(body.stageId);
      return jsonResponse_({ ok: true, stages: stages });
    }
    return jsonResponse_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * デフォルトのステージ一覧（初回自動セットアップ用）
 * マップ記号:
 *   S = スタート, G = ゴール(月の氷), R = 岩, C = クレーター, E = エネルギー結晶(+100pt), . = 通れる月面
 *   行の区切りは「/」または改行
 */
function getDefaultStages_() {
  return [
    [1, 'はじめての月面たんさ', '★☆☆ かんたん', 3, 'E', '...../...../.S..G/...../.....'],
    [2, 'ジャンプで穴をとびこえろ', '★☆☆ かんたん', 4, 'N', '....G/..C../..E../..C../..S..'],
    [3, '岩をよけて穴をとびこえろ', '★★☆ ふつう', 10, 'E', '.C..G/.C.R./S..E./.R.C./.....'],
    [4, 'エネルギー回収ミッション', '★★☆ ふつう', 9, 'N', 'G..../.RRR./E..E./.C.R./..S..'],
    [5, '月面大迷路チャレンジ', '★★★ むずかしい', 11, 'E', 'S.R..G/..RE.C/E...R./.CR.../.RR.../....C.']
  ];
}

/**
 * 「ステージ設定」シートを取得（なければ自動作成）
 */
function getOrCreateStageSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(STAGE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(STAGE_SHEET_NAME);
    const headers = ['ステージ番号', 'ステージ名', '難易度', '目標コマンド数', '初期向き(N/E/S/W)', 'マップデータ(.=道 S=開始 G=ゴール R=岩 C=穴 E=結晶)'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#0f172a')
      .setFontColor('#ffffff');
    const defaults = getDefaultStages_();
    sheet.getRange(2, 1, defaults.length, headers.length).setValues(defaults);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(2, 200);
    sheet.setColumnWidth(3, 130);
    sheet.setColumnWidth(6, 360);
  }
  return sheet;
}

/**
 * 「クリア記録」シートを取得（なければ自動作成）
 */
function getOrCreateScoreSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SCORE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SCORE_SHEET_NAME);
    const headers = ['日時', 'ニックネーム', 'ステージ', 'スコア', 'コマンド数', '星評価'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#1e293b')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 140);
    sheet.setColumnWidth(3, 160);
  }
  return sheet;
}

/**
 * 初回セットアップ用（GASエディタから手動実行してもOK）
 */
function setupSheets() {
  getOrCreateStageSheet_();
  getOrCreateScoreSheet_();
}

/**
 * スプレッドシートから全ステージ設定を取得
 */
function getStages() {
  const sheet = getOrCreateStageSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const stages = [];
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (!r[5]) continue;
    const rawMap = String(r[5]).trim();
    const grid = rawMap.split(/[\/\r\n]+/).map(function(line) {
      return line.trim();
    }).filter(function(line) {
      return line.length > 0;
    });
    if (grid.length === 0) continue;

    stages.push({
      id: Number(r[0]) || (i + 1),
      name: String(r[1] || ('ステージ ' + (i + 1))),
      diff: String(r[2] || '★★☆ ふつう'),
      par: Math.max(1, Number(r[3]) || 8),
      dir: String(r[4] || 'E').trim().toUpperCase(),
      grid: grid
    });
  }
  return stages;
}

/**
 * エディターからステージを保存（同じIDがあれば上書き、なければ新規追加）
 * @param {Object} stageObj { id, name, diff, par, dir, grid }
 */
function saveStage(stageObj) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = getOrCreateStageSheet_();
    const lastRow = sheet.getLastRow();

    const name = String(stageObj.name || 'オリジナルステージ').trim().slice(0, 24) || 'オリジナルステージ';
    const diff = String(stageObj.diff || '★★☆ ふつう');
    const par = Math.max(1, Math.floor(Number(stageObj.par) || 8));
    const dir = ['N', 'E', 'S', 'W'].indexOf(stageObj.dir) >= 0 ? stageObj.dir : 'E';
    const mapStr = Array.isArray(stageObj.grid) ? stageObj.grid.join('/') : String(stageObj.grid || '');

    let targetRow = -1;
    let stageId = Number(stageObj.id) || 0;
    let maxId = 0;

    if (lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        const val = Number(ids[i][0]) || 0;
        if (val > maxId) maxId = val;
        if (stageId > 0 && val === stageId) {
          targetRow = i + 2;
        }
      }
    }

    if (targetRow > 0) {
      sheet.getRange(targetRow, 1, 1, 6).setValues([[stageId, name, diff, par, dir, mapStr]]);
    } else {
      const newId = stageId > 0 ? stageId : (maxId + 1);
      sheet.appendRow([newId, name, diff, par, dir, mapStr]);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getStages();
}

/**
 * 指定IDのステージを削除
 */
function deleteStage(stageId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = getOrCreateStageSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (Number(ids[i][0]) === Number(stageId)) {
          sheet.deleteRow(i + 2);
          break;
        }
      }
      SpreadsheetApp.flush();
    }
  } finally {
    lock.releaseLock();
  }
  return getStages();
}

/**
 * スコアを保存し、最新ランキングを返す
 */
function saveClearRecord(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = getOrCreateScoreSheet_();
    const name = String(payload.name || 'ななし').trim().slice(0, 12) || 'ななし';
    const stageLabel = String(payload.stageLabel || 'ステージ1');
    const score = Math.max(0, Math.floor(Number(payload.score) || 0));
    const steps = Math.max(1, Math.floor(Number(payload.steps) || 1));
    const stars = Math.min(3, Math.max(1, Math.floor(Number(payload.stars) || 1)));

    sheet.appendRow([new Date(), name, stageLabel, score, steps, '★'.repeat(stars)]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getRanking();
}

/**
 * ランキング用レコードを取得（総合トップ10＋各ステージ別トップ10をまとめて返す）
 */
function getRanking() {
  const sheet = getOrCreateScoreSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const rows = values.map(function(r) {
    return {
      name: String(r[1]),
      stageLabel: String(r[2]),
      score: Number(r[3]) || 0,
      steps: Number(r[4]) || 0,
      stars: String(r[5] || '★')
    };
  });

  rows.sort(function(a, b) {
    if (b.score !== a.score) return b.score - a.score;
    return a.steps - b.steps;
  });

  // 各ステージごとに上位10件を抽出（データ量を軽く保ちつつ全ステージ別ランキングに対応）
  const stageCounts = {};
  const result = [];
  for (let i = 0; i < rows.length; i++) {
    const item = rows[i];
    const key = item.stageLabel || 'その他';
    stageCounts[key] = (stageCounts[key] || 0) + 1;
    if (stageCounts[key] <= 10 || result.length < 10) {
      result.push(item);
    }
  }
  return result;
}
