/**
 * Jamf Pro アプリケーション使用ログ → Google スプレッドシート 集計スクリプト
 *
 * 収集対象: 実行日から見た前月 1 日〜末日のみ
 *
 * 出力シート
 *   - アプリ使用明細 : 日付 × 端末 × アプリ ごとの前面使用時間 / 起動時間（分）
 *   - 端末別日次集計 : 日付 × 端末 ごとの合計値
 *   - 端末別月次集計 : 対象月 × 端末 ごとの合計値（使用ログがない端末も 0 で出力）
 *
 * スクリプトプロパティ（[プロジェクトの設定] > [スクリプト プロパティ]）
 *   JAMF_URL            例: https://yourorg.jamfcloud.com （末尾スラッシュなし）
 *   JAMF_CLIENT_ID      API クライアント ID（推奨）
 *   JAMF_CLIENT_SECRET  API クライアントシークレット
 *   JAMF_USERNAME       （API クライアントを使わない場合のみ）
 *   JAMF_PASSWORD       （同上）
 *   SPREADSHEET_ID      （任意）未設定ならコンテナのスプレッドシートに出力
 */

const CONFIG = {
  DETAIL_SHEET: 'アプリ使用明細',
  SUMMARY_SHEET: '端末別日次集計',
  MONTHLY_SHEET: '端末別月次集計',
  TIMEZONE: 'Asia/Tokyo',
  RUN_DAY_OF_MONTH: 3,         // 毎月この日の 6 時台に前月分を集計（月末分のインベントリ送信待ち）
  PAGE_SIZE: 200,              // 端末一覧取得のページサイズ
  CONCURRENCY: 10,             // 同時リクエスト数（fetchAll 1 回あたりの端末数）
  MAX_RUNTIME_MS: 4.5 * 60 * 1000, // 6 分制限の手前で中断して続きをトリガーで再開
  CONTINUE_HANDLER: 'continueJob',
  JOB_KEY: 'JAMF_USAGE_JOB',
};

const DETAIL_HEADER = ['日付', 'コンピュータID', '端末名', 'シリアル番号', 'ユーザー', 'アプリ名', 'バージョン', '前面使用(分)', '起動時間(分)'];
const SUMMARY_HEADER = ['日付', 'コンピュータID', '端末名', 'シリアル番号', 'ユーザー', '使用アプリ数', '前面使用合計(分)', '起動時間合計(分)', '最長使用アプリ'];
const MONTHLY_HEADER = ['対象月', 'コンピュータID', '端末名', 'シリアル番号', 'ユーザー', '使用日数', '前面使用合計(分)', '前面使用合計(時間)', '起動時間合計(分)', '月間最長使用アプリ', '同アプリ前面使用(分)'];

// ============================================================
// エントリポイント
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Jamf 使用ログ')
    .addItem('接続確認', 'manualCheckConnection')
    .addItem('前月分を集計', 'manualRunLastMonth')
    .addItem('実行状況を確認', 'manualShowStatus')
    .addItem('診断（1 台分のレスポンスを表示）', 'manualDiagnose')
    .addSeparator()
    .addItem('毎月の自動実行を設定', 'setupMonthlyTrigger')
    .addItem('実行中ジョブを中止', 'cancelJob')
    .addToUi();
}

/** 前月 1 日〜末日を集計（収集対象は前月分のみ） */
function runLastMonth() {
  const range = lastMonthRange_();
  startJob_(range.start, range.end);
}

/** 実行日から見た前月の初日と末日（yyyy-MM-dd） */
function lastMonthRange_() {
  const now = new Date();
  const ym = Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM').split('-').map(Number);
  const first = new Date(ym[0], ym[1] - 2, 1); // 前月 1 日
  const last = new Date(ym[0], ym[1] - 1, 0);  // 今月 0 日 = 前月末日
  return { start: fmtDate_(first), end: fmtDate_(last) };
}

/** 毎月 RUN_DAY_OF_MONTH 日の 6 時台に runLastMonth を実行するトリガーを作成 */
function setupMonthlyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['runLastMonth', 'runDaily'].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runLastMonth').timeBased()
    .onMonthDay(CONFIG.RUN_DAY_OF_MONTH).atHour(6).inTimezone(CONFIG.TIMEZONE).create();
  Logger.log(`runLastMonth の月次トリガーを作成しました（毎月 ${CONFIG.RUN_DAY_OF_MONTH} 日 6 時台）`);
}

/** 途中で止まったジョブを破棄 */
function cancelJob() {
  PropertiesService.getScriptProperties().deleteProperty(CONFIG.JOB_KEY);
  deleteContinuationTriggers_();
  Logger.log('ジョブを中止しました');
}

// ============================================================
// ジョブ制御（6 分制限対策：オフセットを保存して継続実行）
// ============================================================

function startJob_(start, end) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(CONFIG.JOB_KEY)) {
    throw new Error('実行中のジョブがあります。完了を待つか cancelJob を実行してください: ' + props.getProperty(CONFIG.JOB_KEY));
  }
  // 再実行しても重複しないよう、対象期間の既存行を先に削除
  removeRowsInRange_(getSheet_(CONFIG.DETAIL_SHEET, DETAIL_HEADER), start, end);
  removeRowsInRange_(getSheet_(CONFIG.SUMMARY_SHEET, SUMMARY_HEADER), start, end);
  removeMonthRows_(getSheet_(CONFIG.MONTHLY_SHEET, MONTHLY_HEADER), start.slice(0, 7));

  saveJob_({ start: start, end: end, offset: 0, startedAt: new Date().toISOString(), stats: newStats_() });
  continueJob();
}

/** トリガーからも呼ばれる本体 */
function continueJob() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10 * 1000)) {
    throw new Error('別の実行が進行中のため開始できませんでした。しばらく待ってから再実行してください');
  }
  try {
    deleteContinuationTriggers_();
    const job = loadJob_();
    if (!job) return;

    const t0 = Date.now();
    const computers = listComputers_();
    const detailSheet = getSheet_(CONFIG.DETAIL_SHEET, DETAIL_HEADER);
    const summarySheet = getSheet_(CONFIG.SUMMARY_SHEET, SUMMARY_HEADER);
    const monthlySheet = getSheet_(CONFIG.MONTHLY_SHEET, MONTHLY_HEADER);
    Logger.log(`期間 ${job.start}〜${job.end} / 端末 ${computers.length} 台 / 再開位置 ${job.offset}`);

    while (job.offset < computers.length) {
      if (Date.now() - t0 > CONFIG.MAX_RUNTIME_MS) {
        saveJob_(job);
        ScriptApp.newTrigger(CONFIG.CONTINUE_HANDLER).timeBased().after(60 * 1000).create();
        Logger.log(`時間制限のため中断。${job.offset}/${computers.length} 台処理済み。1 分後に再開します`);
        return;
      }
      const batch = computers.slice(job.offset, job.offset + CONFIG.CONCURRENCY);
      const rows = fetchUsageRows_(batch, job.start, job.end);
      appendRows_(detailSheet, rows.detail);
      appendRows_(summarySheet, rows.summary);
      appendRows_(monthlySheet, rows.monthly);
      rows.stats.detailRows = rows.detail.length;
      rows.stats.summaryRows = rows.summary.length;
      rows.stats.monthlyRows = rows.monthly.length;
      job.stats = mergeStats_(job.stats || newStats_(), rows.stats);
      job.offset += batch.length;
      saveJob_(job);
    }

    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(CONFIG.JOB_KEY);
    sortSheet_(detailSheet);
    sortSheet_(summarySheet);
    sortSheet_(monthlySheet);

    const stats = job.stats || newStats_();
    const summaryText = formatStats_(stats, computers.length);
    props.setProperty(RESULT_KEY, JSON.stringify({
      start: job.start, end: job.end, total: computers.length, finishedAt: new Date().toISOString(), stats: stats,
    }));
    Logger.log(`完了: ${job.start}〜${job.end}\n${summaryText}`);

    // 失敗や 0 件をエラーにして、トリガー実行時は GAS の失敗通知メールで気づけるようにする
    if (stats.failed > 0) {
      throw new Error(`${stats.failed} 台の取得に失敗しました（書き込めた分はシートに出力済み）\n${summaryText}`);
    }
    if (computers.length > 0 && stats.summaryRows === 0) {
      throw new Error('1 行も書き込まれませんでした。manualDiagnose で API のレスポンスを確認してください\n' + summaryText);
    }
  } finally {
    lock.releaseLock();
  }
}

function saveJob_(job) {
  PropertiesService.getScriptProperties().setProperty(CONFIG.JOB_KEY, JSON.stringify(job));
}

function loadJob_() {
  const s = PropertiesService.getScriptProperties().getProperty(CONFIG.JOB_KEY);
  return s ? JSON.parse(s) : null;
}

function deleteContinuationTriggers_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === CONFIG.CONTINUE_HANDLER)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// ============================================================
// Jamf API
// ============================================================

let TOKEN_ = null;
let TOKEN_EXP_ = 0;

function jamfProps_() {
  const p = PropertiesService.getScriptProperties().getProperties();
  if (!p.JAMF_URL) throw new Error('スクリプトプロパティ JAMF_URL が未設定です');
  p.JAMF_URL = p.JAMF_URL.replace(/\/+$/, '');
  return p;
}

/** アクセストークン取得（API クライアント優先、なければユーザー名/パスワード） */
function getToken_() {
  if (TOKEN_ && Date.now() < TOKEN_EXP_ - 30 * 1000) return TOKEN_;
  const p = jamfProps_();
  let res, body;

  if (p.JAMF_CLIENT_ID && p.JAMF_CLIENT_SECRET) {
    res = UrlFetchApp.fetch(p.JAMF_URL + '/api/oauth/token', {
      method: 'post',
      payload: { grant_type: 'client_credentials', client_id: p.JAMF_CLIENT_ID, client_secret: p.JAMF_CLIENT_SECRET },
      muteHttpExceptions: true,
    });
    checkResponse_(res, 'トークン取得(API クライアント)');
    body = JSON.parse(res.getContentText());
    TOKEN_ = body.access_token;
    TOKEN_EXP_ = Date.now() + (Number(body.expires_in) || 60) * 1000;
  } else if (p.JAMF_USERNAME && p.JAMF_PASSWORD) {
    res = UrlFetchApp.fetch(p.JAMF_URL + '/api/v1/auth/token', {
      method: 'post',
      headers: { Authorization: 'Basic ' + Utilities.base64Encode(p.JAMF_USERNAME + ':' + p.JAMF_PASSWORD) },
      muteHttpExceptions: true,
    });
    checkResponse_(res, 'トークン取得(ユーザー認証)');
    body = JSON.parse(res.getContentText());
    TOKEN_ = body.token;
    TOKEN_EXP_ = new Date(body.expires).getTime();
  } else {
    throw new Error('JAMF_CLIENT_ID/JAMF_CLIENT_SECRET または JAMF_USERNAME/JAMF_PASSWORD を設定してください');
  }
  return TOKEN_;
}

function authHeaders_() {
  return { Authorization: 'Bearer ' + getToken_(), Accept: 'application/json' };
}

function checkResponse_(res, label) {
  const code = res.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error(`${label} 失敗: HTTP ${code} ${res.getContentText().slice(0, 300)}`);
  }
}

/** 端末一覧（Jamf Pro API /api/v1/computers-inventory） */
function listComputers_() {
  const base = jamfProps_().JAMF_URL;
  const out = [];
  for (let page = 0; ; page++) {
    const url = `${base}/api/v1/computers-inventory?section=GENERAL&section=HARDWARE&section=USER_AND_LOCATION` +
      `&page=${page}&page-size=${CONFIG.PAGE_SIZE}&sort=${encodeURIComponent('id:asc')}`;
    const res = UrlFetchApp.fetch(url, { headers: authHeaders_(), muteHttpExceptions: true });
    checkResponse_(res, '端末一覧取得');
    const json = JSON.parse(res.getContentText());
    const results = json.results || [];
    results.forEach(r => out.push({
      id: String(r.id),
      name: (r.general && r.general.name) || '',
      serial: (r.hardware && r.hardware.serialNumber) || '',
      user: (r.userAndLocation && r.userAndLocation.username) || '',
    }));
    if (results.length === 0 || out.length >= (json.totalCount || 0)) break;
  }
  // 継続実行時にオフセットがずれないよう ID 順に固定
  out.sort((a, b) => Number(a.id) - Number(b.id));
  return out;
}

/** 複数端末のアプリ使用ログを並列取得し、明細行と集計行に変換 */
function fetchUsageRows_(computers, start, end) {
  const base = jamfProps_().JAMF_URL;
  const makeReq = c => ({
    url: `${base}/JSSResource/computerapplicationusage/id/${c.id}/${start}_${end}`,
    headers: authHeaders_(),
    muteHttpExceptions: true,
  });

  let responses = UrlFetchApp.fetchAll(computers.map(makeReq));

  // 429 / 5xx は少し待って 1 回だけ再試行
  const retryIdx = responses
    .map((r, i) => (r.getResponseCode() === 429 || r.getResponseCode() >= 500 ? i : -1))
    .filter(i => i >= 0);
  if (retryIdx.length) {
    Utilities.sleep(3000);
    const retried = UrlFetchApp.fetchAll(retryIdx.map(i => makeReq(computers[i])));
    retryIdx.forEach((idx, k) => { responses[idx] = retried[k]; });
  }

  const detail = [];
  const summary = [];
  const monthly = [];
  const monthLabel = start.slice(0, 7);
  const stats = newStats_();
  responses.forEach((res, i) => {
    const c = computers[i];
    const code = res.getResponseCode();
    if (code === 404) { // 使用ログなし
      stats.noData++;
      monthly.push(monthlyRow_(monthLabel, c, { days: 0, fg: 0, open: 0, appFg: {} }));
      return;
    }
    if (code < 200 || code >= 300) {
      stats.failed++;
      addError_(stats, `${c.id}(${c.name}): HTTP ${code} ${res.getContentText().slice(0, 120)}`);
      return;
    }
    let days;
    try {
      days = parseUsage_(JSON.parse(res.getContentText()));
    } catch (e) {
      stats.failed++;
      addError_(stats, `${c.id}(${c.name}): レスポンスを解析できません ${e.message}`);
      return;
    }
    let wrote = false;
    const month = { days: 0, fg: 0, open: 0, appFg: {} };
    days.forEach(day => {
      // 日付が期間外・形式違いの日は数えておく（多ければ日付形式の想定違いを疑う）
      if (!day.date || day.date < start || day.date > end) { stats.skippedDays++; return; }
      if (day.apps.length === 0) return;
      wrote = true;
      let fgTotal = 0, openTotal = 0, top = day.apps[0];
      day.apps.forEach(a => {
        detail.push([day.date, c.id, c.name, c.serial, c.user, a.name, a.version, a.foreground, a.open]);
        fgTotal += a.foreground;
        openTotal += a.open;
        if (a.foreground > top.foreground) top = a;
        month.appFg[a.name] = (month.appFg[a.name] || 0) + a.foreground;
      });
      summary.push([day.date, c.id, c.name, c.serial, c.user, day.apps.length, fgTotal, openTotal, top.name]);
      month.days++;
      month.fg += fgTotal;
      month.open += openTotal;
    });
    if (wrote) stats.withData++; else stats.noData++;
    monthly.push(monthlyRow_(monthLabel, c, month));
  });
  return { detail: detail, summary: summary, monthly: monthly, stats: stats };
}

/**
 * 端末の月合計行。使用ログがない端末も 0 で出す（月次で「使っていない端末」も分かるように）。
 * 1 回のジョブは 1 か月分なので、端末ごとのレスポンスにその月のデータがすべて入っている。
 */
function monthlyRow_(monthLabel, c, m) {
  let topName = '', topFg = 0;
  Object.keys(m.appFg).forEach(name => {
    if (m.appFg[name] > topFg) { topName = name; topFg = m.appFg[name]; }
  });
  return [
    monthLabel, c.id, c.name, c.serial, c.user,
    m.days, m.fg, Math.round(m.fg / 60 * 10) / 10, m.open,
    topName, topFg,
  ];
}

// ============================================================
// 集計結果の統計（失敗を黙って捨てないため）
// ============================================================

const RESULT_KEY = 'JAMF_USAGE_LAST_RESULT';
const MAX_ERRORS_KEPT = 20;

function newStats_() {
  return { withData: 0, noData: 0, failed: 0, skippedDays: 0, detailRows: 0, summaryRows: 0, monthlyRows: 0, errors: [] };
}

function addError_(stats, msg) {
  Logger.log('取得失敗: ' + msg);
  if (stats.errors.length < MAX_ERRORS_KEPT) stats.errors.push(msg);
}

function mergeStats_(a, b) {
  ['withData', 'noData', 'failed', 'skippedDays', 'detailRows', 'summaryRows', 'monthlyRows'].forEach(k => { a[k] = (a[k] || 0) + (b[k] || 0); });
  a.errors = a.errors.concat(b.errors).slice(0, MAX_ERRORS_KEPT);
  return a;
}

function formatStats_(s, total) {
  const lines = [
    `端末: ${total} 台（データあり ${s.withData} / データなし ${s.noData} / 取得失敗 ${s.failed}）`,
    `書き込み: 明細 ${s.detailRows} 行 / 端末別日次集計 ${s.summaryRows} 行 / 端末別月次集計 ${s.monthlyRows || 0} 行`,
  ];
  if (s.skippedDays) lines.push(`期間外・日付形式不明で除外した日: ${s.skippedDays} 件`);
  if (s.errors.length) lines.push('失敗の例:\n  ' + s.errors.slice(0, 5).join('\n  '));
  return lines.join('\n');
}

/** 直近に完了したジョブの結果 */
function loadLastResult_() {
  const s = PropertiesService.getScriptProperties().getProperty(RESULT_KEY);
  return s ? JSON.parse(s) : null;
}

/**
 * Classic API の JSON を正規化。
 * 実際の形式: { computer_application_usage: [ { date: "2026/10/30", apps: [ { name, version, foreground, open } ] } ] }
 * （XML→JSON 変換の都合で配列が単一オブジェクトや { app: [...] } になる場合も吸収）
 */
function parseUsage_(json) {
  let days = json.computer_application_usage || [];
  if (!Array.isArray(days)) days = days.usage ? [].concat(days.usage) : [days];
  return days.map(d => {
    let apps = d.apps || [];
    if (!Array.isArray(apps)) apps = apps.app ? [].concat(apps.app) : [apps];
    return {
      date: normalizeDate_(d.date),
      apps: apps.filter(a => a && a.name).map(a => ({
        name: a.name,
        version: a.version || '',
        foreground: Number(a.foreground) || 0,
        open: Number(a.open) || 0,
      })),
    };
  });
}

/**
 * Jamf が返す日付を yyyy-MM-dd にそろえる。
 * 実際のレスポンスは "2026/10/30" 形式。"2026-10-30" や "2026/1/5"、時刻付きも受け付ける。
 */
function normalizeDate_(value) {
  const m = String(value || '').match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
  if (!m) return '';
  return `${m[1]}-${('0' + m[2]).slice(-2)}-${('0' + m[3]).slice(-2)}`;
}

// ============================================================
// スプレッドシート
// ============================================================

function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet_(name, header) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@'); // 日付・ID は文字列で保持（比較・重複削除用）
  }
  return sh;
}

function appendRows_(sheet, rows) {
  if (!rows.length) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/** 期間内の行を削除（再実行時の重複防止） */
function removeRowsInRange_(sheet, start, end) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const width = sheet.getLastColumn();
  const values = sheet.getRange(2, 1, lastRow - 1, width).getValues();
  const keep = values.filter(r => {
    const d = r[0] instanceof Date ? fmtDate_(r[0]) : String(r[0]);
    return d < start || d > end;
  });
  if (keep.length === values.length) return;
  sheet.getRange(2, 1, lastRow - 1, width).clearContent();
  if (keep.length) sheet.getRange(2, 1, keep.length, width).setValues(keep);
}

/** 指定した対象月（yyyy-MM）の行を削除（再実行時の重複防止） */
function removeMonthRows_(sheet, month) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const width = sheet.getLastColumn();
  const values = sheet.getRange(2, 1, lastRow - 1, width).getValues();
  const keep = values.filter(r => {
    const m = r[0] instanceof Date ? Utilities.formatDate(r[0], CONFIG.TIMEZONE, 'yyyy-MM') : String(r[0]);
    return m !== month;
  });
  if (keep.length === values.length) return;
  sheet.getRange(2, 1, lastRow - 1, width).clearContent();
  if (keep.length) sheet.getRange(2, 1, keep.length, width).setValues(keep);
}

/** 日付（または対象月） → コンピュータID 順に並べ替え */
function sortSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).sort([{ column: 1, ascending: true }, { column: 2, ascending: true }]);
}

function fmtDate_(d) {
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');
}
