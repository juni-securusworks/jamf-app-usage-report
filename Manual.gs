/**
 * 手動実行用スクリプト
 *
 * エディタの関数選択、またはスプレッドシートのメニュー「Jamf 使用ログ」から実行する。
 * 収集対象は自動実行と同じく前月 1 日〜末日のみ。
 *
 *   manualCheckConnection : Jamf への接続と端末数だけ確認（シートには書き込まない）
 *   manualRunLastMonth    : 確認のうえ前月分を集計し、結果を表示
 *   manualShowStatus      : 実行中ジョブの進み具合（なければ前回の結果）を表示
 *   manualDiagnose        : 1 台分の使用ログ API のレスポンスを表示（シートには書き込まない）
 */

/** 接続確認：トークン取得と端末一覧の取得だけ行う */
function manualCheckConnection() {
  const t0 = Date.now();
  const computers = listComputers_();
  const range = lastMonthRange_();
  notify_('接続確認 OK',
    `Jamf: ${jamfProps_().JAMF_URL}\n` +
    `端末数: ${computers.length} 台\n` +
    `集計対象（前月）: ${range.start} 〜 ${range.end}\n` +
    `所要時間: ${((Date.now() - t0) / 1000).toFixed(1)} 秒`);
}

/** 前月分を手動で集計 */
function manualRunLastMonth() {
  const range = lastMonthRange_();
  const job = loadJob_();
  if (job) {
    notify_('実行できません',
      `別のジョブが実行中です（${job.start}〜${job.end}、${job.offset} 台処理済み）。\n` +
      '完了を待つか、メニューの「実行中ジョブを中止」で破棄してください。');
    return;
  }

  const msg = `${range.start} 〜 ${range.end} の使用ログを集計します。\n` +
    'この期間の既存行は削除してから書き直します。実行しますか？';
  if (!confirm_('前月分を集計', msg)) return;

  const t0 = Date.now();
  let error = null;
  try {
    startJob_(range.start, range.end);
  } catch (e) {
    error = e;
  }

  if (loadJob_()) {
    // 6 分制限で中断し、継続トリガーに引き継いだ場合
    notify_('処理を継続中',
      `端末数が多いため、続きは 1 分ごとに自動で実行されます。\n` +
      '進み具合はメニューの「実行状況を確認」で確認できます。');
    return;
  }

  const result = loadLastResult_();
  const isThisRun = result && new Date(result.finishedAt).getTime() >= t0;
  if (!isThisRun) {
    // 集計に入る前（トークン取得・端末一覧など）で失敗した
    if (error) throw error;
    return;
  }

  const elapsed = ((Date.now() - t0) / 1000).toFixed(1);
  const body = `期間: ${range.start} 〜 ${range.end}\n${formatStats_(result.stats, result.total)}\n所要時間: ${elapsed} 秒`;
  if (error) {
    notify_('集計完了（要確認）', body + '\n\n' +
      '失敗の詳細は「実行数」のログを、原因の切り分けはメニューの「診断」を使ってください。');
  } else {
    notify_('集計完了', body);
  }
}

/**
 * 診断：1 台分の使用ログ API のレスポンスをそのまま表示する（シートには書き込まない）
 * スクリプトプロパティ DIAG_COMPUTER_ID に端末 ID を入れるとその端末を調べる。
 * 未設定なら先頭から最大 5 台試し、最初に 200 が返った端末を使う。
 */
function manualDiagnose() {
  const range = lastMonthRange_();
  const base = jamfProps_().JAMF_URL;
  const computers = listComputers_();
  if (!computers.length) {
    notify_('診断', '端末一覧が 0 台です。API ロールの権限（Read Computers）を確認してください。');
    return;
  }

  const diagId = PropertiesService.getScriptProperties().getProperty('DIAG_COMPUTER_ID');
  let candidates = diagId ? computers.filter(c => c.id === String(diagId).trim()) : computers.slice(0, 5);
  if (!candidates.length) {
    notify_('診断', `DIAG_COMPUTER_ID=${diagId} の端末が一覧にありません。`);
    return;
  }

  let target = null, res = null;
  const tried = [];
  for (const c of candidates) {
    const url = `${base}/JSSResource/computerapplicationusage/id/${c.id}/${range.start}_${range.end}`;
    res = UrlFetchApp.fetch(url, { headers: authHeaders_(), muteHttpExceptions: true });
    tried.push(`${c.id}(${c.name}): HTTP ${res.getResponseCode()}`);
    target = c;
    if (res.getResponseCode() === 200) break;
  }

  const code = res.getResponseCode();
  const text = res.getContentText();
  const headers = res.getHeaders();
  const contentType = headers['Content-Type'] || headers['content-type'] || '';

  let analysis;
  try {
    const json = JSON.parse(text);
    const days = parseUsage_(json);
    const inRange = days.filter(d => d.date >= range.start && d.date <= range.end);
    const appCount = inRange.reduce((n, d) => n + d.apps.length, 0);
    analysis = [
      `最上位のキー: ${Object.keys(json).join(', ') || '(なし)'}`,
      `解析できた日数: ${days.length}（うち期間内 ${inRange.length}）`,
      `期間内のアプリ件数: ${appCount}`,
      `日付の例: ${days.slice(0, 3).map(d => JSON.stringify(d.date)).join(', ') || '(なし)'}`,
    ].join('\n');
    if (days.length === 0) {
      analysis += '\n→ 日が 0 件: この端末に前月のデータがないか、最上位のキーが computer_application_usage でない';
    } else if (inRange.length === 0) {
      analysis += '\n→ 期間内の日が 0 件: 日付の形式が yyyy-MM-dd でない可能性が高い';
    } else if (appCount === 0) {
      analysis += '\n→ 日はあるのにアプリが 0 件: JSON の構造が parseUsage_ の想定と違う可能性が高い';
    }
  } catch (e) {
    analysis = `JSON として解析できません（${e.message}）。XML が返っている可能性があります`;
  }

  // 全文はログへ（ダイアログには先頭だけ）
  Logger.log(`URL: ${base}/JSSResource/computerapplicationusage/id/${target.id}/${range.start}_${range.end}`);
  Logger.log(`HTTP ${code} / Content-Type: ${contentType}`);
  Logger.log('レスポンス（先頭 5000 文字）:\n' + text.slice(0, 5000));

  notify_('診断結果',
    `期間: ${range.start} 〜 ${range.end}\n` +
    `試した端末: ${tried.join(' / ')}\n` +
    `調べた端末: ${target.id}（${target.name}）\n` +
    `HTTP ${code} / Content-Type: ${contentType}\n\n` +
    `${analysis}\n\n` +
    `レスポンス先頭:\n${text.slice(0, 600)}\n\n` +
    '全文は「実行数」のログに出ています。');
}

/** 実行中ジョブの進み具合を表示 */
function manualShowStatus() {
  const job = loadJob_();
  if (!job) {
    const last = loadLastResult_();
    notify_('実行状況', '実行中のジョブはありません。' + (last
      ? `\n\n前回の結果（${last.finishedAt} 完了、${last.start}〜${last.end}）:\n${formatStats_(last.stats, last.total)}`
      : ''));
    return;
  }
  const total = listComputers_().length;
  notify_('実行状況',
    `期間: ${job.start} 〜 ${job.end}\n` +
    `進み具合: ${job.offset} / ${total} 台\n` +
    `開始: ${job.startedAt}\n` +
    (job.stats ? formatStats_(job.stats, job.offset) : ''));
}

// ------------------------------------------------------------
// 補助
// ------------------------------------------------------------

/** スプレッドシートから実行していればダイアログ、エディタからならログに出す */
function getUiOrNull_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;
  }
}

function notify_(title, message) {
  Logger.log(`[${title}] ${message}`);
  const ui = getUiOrNull_();
  if (ui) ui.alert(title, message, ui.ButtonSet.OK);
}

/** UI があれば確認ダイアログ。エディタ実行時は確認なしで進める */
function confirm_(title, message) {
  const ui = getUiOrNull_();
  if (!ui) {
    Logger.log(`[${title}] ${message} → エディタ実行のため確認なしで続行`);
    return true;
  }
  return ui.alert(title, message, ui.ButtonSet.YES_NO) === ui.Button.YES;
}
