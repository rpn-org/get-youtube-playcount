// ==========================================
// エントリーポイント
// ==========================================

// GAS の実行上限（6分=360秒）に収めるための時間予算（ms）。main() 開始からの経過時間で判定する。
// 付随処理は「着手するか」しか制御できず所要時間は読めないため、着手条件を早めに置き、
// 各段階が最悪でも 60〜90 秒程度で終わる前提で余白を残している。
const MAIN_RECORD_BUDGET_MS   = 150 * 1000; // 動画の記録ループ：これを超えたら残りは次回に持ち越す
const MAIN_RANK_BUDGET_MS     = 170 * 1000; // 順位更新：これ以降は着手しない
const MAIN_TABLE_BUDGET_MS    = 200 * 1000; // 比較テーブル更新：これ以降は着手しない
const MAIN_CHART_BUDGET_MS    = 100 * 1000; // 比較グラフのフォールバック（最重量）：これ以降は着手しない
const MAIN_SORT_BUDGET_MS     = 260 * 1000; // シート並べ替え：これ以降は着手しない
const MAIN_RESUME_KEY         = 'main_resume_video_id'; // 持ち越した先頭の動画 ID

/**
 * トリガーから呼び出すメイン処理（毎時）。
 * 再生数を取得・記録し、12時間ごとに updateChannelRanks_() を呼び出す。
 */
function main() {
  loadConfig_();
  console.log('再生数取得を開始します...');

  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  // トリガーの遅延（〜数分）を吸収するため正時に切り捨てる
  // 例: 13:01:05 に起動 → 13:00:00 として記録
  const now = new Date();
  now.setMinutes(0, 0, 0);

  const startedAt = Date.now();
  const props     = PropertiesService.getScriptProperties();
  const elapsed   = () => Date.now() - startedAt;
  const stage     = name => console.log(`[経過 ${Math.round(elapsed() / 1000)} 秒] ${name}`);

  const videoIds      = collectVideoIds_();
  const watchOnlySet  = new Set(CONFIG.WATCH_ONLY_VIDEO_IDS);
  console.log(`対象: ${videoIds.length} 本`);
  stage('動画 ID 収集完了');

  const videoDataMap = fetchAllVideoData_(videoIds);
  stage('動画メタ取得完了');

  // 推移のみの動画のシート名は API 取得済みのタイトルから解決する
  // （時間切れで未処理になった動画も比較シートから除外するため）
  const excludeSheets = new Set();
  videoIds.forEach(id => {
    const item = videoDataMap[id];
    if (item && watchOnlySet.has(id)) excludeSheets.add(buildSheetName_(item.snippet.title, id));
  });

  // 動画メタ情報（channelId等）を保存（updateChannelRanks_() で再利用）
  saveVideoMetadataToProps_(videoDataMap);

  // 前回時間切れで中断した場合は、未処理だった動画から再開する
  const resumeId = props.getProperty(MAIN_RESUME_KEY);
  const resumeAt = resumeId ? videoIds.indexOf(resumeId) : -1;
  const order    = resumeAt > 0
    ? [...videoIds.slice(resumeAt), ...videoIds.slice(0, resumeAt)]
    : videoIds;

  let deferredId = null;
  for (let index = 0; index < order.length; index++) {
    if (elapsed() > MAIN_RECORD_BUDGET_MS) {
      deferredId = order[index];
      console.warn(`時間予算超過のため残り ${order.length - index} 本を次回に持ち越します（再開: ${deferredId}）`);
      break;
    }
    processVideo_(ss, order[index], index, order.length, now, videoDataMap[order[index]] ?? null);
  }
  if (deferredId) props.setProperty(MAIN_RESUME_KEY, deferredId);
  else            props.deleteProperty(MAIN_RESUME_KEY);
  SpreadsheetApp.flush();
  stage(`記録ループ完了（持ち越し: ${deferredId ?? 'なし'}）`);

  // 記録が済んだ時点で取得時刻を残す（以降は付随処理）
  setSetting_(ss, 'last_fetched_at', new Date().toISOString());

  // 12時間ごとに順位を更新する（記録を優先するため動画ループの後に実行。時間が足りなければ次回）
  if (elapsed() < MAIN_RANK_BUDGET_MS) {
    if (shouldUpdateRank_()) {
      updateChannelRanks_(ss, now);
      stage('順位更新完了');
    }
  } else {
    console.warn(`[経過 ${Math.round(elapsed() / 1000)} 秒] 時間予算超過のため順位更新をスキップします。`);
  }

  // 比較シートのテーブルを更新（チャートは updateAllCharts() で別途更新）
  if (elapsed() < MAIN_TABLE_BUDGET_MS) {
    updateComparisonTableOnly_(ss, excludeSheets);
    stage('比較テーブル更新完了');
  } else {
    console.warn(`[経過 ${Math.round(elapsed() / 1000)} 秒] 時間予算超過のため比較シートのテーブル更新をスキップします。`);
  }

  // updateAllCharts() トリガーが無効化された場合のフォールバック（24時間ごと）
  // 比較グラフのヘルパーシートとチャートを再構築して陳腐化を防ぐ。
  // 重い処理のため、持ち越しがなく、かつ比較テーブル更新後も MAIN_CHART_BUDGET_MS 未満の
  // 場合のみ実行する。試行時刻を先に記録して失敗しても毎時リトライしない（24時間に1回まで）。
  if (!deferredId && elapsed() < MAIN_CHART_BUDGET_MS && shouldUpdateComparisonChart_()) {
    props.setProperty('last_comparison_fallback_attempt', String(Date.now()));
    stage('比較グラフのフォールバック更新を開始します');
    updateComparisonSheet_(ss, excludeSheets);
    stage('比較グラフのフォールバック更新完了');
  }

  // シート並び順は変更があるときだけ動かす（updateAllCharts() でも実行される）。
  // 予算超過時はスキップ（updateAllCharts() でも実行されるため次回以降に回して問題ない）
  if (elapsed() < MAIN_SORT_BUDGET_MS) {
    sortVideoSheetsByPublishDate_(ss);
    stage('シート並べ替え完了');
  } else {
    console.warn(`[経過 ${Math.round(elapsed() / 1000)} 秒] 時間予算超過のためシート並べ替えをスキップします。`);
  }
  console.log(`データ更新完了。(${Math.round(elapsed() / 1000)} 秒)`);
}

/**
 * チャンネル内順位を計算して「チャンネル内順位」シートに記録する。
 * main() から 12 時間ごとに呼び出される。手動実行も可能。
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ss]
 * @param {Date} [now]
 */
function updateChannelRanks(ss, now) {
  updateChannelRanks_(
    ss  ?? SpreadsheetApp.getActiveSpreadsheet(),
    now ?? (() => { const d = new Date(); d.setMinutes(0, 0, 0); return d; })(),
  );
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Date} now
 */
function updateChannelRanks_(ss, now) {
  loadConfig_();
  console.log('チャンネル内順位の更新を開始します...');

  const metaMap = loadVideoMetadataFromProps_();
  if (Object.keys(metaMap).length === 0) {
    console.warn('動画メタデータが未保存です。先に main() を実行してください。');
    return;
  }

  const videoIds      = collectVideoIds_();
  const channelGroups = buildChannelGroups_(metaMap, videoIds);

  const { rankMap } = computeRanksByChannelGroups_(channelGroups);
  if (Object.keys(rankMap).length === 0) {
    console.warn('順位計算結果が空でした（次回リトライ）。');
    return;
  }

  saveRankMapToProps_(rankMap);
  PropertiesService.getScriptProperties().setProperty('last_rank_update', String(Date.now()));
  updateRankHistorySheet_(ss, rankMap, metaMap, now);
  console.log('チャンネル内順位の更新完了。');
}

/**
 * グラフ・比較シート・シート並び替えを更新する。
 * main() とは別トリガー（例: 6時間ごと）で実行することで実行時間超過を回避する。
 *
 * 実行順序：比較シート更新を先に行い、タイムアウトしても必ず反映されるようにする。
 * 個別グラフ更新は後回し（タイムアウトしても比較グラフへの影響なし）。
 */
function updateAllCharts() {
  loadConfig_();
  console.log('グラフ・比較シート更新を開始します...');
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ① 比較シートを先に更新（最重要）
  console.log('比較シートを更新します...');
  updateComparisonSheet_(ss);
  sortVideoSheetsByPublishDate_(ss);

  // ② 順位推移グラフを更新
  console.log('順位推移グラフを更新します...');
  updateRankHistoryChart_(ss);
  SpreadsheetApp.flush();

  // ③ 個別グラフ更新（後回し・タイムアウトしても比較シートには影響しない）
  console.log('個別グラフを更新します...');
  const preserveSet = new Set(CONFIG.PRESERVE_SHEET_NAMES);
  ss.getSheets()
    .filter(sh => !preserveSet.has(sh.getName()) && !sh.getName().startsWith('_'))
    .forEach(sh => {
      updateIndividualChart_(sh);
      updateVideoRankChart_(ss, sh);
      SpreadsheetApp.flush();
    });

  console.log('完了。');
}
