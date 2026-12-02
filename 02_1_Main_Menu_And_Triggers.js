/**
 * ============================================================================
 * 02_1_Main_Menu_And_Triggers.gs（02_Main 3分割の1）
 * ・カスタムメニュー登録（onOpen）・手動取込／充足整理／自動取込トリガー窓口
 * ・バックアップ対応作業メモ整形・日付順ソート・医籍番号からの正式医師名解決
 * ============================================================================
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🤖 超募集くんAgent")
    .addItem("📥 ① 最新データを取り込む（差分マージ・充足整理）", "importLatestJsonSmart")
    .addItem("🚀 ② 確認済の行をSlackへ投稿（同日1枠まとめ更新）", "executeApprovedRows")
    .addItem("🕹️ ③ 修正くんを開く", "openShuseikunModal")
    .addSeparator()
    .addItem("🧹 充足枠のみ最新D6で自動整理", "refreshActiveSheetAgainstD6Only")
    .addToUi();
}

function buildSafeWorkMemoForSlot_(approachType, targetDocLabel, fromClinic) {
  const cleanDoc = String(targetDocLabel || "").replace(/先生$/g, "").trim();
  const docWithHonorific = (!cleanDoc || cleanDoc === "対象未定" || cleanDoc === "該当候補なし" || cleanDoc.includes("\n") || cleanDoc.includes("・"))
    ? (cleanDoc || "対象未定")
    : `${cleanDoc}先生`;

  if (approachType === "バックアップ勤務依頼" || String(fromClinic || "").includes("バックアップ")) {
    return `${docWithHonorific}にバックアップ勤務依頼`;
  }

  const cleanFrom = String(fromClinic || "").replace(/^【+|】+$/g, "").trim();
  const rawMemo = (typeof buildNaturalWorkMemo_ === "function")
    ? buildNaturalWorkMemo_(approachType, targetDocLabel, cleanFrom)
    : `${docWithHonorific}へ${approachType}`;

  return String(rawMemo || "").replace(/【+/g, "【").replace(/】+/g, "】");
}

function importLatestJsonSmart() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(SHEET_NAMES.D7_LOG);
  const loggedIds = getLoggedEmailIdsFromD7Log_(logSheet);

  const offlineBatch = collectLatestJsonBatchFromGmail_(true);
  const voiceBatch = collectLatestJsonBatchFromGmail_(false);

  const hasNewOffline = Boolean(offlineBatch && offlineBatch.latestMsgId && !loggedIds.has(offlineBatch.latestMsgId));
  const hasNewVoice = Boolean(voiceBatch && voiceBatch.latestMsgId && !loggedIds.has(voiceBatch.latestMsgId));

  if (hasNewOffline || hasNewVoice) {
    if (hasNewOffline) runJsonImportCore_(true, { skipIfLogged: true });
    if (hasNewVoice) runJsonImportCore_(false, { skipIfLogged: true });
    return;
  }

  const activeName = ss.getActiveSheet() ? ss.getActiveSheet().getName() : "";
  const offlineSheetName = SHEET_NAMES.D7_OFFLINE_REVIEW || "オフライン修正シート";
  const isOffline = (activeName === offlineSheetName);
  const stats = runJsonImportCore_(isOffline, { pruneOnly: true });
  if (stats) {
    ss.toast(
      `新着JSONメールはありません。最新D6と照合し、充足削除:${stats.removedFilledOrReplacedCount}件 / 再構成・修復:${stats.rebuiltBundleCount}件 / 残存保護:${stats.keptCheckedCount + stats.keptUncheckedCount}件を整理しました。`,
      "🧹 充足整理完了",
      6
    );
  }
}

function refreshActiveSheetAgainstD6Only() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeName = ss.getActiveSheet() ? ss.getActiveSheet().getName() : "";
  const offlineSheetName = SHEET_NAMES.D7_OFFLINE_REVIEW || "オフライン修正シート";
  const isOffline = (activeName === offlineSheetName);
  const stats = runJsonImportCore_(isOffline, { pruneOnly: true });
  if (stats) {
    ss.toast(
      `充足削除:${stats.removedFilledOrReplacedCount}件 / 再構成・修復:${stats.rebuiltBundleCount}件 / 確認済保護:${stats.keptCheckedCount}件 / 未送信維持:${stats.keptUncheckedCount}件`,
      "✅ D6充足整理完了",
      6
    );
  }
}

function sortReviewRowsAndParamsByDate_(reviewRows, draftParamsByRowIdx) {
  if (!reviewRows || reviewRows.length <= 1) return;

  const combined = reviewRows.map(function(row, idx) {
    return {
      row: row,
      param: draftParamsByRowIdx[idx] || null
    };
  });

  combined.sort(function(a, b) {
    const dA = normalizeDateStr_(a.row[3]);
    const dB = normalizeDateStr_(b.row[3]);
    if (dA !== dB) return dA.localeCompare(dB);

    const tA = toMinutes_(String(a.row[5] || "").split("-")[0]);
    const tB = toMinutes_(String(b.row[5] || "").split("-")[0]);
    const minA = isNaN(tA) ? 9999 : tA;
    const minB = isNaN(tB) ? 9999 : tB;
    return minA - minB;
  });

  for (let i = 0; i < combined.length; i++) {
    reviewRows[i] = combined[i].row;
    draftParamsByRowIdx[i] = combined[i].param;
    if (draftParamsByRowIdx[i]) {
      draftParamsByRowIdx[i].rowIndex = i;
    }
  }
}

function importLatestJsonAndBuildReview() {
  return runJsonImportCore_(false, { skipIfLogged: false });
}

function importOfflineDocJsonAndBuildSheet() {
  return runJsonImportCore_(true, { skipIfLogged: false });
}

function resolveExactDocNameByLicenseNo_(licenseNo, fallbackName, dateStr, d3Data) {
  const lic = String(licenseNo || "").trim();
  if (!lic) return fallbackName;

  if (Array.isArray(d3Data)) {
    const onDayHit = d3Data.find(function(s) {
      return s.dateStr === dateStr && String(s.docId || "").trim() === lic;
    });
    if (onDayHit && onDayHit.docName) return onDayHit.docName;

    const anyHit = d3Data.find(function(s) {
      return String(s.docId || "").trim() === lic;
    });
    if (anyHit && anyHit.docName) return anyHit.docName;
  }

  if (typeof neg_fetchDoctorMasterData_ === "function") {
    try {
      const masterDocs = neg_fetchDoctorMasterData_();
      const mHit = masterDocs.find(function(d) {
        return String(d.licenseNo || "").trim() === lic;
      });
      if (mHit && mHit.fullName) return mHit.fullName.replace(/[\s\u3000]+/g, "");
    } catch (e) {}
  }

  return fallbackName;
}

function autoImportTriggerHandler() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(SHEET_NAMES.D7_LOG);
  const loggedIds = getLoggedEmailIdsFromD7Log_(logSheet);

  const offlineBatch = collectLatestJsonBatchFromGmail_(true);
  if (offlineBatch && offlineBatch.latestMsgId && offlineBatch.items.length > 0 && !loggedIds.has(offlineBatch.latestMsgId)) {
    runJsonImportCore_(true, { skipIfLogged: true });
    loggedIds.add(offlineBatch.latestMsgId);
  }

  const voiceBatch = collectLatestJsonBatchFromGmail_(false);
  if (voiceBatch && voiceBatch.latestMsgId && voiceBatch.items.length > 0 && !loggedIds.has(voiceBatch.latestMsgId)) {
    runJsonImportCore_(false, { skipIfLogged: true });
  }
}