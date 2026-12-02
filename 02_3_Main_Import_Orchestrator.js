/**
 * ============================================================================
 * 02_3_Main_Import_Orchestrator.gs（02_Main 3分割の3）
 * JSONバッチ取込オーケストレーター（runJsonImportCore_：マスタ読込・候補抽出・おまとめ集約・スマートマージ書込）
 * ============================================================================
 */

function runJsonImportCore_(isOfflineDocMode, optionsOpt) {
  const opts = optionsOpt || {};
  const d7Ss = SpreadsheetApp.getActiveSpreadsheet();
  const offlineSheetName = SHEET_NAMES.D7_OFFLINE_REVIEW || "オフライン修正シート";
  const targetReviewSheetName = isOfflineDocMode ? offlineSheetName : SHEET_NAMES.D7_REVIEW;
  const headerColor = isOfflineDocMode ? "#0b8043" : "#1a73e8";

  let revSheet = d7Ss.getSheetByName(targetReviewSheetName);
  let confSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_CONFIRM);
  let dictSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_DICT);
  let histSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_HISTORY);
  let logSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_LOG);
  const negSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_NEGOTIATION);
  const excludedSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_EXCLUDED) || d7Ss.getSheets().find(function(s) {
    return s.getSheetId() === 1246480688;
  });

  if (!confSheet || !dictSheet || !histSheet) {
    setupD7Workspace();
    confSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_CONFIRM);
    dictSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_DICT);
    histSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_HISTORY);
    logSheet = d7Ss.getSheetByName(SHEET_NAMES.D7_LOG);
  }
  if (!revSheet) {
    revSheet = ensureReviewStyleSheet_(d7Ss, targetReviewSheetName, headerColor);
  }

  revSheet.getRange(1, 1).setValue("確認済");

  const unfilledSs = SpreadsheetApp.openById(EXTERNAL_IDS.D6_D3_UNFILLED_SS);
  const wageSs = SpreadsheetApp.openById(EXTERNAL_IDS.D4_D5_WAGE_SS);
  const d5ClinicSheet = wageSs.getSheetByName(SHEET_NAMES.D5_CLINICS);

  loadClinicDictionaries_(d5ClinicSheet, dictSheet);

  const d6Data = loadD6ApproachData_(unfilledSs.getSheetByName(SHEET_NAMES.D6_APPROACH));
  const d3Data = loadD3PastedShifts_(unfilledSs.getSheetByName(SHEET_NAMES.D3_PASTED));
  const holidaySet = loadHolidaySet_(d7Ss.getSheetByName(SHEET_NAMES.D7_HOLIDAY));
  const staffList = loadStaffMasterFromD7_(d7Ss);

  let batchResult = null;
  if (!opts.pruneOnly) {
    batchResult = collectLatestJsonBatchFromGmail_(isOfflineDocMode);
    if (batchResult && opts.skipIfLogged) {
      const loggedIds = getLoggedEmailIdsFromD7Log_(logSheet);
      if (batchResult.latestMsgId && loggedIds.has(batchResult.latestMsgId)) {
        batchResult = null;
      }
    }
  }

  if (!batchResult || !batchResult.items || batchResult.items.length === 0) {
    return mergeAndWriteReviewSheetSmart_({
      revSheet: revSheet,
      incomingRows: [],
      d6Data: d6Data,
      d3Data: d3Data,
      wageSs: wageSs,
      holidaySet: holidaySet,
      staffList: staffList
    });
  }

  const items = batchResult.items;
  console.log(batchResult.msgCount + " 通のJSONメールから合計 " + items.length + " 件を読み込み、『" + targetReviewSheetName + "』へスマートマージします...");

  const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm");
  const baseDateYmd = batchResult.latestMsgDateYmd || Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd");

  const reviewRows = [];
  const confirmRows = [];
  const draftParamsByRowIdx = [];
  const individualTargetRows = [];
  const doctorClinicRowMap = new Map();

  const loopCtx = {
    isOfflineDocMode: isOfflineDocMode,
    nowStr: nowStr,
    baseDateYmd: baseDateYmd,
    d6Data: d6Data,
    d3Data: d3Data,
    wageSs: wageSs,
    holidaySet: holidaySet,
    reviewRows: reviewRows,
    confirmRows: confirmRows,
    draftParamsByRowIdx: draftParamsByRowIdx,
    individualTargetRows: individualTargetRows,
    doctorClinicRowMap: doctorClinicRowMap
  };

  for (let i = 0; i < items.length; i++) {
    processSingleJsonItemToRowData_(items[i], loopCtx);
  }

  if (individualTargetRows.length > 0) {
    populateIndividualApproachCandidates_(
      reviewRows, draftParamsByRowIdx, individualTargetRows,
      d3Data, negSheet, excludedSheet, histSheet, d5ClinicSheet, holidaySet
    );
  }

  sortReviewRowsAndParamsByDate_(reviewRows, draftParamsByRowIdx);

  consolidateMultiDateDoctorDraftsV2_(reviewRows, draftParamsByRowIdx);

  for (let r = 0; r < reviewRows.length; r++) {
    const cleanStaff = extractCleanStaffName_(reviewRows[r][15]);
    reviewRows[r][15] = cleanStaff;
    if (reviewRows[r][16]) {
      reviewRows[r][16] = normalizeDraftMessageFormat_(reviewRows[r][16], cleanStaff);
    }
  }

  const mergeStats = mergeAndWriteReviewSheetSmart_({
    revSheet: revSheet,
    incomingRows: reviewRows,
    d6Data: d6Data,
    d3Data: d3Data,
    wageSs: wageSs,
    holidaySet: holidaySet,
    staffList: staffList
  });

  if (!isOfflineDocMode) {
    if (confirmRows.length > 1) {
      confirmRows.sort(function(a, b) {
        return normalizeDateStr_(a[1]).localeCompare(normalizeDateStr_(b[1]));
      });
    }
    writeDataExactRows_(confSheet, confirmRows, 11);
    applyLeftMiddleToSheet_(confSheet);
  }

  const logTypeLabel = isOfflineDocMode ? "JSONマージ取込(オフライン修正)" : "JSONマージ取込(口頭MTG)";
  const summaryMemo = `出力先:${targetReviewSheetName} (新規:${mergeStats.addedNewCount} / 確認済保護:${mergeStats.keptCheckedCount} / 未送信維持:${mergeStats.keptUncheckedCount} / 再構成:${mergeStats.rebuiltBundleCount} / 充足削除:${mergeStats.removedFilledOrReplacedCount})`;
  appendRowAndTrimBlank_(logSheet, [nowStr, logTypeLabel, batchResult.latestMsgId, batchResult.latestSubject, mergeStats.totalCount, summaryMemo], 6);
  applyLeftMiddleToSheet_(logSheet);

  sendImportCompletionNotifications_(targetReviewSheetName);
  return mergeStats;
}