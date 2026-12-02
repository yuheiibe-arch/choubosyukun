/**
 * ============================================================================
 * 【読み取り専用】バックアップシフト勤務依頼の文案・日給・自己修復デバッグスクリプト
 * ※シートの書き換えや送信は一切行いません
 * ============================================================================
 */
function debugVerifyBackupDraftGeneration() {
  console.log("==================================================");
  console.log("🔍 1. 分割・更新済み関数の存在チェック");
  console.log("==================================================");

  const fnChecks = [
    ["buildBackupShiftMessageTemplate_ (01b)", typeof buildBackupShiftMessageTemplate_ === "function"],
    ["buildMessageTemplate_ (01b)", typeof buildMessageTemplate_ === "function"],
    ["buildSafeWorkMemoForSlot_ (02_1)", typeof buildSafeWorkMemoForSlot_ === "function"],
    ["processSingleJsonItemToRowData_ (02_2)", typeof processSingleJsonItemToRowData_ === "function"],
    ["runJsonImportCore_ (02_3)", typeof runJsonImportCore_ === "function"],
    ["resolveBackupApproachSlot_ (03b_2a)", typeof resolveBackupApproachSlot_ === "function"],
    ["resolveDoctorAndShift_ (03b_2b)", typeof resolveDoctorAndShift_ === "function"],
    ["calculateWagesAndAllowance_ (04)", typeof calculateWagesAndAllowance_ === "function"],
    ["needsSelfHealingRebuildForUncheckedRow_ (02b_3)", typeof needsSelfHealingRebuildForUncheckedRow_ === "function"]
  ];

  let hasMissingFn = false;
  fnChecks.forEach(function([label, ok]) {
    console.log((ok ? "  ✅ OK : " : "  ❌ NG（未定義）: ") + label);
    if (!ok) hasMissingFn = true;
  });
  if (hasMissingFn) {
    console.log("🚨 未定義の関数があります。該当ファイルの保存漏れがないか確認してください。");
    return;
  }

  // マスタ・実シフトの読み込み
  const d7Ss = SpreadsheetApp.getActiveSpreadsheet();
  const unfilledSs = SpreadsheetApp.openById(EXTERNAL_IDS.D6_D3_UNFILLED_SS);
  const wageSs = SpreadsheetApp.openById(EXTERNAL_IDS.D4_D5_WAGE_SS);

  loadClinicDictionaries_(
    wageSs.getSheetByName(SHEET_NAMES.D5_CLINICS),
    d7Ss.getSheetByName(SHEET_NAMES.D7_DICT)
  );
  loadStaffMasterFromD7_(d7Ss);

  const d6Data = loadD6ApproachData_(unfilledSs.getSheetByName(SHEET_NAMES.D6_APPROACH));
  const d3Data = loadD3PastedShifts_(unfilledSs.getSheetByName(SHEET_NAMES.D3_PASTED));
  const holidaySet = loadHolidaySet_(d7Ss.getSheetByName(SHEET_NAMES.D7_HOLIDAY));

  console.log("\n==================================================");
  console.log("🧪 2. バックアップ勤務依頼シミュレーション検証（2パターン）");
  console.log("==================================================");

  const testCases = [
    {
      title: "ケースA：2026/12/02 柏の葉 15:00-18:00（特別時給・担当:曽根・当日＝「本日」表記確認）",
      dateStr: "2026/12/02",
      clinicName: "柏の葉",
      d6ClinicKey: "柏の葉",
      dept: "小児科",
      absenceTime: "15:00-18:00",
      isSpecial: true,
      doctorName: "太田遼",
      staffName: "曽根"
    },
    {
      title: "ケースB：2026/12/03 亀有 (小児科) 15:00-18:00（特別時給・小池卓也先生・実シフト突合＆二重カッコ解消確認）",
      dateStr: "2026/12/03",
      clinicName: "亀有",
      d6ClinicKey: "亀有 (小児科)",
      dept: "小児科",
      absenceTime: "15:00-18:00",
      isSpecial: true,
      doctorName: "小池卓也",
      staffName: ""
    }
  ];

  testCases.forEach(function(tc) {
    const isKitaOrKame = (tc.clinicName === "北葛西" || tc.clinicName === "亀有");
    const d6Hit = matchD6RowsSmart_(d6Data, tc.dateStr, tc.clinicName, tc.dept, tc.absenceTime, isKitaOrKame).mergedRow;

    const docRes = resolveDoctorAndShift_(
      tc.doctorName,
      "バックアップ勤務依頼",
      tc.dateStr,
      tc.clinicName,
      tc.dept,
      "関東バックアップ",
      d6Hit,
      d3Data,
      tc.absenceTime,
      "[バックアップ医師に勤務依頼] " + tc.doctorName + "先生",
      ""
    );

    const wageRes = calculateWagesAndAllowance_({
      wageSs: wageSs,
      dateStr: tc.dateStr,
      clinicName: tc.clinicName,
      dept: tc.dept,
      fromClinicName: docRes.fromClinic || "関東バックアップ",
      approachType: docRes.resolvedApproachType,
      absenceTime: tc.absenceTime,
      currentStart: docRes.currentStart,
      currentEnd: docRes.currentEnd,
      consultStart: docRes.consultStart,
      consultEnd: docRes.consultEnd,
      isCurrentVaccine: false,
      isSpecialFromMtg: tc.isSpecial,
      isSpecialFromD6: d6Hit ? d6Hit.isSpecialWage : false,
      isFullTime: Boolean(docRes.isFullTime),
      alreadyHasAllowance: true,
      holidaySet: holidaySet
    });

    const [absS, absE] = tc.absenceTime.split("-");
    const rawDraft = buildMessageTemplate_({
      isFullTime: Boolean(docRes.isFullTime),
      doctorName: docRes.doctorName || tc.doctorName,
      staffName: tc.staffName,
      approachType: docRes.resolvedApproachType,
      shiftType: "確定",
      dateObj: parseDate_(tc.dateStr),
      isTomorrow: isTomorrowDate_(tc.dateStr),
      clinicName: tc.d6ClinicKey,
      currentClinicLabel: docRes.currentClinicLabel || "関東バックアップ",
      fromClinicName: docRes.fromClinic || "関東バックアップ",
      absenceStart: absS,
      absenceEnd: absE,
      currentStart: docRes.currentStart || absS,
      currentEnd: docRes.currentEnd || absE,
      consultStart: docRes.consultStart || absS,
      consultEnd: docRes.consultEnd || absE,
      consultNoteSuffix: "",
      diffHoursText: wageRes.diffHoursText || "",
      isMorningToNightExt: false,
      consultPm1DailyWage: 0,
      currentDailyWage: wageRes.currentDailyWage || 0,
      consultDailyWage: wageRes.consultDailyWage || 0,
      hasRequestAllow: false,
      isPublicRecruit: true
    });
    const finalDraft = normalizeDraftMessageFormat_(rawDraft, tc.staffName);
    const memoPlan = buildSafeWorkMemoForSlot_(
      docRes.resolvedApproachType,
      docRes.doctorName || tc.doctorName,
      docRes.fromClinic || "【関東】バックアップシフト"
    );

    console.log("\n--------------------------------------------------");
    console.log("📌 " + tc.title);
    console.log("  ・H列 アプローチ種別 : " + docRes.resolvedApproachType + (docRes.resolvedApproachType === "バックアップ勤務依頼" ? " ✅" : " ❌"));
    console.log("  ・I列 対象医師名     : " + (docRes.doctorName || tc.doctorName));
    console.log("  ・J列 現在シフト     : " + docRes.currentShiftLabel);
    console.log("  ・K列 相談シフト     : " + docRes.consultShiftLabel);
    console.log("  ・M列 現在日給(空欄) : " + (wageRes.currentDailyWage || "(空欄・0)") + (wageRes.currentDailyWage === 0 ? " ✅" : " ❌"));
    console.log("  ・N列 相談日給(基本) : " + formatComma_(wageRes.consultDailyWage) + "円");
    console.log("  ・R列 作業メモ       : " + memoPlan + (!memoPlan.includes("【【") ? " ✅" : " ❌二重カッコあり"));
    console.log("  ・Q列 生成された送信文案:\n" + finalDraft);
  });

  console.log("\n==================================================");
  console.log("🩺 3. 現在のシート上の『バックアップ行／Q列ズレ行』自動検知チェック");
  console.log("==================================================");

  const sheetNames = [SHEET_NAMES.D7_OFFLINE_REVIEW || "オフライン修正シート", SHEET_NAMES.D7_REVIEW];
  sheetNames.forEach(function(shName) {
    const sh = d7Ss.getSheetByName(shName);
    if (!sh || sh.getLastRow() < 2) return;

    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 24).getDisplayValues();
    let hitCount = 0;

    vals.forEach(function(row, idx) {
      if (row[0] === "TRUE") return;
      const isBk = String(row[7]).includes("バックアップ") || String(row[9]).includes("バックアップ") || String(row[21]).includes("バックアップ");
      const needsHeal = needsSelfHealingRebuildForUncheckedRow_(row);
      if (!isBk && !needsHeal) return;

      hitCount++;
      const draftHead = String(row[16] || "").split(/\r?\n/)[0] || "(空欄)";
      console.log(
        `  ・[${shName} ${idx + 2}行目] ${row[3]} ${row[4]} ${row[5]} | 医師="${row[8]}" | 種別="${row[7]}" | 現Q列1行目="${draftHead}" ➔ ` +
        (needsHeal ? "🛠️ 要自動修復（メニュー『🧹 充足枠のみ最新D6で自動整理』で修正されます）" : "✅ 正常（バックアップ専用文案適用済）")
      );
    });

    if (hitCount === 0) {
      console.log(`  ・[${shName}] 未送信のバックアップ行・Q列ズレ行はありませんでした。`);
    }
  });
}