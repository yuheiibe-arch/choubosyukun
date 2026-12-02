/**
 * ============================================================================
 * 02_2_Main_Item_Builder.gs（02_Main 3分割の2）
 * JSONアイテム1件ごとの解析・D6/D3シフト突合・日給計算・送信文案＆Slack本文の行データ生成
 * ============================================================================
 */

function processSingleJsonItemToRowData_(item, ctx) {
  const {
    isOfflineDocMode, nowStr, baseDateYmd,
    d6Data, d3Data, wageSs, holidaySet,
    reviewRows, confirmRows, draftParamsByRowIdx, individualTargetRows, doctorClinicRowMap
  } = ctx;

  const dateStr = normalizeDateStr_(item.date);
  let clinicName = normalizeClinicByDict_(item.clinic_name || "");
  let dept = (item.department || "小児科").trim();
  let targetTime = normalizeTimeRange_(item.target_time || "");
  let approachType = (item.approach_type || "").trim();
  let rawDocName = String(item.target_doctor || "")
    .replace(/\r\n|\r/g, "\n")
    .split("\n")[0]
    .replace(/(?:→|⇒|⇨).*$/g, "")
    .replace(/^(?:【?案\s*[123１２３]?】?\s*)+/g, "")
    .replace(/(?:[\s\u3000]*(?:他|ほか|外)\s*\d+\s*名.*$)/g, "")
    .replace(/先生$/g, "")
    .trim();

  const itemLicenseNo = String(item.license_no || "").trim();
  let rawAssignee = (item.assignee || "").trim();

  if (/^(?:バックアップ医師|関東バックアップ|関西バックアップ|バックアップ)$/.test(rawDocName)) {
    if (!approachType) approachType = "バックアップ勤務依頼";
    rawDocName = "";
  }

  if (itemLicenseNo) {
    rawDocName = resolveExactDocNameByLicenseNo_(itemLicenseNo, rawDocName, dateStr, d3Data);
  }

  if (dateStr && dateStr < baseDateYmd) {
    return;
  }
  if (isPastCompletedReport_(item.evidence)) {
    return;
  }

  const staffFromDoc = resolveStaffByAlias_(rawDocName);
  if (staffFromDoc && !itemLicenseNo) {
    rawAssignee = rawAssignee || staffFromDoc;
    rawDocName = "";
    if (!approachType || approachType === "要確認") {
      approachType = "個別アプローチ";
    }
  }

  if (String(item.evidence || "").includes("別アプローチ") && approachType === "募集継続・ステイ") {
    approachType = "個別アプローチ";
  }

  if (
    approachType === "募集継続・ステイ" ||
    approachType === "ステイ" ||
    /^(?:ステイ|募集継続・ステイ|特別時給.*ステイ|充足|応募あり充足)/.test(rawDocName)
  ) {
    return;
  }
  if (rawDocName && (/[\(\)（）⭕❌📩⚠️]|000円|^両方|要確認|返信待ち|辞退|承諾/.test(rawDocName) || /^\d+$/.test(rawDocName))) {
    return;
  }

  const resolvedClinic = resolveAmbiguousClinic_(
    clinicName, item.raw_clinic_name, dateStr, targetTime, rawDocName, item.from_clinic, d6Data, d3Data
  );
  clinicName = resolvedClinic.clinicName;

  if (!targetTime || !targetTime.includes("-")) {
    targetTime = inferTimeFromCategory_(item.time_category, clinicName === "北葛西") || targetTime;
  }

  const isKitaOrKame = (clinicName === "北葛西" || clinicName === "亀有");
  const d6MatchResult = matchD6RowsSmart_(d6Data, dateStr, clinicName, dept, targetTime, isKitaOrKame);
  let d6Row = d6MatchResult.mergedRow;

  if (isKitaOrKame && dept === "要確認" && d6Row && d6Row.dept) {
    dept = d6Row.dept;
  }

  if (!d6Row && dept !== "ワクチン専任" && d6Data.length > 0 && isOfflineDocMode) {
    return;
  }

  let d6ClinicKey = d6Row
    ? d6Row.clinicRaw
    : (isKitaOrKame && dept !== "要確認" ? clinicName + " (" + dept + ")" : clinicName);
  let effectiveAbsenceTime = d6Row ? d6Row.absenceTime : targetTime;

  const docResolution = resolveDoctorAndShift_(
    rawDocName, approachType, dateStr, clinicName, dept,
    item.from_clinic || resolvedClinic.inferredFromClinic,
    d6Row, d3Data, effectiveAbsenceTime, item.evidence, itemLicenseNo
  );

  approachType = docResolution.resolvedApproachType || approachType;
  dept = docResolution.resolvedDept || dept;
  const effectiveFromClinic = docResolution.fromClinic || item.from_clinic || resolvedClinic.inferredFromClinic || "";
  const finalDocName = docResolution.isUnresolvedBackup ? "" : (docResolution.doctorName || rawDocName);

  const mergeKey = finalDocName ? [dateStr, d6ClinicKey, finalDocName].join("|") : "";
  const existingRowIdx = (mergeKey && doctorClinicRowMap.has(mergeKey)) ? doctorClinicRowMap.get(mergeKey) : -1;

  let combinedEvidence = String(item.evidence || "");
  if (itemLicenseNo && !combinedEvidence.includes(itemLicenseNo)) {
    combinedEvidence += " [医籍:" + itemLicenseNo + "]";
  }

  if (existingRowIdx !== -1) {
    const prevEv = doctorClinicRowMap.get(mergeKey + "_EVIDENCE") || "";
    combinedEvidence = prevEv.includes(combinedEvidence) ? prevEv : prevEv + " / " + combinedEvidence;

    const prevAbsence = reviewRows[existingRowIdx][5];
    const isNarrowingNow = /とりあえず|まずは|一旦/.test(String(item.evidence || ""));
    if (!isNarrowingNow && approachType !== "バックアップ勤務依頼" && hasTimeExpansionIntentForMover_(combinedEvidence, effectiveFromClinic)) {
      const prevParts = String(prevAbsence || "-").split("-");
      const curParts = String(effectiveAbsenceTime || "-").split("-");
      const pS = prevParts[0], pE = prevParts[1];
      const cS = curParts[0], cE = curParts[1];
      const mergedS = (pS && cS) ? (toMinutes_(pS) <= toMinutes_(cS) ? pS : cS) : (pS || cS);
      const mergedE = (pE && cE) ? (toMinutes_(pE) >= toMinutes_(cE) ? pE : cE) : (pE || cE);
      if (mergedS && mergedE) {
        effectiveAbsenceTime = mergedS + "-" + mergedE;
        const expandedD6 = matchD6RowsSmart_(d6Data, dateStr, clinicName, dept, effectiveAbsenceTime, isKitaOrKame).mergedRow;
        if (expandedD6) {
          d6Row = expandedD6;
          d6ClinicKey = expandedD6.clinicRaw;
          effectiveAbsenceTime = expandedD6.absenceTime;
        }
      }
    }

    const reResolved = resolveDoctorAndShift_(
      rawDocName, approachType, dateStr, clinicName, dept,
      effectiveFromClinic, d6Row, d3Data, effectiveAbsenceTime, combinedEvidence, itemLicenseNo
    );
    Object.assign(docResolution, reResolved);
    approachType = docResolution.resolvedApproachType || approachType;
  }

  if (approachType === "勤務地変更相談" && !docResolution.hasTimeExpansion && docResolution.consultStart && docResolution.consultEnd) {
    const actualConsultRange = docResolution.consultStart + "-" + docResolution.consultEnd;
    if (actualConsultRange !== effectiveAbsenceTime) {
      const exactD6 = matchD6RowsSmart_(d6Data, dateStr, clinicName, dept, actualConsultRange, isKitaOrKame).mergedRow;
      if (exactD6) {
        d6Row = exactD6;
        d6ClinicKey = exactD6.clinicRaw;
        effectiveAbsenceTime = exactD6.absenceTime;
      }
    }
  }

  const isNoChangeShift =
    docResolution.currentShiftLabel &&
    docResolution.currentShiftLabel !== "要確認" &&
    docResolution.currentShiftLabel === docResolution.consultShiftLabel;

  if (isNoChangeShift) {
    return;
  }

  const isSpecialFromMtg = Boolean(item.is_special_wage) || String(combinedEvidence).includes("特別時給");
  const isSpecialFromD6 = d6Row ? d6Row.isSpecialWage : false;

  const wageResult = calculateWagesAndAllowance_({
    wageSs: wageSs,
    dateStr: dateStr,
    clinicName: clinicName,
    dept: (dept === "ワクチン専任" ? "小児科" : dept),
    fromClinicName: effectiveFromClinic,
    approachType: approachType,
    absenceTime: effectiveAbsenceTime,
    currentStart: docResolution.currentStart,
    currentEnd: docResolution.currentEnd,
    consultStart: docResolution.consultStart,
    consultEnd: docResolution.consultEnd,
    isCurrentVaccine: Boolean(docResolution.isCurrentVaccine),
    isSpecialFromMtg: isSpecialFromMtg,
    isSpecialFromD6: isSpecialFromD6,
    isFullTime: docResolution.isFullTime,
    alreadyHasAllowance: docResolution.alreadyHasAllowance,
    holidaySet: holidaySet,
    specialWageHintText: String(item.special_wage_addon || item.memo || ""),
    evidenceText: combinedEvidence
  });

  const reasons = [];
  if (clinicName === "要確認" || !clinicName) {
    reasons.push(resolvedClinic.note || item.note_for_review || "拠点名が未確定");
  }
  if (isKitaOrKame && dept === "要確認") {
    reasons.push("北葛西・亀有の診療科が未確定");
  }
  if (!d6Row && dept !== "ワクチン専任") {
    reasons.push("D6アプローチシートに一致枠なし");
  }
  if (docResolution.status !== "OK") {
    reasons.push(docResolution.reason);
  }
  if (wageResult.status !== "OK") {
    reasons.push(wageResult.reason);
  }

  if (reasons.length > 0 && !isOfflineDocMode) {
    confirmRows.push([
      nowStr, dateStr, item.raw_clinic_name,
      resolvedClinic.candidatesText || clinicName,
      dept, effectiveAbsenceTime || item.time_category, approachType,
      finalDocName,
      d6Row ? "D6一致(" + d6Row.rowNumsText + "行目)" : "D6不一致",
      reasons.join(" / "), combinedEvidence
    ]);
    return;
  }

  const rowState = "未レビュー";
  const warnNote = (isOfflineDocMode && reasons.length > 0) ? reasons.join(" / ") : "";
  const initialStaff = extractCleanStaffName_(
    resolveStaffByAlias_(rawAssignee) ||
    detectStaffInEvidence_(combinedEvidence) ||
    rawAssignee ||
    (d6Row ? d6Row.staff : "")
  );
  const targetRowIdx = existingRowIdx !== -1 ? existingRowIdx : reviewRows.length;

  let draftParams = null;
  let draftMessage = "";
  if (finalDocName || approachType === "個別アプローチ" || approachType === "バックアップ勤務依頼" || docResolution.isUnresolvedBackup) {
    const absParts = (effectiveAbsenceTime || "-").split("-");
    const absStart = absParts[0];
    const absEnd = absParts[1];
    draftParams = {
      rowIndex: targetRowIdx,
      rowState: rowState,
      isDocResolved: (docResolution.status === "OK"),
      dateStr: dateStr,
      isFullTime: docResolution.isFullTime,
      doctorName: finalDocName || "{医師名}",
      staffName: initialStaff,
      approachType: approachType,
      shiftType: "確定",
      dateObj: parseDate_(dateStr),
      isTomorrow: isTomorrowDate_(dateStr),
      clinicName: d6ClinicKey,
      currentClinicLabel: docResolution.currentClinicLabel || d6ClinicKey,
      fromClinicName: docResolution.currentClinicLabel || effectiveFromClinic || "現在拠点",
      absenceStart: absStart || "{不在開始}",
      absenceEnd: absEnd || "{不在終了}",
      currentStart: docResolution.currentStart || "{現在開始}",
      currentEnd: docResolution.currentEnd || "{現在終了}",
      consultStart: docResolution.consultStart || absStart || "{相談開始}",
      consultEnd: docResolution.consultEnd || absEnd || "{相談終了}",
      consultNoteSuffix: docResolution.consultNoteSuffix || "",
      diffHoursText: wageResult.diffHoursText || "{時間}",
      isMorningToNightExt: Boolean(wageResult.isMorningToNightExt),
      consultPm1DailyWage: wageResult.consultPm1DailyWage || 0,
      currentDailyWage: wageResult.currentDailyWage || 0,
      consultDailyWage: wageResult.consultDailyWage || 0,
      hasRequestAllow: (wageResult.requestAllowance || 0) > 0,
      isPublicRecruit: true
    };
    draftMessage = buildMessageTemplate_(draftParams);
  }

  const mdShort = formatSlackDateHeader_(dateStr);
  const targetDocLabel = finalDocName || (approachType === "個別アプローチ" ? "候補医師抽出対象" : "対象未定");
  const memoPlan = (targetDocLabel === "候補医師抽出対象")
    ? "候補医師抽出対象に個別アプローチ交渉"
    : buildSafeWorkMemoForSlot_(approachType, targetDocLabel, effectiveFromClinic);
  const threadTitle = buildSlackThreadTitle_(dateStr);
  const slackBody = "`" + mdShort + "`\n```\n【" + d6ClinicKey + "】" + effectiveAbsenceTime + (wageResult.isSpecial ? "【特別時給】" : "") + "\n・" + memoPlan + "\n```";

  const sheetNameUsed = wageResult.sheetNameUsed ? wageResult.sheetNameUsed : "-";
  const wageNoteUsed = wageResult.wageNote ? wageResult.wageNote : "";
  const evidenceText = [
    "[MTG発言] " + combinedEvidence,
    d6Row ? "[D6] " + d6Row.rowNumsText + "行目一致" : "[D6] 未一致",
    docResolution.evidenceNote ? "[医師特定] " + docResolution.evidenceNote : "",
    "[時給表] " + sheetNameUsed + " (" + wageNoteUsed + ")"
  ].filter(Boolean).join("\n");

  const rowData = [
    false, rowState, warnNote, dateStr, d6ClinicKey,
    effectiveAbsenceTime, dept, approachType, finalDocName,
    docResolution.currentShiftLabel || "-", docResolution.consultShiftLabel || (d6ClinicKey + " " + effectiveAbsenceTime),
    wageResult.isSpecial ? "特別時給" : "通常時給",
    wageResult.currentDailyWage || "", wageResult.consultDailyWage || "", wageResult.requestAllowance || "",
    initialStaff,
    draftMessage, memoPlan, threadTitle, "通常", slackBody, evidenceText, "", ""
  ];

  if (existingRowIdx !== -1) {
    reviewRows[existingRowIdx] = rowData;
    draftParamsByRowIdx[existingRowIdx] = draftParams;
    doctorClinicRowMap.set(mergeKey + "_EVIDENCE", combinedEvidence);
  } else {
    if (mergeKey) {
      doctorClinicRowMap.set(mergeKey, reviewRows.length);
      doctorClinicRowMap.set(mergeKey + "_EVIDENCE", combinedEvidence);
    }
    if (approachType === "個別アプローチ" && !finalDocName && clinicName && clinicName !== "要確認") {
      individualTargetRows.push({
        rowIndex: reviewRows.length,
        dateStr: dateStr,
        clinicName: clinicName,
        dept: (dept === "ワクチン専任" ? "小児科" : dept),
        d6ClinicKey: d6ClinicKey,
        absenceTime: effectiveAbsenceTime,
        d6Row: d6Row
      });
    }
    reviewRows.push(rowData);
    draftParamsByRowIdx.push(draftParams);
  }
}