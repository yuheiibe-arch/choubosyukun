/**
 * ============================================================================
 * 02b_4_Merge_DoctorBundler.gs（マージ管理・滞留行×新着行の同一医師おまとめ統合）
 * ・オフライン修正シート／レビュー表に残っている「未チェック（未送信）滞留行」と
 *   後から届いた「同一医師の新規打診枠」を自動で1行・1通のおまとめ文案へ統合する
 * ・既存の割り振り済み担当者（例：髙橋）および各枠の個別日給・特別時給を完全維持
 * ============================================================================
 */

function extractSingleTargetDoctorForMerge_(docCellText) {
  const lines = String(docCellText || "")
    .split(/\r?\n/)
    .map(function(s) { return s.replace(/先生$/g, "").trim(); })
    .filter(Boolean);
  if (lines.length !== 1) return null;

  const name = lines[0];
  if (!name || /^(?:該当候補なし|対象未定|\{医師名\}|要確認|未定|なし|不明|バックアップ医師|候補医師.*)$/.test(name)) {
    return null;
  }
  const normKey = toStandardKanji_(name);
  if (!normKey) return null;

  return { displayName: name, normKey: normKey };
}

function inferSubSlotApproachType_(rowApproachText, slackBlockText, consultShiftLine) {
  const types = String(rowApproachText || "個別アプローチ")
    .split("・")
    .map(function(s) { return s.trim(); })
    .filter(Boolean);
  if (types.length === 1) return types[0];

  const hint = String(slackBlockText || "") + " " + String(consultShiftLine || "");
  if (hint.includes("移動") || hint.includes("変更")) return "勤務地変更相談";
  if (hint.includes("延長")) return "延長相談";
  if (hint.includes("早出") || hint.includes("前倒")) return "早出相談";
  if (hint.includes("バックアップ")) return "バックアップ勤務依頼";
  return "個別アプローチ";
}

function parseStoredSlotConsultWages_(col13Val, slotCount) {
  if (slotCount <= 1) {
    const singleNum = Number(String(col13Val || "").replace(/[^0-9]/g, "")) || 0;
    return [singleNum];
  }
  const lines = String(col13Val || "").split(/\r?\n/);
  const list = [];
  for (let i = 0; i < slotCount; i++) {
    list.push(Number(String(lines[i] || "").replace(/[^0-9]/g, "")) || 0);
  }
  return list;
}

function decomposeReviewRowIntoSlotObjects_(row, docInfo, ctx) {
  const { d6Data, d3Data, wageSs, holidaySet, todayYmd } = ctx;

  const dList = String(row[3] || "").split(/\r?\n/).map(normalizeDateStr_).filter(Boolean);
  const cList = String(row[4] || "").split(/\r?\n/).map(function(s) { return s.trim(); }).filter(Boolean);
  const tList = String(row[5] || "").split(/\r?\n/).map(normalizeTimeRange_).filter(Boolean);
  const slotCount = Math.max(dList.length, cList.length, 1);

  const curShiftLines = String(row[9] || "").split(/\r?\n/).map(function(s) { return s.trim(); });
  const conShiftLines = String(row[10] || "").split(/\r?\n/).map(function(s) { return s.trim(); });
  const storedWages = parseStoredSlotConsultWages_(row[13], slotCount);
  const storedCurWage = Number(String(row[12] || "").replace(/[^0-9]/g, "")) || 0;
  const storedAllow = Number(String(row[14] || "").replace(/[^0-9]/g, "")) || 0;
  const staff = extractCleanStaffName_(row[15]);
  const rawSlackBlocks = String(row[20] || "")
    .split(/(?=`\d{1,2}月\s*\d{1,2}日)/)
    .map(function(s) { return s.trim(); })
    .filter(Boolean);

  const slotObjs = [];

  for (let k = 0; k < slotCount; k++) {
    const sDate = dList[k] || dList[0] || "";
    const sClinicKey = cList[k] || cList[0] || "";
    const sTime = tList[k] || tList[0] || "";
    if (!sDate || !sClinicKey) continue;

    const baseClinic = sClinicKey.replace(/[\(（].*?[\)）]/g, "").trim();
    const slotDept = (sClinicKey.includes("内科") || String(row[6] || "") === "内科") ? "内科" : "小児科";
    const d6Check = checkSlotStillUnfilledInD6_(sDate, sClinicKey, sTime, slotDept, d6Data, todayYmd);
    const d6Row = d6Check.d6Row;

    const rawConLine = (conShiftLines[k] || conShiftLines[0] || "").replace(/^\d{1,2}\/\d{1,2}\s+/, "").trim();
    const rawCurLine = curShiftLines[k] || curShiftLines[0] || "";
    const slackBlock = rawSlackBlocks[k] || "";

    const guessedApproach = inferSubSlotApproachType_(row[7], slackBlock, rawConLine);
    const isSpecial = detectSlotSpecialFromExistingRow_(row, k, slotCount, d6Row);

    const docRes = resolveDoctorAndShift_(
      docInfo.displayName,
      guessedApproach,
      sDate,
      baseClinic,
      slotDept,
      "",
      d6Row,
      d3Data,
      sTime,
      "",
      ""
    );

    const effApproach = docRes.resolvedApproachType || guessedApproach;

    const curTimeMatch = rawCurLine.match(/(\d{1,2}:\d{2})-(\d{1,2}:\d{2})/);
    const conTimeMatch = rawConLine.match(/(\d{1,2}:\d{2})-(\d{1,2}:\d{2})/);
    const fallbackFromClinic = (rawCurLine && rawCurLine !== "-")
      ? rawCurLine.split(/\s+/)[0].replace(/[\(（].*?[\)）]/g, "").trim()
      : "";

    const effFromClinic = docRes.fromClinic || (effApproach === "勤務地変更相談" ? fallbackFromClinic : "");
    const curStart = docRes.currentStart || (curTimeMatch ? padTime_(curTimeMatch[1]) : "");
    const curEnd = docRes.currentEnd || (curTimeMatch ? padTime_(curTimeMatch[2]) : "");
    const conStart = docRes.consultStart || (conTimeMatch ? padTime_(conTimeMatch[1]) : "");
    const conEnd = docRes.consultEnd || (conTimeMatch ? padTime_(conTimeMatch[2]) : "");

    const wageRes = calculateWagesAndAllowance_({
      wageSs: wageSs,
      dateStr: sDate,
      clinicName: baseClinic,
      dept: slotDept,
      fromClinicName: effFromClinic,
      approachType: effApproach,
      absenceTime: sTime,
      currentStart: curStart,
      currentEnd: curEnd,
      consultStart: conStart,
      consultEnd: conEnd,
      isCurrentVaccine: Boolean(docRes.isCurrentVaccine),
      isSpecialFromMtg: isSpecial,
      isSpecialFromD6: d6Row ? d6Row.isSpecialWage : false,
      isFullTime: Boolean(docRes.isFullTime),
      alreadyHasAllowance: Boolean(docRes.alreadyHasAllowance),
      holidaySet: holidaySet
    });

    const finalConsultWage = storedWages[k] > 0 ? storedWages[k] : (wageRes.consultDailyWage || 0);
    const finalCurrentWage = (slotCount === 1 && storedCurWage > 0) ? storedCurWage : (wageRes.currentDailyWage || 0);
    const finalAllow = (effApproach === "勤務地変更相談")
      ? ((slotCount === 1 && storedAllow > 0) ? storedAllow : (wageRes.requestAllowance || 0))
      : 0;

    const absParts = String(sTime || "-").split("-");
    const mdShort = formatSlackDateHeader_(sDate);
    const memoPlan = buildNaturalWorkMemo_(effApproach, docInfo.displayName, effFromClinic);
    const finalSlackBlock = slackBlock || (
      "`" + mdShort + "`\n```\n【" + sClinicKey + "】" + sTime + (isSpecial ? "【特別時給】" : "") + "\n・" + memoPlan + "\n```"
    );

    slotObjs.push({
      idObj: makeSlotIdentityForMerge_(sDate, sClinicKey, slotDept, sTime),
      dateStr: sDate,
      d6ClinicKey: sClinicKey,
      absenceTime: sTime,
      dept: slotDept,
      approachType: effApproach,
      isSpecial: Boolean(isSpecial),
      staff: staff,
      currentShiftLabel: docRes.currentShiftLabel || (rawCurLine || "-"),
      consultShiftLabel: rawConLine || docRes.consultShiftLabel || (sClinicKey + " " + sTime),
      currentDailyWage: finalCurrentWage,
      consultDailyWage: finalConsultWage,
      requestAllowance: finalAllow,
      memoPlan: memoPlan,
      slackBody: finalSlackBlock,
      noteCol2: String(row[2] || "").trim(),
      postType: String(row[19] || "通常").trim() || "通常",
      entryParam: {
        rowIndex: 0,
        rowState: "未レビュー",
        isDocResolved: true,
        dateStr: sDate,
        isFullTime: Boolean(docRes.isFullTime),
        doctorName: docInfo.displayName,
        staffName: staff,
        approachType: effApproach,
        shiftType: "確定",
        dateObj: parseDate_(sDate),
        isTomorrow: isTomorrowDate_(sDate),
        clinicName: sClinicKey,
        currentClinicLabel: docRes.currentClinicLabel || sClinicKey,
        fromClinicName: docRes.currentClinicLabel || effFromClinic || "現在拠点",
        absenceStart: absParts[0] || "{不在開始}",
        absenceEnd: absParts[1] || "{不在終了}",
        currentStart: curStart || "{現在開始}",
        currentEnd: curEnd || "{現在終了}",
        consultStart: conStart || absParts[0] || "{相談開始}",
        consultEnd: conEnd || absParts[1] || "{相談終了}",
        consultNoteSuffix: docRes.consultNoteSuffix || "",
        diffHoursText: wageRes.diffHoursText || "{時間}",
        isMorningToNightExt: Boolean(wageRes.isMorningToNightExt),
        consultPm1DailyWage: wageRes.consultPm1DailyWage || 0,
        currentDailyWage: finalCurrentWage,
        consultDailyWage: finalConsultWage,
        hasRequestAllow: finalAllow > 0,
        isPublicRecruit: true
      }
    });
  }

  return slotObjs;
}

function buildMergedRowFromDoctorSlotObjects_(docDisplayName, slotObjs, pickedStaff) {
  slotObjs.sort(function(a, b) {
    if (a.dateStr !== b.dateStr) return a.dateStr.localeCompare(b.dateStr);
    const tA = toMinutes_(String(a.absenceTime || "").split("-")[0]);
    const tB = toMinutes_(String(b.absenceTime || "").split("-")[0]);
    if (!isNaN(tA) && !isNaN(tB) && tA !== tB) return tA - tB;
    return String(a.d6ClinicKey || "").localeCompare(String(b.d6ClinicKey || ""), "ja");
  });

  const entries = slotObjs.map(function(s, idx) {
    const ep = Object.assign({}, s.entryParam);
    ep.rowIndex = idx;
    ep.staffName = pickedStaff || "";
    return ep;
  });

  const uniqueDates = Array.from(new Set(entries.map(function(e) { return e.dateStr; })));
  const allMovers = entries.every(function(e) { return e.approachType === "勤務地変更相談"; });
  const allIndividuals = entries.every(function(e) { return e.approachType === "個別アプローチ"; });

  let combinedDraft = "";
  if (uniqueDates.length === 1 && allMovers) {
    combinedDraft = buildSameDateMultiClinicMoverTemplate_(entries);
  } else if (allIndividuals) {
    combinedDraft = buildMultiDateIndividualTemplate_(entries);
  } else {
    combinedDraft = buildUnifiedMultiSlotDraftTemplate_(entries);
  }
  if (combinedDraft) {
    combinedDraft = normalizeDraftMessageFormat_(combinedDraft, pickedStaff);
  }

  const curShifts = Array.from(new Set(
    slotObjs.map(function(s) { return s.currentShiftLabel; }).filter(function(v) { return v && v !== "-"; })
  ));
  const wageLabels = slotObjs.map(function(s) {
    return s.consultDailyWage > 0 ? (formatComma_(s.consultDailyWage) + "円") : "-";
  });
  const firstCurWageObj = slotObjs.find(function(s) { return s.currentDailyWage > 0; });
  const firstAllowObj = slotObjs.find(function(s) { return s.requestAllowance > 0; });
  const notesCol2 = Array.from(new Set(slotObjs.map(function(s) { return s.noteCol2; }).filter(Boolean))).join(" / ");

  let memo0 = slotObjs[0].memoPlan;
  if (uniqueDates.length === 1 && allMovers) {
    const allClinicsLabel = entries.map(function(e) { return e.clinicName; }).join("・");
    if (memo0 && !memo0.includes("候補：")) memo0 += "（候補：" + allClinicsLabel + "）";
  }

  const slotSummary = entries.map(function(e) { return e.dateStr.slice(5) + " " + e.clinicName; }).join("・");

  return [
    false,
    "未レビュー",
    notesCol2,
    slotObjs.map(function(s) { return s.dateStr; }).join("\n"),
    slotObjs.map(function(s) { return s.d6ClinicKey; }).join("\n"),
    slotObjs.map(function(s) { return s.absenceTime; }).join("\n"),
    Array.from(new Set(slotObjs.map(function(s) { return s.dept; }))).join("・") || "小児科",
    Array.from(new Set(slotObjs.map(function(s) { return s.approachType; }))).join("・"),
    docDisplayName,
    curShifts.length > 0 ? curShifts.join("\n") : "-",
    slotObjs.map(function(s) { return s.dateStr.slice(5) + " " + s.consultShiftLabel; }).join("\n"),
    slotObjs.some(function(s) { return s.isSpecial; }) ? "特別時給" : "通常時給",
    firstCurWageObj ? firstCurWageObj.currentDailyWage : "",
    wageLabels.every(function(w) { return w === "-"; }) ? "" : wageLabels.join("\n"),
    firstAllowObj ? firstAllowObj.requestAllowance : "",
    pickedStaff || "",
    combinedDraft,
    memo0,
    buildSlackThreadTitle_(slotObjs[0].dateStr),
    slotObjs[0].postType || "通常",
    slotObjs.map(function(s) { return s.slackBody; }).join("\n\n"),
    "おまとめ全" + entries.length + "枠（" + slotSummary + "）",
    "",
    ""
  ];
}

/**
 * survivingItems 内の未チェック行を走査し、同一医師（1名特定）が複数行に分かれている場合に1行へ統合する
 */
function consolidateSurvivingUncheckedRowsByDoctor_(survivingItems, ctx) {
  if (!survivingItems || survivingItems.length < 2) return survivingItems;

  const indicesByDocKey = new Map();

  for (let i = 0; i < survivingItems.length; i++) {
    const it = survivingItems[i];
    if (it.isChecked) continue;

    const apType = String(it.row[7] || "").trim();
    if (apType === "募集継続・ステイ" || apType === "ステイ") continue;

    const docInfo = extractSingleTargetDoctorForMerge_(it.row[8]);
    if (!docInfo) continue;

    if (!indicesByDocKey.has(docInfo.normKey)) {
      indicesByDocKey.set(docInfo.normKey, { displayName: docInfo.displayName, indices: [] });
    }
    indicesByDocKey.get(docInfo.normKey).indices.push(i);
  }

  const indicesToRemove = new Set();

  indicesByDocKey.forEach(function(group) {
    if (group.indices.length < 2) return;

    let pickedStaff = "";
    const mergedSlotObjs = [];

    group.indices.forEach(function(itemIdx) {
      const row = survivingItems[itemIdx].row;
      const rowStaff = extractCleanStaffName_(row[15]);
      if (!pickedStaff && rowStaff) {
        pickedStaff = rowStaff;
      }

      const decomposed = decomposeReviewRowIntoSlotObjects_(row, { displayName: group.displayName }, ctx);
      decomposed.forEach(function(slObj) {
        const isDup = mergedSlotObjs.some(function(ex) {
          return isSameOrOverlappingSlotIdentity_(ex.idObj, slObj.idObj);
        });
        if (!isDup) {
          mergedSlotObjs.push(slObj);
        }
      });
    });

    if (mergedSlotObjs.length < 2) {
      // 重複除外の結果1枠のみになった場合も、担当者が引き継げていれば1行目に反映して2行目以降を消す
      const firstRow = survivingItems[group.indices[0]].row;
      if (pickedStaff && !extractCleanStaffName_(firstRow[15])) {
        firstRow[15] = pickedStaff;
        if (firstRow[16]) firstRow[16] = normalizeDraftMessageFormat_(firstRow[16], pickedStaff);
      }
      for (let k = 1; k < group.indices.length; k++) {
        indicesToRemove.add(group.indices[k]);
      }
      return;
    }

    const mergedRow = buildMergedRowFromDoctorSlotObjects_(group.displayName, mergedSlotObjs, pickedStaff);
    survivingItems[group.indices[0]] = {
      row: mergedRow,
      isChecked: false,
      bgRow: null,
      fontRow: null
    };

    for (let k = 1; k < group.indices.length; k++) {
      indicesToRemove.add(group.indices[k]);
    }
  });

  if (indicesToRemove.size === 0) return survivingItems;
  return survivingItems.filter(function(_, idx) { return !indicesToRemove.has(idx); });
}