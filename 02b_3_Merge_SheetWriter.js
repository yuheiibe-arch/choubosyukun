/**
 * ============================================================================
 * 02b_3_Merge_SheetWriter.gs（マージ管理 3分割の3）
 * ・確認済(チェックON)行の完全保護
 * ・未送信行のQ列ズレ（医師名・拠点不一致）および旧バックアップ行の自動自己修復搭載
 * ・滞留中の未送信行 × 新着行の「同一医師おまとめ自動統合」連携
 * ============================================================================
 */

function extractNormalizedDocSetFromRowCell_(docCellText) {
  const set = new Set();
  String(docCellText || "")
    .split(/[\r\n、,，・\/／]+/)
    .forEach(function(part) {
      const cleaned = part.replace(/先生$/g, "").replace(/[\(（\[【].*$/g, "").trim();
      const norm = toStandardKanji_(cleaned);
      if (norm && norm !== "該当候補なし" && norm !== "対象未定" && norm !== "{医師名}") {
        set.add(norm);
      }
    });
  return set;
}

function parseRowSubSlotsWithDoctors_(row) {
  const dList = String(row[3] || "").split(/\r?\n/).map(normalizeDateStr_).filter(Boolean);
  const cList = String(row[4] || "").split(/\r?\n/).map(function(s) { return s.trim(); }).filter(Boolean);
  const tList = String(row[5] || "").split(/\r?\n/).map(normalizeTimeRange_).filter(Boolean);
  const cnt = Math.max(dList.length, cList.length, 1);
  const docSet = extractNormalizedDocSetFromRowCell_(row[8]);
  const staff = extractCleanStaffName_(row[15]);
  const storedWages = typeof parseStoredSlotConsultWages_ === "function"
    ? parseStoredSlotConsultWages_(row[13], cnt)
    : [];
  const slots = [];

  for (let k = 0; k < cnt; k++) {
    const d = dList[k] || dList[0] || "";
    const c = cList[k] || cList[0] || "";
    const t = tList[k] || tList[0] || "";
    if (!d || !c) continue;
    slots.push({
      slotIndex: k,
      slotCount: cnt,
      dateStr: d,
      d6ClinicKey: c,
      absenceTime: t,
      dept: row[6],
      idObj: makeSlotIdentityForMerge_(d, c, row[6], t),
      docSet: docSet,
      staff: staff,
      storedConsultWage: storedWages[k] || 0
    });
  }
  return slots;
}

function hasAnyCommonDoctorInSets_(setA, setB) {
  if (!setA || !setB) return false;
  if (setA.size === 0 && setB.size === 0) return true;
  for (const d of setA) {
    if (setB.has(d)) return true;
  }
  return false;
}

/**
 * 未チェック行に「Q列の行ズレ（別医師・別拠点の文案混入）」や「旧式のバックアップ移動表記」があるかを検知する
 */
function needsSelfHealingRebuildForUncheckedRow_(row) {
  const draft = String(row[16] || "").trim();
  const apType = String(row[7] || "").trim();
  if (apType === "募集継続・ステイ" || apType === "ステイ") return false;

  const isBackupRow =
    apType === "バックアップ勤務依頼" ||
    String(row[9] || "").includes("バックアップ") ||
    String(row[21] || "").includes("バックアップ医師に勤務依頼");

  if (isBackupRow) {
    if (apType !== "バックアップ勤務依頼") return true;
    if (!draft.includes("バックアップシフト勤務のご依頼")) return true;
    if (String(row[17] || "").includes("【【")) return true;
  }

  const docLines = String(row[8] || "").split(/\r?\n/).map(function(s) { return s.replace(/先生$/g, "").trim(); }).filter(Boolean);
  if (docLines.length === 1 && docLines[0] !== "該当候補なし" && docLines[0] !== "{医師名}") {
    if (!draft) return true;
    const firstLine = draft.split(/\r?\n/)[0].replace(/先生$/g, "").trim();
    if (firstLine !== "{医師名}" && toStandardKanji_(firstLine) !== toStandardKanji_(docLines[0])) {
      return true; // ★例：I列が小池卓也なのにQ列が宮本大輔先生になっている行ズレを検知！
    }
  }

  const firstClinicBase = String(row[4] || "").split(/\r?\n/)[0].replace(/[\(（].*?[\)）]/g, "").trim();
  if (draft && firstClinicBase && firstClinicBase !== "要確認" && !draft.includes(firstClinicBase)) {
    return true; // ★例：E列が亀有なのにQ列が高田になっている行ズレを検知！
  }

  return false;
}

function mergeAndWriteReviewSheetSmart_(params) {
  const {
    revSheet, incomingRows, d6Data, d3Data, wageSs, holidaySet, staffList
  } = params;

  const todayYmd = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd");

  const incomingParsedList = (incomingRows || []).map(function(r) {
    return {
      row: r,
      subSlots: parseRowSubSlotsWithDoctors_(r)
    };
  });

  let survivingItems = [];
  const protectedExistingSubSlots = [];
  const existingAssignedStaffList = [];

  let keptCheckedCount = 0;
  let keptUncheckedCount = 0;
  let rebuiltBundleCount = 0;
  let removedFilledOrReplacedCount = 0;

  const lastRow = revSheet.getLastRow();
  if (lastRow >= 2) {
    const existingRange = revSheet.getRange(2, 1, lastRow - 1, 24);
    const rawVals = existingRange.getValues();
    const dispVals = existingRange.getDisplayValues();
    const bgs = existingRange.getBackgrounds();
    const fontColors = existingRange.getFontColors();

    for (let i = 0; i < dispVals.length; i++) {
      const disp = dispVals[i];
      const raw = rawVals[i];
      if (!String(disp[3] || "").trim() && !String(disp[4] || "").trim()) continue;

      const safeRow = disp.map(function(v, colIdx) {
        if (colIdx === 0) return (raw[0] === true || v === "TRUE");
        if ((colIdx === 12 || colIdx === 13 || colIdx === 14) && typeof raw[colIdx] === "number") {
          return raw[colIdx];
        }
        return v;
      });

      const existingCleanStaff = extractCleanStaffName_(safeRow[15]);
      safeRow[15] = existingCleanStaff;
      if (safeRow[16]) {
        safeRow[16] = normalizeDraftMessageFormat_(safeRow[16], existingCleanStaff);
      }

      const isChecked = (safeRow[0] === true);
      const exSubSlots = parseRowSubSlotsWithDoctors_(safeRow);

      if (existingCleanStaff) {
        exSubSlots.forEach(function(sl) {
          existingAssignedStaffList.push({
            idObj: sl.idObj,
            staff: existingCleanStaff
          });
        });
      }

      if (isChecked) {
        keptCheckedCount++;
        survivingItems.push({
          row: safeRow,
          isChecked: true,
          bgRow: bgs[i],
          fontRow: fontColors[i]
        });
        exSubSlots.forEach(function(sl) {
          protectedExistingSubSlots.push({ idObj: sl.idObj, docSet: sl.docSet, isChecked: true });
        });
        continue;
      }

      const survivingSubSlots = [];
      for (let k = 0; k < exSubSlots.length; k++) {
        const sl = exSubSlots[k];

        const isChangedToDifferentDoctor = incomingParsedList.some(function(inc) {
          return inc.subSlots.some(function(incSl) {
            if (!isSameOrOverlappingSlotIdentity_(sl.idObj, incSl.idObj)) return false;
            if (hasAnyCommonDoctorInSets_(sl.docSet, incSl.docSet)) return false;
            return true;
          });
        });

        if (isChangedToDifferentDoctor) continue;

        const d6Check = checkSlotStillUnfilledInD6_(sl.dateStr, sl.d6ClinicKey, sl.absenceTime, safeRow[6], d6Data, todayYmd);
        if (!d6Check.unfilled) continue;

        survivingSubSlots.push({
          dateStr: sl.dateStr,
          d6ClinicKey: d6Check.d6Row ? d6Check.d6Row.clinicRaw : sl.d6ClinicKey,
          absenceTime: d6Check.d6Row ? d6Check.d6Row.absenceTime : sl.absenceTime,
          dept: safeRow[6],
          d6Row: d6Check.d6Row,
          idObj: sl.idObj,
          docSet: sl.docSet,
          storedConsultWage: sl.storedConsultWage || 0,
          isSpecial: detectSlotSpecialFromExistingRow_(safeRow, k, sl.slotCount, d6Check.d6Row)
        });
      }

      if (survivingSubSlots.length === 0) {
        removedFilledOrReplacedCount++;
        continue;
      }

      const needsHealing = needsSelfHealingRebuildForUncheckedRow_(safeRow);

      if (survivingSubSlots.length === exSubSlots.length && !needsHealing) {
        keptUncheckedCount++;
        survivingItems.push({
          row: safeRow,
          isChecked: false,
          bgRow: null,
          fontRow: null
        });
        survivingSubSlots.forEach(function(sl) {
          protectedExistingSubSlots.push({ idObj: sl.idObj, docSet: sl.docSet, isChecked: false });
        });
      } else {
        // バックアップ行だった場合は種別を補正してから再構築する
        if (String(safeRow[9] || "").includes("バックアップ") || String(safeRow[21] || "").includes("バックアップ医師に勤務依頼")) {
          safeRow[7] = "バックアップ勤務依頼";
        }
        const rebuiltRow = rebuildSurvivingSubsetRow_(safeRow, survivingSubSlots, {
          d3Data: d3Data,
          wageSs: wageSs,
          holidaySet: holidaySet
        });
        if (needsHealing && survivingSubSlots.length === exSubSlots.length) {
          rebuiltRow[21] = safeRow[21];
        }
        rebuiltBundleCount++;
        survivingItems.push({
          row: rebuiltRow,
          isChecked: false,
          bgRow: null,
          fontRow: null
        });
        survivingSubSlots.forEach(function(sl) {
          protectedExistingSubSlots.push({ idObj: sl.idObj, docSet: sl.docSet, isChecked: false });
        });
      }
    }
  }

  let addedNewCount = 0;
  incomingParsedList.forEach(function(inc) {
    const newRow = inc.row;
    const incSlots = inc.subSlots;

    if (incSlots.length > 0) {
      const allAlreadyKeptOnSheet = incSlots.every(function(incSl) {
        return protectedExistingSubSlots.some(function(prot) {
          return isSameOrOverlappingSlotIdentity_(incSl.idObj, prot.idObj) &&
                 hasAnyCommonDoctorInSets_(incSl.docSet, prot.docSet);
        });
      });
      if (allAlreadyKeptOnSheet) return;

      const trulyNewSubSlots = incSlots.filter(function(incSl) {
        return !protectedExistingSubSlots.some(function(prot) {
          return isSameOrOverlappingSlotIdentity_(incSl.idObj, prot.idObj) &&
                 hasAnyCommonDoctorInSets_(incSl.docSet, prot.docSet);
        });
      });

      if (trulyNewSubSlots.length > 0 && trulyNewSubSlots.length < incSlots.length) {
        const subsetForRebuild = trulyNewSubSlots.map(function(sl) {
          const d6Check = checkSlotStillUnfilledInD6_(sl.dateStr, sl.d6ClinicKey, sl.absenceTime, newRow[6], d6Data, todayYmd);
          return {
            dateStr: sl.dateStr,
            d6ClinicKey: d6Check.d6Row ? d6Check.d6Row.clinicRaw : sl.d6ClinicKey,
            absenceTime: d6Check.d6Row ? d6Check.d6Row.absenceTime : sl.absenceTime,
            dept: newRow[6],
            d6Row: d6Check.d6Row,
            storedConsultWage: sl.storedConsultWage || 0,
            isSpecial: detectSlotSpecialFromExistingRow_(newRow, sl.slotIndex, sl.slotCount, d6Check.d6Row)
          };
        });
        const rebuiltIncoming = rebuildSurvivingSubsetRow_(newRow, subsetForRebuild, {
          d3Data: d3Data,
          wageSs: wageSs,
          holidaySet: holidaySet
        });
        for (let c = 0; c < 24; c++) newRow[c] = rebuiltIncoming[c];
      }
    }

    let finalStaff = extractCleanStaffName_(newRow[15]);
    if (!finalStaff && existingAssignedStaffList.length > 0) {
      for (let sIdx = 0; sIdx < incSlots.length; sIdx++) {
        const hitStaffObj = existingAssignedStaffList.find(function(exSt) {
          return isSameOrOverlappingSlotIdentity_(incSlots[sIdx].idObj, exSt.idObj);
        });
        if (hitStaffObj && hitStaffObj.staff) {
          finalStaff = hitStaffObj.staff;
          break;
        }
      }
    }

    newRow[15] = finalStaff;
    if (newRow[16]) {
      newRow[16] = normalizeDraftMessageFormat_(newRow[16], finalStaff);
    }

    addedNewCount++;
    survivingItems.push({
      row: newRow,
      isChecked: false,
      bgRow: null,
      fontRow: null
    });
  });

  if (typeof consolidateSurvivingUncheckedRowsByDoctor_ === "function") {
    survivingItems = consolidateSurvivingUncheckedRowsByDoctor_(survivingItems, {
      d6Data: d6Data,
      d3Data: d3Data,
      wageSs: wageSs,
      holidaySet: holidaySet,
      todayYmd: todayYmd
    });
  }

  survivingItems.sort(function(a, b) {
    const dA = normalizeDateStr_(String(a.row[3] || "").split(/\r?\n/)[0]);
    const dB = normalizeDateStr_(String(b.row[3] || "").split(/\r?\n/)[0]);
    if (dA !== dB) return dA.localeCompare(dB);

    const tA = toMinutes_(String(a.row[5] || "").split(/\r?\n/)[0].split("-")[0]);
    const tB = toMinutes_(String(b.row[5] || "").split(/\r?\n/)[0].split("-")[0]);
    const minA = isNaN(tA) ? 9999 : tA;
    const minB = isNaN(tB) ? 9999 : tB;
    if (minA !== minB) return minA - minB;

    return String(a.row[4] || "").localeCompare(String(b.row[4] || ""), "ja");
  });

  const finalRows = survivingItems.map(function(it) { return it.row; });

  writeDataExactRows_(revSheet, finalRows, 24);

  if (finalRows.length > 0) {
    const outBgs = survivingItems.map(function(it) {
      if (it.isChecked) {
        const hasGray = it.bgRow && it.bgRow[0] && it.bgRow[0].toLowerCase() !== "#ffffff";
        return hasGray ? it.bgRow : new Array(24).fill("#f3f4f6");
      }
      return new Array(24).fill("#ffffff");
    });
    const outFonts = survivingItems.map(function(it) {
      if (it.isChecked) {
        const hasCustomFont = it.fontRow && it.fontRow[0] && it.fontRow[0].toLowerCase() !== "#000000";
        return hasCustomFont ? it.fontRow : new Array(24).fill("#6b7280");
      }
      return new Array(24).fill("#000000");
    });

    revSheet.getRange(2, 1, finalRows.length, 24).setBackgrounds(outBgs).setFontColors(outFonts);

    const checkRange = revSheet.getRange(2, 1, finalRows.length, 1);
    checkRange.insertCheckboxes();
    checkRange.setValues(survivingItems.map(function(it) { return [Boolean(it.isChecked)]; }));

    const specialRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["特別時給", "通常時給"], true)
      .setAllowInvalid(false)
      .build();
    revSheet.getRange(2, 12, finalRows.length, 1).setDataValidation(specialRule);

    if (staffList && staffList.length > 0) {
      const staffRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(staffList, true)
        .setAllowInvalid(true)
        .build();
      revSheet.getRange(2, 16, finalRows.length, 1).setDataValidation(staffRule);
    }

    const postTypeRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["通常", "引用して更新"], true)
      .setAllowInvalid(false)
      .build();
    revSheet.getRange(2, 20, finalRows.length, 1).setDataValidation(postTypeRule);
  }

  applyLeftMiddleToSheet_(revSheet);

  return {
    totalCount: finalRows.length,
    addedNewCount: addedNewCount,
    keptCheckedCount: keptCheckedCount,
    keptUncheckedCount: keptUncheckedCount,
    rebuiltBundleCount: rebuiltBundleCount,
    removedFilledOrReplacedCount: removedFilledOrReplacedCount
  };
}