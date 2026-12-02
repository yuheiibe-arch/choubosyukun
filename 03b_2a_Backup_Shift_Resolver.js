/**
 * ============================================================================
 * 03b_2a_Backup_Shift_Resolver.gs（03b_2 2分割の1）
 * ・KINMU_SHIFT_NEW（確定シフト）からのバックアップ枠軽量取得＆メモリキャッシュ
 * ・バックアップ勤務依頼の待機医特定ロジック（resolveBackupApproachSlot_）
 * ============================================================================
 */

var BACKUP_SHIFT_NEW_MEM_CACHE_ = null;

function getBackupShiftsFromShiftNewCached_() {
  if (BACKUP_SHIFT_NEW_MEM_CACHE_) return BACKUP_SHIFT_NEW_MEM_CACHE_;
  BACKUP_SHIFT_NEW_MEM_CACHE_ = [];

  try {
    if (typeof EXTERNAL_IDS === "undefined" || !EXTERNAL_IDS.KINMU_SHIFT_NEW) {
      return BACKUP_SHIFT_NEW_MEM_CACHE_;
    }
    const ss = SpreadsheetApp.openById(EXTERNAL_IDS.KINMU_SHIFT_NEW);
    const sh = ss.getSheetByName("確定シフト");
    if (!sh || sh.getLastRow() < 2) return BACKUP_SHIFT_NEW_MEM_CACHE_;

    const vals = sh.getDataRange().getValues();
    const h = vals[0];
    const iId = h.indexOf("医籍番号");
    const iName = h.indexOf("名前");
    const iClinic = h.indexOf("クリニック名");
    const iDate = h.indexOf("勤務日");
    const iStart = h.indexOf("勤務開始時間");
    const iEnd = h.indexOf("勤務終了時間");
    const iWage = h.indexOf("時給合計");
    if (iName === -1 || iClinic === -1 || iDate === -1) return BACKUP_SHIFT_NEW_MEM_CACHE_;

    for (let r = 1; r < vals.length; r++) {
      const row = vals[r];
      const clinicName = String(row[iClinic] || "").trim();
      if (!clinicName.includes("バックアップ")) continue;

      const docName = String(row[iName] || "").replace(/\s+/g, "").trim();
      if (!docName || docName.includes("休館")) continue;

      const dateStr = normalizeDateStr_(row[iDate]);
      if (!dateStr) continue;

      const stStr = iStart !== -1 && typeof formatCellTimeHHMM_ === "function"
        ? formatCellTimeHHMM_(row[iStart])
        : padTime_(row[iStart]);
      const enStr = iEnd !== -1 && typeof formatCellTimeHHMM_ === "function"
        ? formatCellTimeHHMM_(row[iEnd])
        : padTime_(row[iEnd]);
      const wageVal = iWage !== -1 && row[iWage] !== "" ? Number(String(row[iWage]).replace(/,/g, "")) : -1;

      BACKUP_SHIFT_NEW_MEM_CACHE_.push({
        docId: iId !== -1 ? String(row[iId] || "").trim() : "",
        docName,
        normName: toStandardKanji_(docName),
        clinicName,
        dateStr,
        startTime: stStr,
        endTime: enStr,
        isFullTime: wageVal === 0
      });
    }
  } catch (e) {
    console.log("確定シフトからのバックアップ枠取得スキップ: " + e.message);
  }

  return BACKUP_SHIFT_NEW_MEM_CACHE_;
}

function isBackupPlaceholderName_(name) {
  const s = String(name || "").replace(/先生$/g, "").replace(/[\s\u3000]+/g, "").trim();
  return !s || /^(?:バックアップ医師|関東バックアップ|関西バックアップ|バックアップ)$/.test(s);
}

/**
 * バックアップ勤務依頼（または移動元がバックアップで医師未特定）の特定ロジック
 */
function resolveBackupApproachSlot_(params) {
  const {
    cleanTarget, cleanLic, dateStr, clinicName, targetDept,
    d6Row, d3Data, effectiveAbsenceTime, absStart, absEnd
  } = params;

  const targetClinicDisp = d6Row ? d6Row.clinicRaw : clinicName;
  const clinicMeta = (typeof CLINIC_META_MAP !== "undefined" && CLINIC_META_MAP.get(clinicName)) || { area: "" };
  const defaultBkLabel = clinicMeta.area === "関西" ? "関西バックアップ" : "関東バックアップ";

  let bkShift = null;
  if (cleanLic || cleanTarget) {
    bkShift = d3Data.find(s =>
      s.dateStr === dateStr &&
      ((cleanLic && s.docId === cleanLic) || (cleanTarget && toStandardKanji_(s.docName) === toStandardKanji_(cleanTarget)))
    );
    if (!bkShift) {
      const shiftNewBk = getBackupShiftsFromShiftNewCached_();
      bkShift = shiftNewBk.find(s =>
        s.dateStr === dateStr &&
        ((cleanLic && s.docId === cleanLic) || (cleanTarget && s.normName === toStandardKanji_(cleanTarget)))
      ) || null;
    }
  }

  if (!bkShift && !cleanTarget) {
    const filterBkPool = pool => pool.filter(s => {
      if (s.dateStr !== dateStr) return false;
      if (!String(s.clinicName || "").includes("バックアップ")) return false;
      if (defaultBkLabel === "関西バックアップ" && s.clinicName.includes("関東")) return false;
      if (defaultBkLabel === "関東バックアップ" && s.clinicName.includes("関西")) return false;
      if (!effectiveAbsenceTime || !s.startTime || !s.endTime) return true;
      return isTimeOverlapping_(`${s.startTime}-${s.endTime}`, effectiveAbsenceTime);
    });

    let bkCandidates = filterBkPool(d3Data);
    if (bkCandidates.length === 0) {
      bkCandidates = filterBkPool(getBackupShiftsFromShiftNewCached_());
    }

    const uniqueBkDocs = Array.from(new Set(bkCandidates.map(s => s.docName)));
    if (uniqueBkDocs.length === 1) {
      bkShift = bkCandidates[0];
    } else if (uniqueBkDocs.length > 1) {
      const curStart = absStart || "09:00";
      const curEnd = absEnd || "13:00";
      return {
        status: "要確認",
        isUnresolvedBackup: true,
        resolvedApproachType: "バックアップ勤務依頼",
        resolvedDept: targetDept,
        reason: `当日バックアップ待機医師が複数名います（${uniqueBkDocs.join(" / ")}）`,
        doctorName: "",
        fromClinic: defaultBkLabel,
        isCurrentVaccine: false,
        currentClinicLabel: defaultBkLabel,
        currentStart: curStart,
        currentEnd: curEnd,
        consultStart: absStart || curStart,
        consultEnd: absEnd || curEnd,
        hasTimeExpansion: false,
        consultNoteSuffix: "",
        currentShiftLabel: `${defaultBkLabel}(候補:${uniqueBkDocs.join("・")})`,
        consultShiftLabel: `${targetClinicDisp} ${absStart || curStart}-${absEnd || curEnd}`,
        isFullTime: false,
        alreadyHasAllowance: true
      };
    }
  }

  const resolvedDocName = bkShift ? bkShift.docName : cleanTarget;
  if (!resolvedDocName) {
    const curStart = absStart || "09:00";
    const curEnd = absEnd || "13:00";
    return {
      status: "要確認",
      isUnresolvedBackup: true,
      resolvedApproachType: "バックアップ勤務依頼",
      resolvedDept: targetDept,
      reason: "当日シフトに該当時間帯のバックアップ待機医師が見つかりません（バックアップ募集施策の場合は文案送信不要）",
      doctorName: "",
      fromClinic: defaultBkLabel,
      isCurrentVaccine: false,
      currentClinicLabel: defaultBkLabel,
      currentStart: curStart,
      currentEnd: curEnd,
      consultStart: absStart || curStart,
      consultEnd: absEnd || curEnd,
      hasTimeExpansion: false,
      consultNoteSuffix: "",
      currentShiftLabel: `${defaultBkLabel} ${curStart}-${curEnd}(待機医未定)`,
      consultShiftLabel: `${targetClinicDisp} ${absStart || curStart}-${absEnd || curEnd}`,
      isFullTime: false,
      alreadyHasAllowance: true
    };
  }

  const bkOriginLabel = (bkShift && bkShift.clinicName && bkShift.clinicName.includes("バックアップ"))
    ? bkShift.clinicName
    : defaultBkLabel;
  const curStart = bkShift ? bkShift.startTime : (absStart || "09:00");
  const curEnd = bkShift ? bkShift.endTime : (absEnd || "13:00");

  return {
    status: "OK",
    resolvedApproachType: "バックアップ勤務依頼",
    resolvedDept: targetDept,
    doctorName: resolvedDocName,
    fromClinic: bkOriginLabel,
    isCurrentVaccine: false,
    currentClinicLabel: bkOriginLabel,
    currentStart: curStart,
    currentEnd: curEnd,
    consultStart: absStart || curStart,
    consultEnd: absEnd || curEnd,
    hasTimeExpansion: false,
    consultNoteSuffix: "",
    currentShiftLabel: `${bkOriginLabel} ${curStart}-${curEnd}`,
    consultShiftLabel: `${targetClinicDisp} ${absStart || curStart}-${absEnd || curEnd}`,
    isFullTime: bkShift ? bkShift.isFullTime : false,
    alreadyHasAllowance: true,
    evidenceNote: `バックアップ医師に勤務依頼(${resolvedDocName})`
  };
}