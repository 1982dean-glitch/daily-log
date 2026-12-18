// 預設備用對照表
const SITES_MAP = {
  "板橋電銷": "1VL9Px8nqxFva_KEXhsYnbWeAcgSKhlXD4AEGOFelB_o",
  "永和國光": "1J_KXCEshTFqNITGPvyv0PawsnQLngggDwBUfhyf8Nas",
  "SME": "1bjRHFVJGctu9rndm1XsGhaWynYDKU-GY9AU6SgyTXdk"
};

// 雲端資料夾與全案場總表設定（透過錨點試算表自動定位「施工日誌」與其下「已完工」資料夾）
const MAIN_FOLDER_NAME = "施工日誌";
const COMPLETED_FOLDER_NAME = "已完工";
const MASTER_SHEET_ID = "1mSAW5G6e6JfQcpQgi76GROMITxg6A6Ztqv-pLznO79s"; // 施工日誌-全案場總表
const MASTER_WORK_HEADERS = ["大工", "小工", "隔間", "油漆", "木工", "金屬", "空調", "泥作", "機電", "清運", "其他"]; // D..N 共 11 欄
const MASTER_WORK_UNITS = ["人", "人", "人", "人", "人", "人", "人", "人", "人", "人/車", "人"];
const MASTER_TAB_NAME_BY_ID = {
  "1J_KXCEshTFqNITGPvyv0PawsnQLngggDwBUfhyf8Nas": "永和國光",
  "1VL9Px8nqxFva_KEXhsYnbWeAcgSKhlXD4AEGOFelB_o": "板橋電銷",
  "1bjRHFVJGctu9rndm1XsGhaWynYDKU-GY9AU6SgyTXdk": "SME"
};
const ANCHOR_SHEET_IDS = [
  MASTER_SHEET_ID,                                // 施工日誌-全案場總表
  "1VL9Px8nqxFva_KEXhsYnbWeAcgSKhlXD4AEGOFelB_o", // 日誌-板橋電銷
  "1TXXltNAvh6aKjvFi8opKfa0sDkFb6niDp4R3g9sIe70"  // 日誌-範本
];

/**
 * 首次啟用 Google 雲端硬碟檔案總覽時，可在 Apps Script 編輯器手動執行此函式一次以完成授權。
 */
function authorizeDrive() {
  const result = listProjectFiles_();
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : "";
    if (action === "listFiles") {
      const payload = listProjectFiles_();
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (action === "getDayLog") {
      const sheetId = String((e.parameter && e.parameter.sheetId) || "").trim();
      const dateStr = String((e.parameter && e.parameter.date) || "").trim();
      const siteName = String((e.parameter && e.parameter.site) || "").trim();
      const payload = getDayLog_(sheetId, dateStr, siteName);
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (action === "syncMaster") {
      const payload = syncMasterSummary();
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (action === "getPettyCash") {
      const site = String((e.parameter && e.parameter.site) || "").trim();
      const limit = Number((e.parameter && e.parameter.limit) || 100);
      const payload = getPettyCashData_({ site: site, limit: limit });
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (action === "getSiteHeaders") {
      const sheetId = String((e.parameter && e.parameter.sheetId) || "").trim();
      const payload = getSiteHeaders_(sheetId);
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput("✅ 施工日誌 API 連線正常（支援動態工地、當日查詢、總表同步與雲端檔案總覽）！");
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function resolveProjectFolders_() {
  let mainFolder = null;
  let fallbackFolder = null;

  for (let i = 0; i < ANCHOR_SHEET_IDS.length; i++) {
    try {
      const file = DriveApp.getFileById(ANCHOR_SHEET_IDS[i]);
      const parents = file.getParents();
      while (parents.hasNext()) {
        const parent = parents.next();
        if (!fallbackFolder) fallbackFolder = parent;
        if (parent.getName() === MAIN_FOLDER_NAME) {
          mainFolder = parent;
          break;
        }
      }
      if (mainFolder) break;
    } catch (e) {
      // 略過無權限或已移動的錨點檔案，繼續嘗試下一個
    }
  }

  if (!mainFolder) {
    const foldersByName = DriveApp.getFoldersByName(MAIN_FOLDER_NAME);
    if (foldersByName.hasNext()) {
      mainFolder = foldersByName.next();
    } else if (fallbackFolder) {
      mainFolder = fallbackFolder;
    }
  }

  if (!mainFolder) {
    throw new Error(`找不到【${MAIN_FOLDER_NAME}】雲端資料夾，請確認檔案位置與權限！`);
  }

  let completedFolder = null;
  const subFolders = mainFolder.getFoldersByName(COMPLETED_FOLDER_NAME);
  if (subFolders.hasNext()) {
    completedFolder = subFolders.next();
  }

  return { mainFolder: mainFolder, completedFolder: completedFolder };
}

function deriveSiteName_(fileName) {
  return String(fileName || "")
    .replace(/^(施工日誌|日誌)\s*[-－—_]\s*/, "")
    .trim() || String(fileName || "");
}

function collectSheetFiles_(folder) {
  const items = [];
  if (!folder) return items;
  const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    const updated = f.getLastUpdated();
    const name = f.getName();
    items.push({
      id: f.getId(),
      name: name,
      siteName: deriveSiteName_(name),
      url: f.getUrl(),
      updatedAt: Utilities.formatDate(updated, "Asia/Taipei", "yyyy/MM/dd HH:mm"),
      updatedTs: updated.getTime()
    });
  }
  items.sort((a, b) => b.updatedTs - a.updatedTs);
  return items;
}

function listProjectFiles_() {
  const { mainFolder, completedFolder } = resolveProjectFolders_();
  const rootSheets = collectSheetFiles_(mainFolder);

  const active = [];
  const reference = [];
  rootSheets.forEach(item => {
    if (/(總表|範本|模板|架構|零用金)/.test(item.name)) {
      reference.push(item);
    } else {
      active.push(item);
    }
  });

  const completed = collectSheetFiles_(completedFolder);

  return {
    status: "success",
    mainFolder: {
      id: mainFolder.getId(),
      name: mainFolder.getName(),
      url: mainFolder.getUrl()
    },
    completedFolder: completedFolder ? {
      id: completedFolder.getId(),
      name: completedFolder.getName(),
      url: completedFolder.getUrl()
    } : null,
    active: active,
    completed: completed,
    reference: reference,
    syncedAt: Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss")
  };
}

const DEFAULT_WORK_HEADERS = ["大工", "小工", "隔間", "油漆", "木工", "金屬", "泥作", "機電", "清運"];

function openLogSheet_(sheetId) {
  const ss = SpreadsheetApp.openById(sheetId);
  return ss.getSheetByName("曆(實際出工)") || ss.getSheets()[0];
}

function readSheetHeaders_(sheet) {
  return sheet.getRange(1, 4, 1, 9).getDisplayValues()[0].map((h, idx) => {
    const clean = String(h || "").trim();
    return clean || DEFAULT_WORK_HEADERS[idx];
  });
}

function getSiteHeaders_(sheetId) {
  if (!sheetId) throw new Error("缺少試算表 ID！");
  const sheet = openLogSheet_(sheetId);
  const headers = readSheetHeaders_(sheet);
  const lastRow = sheet.getLastRow();
  const counts = [0, 0, 0, 0, 0, 0, 0, 0, 0];
  if (lastRow >= 4) {
    const vals = sheet.getRange(4, 4, lastRow - 3, 9).getValues();
    for (let r = 0; r < vals.length; r++) {
      for (let c = 0; c < 9; c++) {
        const n = Number(vals[r][c]);
        if (!isNaN(n) && n > 0) counts[c] += n;
      }
    }
  }
  return {
    status: "success",
    sheetId: sheetId,
    headers: headers,
    counts: counts.map(n => Math.round(n * 10) / 10)
  };
}

function createSiteFromTemplate_(data) {
  const siteName = String(data.siteName || "").trim();
  if (!siteName) throw new Error("請輸入工地名稱！");

  const templateId = String(data.templateId || "1TXXltNAvh6aKjvFi8opKfa0sDkFb6niDp4R3g9sIe70").trim();
  const { mainFolder } = resolveProjectFolders_();
  const templateFile = DriveApp.getFileById(templateId);
  const targetFileName = /^日誌[-－—_]/.test(siteName) ? siteName : `日誌-${siteName}`;
  const newFile = templateFile.makeCopy(targetFileName, mainFolder);
  const newId = newFile.getId();

  const sheet = openLogSheet_(newId);
  const startDateStr = String(data.startDate || "").trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(startDateStr)) {
    const parts = startDateStr.split("-");
    const dateObj = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    sheet.getRange(4, 2).setValue(dateObj);
  }

  if (Array.isArray(data.headers) && data.headers.length === 9) {
    const cleanHeaders = data.headers.map((h, idx) => String(h || "").trim() || DEFAULT_WORK_HEADERS[idx]);
    sheet.getRange(1, 4, 1, 9).setValues([cleanHeaders]);
  }
  SpreadsheetApp.flush();

  return {
    status: "success",
    message: `✅ 已從範本建立新工地【${deriveSiteName_(targetFileName)}】！`,
    newSite: {
      id: newId,
      name: targetFileName,
      siteName: deriveSiteName_(targetFileName),
      url: newFile.getUrl(),
      headers: readSheetHeaders_(sheet)
    },
    files: listProjectFiles_()
  };
}

function updateSiteHeaders_(data) {
  const sheetId = String(data.sheetId || "").trim();
  if (!sheetId) throw new Error("缺少試算表 ID！");
  if (!Array.isArray(data.headers) || data.headers.length !== 9) {
    throw new Error("工項格式錯誤，必須為 9 個欄位！");
  }
  const sheet = openLogSheet_(sheetId);
  const cleanHeaders = data.headers.map((h, idx) => String(h || "").trim() || DEFAULT_WORK_HEADERS[idx]);
  sheet.getRange(1, 4, 1, 9).setValues([cleanHeaders]);
  SpreadsheetApp.flush();
  return {
    status: "success",
    message: "✅ 已更新工地工項表頭！",
    headers: cleanHeaders
  };
}

function findTargetRow_(sheet, dateStr) {
  const dateParts = String(dateStr || "").split('-');
  if (dateParts.length < 3) {
    throw new Error("日期格式錯誤，應為 YYYY-MM-DD！");
  }
  const targetMonth = parseInt(dateParts[1], 10);
  const targetDay = parseInt(dateParts[2], 10);

  const lastRow = sheet.getLastRow();
  if (lastRow < 4) {
    return { targetRow: -1, targetMonth: targetMonth, targetDay: targetDay };
  }

  const displayValues = sheet.getRange(1, 2, lastRow, 1).getDisplayValues();
  const rawValues = sheet.getRange(1, 2, lastRow, 1).getValues();

  let targetRow = -1;
  for (let i = 3; i < lastRow; i++) {
    const disp = String(displayValues[i][0] || "").trim();
    const raw = rawValues[i][0];

    if (raw instanceof Date && (raw.getMonth() + 1) === targetMonth && raw.getDate() === targetDay) {
      targetRow = i + 1;
      break;
    }
    if (disp) {
      const regex = new RegExp(`(^|/|-)${targetMonth}/0?${targetDay}($|\\s)`);
      if (regex.test(disp) || disp === `${targetMonth}/${targetDay}` || disp === `${targetMonth}/0${targetDay}`) {
        targetRow = i + 1;
        break;
      }
    }
  }

  return { targetRow: targetRow, targetMonth: targetMonth, targetDay: targetDay };
}

/**
 * 超過預排工期時，在最後一個日期列後方自動追加實際施工日一列（避開表尾合計列）
 */
function appendOutOfScheduleRow_(sheet, dateStr) {
  const dateParts = String(dateStr || "").split('-');
  const year = parseInt(dateParts[0], 10);
  const month = parseInt(dateParts[1], 10);
  const day = parseInt(dateParts[2], 10);
  const dateObj = new Date(year, month - 1, day);

  const lastRow = sheet.getLastRow();
  let lastDateRow = -1;
  if (lastRow >= 4) {
    const colBDisp = sheet.getRange(1, 2, lastRow, 1).getDisplayValues();
    const colBRaw = sheet.getRange(1, 2, lastRow, 1).getValues();
    for (let i = lastRow - 1; i >= 3; i--) {
      const raw = colBRaw[i][0];
      const disp = String(colBDisp[i][0] || "").trim();
      if (raw instanceof Date && !isNaN(raw.getTime())) {
        lastDateRow = i + 1;
        break;
      }
      if (/^\d{1,2}\/\d{1,2}/.test(disp) || /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(disp)) {
        lastDateRow = i + 1;
        break;
      }
    }
  }

  const insertRow = lastDateRow >= 4 ? lastDateRow + 1 : 4;
  if (insertRow <= lastRow) {
    sheet.insertRowBefore(insertRow);
  }

  if (lastDateRow >= 4) {
    sheet.getRange(lastDateRow, 1, 1, 16).copyTo(
      sheet.getRange(insertRow, 1, 1, 16),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );
    sheet.getRange(insertRow, 1, 1, 16).clearContent();
  }

  // A 欄流水天：若上一列是數字則自動 +1，否則標註「追加」
  let nextSeq = "追加";
  if (lastDateRow >= 4) {
    const prevSeq = sheet.getRange(lastDateRow, 1).getValue();
    if (typeof prevSeq === "number" && !isNaN(prevSeq)) {
      nextSeq = prevSeq + 1;
    }
  }
  const weekdays = ["日", "一", "二", "三", "四", "五", "六"];
  sheet.getRange(insertRow, 1).setValue(nextSeq);
  sheet.getRange(insertRow, 2).setValue(dateObj);
  sheet.getRange(insertRow, 3).setValue(weekdays[dateObj.getDay()]);

  return insertRow;
}

function readDayLogRow_(sheet, targetRow, sheetHeaders) {
  const row = sheet.getRange(targetRow, 4, 1, 13).getValues()[0];
  const workers = [];
  let totalWorkers = 0;

  for (let i = 0; i < 9; i++) {
    const count = Number(row[i]) || 0;
    if (count > 0) {
      workers.push({ name: sheetHeaders[i], count: count });
      totalWorkers += count;
    }
  }
  const otherCount = Number(row[9]) || 0;
  if (otherCount > 0) {
    workers.push({ name: "其他", count: otherCount });
    totalWorkers += otherCount;
  }

  const mainTask = String(row[10] || "").trim();
  const subTask = String(row[11] || "").trim();
  const notes = String(row[12] || "").trim();
  const hasData = totalWorkers > 0 || Boolean(mainTask || subTask || notes);

  return {
    hasData: hasData,
    totalWorkers: totalWorkers,
    workers: workers,
    mainTask: mainTask,
    subTask: subTask,
    notes: notes
  };
}

function getDayLog_(rawSheetId, dateStr, siteName) {
  const sheetId = (rawSheetId || SITES_MAP[siteName] || "").trim();
  if (!sheetId) {
    throw new Error("缺少試算表 ID，無法查詢當日紀錄！");
  }
  const sheet = openLogSheet_(sheetId);
  const { targetRow, targetMonth, targetDay } = findTargetRow_(sheet, dateStr);
  if (targetRow === -1) {
    return {
      status: "success",
      foundRow: false,
      date: dateStr,
      displayDate: `${targetMonth}/${targetDay}`,
      dayLog: null
    };
  }
  const sheetHeaders = readSheetHeaders_(sheet);
  const dayLog = readDayLogRow_(sheet, targetRow, sheetHeaders);
  return {
    status: "success",
    foundRow: true,
    date: dateStr,
    displayDate: `${targetMonth}/${targetDay}`,
    dayLog: dayLog
  };
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("未接收到任何有效資料！");
    }

    const data = JSON.parse(e.postData.contents);
    if (data.action === "syncMaster") {
      const payload = syncMasterSummary();
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (data.action === "addPettyCash") {
      const payload = addPettyCashEntry_(data);
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (data.action === "updatePettyCash") {
      const payload = updatePettyCashEntry_(data);
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (data.action === "deletePettyCash") {
      const payload = deletePettyCashEntry_(data);
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (data.action === "createSite") {
      const payload = createSiteFromTemplate_(data);
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (data.action === "updateSiteHeaders") {
      const payload = updateSiteHeaders_(data);
      return ContentService.createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const siteName = data.site || "板橋電銷";
    // 優先使用前端動態傳入的 sheetId，若無則讀取預設對照表
    const sheetId = (data.sheetId || SITES_MAP[siteName] || "").trim();

    if (!sheetId) {
      throw new Error(`找不到【${siteName}】對應的試算表 ID，請至 App 設定中確認！`);
    }

    const sheet = openLogSheet_(sheetId);
    let { targetRow, targetMonth, targetDay } = findTargetRow_(sheet, data.date);

    if (targetRow === -1) {
      if (data.action === "delete") {
        throw new Error(`在工作表中找不到【${targetMonth}/${targetDay}】對應的列位！`);
      }
      targetRow = appendOutOfScheduleRow_(sheet, data.date);
    }

    const sheetHeaders = readSheetHeaders_(sheet);

    // ── 分支 1：清空當日紀錄 (D~P 共 13 欄) ──
    if (data.action === "delete") {
      sheet.getRange(targetRow, 4, 1, 13).clearContent();
      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        message: `已完全清空【${siteName}】（${targetMonth}/${targetDay}）的出工與施作內容！`,
        dayLog: readDayLogRow_(sheet, targetRow, sheetHeaders)
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 常見別名正規化（兼容未更新快取的舊版手機前端）
    const ALIAS_TO_CANONICAL = {
      "冷氣": "空調", "冷氣工": "空調", "空調工": "空調", "空調師傅": "空調", "冷氣師傅": "空調",
      "鐵工": "金屬", "鐵件": "金屬", "金屬工": "金屬", "鐵工師傅": "金屬"
    };

    // 彙整本次傳入的所有工種與人數（標準工種 + 自訂工種）
    const allReported = {};
    const addReported = (name, val) => {
      let key = String(name || "").trim();
      const num = Number(val) || 0;
      if (!key || num <= 0) return;
      if (ALIAS_TO_CANONICAL[key] && sheetHeaders.indexOf(ALIAS_TO_CANONICAL[key]) !== -1) {
        key = ALIAS_TO_CANONICAL[key];
      }
      allReported[key] = (allReported[key] || 0) + num;
    };

    const w = data.workers || {};
    Object.keys(w).forEach(jobName => addReported(jobName, w[jobName]));

    const cw = data.customWorkers || {};
    const hasCustomWorkersObj = Object.keys(cw).length > 0;
    if (hasCustomWorkersObj) {
      Object.keys(cw).forEach(jobName => addReported(jobName, cw[jobName]));
    } else if (data.otherDetails) {
      // 相容舊版前端：從 otherDetails（如 "空調: 2人、玻璃: 1人"）拆解工種與人數
      String(data.otherDetails).split(/[、,，;；]+/).forEach(part => {
        const m = part.trim().match(/^(.+?)[:：]\s*([0-9]+(?:\.[0-9]+)?)/);
        if (m) addReported(m[1], m[2]);
      });
    }

    // 依該表 D1:L1 實際標題分配至對應欄位；無對應欄位的工種才歸入 M 欄（其他）
    const newWorkerCounts = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0]; // D~L (0..8) + M 其他 (9)
    const unmatchedOtherDetails = [];

    Object.keys(allReported).forEach(jobName => {
      const count = allReported[jobName];
      const colIdx = sheetHeaders.indexOf(jobName);
      if (colIdx !== -1) {
        newWorkerCounts[colIdx] += count;
      } else {
        newWorkerCounts[9] += count;
        unmatchedOtherDetails.push(`${jobName}: ${count}人`);
      }
    });

    // 若舊版前端有傳 otherWorkers 但未附明細，補上差額至 M 欄
    if (!hasCustomWorkersObj && !data.otherDetails && Number(data.otherWorkers) > 0) {
      newWorkerCounts[9] += Number(data.otherWorkers);
    }

    const newMainTask = (data.mainTask || "").trim();
    const newSubTask = (data.subTask || "").trim();

    // 清理前端可能自動帶入的 [其他] / 舊版 [其他工班] 標籤，避免重複或已歸入標準欄時殘留備註
    let rawNotes = (data.notes || "").trim();
    if (rawNotes.startsWith("[其他]") || rawNotes.startsWith("[其他工班]")) {
      rawNotes = "";
    }
    let newNotes = rawNotes;
    if (unmatchedOtherDetails.length > 0) {
      const otherNote = `[其他] ${unmatchedOtherDetails.join("、")}`;
      if (!newNotes.includes(otherNote)) {
        newNotes = newNotes ? `${newNotes}；${otherNote}` : otherNote;
      }
    }

    const mode = data.mode || "append";

    if (mode === "overwrite") {
      // ── 分支 2：覆蓋修正模式 ──
      const rowOutput = newWorkerCounts.map(n => n > 0 ? n : "");
      sheet.getRange(targetRow, 4, 1, 10).setValues([rowOutput]);
      sheet.getRange(targetRow, 14).setValue(newMainTask);
      sheet.getRange(targetRow, 15).setValue(newSubTask);
      sheet.getRange(targetRow, 16).setValue(newNotes);

      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        message: `✏️ 已【覆蓋修正】${siteName}（${targetMonth}/${targetDay}）紀錄！`,
        dayLog: readDayLogRow_(sheet, targetRow, sheetHeaders)
      })).setMimeType(ContentService.MimeType.JSON);
    } else {
      // ── 分支 3：累加附加模式 ──
      const existingRange = sheet.getRange(targetRow, 4, 1, 13).getValues()[0];

      const mergedWorkers = [];
      for (let idx = 0; idx < 10; idx++) {
        const oldVal = Number(existingRange[idx]) || 0;
        const sumVal = oldVal + newWorkerCounts[idx];
        mergedWorkers.push(sumVal > 0 ? sumVal : "");
      }
      sheet.getRange(targetRow, 4, 1, 10).setValues([mergedWorkers]);

      const mergeText = (oldStr, addStr, sep) => {
        const o = String(oldStr || "").trim();
        const a = String(addStr || "").trim();
        if (!o) return a;
        if (!a || o === a) return o;
        return `${o}${sep}${a}`;
      };

      sheet.getRange(targetRow, 14).setValue(mergeText(existingRange[10], newMainTask, "、"));
      sheet.getRange(targetRow, 15).setValue(mergeText(existingRange[11], newSubTask, "、"));
      sheet.getRange(targetRow, 16).setValue(mergeText(existingRange[12], newNotes, "；"));

      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        message: `➕ 已【累加新增】至 ${siteName}（${targetMonth}/${targetDay}），既有資料已保留！`,
        dayLog: readDayLogRow_(sheet, targetRow, sheetHeaders)
      })).setMimeType(ContentService.MimeType.JSON);
    }
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ── 全案場總表自動同步（可搭配 Apps Script 每日 23:30 觸發條件或 PWA 立即觸發） ──

function normalizeMasterTradeName_(rawName) {
  const clean = String(rawName || "").trim();
  if (!clean) return "";
  const aliases = {
    "冷氣": "空調", "冷氣工": "空調", "空調工": "空調", "空調師傅": "空調", "冷氣師傅": "空調",
    "鐵工": "金屬", "鐵件": "金屬", "金屬工": "金屬", "鐵工師傅": "金屬",
    "雜工": "小工", "輕隔間": "隔間", "輕鋼架": "隔間", "木作": "木工",
    "泥水": "泥作", "泥工": "泥作", "水電": "機電", "電工": "機電",
    "清潔": "清運", "垃圾車": "清運"
  };
  return aliases[clean] || clean;
}

function ensureMasterTabSchema_(sheet) {
  if (sheet.getMaxColumns() < 17) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 17 - sheet.getMaxColumns());
  }
  const row1 = sheet.getRange(1, 1, 1, 17).getDisplayValues()[0].map(v => String(v || "").trim());
  // 舊版 16 欄（I=金屬、J=泥作）自動在 I 欄後方插入 J 欄「空調」，保留原有欄寬與格線格式
  if (row1[8] === "金屬" && row1[9] !== "空調") {
    sheet.insertColumnAfter(9);
  }
  sheet.getRange(1, 1, 1, 17).setValues([[
    "流水天", "日期", "星期",
    ...MASTER_WORK_HEADERS,
    "施工項目", "配合項目", "備註/清運"
  ]]);
  sheet.getRange(2, 4, 1, 14).setValues([[
    ...MASTER_WORK_UNITS,
    "主要施作內容", "協力/收尾工項", "物料及現場備註"
  ]]);
}

function getManagedSiteTabs_(masterSs) {
  const sheets = masterSs.getSheets();
  const startIdx = sheets.findIndex(s => s.getName() === "起始");
  const endIdx = sheets.findIndex(s => s.getName() === "結束");
  if (startIdx === -1 || endIdx === -1 || endIdx <= startIdx) return [];
  return sheets.slice(startIdx + 1, endIdx).map(s => s.getName());
}

function resolveMasterTabName_(file, existingTabs) {
  if (MASTER_TAB_NAME_BY_ID[file.id]) {
    return MASTER_TAB_NAME_BY_ID[file.id];
  }
  const derived = deriveSiteName_(file.name).replace(/[\[\]\*\?\/\\:]/g, "").trim().slice(0, 40);
  if (existingTabs.indexOf(derived) !== -1) return derived;
  for (let i = 0; i < existingTabs.length; i++) {
    const existing = existingTabs[i];
    if (derived.indexOf(existing) !== -1 || existing.indexOf(derived) !== -1) {
      return existing;
    }
  }
  return derived || file.name.slice(0, 40);
}

function getOrCreateMasterSiteTab_(masterSs, tabName, templateSheet) {
  let tab = masterSs.getSheetByName(tabName);
  if (tab) return tab;

  const newTab = templateSheet.copyTo(masterSs);
  newTab.setName(tabName);
  const endSheet = masterSs.getSheetByName("結束");
  if (endSheet) {
    masterSs.setActiveSheet(newTab);
    masterSs.moveActiveSheet(endSheet.getIndex());
  }
  return newTab;
}

function syncSingleLogToMasterTab_(srcSheet, targetTab) {
  ensureMasterTabSchema_(targetTab);

  const srcLastRow = srcSheet.getLastRow();
  const srcLastCol = Math.max(srcSheet.getLastColumn(), 16);
  const srcHeaders = srcSheet.getRange(1, 1, 1, srcLastCol).getDisplayValues()[0].map(h => String(h || "").trim());

  let mainTaskCol = srcHeaders.findIndex(h => /施工項目|主要施作/.test(h));
  let subTaskCol = srcHeaders.findIndex(h => /配合項目|協力/.test(h));
  let notesCol = srcHeaders.findIndex(h => /備註/.test(h));

  if (mainTaskCol === -1) mainTaskCol = 13;
  if (subTaskCol === -1) subTaskCol = 14;
  if (notesCol === -1) notesCol = 15;

  const workerColMappings = [];
  const workerEndCol = Math.min(mainTaskCol, srcLastCol);
  for (let c = 3; c < workerEndCol; c++) {
    const norm = normalizeMasterTradeName_(srcHeaders[c]);
    const masterIdx = MASTER_WORK_HEADERS.indexOf(norm);
    workerColMappings.push({
      srcCol: c,
      masterIdx: masterIdx !== -1 ? masterIdx : (MASTER_WORK_HEADERS.length - 1)
    });
  }

  let outRows = [];
  if (srcLastRow >= 4) {
    const srcValues = srcSheet.getRange(4, 1, srcLastRow - 3, srcLastCol).getValues();
    let lastNonEmpty = -1;
    for (let r = srcValues.length - 1; r >= 0; r--) {
      if (srcValues[r].some(v => v !== "" && v !== null && v !== undefined)) {
        lastNonEmpty = r;
        break;
      }
    }

    for (let r = 0; r <= lastNonEmpty; r++) {
      const row = srcValues[r];
      const counts = new Array(MASTER_WORK_HEADERS.length).fill(0);
      for (let m = 0; m < workerColMappings.length; m++) {
        const map = workerColMappings[m];
        const num = Number(row[map.srcCol]) || 0;
        if (num > 0) counts[map.masterIdx] += num;
      }

      const out = [
        row[0],
        row[1],
        row[2],
        ...counts.map(n => n > 0 ? n : ""),
        mainTaskCol < row.length ? row[mainTaskCol] : "",
        subTaskCol < row.length ? row[subTaskCol] : "",
        notesCol < row.length ? row[notesCol] : ""
      ];
      outRows.push(out);
    }
  }

  const requiredRows = Math.max(outRows.length + 3, 100);
  if (targetTab.getMaxRows() < requiredRows) {
    targetTab.insertRowsAfter(targetTab.getMaxRows(), requiredRows - targetTab.getMaxRows());
  }

  const clearEndRow = Math.max(targetTab.getLastRow(), 4);
  if (clearEndRow >= 4) {
    targetTab.getRange(4, 1, clearEndRow - 3, 17).clearContent();
  }

  if (outRows.length > 0) {
    targetTab.getRange(4, 1, outRows.length, 17).setValues(outRows);
  }

  const colLetters = ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"];
  const sumFormulas = colLetters.map(L => `=SUM(${L}4:${L}${requiredRows})`);
  targetTab.getRange(3, 4, 1, 11).setFormulas([sumFormulas]);
  targetTab.getRange(3, 15).setFormula('="總出工數: " & SUM(D3:N3) & " 人次"');
  targetTab.getRange(3, 16, 1, 2).clearContent();

  return outRows.length;
}

function rebuildMasterDashboard_(masterSs, syncedEntries, syncedAt) {
  const dashboard = masterSs.getSheetByName("Dashboard總覽");
  if (!dashboard) return;

  if (dashboard.getMaxColumns() < 14) {
    dashboard.insertColumnsAfter(dashboard.getMaxColumns(), 14 - dashboard.getMaxColumns());
  }

  const row3 = dashboard.getRange(3, 1, 1, 14).getDisplayValues()[0].map(v => String(v || "").trim());
  // 舊版 12 欄（G=金屬、H=泥作）自動在 G 欄後插入 H 欄「空調」
  if (row3[6] === "金屬" && row3[7] !== "空調") {
    dashboard.insertColumnAfter(7);
  }

  // 確保第 1 列大標題跨 A..N 置中
  dashboard.getRange(1, 1, 1, 14).breakApart().merge();
  dashboard.getRange(2, 1).setValue(`最後同步：${syncedAt}（每日 23:30 自動同步，亦可由 PWA 立即同步）`)
    .setFontColor("#64748b").setFontSize(9);

  // 更新總覽表頭與明細表頭
  dashboard.getRange(3, 1, 1, 13).setValues([["項目", ...MASTER_WORK_HEADERS, "總出工數 (人次)"]]);
  dashboard.getRange(7, 1, 1, 14).setValues([["工地案場", ...MASTER_WORK_HEADERS, "總出工數 (人次)", "狀態"]]);
  dashboard.getRange(7, 13).copyFormatToRange(dashboard, 14, 14, 7, 7);

  // 補上任何手動建在「起始～結束」間但未在雲端掃描清單內的分頁，避免漏統計
  const entries = [...syncedEntries];
  const includedNames = {};
  entries.forEach(e => { includedNames[e.tabName] = true; });
  getManagedSiteTabs_(masterSs).forEach(tabName => {
    if (!includedNames[tabName]) {
      entries.push({ tabName: tabName, statusLabel: "📁 既有分頁" });
    }
  });

  // 清理第 8 列以後的舊明細與備註
  const clearRows = Math.max(dashboard.getLastRow() - 7, 25);
  const clearRange = dashboard.getRange(8, 1, clearRows, 14);
  clearRange.breakApart();
  clearRange.clearContent();
  clearRange.setBackground(null).setFontWeight("normal").setFontColor("#0f172a").setBorder(false, false, false, false, false, false);

  const srcCols = ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"];
  const dashCols = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"];

  if (entries.length > 0) {
    const detailRows = entries.map((entry, idx) => {
      const r = 8 + idx;
      const safeRef = `'${entry.tabName.replace(/'/g, "''")}'`;
      const tradeFormulas = srcCols.map(col => `=${safeRef}!${col}3`);
      return [entry.tabName, ...tradeFormulas, `=SUM(B${r}:L${r})`, entry.statusLabel];
    });

    const detailRange = dashboard.getRange(8, 1, detailRows.length, 14);
    detailRange.setValues(detailRows);
    detailRange.setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
    dashboard.getRange(8, 2, detailRows.length, 12).setHorizontalAlignment("right").setNumberFormat("#,##0.##");
    dashboard.getRange(8, 14, detailRows.length, 1).setHorizontalAlignment("center");

    const lastSiteRow = 7 + detailRows.length;
    const totalRow = lastSiteRow + 1;
    const totalFormulas = dashCols.map(col => `=SUM(${col}8:${col}${lastSiteRow})`);
    const totalRange = dashboard.getRange(totalRow, 1, 1, 14);
    totalRange.setValues([["全案場合計", ...totalFormulas, `=SUM(B${totalRow}:L${totalRow})`, ""]]);
    totalRange.setFontWeight("bold").setBackground("#eff6ff")
      .setBorder(true, true, true, true, true, true, "#93c5fd", SpreadsheetApp.BorderStyle.SOLID);
    dashboard.getRange(totalRow, 2, 1, 12).setHorizontalAlignment("right").setNumberFormat("#,##0.##");

    // 更新第 4 列「全案場累計」指向最新合計列
    const topLinks = dashCols.map(col => `=${col}${totalRow}`);
    dashboard.getRange(4, 1, 1, 13).setValues([["全案場累計", ...topLinks, "=SUM(B4:L4)"]]);
    dashboard.getRange(4, 2, 1, 12).setNumberFormat("#,##0.##");

    // 底部說明文字
    const noteRow = totalRow + 2;
    dashboard.getRange(noteRow, 1, 1, 14).merge()
      .setValue("※ 本總表自動彙整「施工日誌」與「已完工」資料夾所有個別日誌（依工種名稱對齊欄位，每日 23:30 自動同步，亦可由 PWA 立即同步）。")
      .setFontColor("#64748b").setFontSize(9);
  }
}

/**
 * 同步所有個別工地日誌至《施工日誌-全案場總表》並更新 Dashboard總覽。
 * 可由 Apps Script 觸發條件（每天 23:00-00:00）自動執行，或由前端 PWA 呼叫立即同步。
 */
function syncMasterSummary() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    throw new Error("總表目前正在同步中，請稍候再試！");
  }

  try {
    const listing = listProjectFiles_();
    const masterSs = SpreadsheetApp.openById(MASTER_SHEET_ID);
    const templateSheet = masterSs.getSheetByName("標準範本");
    if (!templateSheet) {
      throw new Error("全案場總表缺少「標準範本」工作表，無法同步！");
    }

    // 先確保標準範本已升級為 11 工種（含空調）
    ensureMasterTabSchema_(templateSheet);

    const existingTabs = getManagedSiteTabs_(masterSs);
    const sourceFiles = [
      ...(listing.active || []).map(f => ({ ...f, statusLabel: "🚧 進行中" })),
      ...(listing.completed || []).map(f => ({ ...f, statusLabel: "✅ 已完工" }))
    ].filter(f => f.id && f.id !== MASTER_SHEET_ID);

    const syncedEntries = [];
    for (let i = 0; i < sourceFiles.length; i++) {
      const file = sourceFiles[i];
      const tabName = resolveMasterTabName_(file, existingTabs);
      if (existingTabs.indexOf(tabName) === -1) existingTabs.push(tabName);

      const srcSheet = openLogSheet_(file.id);
      const targetTab = getOrCreateMasterSiteTab_(masterSs, tabName, templateSheet);
      const rowCount = syncSingleLogToMasterTab_(srcSheet, targetTab);

      syncedEntries.push({
        id: file.id,
        fileName: file.name,
        tabName: tabName,
        statusLabel: file.statusLabel,
        rowCount: rowCount
      });
    }

    const syncedAt = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
    rebuildMasterDashboard_(masterSs, syncedEntries, syncedAt);
    SpreadsheetApp.flush();

    return {
      status: "success",
      message: `📊 已完成全案場總表同步，共更新 ${syncedEntries.length} 個案場！`,
      syncedCount: syncedEntries.length,
      tabs: syncedEntries.map(e => `${e.tabName} (${e.statusLabel})`),
      syncedAt: syncedAt,
      masterUrl: masterSs.getUrl()
    };
  } finally {
    lock.releaseLock();
  }
}