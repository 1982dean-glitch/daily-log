// 預設備用對照表
const SITES_MAP = {
  "板橋電銷": "1VL9Px8nqxFva_KEXhsYnbWeAcgSKhlXD4AEGOFelB_o",
  "永和國光": "1J_KXCEshTFqNITGPvyv0PawsnQLngggDwBUfhyf8Nas",
  "SME": "1bjRHFVJGctu9rndm1XsGhaWynYDKU-GY9AU6SgyTXdk"
};

// 雲端資料夾設定（透過錨點試算表自動定位「施工日誌」與其下「已完工」資料夾）
const MAIN_FOLDER_NAME = "施工日誌";
const COMPLETED_FOLDER_NAME = "已完工";
const ANCHOR_SHEET_IDS = [
  "1mSAW5G6e6JfQcpQgi76GROMITxg6A6Ztqv-pLznO79s", // 施工日誌-全案場總表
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
    return ContentService.createTextOutput("✅ 施工日誌 API 連線正常（支援動態工地、當日查詢與雲端檔案總覽）！");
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
    if (/(總表|範本|模板|架構)/.test(item.name)) {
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
    const siteName = data.site || "板橋電銷";
    // 優先使用前端動態傳入的 sheetId，若無則讀取預設對照表
    const sheetId = (data.sheetId || SITES_MAP[siteName] || "").trim();

    if (!sheetId) {
      throw new Error(`找不到【${siteName}】對應的試算表 ID，請至 App 設定中確認！`);
    }

    const sheet = openLogSheet_(sheetId);
    const { targetRow, targetMonth, targetDay } = findTargetRow_(sheet, data.date);

    if (targetRow === -1) {
      throw new Error(`在工作表中找不到【${targetMonth}/${targetDay}】對應的列位！`);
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

    // 清理前端可能自動帶入的 [其他工班] 標籤，避免重複或已歸入標準欄時殘留備註
    let rawNotes = (data.notes || "").trim();
    if (rawNotes.startsWith("[其他工班]")) {
      rawNotes = "";
    }
    let newNotes = rawNotes;
    if (unmatchedOtherDetails.length > 0) {
      const otherNote = `[其他工班] ${unmatchedOtherDetails.join("、")}`;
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