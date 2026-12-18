// ── 施工零用金雲端模組 ──────────────────────────────────────────────
const PETTY_CASH_FILE_NAME = "施工零用金";
const PETTY_CASH_SHEET_NAME = "115";
const PETTY_CASH_PROP_KEY = "PETTY_CASH_SHEET_ID";
const PETTY_CASH_HEADER_ROW = 17;
const PETTY_CASH_DATA_START_ROW = 18;
const LABOR_BIG_RATE = 3700;
const LABOR_SMALL_RATE = 2700;

/**
 * 取得或自動建立《施工零用金》Google Sheet（置於「施工日誌」主資料夾）
 */
function resolvePettyCashSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const cachedId = String(props.getProperty(PETTY_CASH_PROP_KEY) || "").trim();
  if (cachedId) {
    try {
      const f = DriveApp.getFileById(cachedId);
      if (!f.isTrashed()) {
        return SpreadsheetApp.openById(cachedId);
      }
    } catch (e) {
      // 快取失效，往下重新搜尋或建立
    }
  }

  const { mainFolder } = resolveProjectFolders_();
  const files = mainFolder.getFilesByType(MimeType.GOOGLE_SHEETS);
  let targetFile = null;
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    if (/零用金/.test(f.getName())) {
      targetFile = f;
      break;
    }
  }

  if (targetFile) {
    const id = targetFile.getId();
    props.setProperty(PETTY_CASH_PROP_KEY, id);
    return SpreadsheetApp.openById(id);
  }

  // 尚未建立：建立新試算表並移至「施工日誌」資料夾
  const ss = SpreadsheetApp.create(PETTY_CASH_FILE_NAME);
  const newId = ss.getId();
  try {
    DriveApp.getFileById(newId).moveTo(mainFolder);
  } catch (e) {
    // 若無 moveTo 權限仍可正常讀寫，僅留存於根目錄
  }
  props.setProperty(PETTY_CASH_PROP_KEY, newId);
  return ss;
}

/**
 * 確保工作表結構與統計公式就緒；若為全新空白表則自動匯入歷史種子資料
 */
function ensurePettyCashSheet_(ss) {
  let sheet = ss.getSheetByName(PETTY_CASH_SHEET_NAME);
  let isNewSheet = false;

  if (!sheet) {
    const first = ss.getSheets()[0];
    if (first && first.getLastRow() === 0) {
      first.setName(PETTY_CASH_SHEET_NAME);
      sheet = first;
    } else {
      sheet = ss.insertSheet(PETTY_CASH_SHEET_NAME);
    }
    isNewSheet = true;
  }

  const headerVal = String(sheet.getRange(PETTY_CASH_HEADER_ROW, 1).getValue() || "").trim();
  if (isNewSheet || headerVal !== "工地") {
    setupPettyCashLayout_(sheet);
  }

  // 若明細區尚無任何資料，匯入歷史種子資料（僅執行一次）
  if (sheet.getLastRow() < PETTY_CASH_DATA_START_ROW && typeof PETTY_CASH_SEED_ROWS !== "undefined" && PETTY_CASH_SEED_ROWS.length > 0) {
    seedPettyCashHistory_(sheet, PETTY_CASH_SEED_ROWS);
  }

  return sheet;
}

function setupPettyCashLayout_(sheet) {
  // 統計摘要區 (Row 1~3)
  sheet.getRange("A1").setFormula('=SUMIF(G18:G, ">0")').setNumberFormat("#,##0");
  sheet.getRange("C1").setValue("總存入");
  sheet.getRange("A2").setFormula('=SUMIF(G18:G, "<0")').setNumberFormat("#,##0.##");
  sheet.getRange("C2").setValue("總支出");
  sheet.getRange("A3").setFormula("=A1+A2").setNumberFormat("#,##0.##");
  sheet.getRange("C3").setValue("目前結餘");

  sheet.getRange("A1:C3").setFontWeight("bold");
  sheet.getRange("A1").setFontColor("#15803d");
  sheet.getRange("A2").setFontColor("#b91c1c");
  sheet.getRange("A3").setFontColor("#1e40af").setFontSize(12);

  // 月別 × 工地支出樞紐表（Google Sheets 原生 QUERY）
  sheet.getRange("E1").setFormula(
    '=IFERROR(QUERY(A17:G, "select month(B)+1, sum(G) where A is not null and A <> \'存入\' and B is not null group by month(B)+1 pivot A label month(B)+1 \'月份\'", 1), "尚無支出資料")'
  );

  // 明細表頭 (Row 17)
  const headers = ["工地", "日期", "商號", "摘要", "點工", "五金", "小計", "備註", "大", "小"];
  const headerRange = sheet.getRange(PETTY_CASH_HEADER_ROW, 1, 1, headers.length);
  headerRange.setValues([headers]);
  headerRange.setFontWeight("bold")
    .setBackground("#1e293b")
    .setFontColor("#ffffff")
    .setHorizontalAlignment("center");
  sheet.setFrozenRows(PETTY_CASH_HEADER_ROW);
}

function parseYmdToDate_(dateStr) {
  const s = String(dateStr || "").trim();
  const m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!m) {
    const now = new Date();
    return new Date(now.getFullYear(), now.getMonth(), now.getDate());
  }
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

function buildPettyCashRowValues_(entry, rowNum) {
  const txType = String(entry.txType || "").trim(); // hardware | labor | deposit
  const isDeposit = txType === "deposit" || String(entry.site || "").trim() === "存入";
  const site = isDeposit ? "存入" : (String(entry.site || "").trim() || "其他");
  const dateObj = parseYmdToDate_(entry.date);
  const summary = String(entry.summary || "").trim();
  const note = String(entry.note || "").trim();

  if (isDeposit) {
    const amount = Math.abs(Number(entry.amount != null ? entry.amount : entry.subtotal) || 0);
    return [
      "存入",
      dateObj,
      "",
      summary,
      `=${LABOR_BIG_RATE}*I${rowNum}+${LABOR_SMALL_RATE}*J${rowNum}`,
      "",
      amount,
      note,
      "",
      ""
    ];
  }

  const big = Number(entry.big) || 0;
  const small = Number(entry.small) || 0;
  const laborExtra = Number(entry.laborExtra) || 0;
  const isLabor = txType === "labor" || big > 0 || small > 0 || String(entry.vendor || "").trim() === "點工";

  let vendor = String(entry.vendor || "").trim();
  if (isLabor && !vendor) vendor = "點工";

  let laborFormula = `=${LABOR_BIG_RATE}*I${rowNum}+${LABOR_SMALL_RATE}*J${rowNum}`;
  if (laborExtra > 0) laborFormula += `+${laborExtra}`;
  else if (laborExtra < 0) laborFormula += `${laborExtra}`;

  const hardware = Number(entry.hardware != null ? entry.hardware : (!isLabor ? Math.abs(Number(entry.amount) || 0) : 0)) || 0;

  return [
    site,
    dateObj,
    vendor,
    summary,
    laborFormula,
    hardware > 0 ? hardware : "",
    `=-(E${rowNum}+F${rowNum})`,
    note,
    big > 0 ? big : "",
    small > 0 ? small : ""
  ];
}

function seedPettyCashHistory_(sheet, seedRows) {
  const rows = [];
  for (let i = 0; i < seedRows.length; i++) {
    const r = seedRows[i];
    const rowNum = PETTY_CASH_DATA_START_ROW + i;
    const isDeposit = r.site === "存入" || Number(r.subtotal) > 0;
    rows.push(buildPettyCashRowValues_({
      txType: isDeposit ? "deposit" : ((Number(r.big) > 0 || Number(r.small) > 0 || r.vendor === "點工") ? "labor" : "hardware"),
      site: r.site,
      date: r.date,
      vendor: r.vendor,
      summary: r.summary,
      laborExtra: r.laborExtra || 0,
      hardware: r.hardware || 0,
      subtotal: r.subtotal || 0,
      note: r.note || "",
      big: r.big || 0,
      small: r.small || 0
    }, rowNum));
  }
  if (rows.length > 0) {
    const range = sheet.getRange(PETTY_CASH_DATA_START_ROW, 1, rows.length, 10);
    range.setValues(rows);
    sheet.getRange(PETTY_CASH_DATA_START_ROW, 2, rows.length, 1).setNumberFormat("yyyy/mm/dd");
    sheet.getRange(PETTY_CASH_DATA_START_ROW, 5, rows.length, 3).setNumberFormat("#,##0.##");
  }
}

/**
 * 讀取零用金彙總與明細
 */
function getPettyCashData_(options) {
  const opts = options || {};
  const ss = resolvePettyCashSpreadsheet_();
  const sheet = ensurePettyCashSheet_(ss);
  const lastRow = sheet.getLastRow();

  let totalIn = 0;
  let totalOut = 0;
  const bySite = {};
  const byMonth = {};
  const vendorCount = {};
  const items = [];

  if (lastRow >= PETTY_CASH_DATA_START_ROW) {
    const numRows = lastRow - PETTY_CASH_DATA_START_ROW + 1;
    const values = sheet.getRange(PETTY_CASH_DATA_START_ROW, 1, numRows, 10).getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rowIndex = PETTY_CASH_DATA_START_ROW + i;
      const site = String(row[0] || "").trim();
      const rawDate = row[1];
      const vendor = String(row[2] || "").trim();
      const summary = String(row[3] || "").trim();
      const labor = Number(row[4]) || 0;
      const hardware = Number(row[5]) || 0;
      const subtotal = Number(row[6]) || 0;
      const note = String(row[7] || "").trim();
      const big = Number(row[8]) || 0;
      const small = Number(row[9]) || 0;

      if (!site && !rawDate && subtotal === 0 && !summary && !vendor) {
        continue;
      }

      let dateStr = "";
      if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
        dateStr = Utilities.formatDate(rawDate, "Asia/Taipei", "yyyy-MM-dd");
      } else if (rawDate) {
        dateStr = String(rawDate).trim();
      }

      if (subtotal > 0) {
        totalIn += subtotal;
      } else if (subtotal < 0) {
        totalOut += subtotal;
        const siteKey = site || "其他";
        bySite[siteKey] = (bySite[siteKey] || 0) + subtotal;
        if (dateStr.length >= 7) {
          const ym = dateStr.slice(0, 7);
          byMonth[ym] = (byMonth[ym] || 0) + subtotal;
        }
      }

      if (vendor && vendor !== "點工") {
        vendorCount[vendor] = (vendorCount[vendor] || 0) + 1;
      }

      const txType = (site === "存入" || subtotal > 0)
        ? "deposit"
        : ((big > 0 || small > 0 || vendor === "點工") ? "labor" : "hardware");

      const expectedLabor = big * LABOR_BIG_RATE + small * LABOR_SMALL_RATE;
      const laborExtra = txType === "labor" ? Math.round((labor - expectedLabor) * 100) / 100 : 0;

      items.push({
        rowIndex: rowIndex,
        txType: txType,
        site: site,
        date: dateStr,
        vendor: vendor,
        summary: summary,
        labor: Math.round(labor * 100) / 100,
        laborExtra: laborExtra,
        hardware: Math.round(hardware * 100) / 100,
        subtotal: Math.round(subtotal * 100) / 100,
        note: note,
        big: big,
        small: small
      });
    }
  }

  // 依日期新→舊、列號大→小排序
  items.sort((a, b) => {
    if (a.date !== b.date) return a.date < b.date ? 1 : -1;
    return b.rowIndex - a.rowIndex;
  });

  const filterSite = String(opts.site || "").trim();
  const filteredItems = filterSite ? items.filter(x => x.site === filterSite) : items;
  const limit = Number(opts.limit) > 0 ? Number(opts.limit) : 100;

  const vendors = Object.keys(vendorCount).sort((a, b) => vendorCount[b] - vendorCount[a]);

  // 整理各工地支出排序（支出最多排前面）
  const siteTotals = Object.keys(bySite)
    .map(name => ({ site: name, total: Math.round(bySite[name] * 100) / 100 }))
    .sort((a, b) => a.total - b.total);

  return {
    status: "success",
    sheetId: ss.getId(),
    sheetUrl: ss.getUrl(),
    sheetName: PETTY_CASH_SHEET_NAME,
    summary: {
      totalIn: Math.round(totalIn * 100) / 100,
      totalOut: Math.round(totalOut * 100) / 100,
      balance: Math.round((totalIn + totalOut) * 100) / 100,
      siteTotals: siteTotals,
      byMonth: byMonth
    },
    vendors: vendors,
    items: filteredItems.slice(0, limit),
    totalCount: filteredItems.length,
    syncedAt: Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss")
  };
}

function addPettyCashEntry_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = resolvePettyCashSpreadsheet_();
    const sheet = ensurePettyCashSheet_(ss);
    const nextRow = Math.max(sheet.getLastRow() + 1, PETTY_CASH_DATA_START_ROW);
    const rowValues = buildPettyCashRowValues_(data, nextRow);

    sheet.getRange(nextRow, 1, 1, 10).setValues([rowValues]);
    sheet.getRange(nextRow, 2).setNumberFormat("yyyy/mm/dd");
    sheet.getRange(nextRow, 5, 1, 3).setNumberFormat("#,##0.##");
    SpreadsheetApp.flush();

    const result = getPettyCashData_({});
    result.message = "💾 已新增零用金紀錄！";
    return result;
  } finally {
    lock.releaseLock();
  }
}

function updatePettyCashEntry_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rowIndex = Number(data.rowIndex);
    if (!rowIndex || rowIndex < PETTY_CASH_DATA_START_ROW) {
      throw new Error("無效的紀錄列號（rowIndex）！");
    }
    const ss = resolvePettyCashSpreadsheet_();
    const sheet = ensurePettyCashSheet_(ss);
    if (rowIndex > sheet.getLastRow()) {
      throw new Error("找不到該筆零用金紀錄，可能已被刪除！");
    }

    const rowValues = buildPettyCashRowValues_(data, rowIndex);
    sheet.getRange(rowIndex, 1, 1, 10).setValues([rowValues]);
    sheet.getRange(rowIndex, 2).setNumberFormat("yyyy/mm/dd");
    sheet.getRange(rowIndex, 5, 1, 3).setNumberFormat("#,##0.##");
    SpreadsheetApp.flush();

    const result = getPettyCashData_({});
    result.message = "✏️ 已更新零用金紀錄！";
    return result;
  } finally {
    lock.releaseLock();
  }
}

function deletePettyCashEntry_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rowIndex = Number(data.rowIndex);
    if (!rowIndex || rowIndex < PETTY_CASH_DATA_START_ROW) {
      throw new Error("無效的紀錄列號（rowIndex）！");
    }
    const ss = resolvePettyCashSpreadsheet_();
    const sheet = ensurePettyCashSheet_(ss);
    if (rowIndex > sheet.getLastRow()) {
      throw new Error("找不到該筆零用金紀錄，可能已被刪除！");
    }

    sheet.deleteRow(rowIndex);
    SpreadsheetApp.flush();

    const result = getPettyCashData_({});
    result.message = "🗑️ 已刪除該筆零用金紀錄！";
    return result;
  } finally {
    lock.releaseLock();
  }
}
