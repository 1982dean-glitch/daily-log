// ── 施工零用金雲端模組 ──────────────────────────────────────────────
const PETTY_CASH_FILE_NAME = "施工零用金";
const PETTY_CASH_SHEET_NAME = "115";
const PETTY_CASH_DASHBOARD_NAME = "Dashboard總覽";
const PETTY_CASH_PROP_KEY = "PETTY_CASH_SHEET_ID";
const PETTY_CASH_HEADER_ROW = 3;
const PETTY_CASH_DATA_START_ROW = 4;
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

  const ss = SpreadsheetApp.create(PETTY_CASH_FILE_NAME);
  const newId = ss.getId();
  try {
    DriveApp.getFileById(newId).moveTo(mainFolder);
  } catch (e) {
    // 若無 moveTo 權限仍可正常讀寫
  }
  props.setProperty(PETTY_CASH_PROP_KEY, newId);
  return ss;
}

/**
 * 確保工作表結構與精簡版面就緒；若偵測到舊版第 17 列表頭則自動安全遷移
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

  const row3Header = String(sheet.getRange(PETTY_CASH_HEADER_ROW, 1).getValue() || "").trim();
  const row17Header = String(sheet.getRange(17, 1).getValue() || "").trim();

  if (!isNewSheet && row3Header !== "工地" && row17Header === "工地") {
    migrateLegacyPettyCashLayout_(sheet);
  } else if (isNewSheet || row3Header !== "工地") {
    setupPettyCashLayout_(sheet);
  }

  if (sheet.getLastRow() < PETTY_CASH_DATA_START_ROW && typeof PETTY_CASH_SEED_ROWS !== "undefined" && PETTY_CASH_SEED_ROWS.length > 0) {
    seedPettyCashHistory_(sheet, PETTY_CASH_SEED_ROWS);
  }

  return sheet;
}

/**
 * 將舊版（第 1～16 列統計/空白 + 第 17 列表頭）安全遷移為精簡版（第 1 列餘額 + 第 3 列表頭 + 第 4 列起明細）
 */
function migrateLegacyPettyCashLayout_(sheet) {
  // 1. 先清除舊版統計區（第 1～16 列，含舊的 E1 QUERY 公式）
  sheet.getRange(1, 1, 16, Math.max(sheet.getMaxColumns(), 12)).clearContent().clearFormat();
  // 解除 A1:B1, A2:B2, A3:B3 可能存在的合併儲存格
  try {
    sheet.getRange("A1:B3").breakApart();
  } catch (e) {}

  // 2. 刪除第 3～16 列（共 14 列），使原本第 17 列表頭移至第 3 列、第 18 列資料移至第 4 列
  sheet.deleteRows(3, 14);

  // 3. 套用新版第 1 列精簡餘額與第 3 列表頭樣式
  setupPettyCashLayout_(sheet);

  // 4. 重新校準第 4 列起每一列的 E（點工）與 G（小計）公式列號
  const lastRow = sheet.getLastRow();
  if (lastRow >= PETTY_CASH_DATA_START_ROW) {
    const numRows = lastRow - PETTY_CASH_DATA_START_ROW + 1;
    const values = sheet.getRange(PETTY_CASH_DATA_START_ROW, 1, numRows, 10).getValues();
    const formulas = sheet.getRange(PETTY_CASH_DATA_START_ROW, 1, numRows, 10).getFormulas();

    for (let i = 0; i < numRows; i++) {
      const rowNum = PETTY_CASH_DATA_START_ROW + i;
      const site = String(values[i][0] || "").trim();
      const subtotalVal = Number(values[i][6]) || 0;
      const isDeposit = site === "存入" || (subtotalVal > 0 && !formulas[i][6]);

      // E 欄點工公式保留可能的加減微調（例如 +50）
      const oldEFormula = String(formulas[i][4] || "");
      let extraSuffix = "";
      const extraMatch = oldEFormula.match(/J\d+\s*([+-]\s*\d+(?:\.\d+)?)/i);
      if (extraMatch) {
        extraSuffix = extraMatch[1].replace(/\s+/g, "");
      }
      sheet.getRange(rowNum, 5).setFormula(`=${LABOR_BIG_RATE}*I${rowNum}+${LABOR_SMALL_RATE}*J${rowNum}${extraSuffix}`);

      if (!isDeposit) {
        sheet.getRange(rowNum, 7).setFormula(`=-(E${rowNum}+F${rowNum})`);
      }
    }
    sheet.getRange(PETTY_CASH_DATA_START_ROW, 2, numRows, 1).setNumberFormat("yyyy/mm/dd");
    sheet.getRange(PETTY_CASH_DATA_START_ROW, 5, numRows, 3).setNumberFormat("#,##0.##");
  }
  SpreadsheetApp.flush();
}

function setupPettyCashLayout_(sheet) {
  // 第 1 列：精簡餘額列（A1:F1）
  sheet.getRange("A1:F1").clearContent();
  sheet.getRange("A1").setValue("總存入").setFontColor("#475569").setHorizontalAlignment("right");
  sheet.getRange("B1").setFormula('=SUMIF(G4:G, ">0")').setNumberFormat("#,##0").setFontColor("#15803d");
  sheet.getRange("C1").setValue("總支出").setFontColor("#475569").setHorizontalAlignment("right");
  sheet.getRange("D1").setFormula('=SUMIF(G4:G, "<0")').setNumberFormat("#,##0.##").setFontColor("#b91c1c");
  sheet.getRange("E1").setValue("目前結餘").setFontColor("#1e293b").setHorizontalAlignment("right");
  sheet.getRange("F1").setFormula("=B1+D1").setNumberFormat("#,##0.##").setFontColor("#1d4ed8").setFontSize(12);
  sheet.getRange("A1:F1").setFontWeight("bold").setBackground("#f8fafc");

  // 第 2 列：保留 1 列空白間隔
  sheet.getRange("A2:J2").clearContent().setBackground(null);

  // 第 3 列：明細表頭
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
  const txType = String(entry.txType || "").trim();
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
 * 重建獨立的《Dashboard總覽》分頁（含各工地×月份支出總表與點工/五金拆解統計）
 */
function rebuildPettyCashDashboard_(ss, items, summary) {
  let dash = ss.getSheetByName(PETTY_CASH_DASHBOARD_NAME);
  if (!dash) {
    dash = ss.insertSheet(PETTY_CASH_DASHBOARD_NAME, 0);
  } else {
    const sheets = ss.getSheets();
    if (sheets[0].getSheetId() !== dash.getSheetId()) {
      ss.setActiveSheet(dash);
      ss.moveActiveSheet(1);
    }
  }

  dash.clear();
  const syncedAt = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm");

  // ── 1. 頂部標題與總覽 KPI ──
  dash.getRange("A1:G1").merge()
    .setValue("💰 施工零用金 Dashboard 總覽")
    .setFontSize(14)
    .setFontWeight("bold")
    .setBackground("#0f172a")
    .setFontColor("#ffffff")
    .setVerticalAlignment("middle");
  dash.setRowHeight(1, 34);

  dash.getRange("A2:G2").merge()
    .setValue(`最後更新：${syncedAt}　｜　明細來源：${PETTY_CASH_SHEET_NAME} 工作表`)
    .setFontSize(10)
    .setFontColor("#64748b")
    .setBackground("#f8fafc");

  const kpiHeaders = ["總存入", "總支出", "目前結餘", "有效筆數"];
  const kpiValues = [summary.totalIn, summary.totalOut, summary.balance, items.length];
  dash.getRange(3, 1, 1, 4).setValues([kpiHeaders])
    .setFontWeight("bold").setFontSize(10).setBackground("#e2e8f0").setFontColor("#334155").setHorizontalAlignment("center");
  const kpiValRange = dash.getRange(4, 1, 1, 4).setValues([kpiValues])
    .setFontWeight("bold").setFontSize(13).setHorizontalAlignment("center");
  dash.getRange(4, 1).setNumberFormat("#,##0").setFontColor("#15803d").setBackground("#f0fdf4");
  dash.getRange(4, 2).setNumberFormat("#,##0.##").setFontColor("#b91c1c").setBackground("#fef2f2");
  dash.getRange(4, 3).setNumberFormat("#,##0.##").setFontColor("#1d4ed8").setBackground("#eff6ff");
  dash.getRange(4, 4).setNumberFormat("#,##0").setFontColor("#0f172a").setBackground("#f8fafc");
  kpiValRange.setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);

  // ── 2. 整理各工地 × 月份支出 & 點工/五金拆解統計 ──
  const monthSiteMap = {}; // { "2026-10": { "永和國光": -64597 } }
  const siteBreakdown = {}; // { "永和國光": { labor: 0, hardware: 0, big: 0, small: 0, total: 0 } }
  const monthSet = new Set();

  items.forEach(item => {
    if (item.subtotal >= 0) return; // 只統計支出
    const site = item.site || "其他";
    const ym = (item.date && item.date.length >= 7) ? item.date.slice(0, 7) : "未知月份";
    monthSet.add(ym);

    if (!monthSiteMap[ym]) monthSiteMap[ym] = {};
    monthSiteMap[ym][site] = (monthSiteMap[ym][site] || 0) + item.subtotal;

    if (!siteBreakdown[site]) {
      siteBreakdown[site] = { labor: 0, hardware: 0, big: 0, small: 0, total: 0 };
    }
    siteBreakdown[site].labor += Number(item.labor) || 0;
    siteBreakdown[site].hardware += Number(item.hardware) || 0;
    siteBreakdown[site].big += Number(item.big) || 0;
    siteBreakdown[site].small += Number(item.small) || 0;
    siteBreakdown[site].total += item.subtotal;
  });

  const sortedSites = Object.keys(siteBreakdown).sort((a, b) => siteBreakdown[a].total - siteBreakdown[b].total);
  const sortedMonths = Array.from(monthSet).sort();

  // ── 3. 區塊一：各工地 × 月份支出總表 ──
  let curRow = 6;
  dash.getRange(curRow, 1, 1, Math.max(sortedSites.length + 2, 4)).merge()
    .setValue("📅 各工地月份支出總表（單位：元）")
    .setFontWeight("bold").setFontSize(11).setFontColor("#0f172a");
  curRow++;

  if (sortedMonths.length > 0 && sortedSites.length > 0) {
    const matrixHeader = ["月份", ...sortedSites, "當月合計"];
    const totalCols = matrixHeader.length;
    dash.getRange(curRow, 1, 1, totalCols).setValues([matrixHeader])
      .setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff").setHorizontalAlignment("center");
    curRow++;

    const startDataRow = curRow;
    const matrixRows = [];
    const siteColTotals = new Array(sortedSites.length).fill(0);
    let grandTotal = 0;

    sortedMonths.forEach(ym => {
      const row = [ym];
      let monthSum = 0;
      sortedSites.forEach((s, idx) => {
        const val = Math.round(((monthSiteMap[ym] && monthSiteMap[ym][s]) || 0) * 100) / 100;
        row.push(val === 0 ? "" : val);
        siteColTotals[idx] += val;
        monthSum += val;
      });
      row.push(Math.round(monthSum * 100) / 100);
      grandTotal += monthSum;
      matrixRows.push(row);
    });

    const dataRange = dash.getRange(startDataRow, 1, matrixRows.length, totalCols);
    dataRange.setValues(matrixRows);
    dash.getRange(startDataRow, 1, matrixRows.length, 1).setHorizontalAlignment("center").setFontWeight("bold");
    dash.getRange(startDataRow, 2, matrixRows.length, totalCols - 1).setNumberFormat("#,##0.##");
    dash.getRange(startDataRow, totalCols, matrixRows.length, 1).setFontWeight("bold").setBackground("#f8fafc");
    curRow += matrixRows.length;

    const totalRow = ["累計總計", ...siteColTotals.map(v => Math.round(v * 100) / 100), Math.round(grandTotal * 100) / 100];
    dash.getRange(curRow, 1, 1, totalCols).setValues([totalRow])
      .setFontWeight("bold").setBackground("#e2e8f0").setFontColor("#0f172a");
    dash.getRange(curRow, 1).setHorizontalAlignment("center");
    dash.getRange(curRow, 2, 1, totalCols - 1).setNumberFormat("#,##0.##");
    dash.getRange(startDataRow - 1, 1, matrixRows.length + 2, totalCols)
      .setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
    curRow += 2;
  } else {
    dash.getRange(curRow, 1).setValue("尚無支出紀錄");
    curRow += 2;
  }

  // ── 4. 區塊二：各工地 點工 / 五金 拆解統計 ──
  dash.getRange(curRow, 1, 1, 7).merge()
    .setValue("🔧 各工地「點工 / 五金」支出拆解統計")
    .setFontWeight("bold").setFontSize(11).setFontColor("#0f172a");
  curRow++;

  if (sortedSites.length > 0) {
    const bdHeaders = ["工地", "點工支出", "大工(天)", "小工(天)", "五金/雜支", "支出合計", "佔比"];
    dash.getRange(curRow, 1, 1, 7).setValues([bdHeaders])
      .setFontWeight("bold").setBackground("#334155").setFontColor("#ffffff").setHorizontalAlignment("center");
    curRow++;

    const bdStartRow = curRow;
    const totalAbsOut = Math.abs(summary.totalOut) || 1;
    let sumLabor = 0;
    let sumBig = 0;
    let sumSmall = 0;
    let sumHardware = 0;
    let sumTotal = 0;

    const bdRows = sortedSites.map(s => {
      const d = siteBreakdown[s];
      const laborOut = -Math.round(d.labor * 100) / 100;
      const hwOut = -Math.round(d.hardware * 100) / 100;
      const totalOut = Math.round(d.total * 100) / 100;
      const ratio = Math.abs(totalOut) / totalAbsOut;

      sumLabor += laborOut;
      sumBig += d.big;
      sumSmall += d.small;
      sumHardware += hwOut;
      sumTotal += totalOut;

      return [s, laborOut === 0 ? 0 : laborOut, d.big, d.small, hwOut === 0 ? 0 : hwOut, totalOut, ratio];
    });

    dash.getRange(bdStartRow, 1, bdRows.length, 7).setValues(bdRows);
    dash.getRange(bdStartRow, 1, bdRows.length, 1).setFontWeight("bold");
    dash.getRange(bdStartRow, 2, bdRows.length, 1).setNumberFormat("#,##0.##");
    dash.getRange(bdStartRow, 3, bdRows.length, 2).setNumberFormat("0.#").setHorizontalAlignment("center");
    dash.getRange(bdStartRow, 5, bdRows.length, 2).setNumberFormat("#,##0.##");
    dash.getRange(bdStartRow, 6, bdRows.length, 1).setFontWeight("bold");
    dash.getRange(bdStartRow, 7, bdRows.length, 1).setNumberFormat("0.0%").setHorizontalAlignment("right");
    curRow += bdRows.length;

    const bdTotalRow = ["合計", Math.round(sumLabor * 100) / 100, sumBig, sumSmall, Math.round(sumHardware * 100) / 100, Math.round(sumTotal * 100) / 100, 1];
    dash.getRange(curRow, 1, 1, 7).setValues([bdTotalRow])
      .setFontWeight("bold").setBackground("#e2e8f0").setFontColor("#0f172a");
    dash.getRange(curRow, 2).setNumberFormat("#,##0.##");
    dash.getRange(curRow, 3, 1, 2).setNumberFormat("0.#").setHorizontalAlignment("center");
    dash.getRange(curRow, 5, 1, 2).setNumberFormat("#,##0.##");
    dash.getRange(curRow, 7).setNumberFormat("0.0%").setHorizontalAlignment("right");

    dash.getRange(bdStartRow - 1, 1, bdRows.length + 2, 7)
      .setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
  }

  // 自動調整欄寬讓報表易讀
  for (let c = 1; c <= Math.max(sortedSites.length + 2, 7); c++) {
    dash.autoResizeColumn(c);
    const w = dash.getColumnWidth(c);
    if (w < 90) dash.setColumnWidth(c, 90);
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

  const summaryObj = {
    totalIn: Math.round(totalIn * 100) / 100,
    totalOut: Math.round(totalOut * 100) / 100,
    balance: Math.round((totalIn + totalOut) * 100) / 100,
    siteTotals: Object.keys(bySite)
      .map(name => ({ site: name, total: Math.round(bySite[name] * 100) / 100 }))
      .sort((a, b) => a.total - b.total),
    byMonth: byMonth
  };

  if (opts.rebuildDashboard !== false) {
    rebuildPettyCashDashboard_(ss, items, summaryObj);
  }

  items.sort((a, b) => {
    if (a.date !== b.date) return a.date < b.date ? 1 : -1;
    return b.rowIndex - a.rowIndex;
  });

  const filterSite = String(opts.site || "").trim();
  const filteredItems = filterSite ? items.filter(x => x.site === filterSite) : items;
  const limit = Number(opts.limit) > 0 ? Number(opts.limit) : 100;
  const vendors = Object.keys(vendorCount).sort((a, b) => vendorCount[b] - vendorCount[a]);
  const baseUrl = ss.getUrl();
  const dashSheet = ss.getSheetByName(PETTY_CASH_DASHBOARD_NAME);
  const dashboardUrl = dashSheet ? `${baseUrl}#gid=${dashSheet.getSheetId()}` : baseUrl;
  const detailUrl = `${baseUrl}#gid=${sheet.getSheetId()}`;

  return {
    status: "success",
    sheetId: ss.getId(),
    sheetUrl: baseUrl,
    dashboardUrl: dashboardUrl,
    detailUrl: detailUrl,
    sheetName: PETTY_CASH_SHEET_NAME,
    summary: summaryObj,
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

    const result = getPettyCashData_({ rebuildDashboard: true });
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

    const result = getPettyCashData_({ rebuildDashboard: true });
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

    const result = getPettyCashData_({ rebuildDashboard: true });
    result.message = "🗑️ 已刪除該筆零用金紀錄！";
    return result;
  } finally {
    lock.releaseLock();
  }
}
