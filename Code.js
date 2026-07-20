/* ==========================================
   VAS - Google Apps Script (Code.gs)
   ★ GAS単体プロジェクト用に再構成
   ★ google.script.run 経由で呼び出す想定
========================================== */

const SHEET_ENTRIES = "Entries";
const SHEET_SETTINGS = "Settings";
const SHEET_CATEGORIES = "Categories";
const SHEET_ANNUAL_LEDGER = "AnnualLedger";
const FOLDER_RECEIPTS = "VAS_Receipts";

/* ==========================================
   Web App エントリーポイント
   ★ テンプレート評価(include用)に変更
========================================== */

/* ==========================================
   Web App エントリーポイント
========================================== */

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const page = params.page || 'index';

  const allowedPages = [
    'index', 'Entry', 'Ledger', 'Receipts', 'Settings',
    'Categories', 'Reports',
    'manifest', 'Manifest',
    'sw', 'Sw'
  ];

  const target = allowedPages.includes(page)
    ? (page === 'index' ? 'index' : page.charAt(0).toUpperCase() + page.slice(1))
    : 'index';

  const template = HtmlService.createTemplateFromFile(target);

  return template.evaluate()
    .setTitle('末吉中-会計管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}




// HTMLファイルを結合するための共通関数(Style/App/Api の読み込みに必須)
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ==========================================
   ★ google.script.run 用の統一ルーター
   フロント側の callGasAPI(action, data) から
   google.script.run.gasApiRouter(action, data) として呼ばれる
========================================== */

function gasApiRouter(action, data) {
  try {
    switch (action) {

      case "saveEntry": return saveEntry(data);
      case "getEntries": return getEntries();

      case "getDashboard": return getDashboard();
      case "getMonthlyRemain": return getMonthlyRemain();

      case "getPendingReceipts": return getPendingReceipts();
      case "uploadReceiptImage": return uploadReceiptImage(data);

      case "exportCSV": return exportCSV(data);

      case "checkDataIntegrity": return checkDataIntegrity();

      case "getSettings": return getSettings();
      case "saveSettings": return saveSettings(data);

      case "changePassword": return changePassword(data);

      case "getCategories": return getCategories();
      case "addCategory": return addCategory(data);
      case "deleteCategory": return deleteCategory(data);

      case "runMonthClose": return runMonthClose();

      case "exportMonthlyLedger":
        return exportMonthlyLedger(data.year, data.month);

      case "ping": return ping();

      default:
        return { success: false, message: "未知のアクション: " + action };
    }
  } catch (error) {
    return { success: false, message: "GAS内部エラー: " + error.toString() };
  }
}

/* ==========================================
   （互換用）doPost：外部からJSON POSTしたい場合に残す
   ※ 通常のWebアプリ画面からは使用しない
========================================== */

function doPost(e) {
  if (!e || !e.postData || !e.postData.contents) {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, message: "データが空です" })
    ).setMimeType(ContentService.MimeType.TEXT);
  }

  try {
    const request = JSON.parse(e.postData.contents);
    const result = gasApiRouter(request.action, request.data);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.TEXT);
  } catch (error) {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, message: "GAS内部エラー: " + error.toString() })
    ).setMimeType(ContentService.MimeType.TEXT);
  }
}

/* ==========================================
   会計データ保存
========================================== */

function saveEntry(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const id = getNextAccountingNo(sheet);
  const receiptNo = createReceiptNumber(data.date, sheet);

  let driveUrl = "";
  if (data.receiptStatus === "あり" && data.imageData && data.imageName) {
    driveUrl = saveToDrive(data.imageData, data.imageName, receiptNo);
  }

  sheet.appendRow([
    id,
    receiptNo,
    data.date,
    data.type,
    data.category,
    data.description || "",
    Number(data.amount),
    data.receiptStatus,
    driveUrl,
    new Date()
  ]);

  return { success: true, id: id, receiptNo: receiptNo };
}

/* ==========================================
   会計番号・レシート番号の採番
========================================== */

function getNextAccountingNo(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 1;

  const lastId = sheet.getRange(lastRow, 1).getValue();
  const n = Number(lastId);
  return isNaN(n) ? lastRow : n + 1;
}

function createReceiptNumber(dateStr, sheet) {

  const d = (dateStr instanceof Date)
    ? dateStr
    : new Date(String(dateStr).replace(/-/g, "/"));

  const y = d.getFullYear();
  const m = ("0" + (d.getMonth() + 1)).slice(-2);
  const prefix = `${y}-${m}-`;

  const values = sheet.getDataRange().getValues();
  let count = 0;

  for (let i = 1; i < values.length; i++) {

    const rowDate = values[i][2];
    const driveUrl = values[i][8];

    if (!rowDate) continue;

    const rd = (rowDate instanceof Date)
      ? rowDate
      : new Date(String(rowDate).replace(/-/g, "/"));

    const ry = rd.getFullYear();
    const rm = rd.getMonth() + 1;

    // 同じ月で、ドライブURLが入っている行だけ数える
    if (ry === y && rm === Number(m) && driveUrl) {
      count++;
    }
  }

  const seq = ("0" + (count + 1)).slice(-2);
  return `${prefix}${seq}`;
}


/* ==========================================
   画像保存（Drive）
========================================== */

const RECEIPT_FOLDER_ID = "1VF9roKeFUvnpzozsvppE6X-n7l6VrsuT";

function saveToDrive(base64Data, originalFileName, receiptNo) {

  const folder = DriveApp.getFolderById(RECEIPT_FOLDER_ID);

  const ext = originalFileName.includes(".")
    ? originalFileName.split(".").pop()
    : "jpg";

  const newFileName = receiptNo + "." + ext;

  const contentType = base64Data.substring(
    5,
    base64Data.indexOf(";base64,")
  );

  const bytes = Utilities.base64Decode(
    base64Data.substring(base64Data.indexOf(";base64,") + 8)
  );

  const blob = Utilities.newBlob(bytes, contentType, newFileName);

  const file = folder.createFile(blob);

  file.setSharing(
    DriveApp.Access.ANYONE_WITH_LINK,
    DriveApp.Permission.VIEW
  );

  // ★ ここが重要
  return String(file.getUrl());
}

/* ==========================================
   レシート未登録一覧
========================================== */

function getPendingReceipts() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const displayValues = sheet.getDataRange().getDisplayValues();
  const pending = [];

  for (let i = 1; i < displayValues.length; i++) {
    if (displayValues[i][7] === "あとで登録") {
      pending.push({
        id: displayValues[i][0],
        receiptNo: displayValues[i][1],
        date: displayValues[i][2],
        amount: displayValues[i][6]
      });
    }
  }
  return { success: true, data: pending };
}

/* ==========================================
   レシート画像アップロード
========================================== */

function uploadReceiptImage(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const displayValues = sheet.getDataRange().getDisplayValues();

  const searchNo = String(data.receiptNo).trim();
  let targetRow = -1;

  // ★ 重複チェック用カウンタ
  let duplicateCount = 0;

  for (let i = 1; i < displayValues.length; i++) {
      const currentNo = String(displayValues[i][1]).trim();

      if (currentNo === searchNo) {
        duplicateCount++;

        // 最初に見つかった行を記録（更新対象）
        if (targetRow === -1) {
          targetRow = i + 1;
        }
      }
    }

    // ★★★ 重複していたら警告を返す ★★★
    if (duplicateCount > 1) {
      return {
        success: false,
        message: `レシート番号「${searchNo}」が重複しています。`
      };
    }

    if (targetRow === -1) {
      return {
        success: false,
        message: `対象のレシート番号「${searchNo}」が見つかりません。`
      };
    }

    // ★ Drive 保存
    const driveUrl = saveToDrive(data.imageData, data.imageName, searchNo);

    // ★ スプシ更新
    sheet.getRange(targetRow, 8).setValue("あり");
    sheet.getRange(targetRow, 9).setValue(driveUrl);

    return { success: true, driveUrl: driveUrl, receiptNo: searchNo };
  }

/* ==========================================
   全件取得
========================================== */

function getEntries() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const values = sheet.getDataRange().getValues();
  values.shift();

  const safeValues = values.map(row => {
    return row.map(cell => {
      if (cell instanceof Date) {
        const y = cell.getFullYear();
        const m = ("0" + (cell.getMonth() + 1)).slice(-2);
        const d = ("0" + cell.getDate()).slice(-2);
        return `${y}-${m}-${d}`;
      }
      return cell;
    });
  });

  return { success: true, data: safeValues };
}

/* ==========================================
   ★ 今月のダッシュボード集計
========================================== */

function getDashboard() {
  const today = new Date();
  const year = today.getFullYear();
  const month = today.getMonth() + 1;

  const monthlyData = getMonthlyData(year, month);
  const aggregated = aggregateMonthlyData(monthlyData);

  return {
    success: true,
    income: aggregated.income,
    expense: aggregated.expense,
    balance: aggregated.income - aggregated.expense
  };
}

/* ==========================================
   ★月別予算残高
========================================== */

function getMonthlyRemain() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const settings = getSettings();
  const carryover = Number(settings.carryover) || 0;

  const values = sheet.getDataRange().getValues();

  const months = ["7月", "8月", "9月", "10月", "11月", "12月"];
  const remainList = [];

  let currentRemain = carryover;

  for (let m = 7; m <= 12; m++) {
    let income = 0;
    let expense = 0;

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const dateStr = row[2];
      const type = row[3];
      const amount = Number(row[6]);

      if (!dateStr) continue;

      const d = (dateStr instanceof Date) ? dateStr : new Date(String(dateStr).replace(/-/g, "/"));
      const month = d.getMonth() + 1;

      if (month === m) {
        if (type === "収入") income += amount;
        if (type === "支出") expense += amount;
      }
    }

    currentRemain = currentRemain + income - expense;
    remainList.push(currentRemain);
  }

  return {
    success: true,
    months: months,
    remains: remainList
  };
}

/* ==========================================
   ★★★ 月締め処理
========================================== */

function runMonthClose() {
  const today = new Date();
  const year = today.getFullYear();
  const month = today.getMonth() + 1;

  const targetMonth = month - 1 === 0 ? 12 : month - 1;
  const targetYear = month - 1 === 0 ? year - 1 : year;

  const monthlyData = getMonthlyData(targetYear, targetMonth);
  const aggregated = aggregateMonthlyData(monthlyData);

  const integrity = checkMonthlyIntegrity(aggregated);
  if (!integrity.success) {
    return { success: false, message: integrity.message };
  }

  updateAnnualLedger(targetYear, targetMonth, aggregated);
  updateCarryover(aggregated.endBalance);

  return {
    success: true,
    message: `${targetYear}年${targetMonth}月の月締めが完了しました`,
    data: aggregated
  };
}

/* ==========================================
   月次データ取得
========================================== */

function getMonthlyData(year, month) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const values = sheet.getDataRange().getValues();

  const result = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const dateStr = row[2];
    if (!dateStr) continue;

    const d = (dateStr instanceof Date)
      ? dateStr
      : new Date(String(dateStr).replace(/-/g, "/"));

    const y = d.getFullYear();
    const m = d.getMonth() + 1;

    if (y === year && m === month) {
      result.push({
        date: dateStr,
        category: row[4],
        description: row[5],
        amount: Number(row[6]),
        type: row[3],
        receipt: row[7],
        driveUrl: row[8]
      });
    }
  }

  return result;
}

/* ==========================================
   月次集計（収入・支出・科目別）
========================================== */

function aggregateMonthlyData(data) {
  let income = 0;
  let expense = 0;

  const categoryIncome = {};
  const categoryExpense = {};

  data.forEach(item => {
    if (item.type === "収入") {
      income += item.amount;
      categoryIncome[item.category] = (categoryIncome[item.category] || 0) + item.amount;
    } else if (item.type === "支出") {
      expense += item.amount;
      categoryExpense[item.category] = (categoryExpense[item.category] || 0) + item.amount;
    }
  });

  const settings = getSettings();
  const startBalance = Number(settings.carryover) || 0;
  const endBalance = startBalance + income - expense;

  return {
    income,
    expense,
    startBalance,
    endBalance,
    categoryIncome,
    categoryExpense,
    entries: data
  };
}

/* ==========================================
   月次整合性チェック（月締め時）
========================================== */

function checkMonthlyIntegrity(aggregated) {
  let errors = [];

  if (aggregated.income < 0) errors.push("収入が負の値です");
  if (aggregated.expense < 0) errors.push("支出が負の値です");
  if (aggregated.endBalance < 0) errors.push("月末残高がマイナスです");

  aggregated.entries.forEach(item => {
    if (!item.category || item.category === "") {
      errors.push(`日付 ${item.date}: カテゴリが未設定です`);
    }
  });

  if (errors.length > 0) {
    return { success: false, message: errors.join("\n") };
  }

  return { success: true };
}

/* ==========================================
   ★ データ整合性チェック（全件・設定画面用）
========================================== */

function checkDataIntegrity() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const values = sheet.getDataRange().getValues();
  const errors = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const rowNum = i + 1;

    if (!row[2]) errors.push(`行${rowNum}: 日付が空です`);
    if (row[3] !== "収入" && row[3] !== "支出") errors.push(`行${rowNum}: 区分が不正です（${row[3]}）`);
    if (!row[4]) errors.push(`行${rowNum}: 科目が未設定です`);
    if (isNaN(Number(row[6])) || Number(row[6]) <= 0) errors.push(`行${rowNum}: 金額が不正です`);
    if (row[7] === "あり" && !row[8]) errors.push(`行${rowNum}: 領収書「あり」なのに画像URLがありません`);
  }

  if (errors.length > 0) {
    return { success: false, message: errors.join("\n") };
  }
  return { success: true, message: "問題は見つかりませんでした" };
}

/* ==========================================
   年間台帳更新
========================================== */

function updateAnnualLedger(year, month, aggregated) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_ANNUAL_LEDGER);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_ANNUAL_LEDGER);
    sheet.appendRow([
      "年月", "前月繰越", "部費", "雑収入", "その他収入",
      "収入合計", "大会参加費", "飲食費", "事務費", "消耗品",
      "用具代", "卒部式", "その他支出", "支出合計", "月末残高"
    ]);
  }

  const ym = `${year}/${month}`;
  const values = sheet.getDataRange().getValues();

  let targetRow = -1;

  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === ym) {
      targetRow = i + 1;
      break;
    }
  }

  if (targetRow === -1) {
    targetRow = sheet.getLastRow() + 1;
    sheet.appendRow([ym]);
  }

  sheet.getRange(targetRow, 2).setValue(aggregated.startBalance);
  sheet.getRange(targetRow, 3).setValue(aggregated.categoryIncome["部費"] || 0);
  sheet.getRange(targetRow, 4).setValue(aggregated.categoryIncome["雑収入"] || 0);
  sheet.getRange(targetRow, 5).setValue(aggregated.categoryIncome["その他"] || 0);
  sheet.getRange(targetRow, 6).setValue(aggregated.income);

  sheet.getRange(targetRow, 7).setValue(aggregated.categoryExpense["大会参加費"] || 0);
  sheet.getRange(targetRow, 8).setValue(aggregated.categoryExpense["飲食費"] || 0);
  sheet.getRange(targetRow, 9).setValue(aggregated.categoryExpense["事務費"] || 0);
  sheet.getRange(targetRow, 10).setValue(aggregated.categoryExpense["消耗品"] || 0);
  sheet.getRange(targetRow, 11).setValue(aggregated.categoryExpense["用具代"] || 0);
  sheet.getRange(targetRow, 12).setValue(aggregated.categoryExpense["卒部式"] || 0);
  sheet.getRange(targetRow, 13).setValue(aggregated.categoryExpense["その他"] || 0);

  sheet.getRange(targetRow, 14).setValue(aggregated.expense);
  sheet.getRange(targetRow, 15).setValue(aggregated.endBalance);
}

/* ==========================================
   繰越更新
========================================== */

function updateCarryover(amount) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === "carryover") {
      sheet.getRange(i + 1, 2).setValue(amount);
      return;
    }
  }
  // "carryover" 行が無い場合は追加
  sheet.appendRow(["carryover", amount]);
}

/* ==========================================
   設定取得
   ★ success フラグ・categories を必ず含める
========================================== */

function getSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const values = sheet.getDataRange().getValues();

  const settings = {};

  for (let i = 1; i < values.length; i++) {
    const key = values[i][0];
    const value = values[i][1];
    if (key) settings[key] = value;
  }

  settings.success = true;
  settings.categories = getCategories().data;

  return settings;
}

/* ==========================================
   設定保存
   ★ パスワード照合を追加（元コードは未検証だったため修正）
   ★ password キー自体はここでは書き換えない（changePassword専用）
========================================== */

function saveSettings(data) {
  const current = getSettings();
  const storedPass = String(current.password || "");

  if (storedPass && String(data.password) !== storedPass) {
    return { success: false, message: "パスワードが違います" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    const key = values[i][0];
    if (key === "password") continue; // パスワードはここでは変更しない
    if (data.hasOwnProperty(key)) {
      sheet.getRange(i + 1, 2).setValue(data[key]);
    }
  }

  return { success: true };
}

/* ==========================================
   パスワード変更
========================================== */

function changePassword(data) {
  const current = getSettings();
  const storedPass = String(current.password || "");

  if (storedPass !== String(data.oldPassword)) {
    return { success: false, message: "現在のパスワードが違います" };
  }

  if (!data.newPassword) {
    return { success: false, message: "新しいパスワードを入力してください" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === "password") {
      sheet.getRange(i + 1, 2).setValue(data.newPassword);
      return { success: true };
    }
  }

  // password行が無い場合は追加
  sheet.appendRow(["password", data.newPassword]);
  return { success: true };
}

/* ==========================================
   ★ カテゴリ管理
========================================== */

function getCategories() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_CATEGORIES);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_CATEGORIES);
    sheet.appendRow(["カテゴリ名"]);
    ["部費", "雑収入", "大会参加費", "飲食費", "事務費", "消耗品", "用具代", "卒部式", "その他"]
      .forEach(c => sheet.appendRow([c]));
  }

  const values = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    if (values[i][0]) list.push(values[i][0]);
  }
  return { success: true, data: list };
}

function addCategory(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_CATEGORIES);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_CATEGORIES);
    sheet.appendRow(["カテゴリ名"]);
  }

  const name = String(data.name || "").trim();
  if (!name) {
    return { success: false, message: "カテゴリ名を入力してください" };
  }

  const existing = getCategories().data;
  if (existing.includes(name)) {
    return { success: false, message: "既に存在するカテゴリです" };
  }

  sheet.appendRow([name]);
  return { success: true };
}

function deleteCategory(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_CATEGORIES);
  if (!sheet) {
    return { success: false, message: "カテゴリシートがありません" };
  }

  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === data.name) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, message: "カテゴリが見つかりません" };
}

/* ==========================================
   ★ CSVエクスポート
========================================== */

function exportCSV(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const values = sheet.getDataRange().getValues();
  const header = values[0];
  let rows = values.slice(1);

  if (data && data.year && data.month) {
    rows = rows.filter(row => {
      const raw = row[2];
      if (!raw) return false;
      const d = (raw instanceof Date) ? raw : new Date(String(raw).replace(/-/g, "/"));
      return d.getFullYear() === Number(data.year) && (d.getMonth() + 1) === Number(data.month);
    });
  }

  const csvRows = [header, ...rows].map(r =>
    r.map(cell => {
      const s = String(cell === null || cell === undefined ? "" : cell).replace(/"/g, '""');
      return `"${s}"`;
    }).join(",")
  );

  const csvContent = csvRows.join("\r\n");
  const bom = "\uFEFF"; // Excelで文字化けしないようにBOM付与
  const fileName = (data && data.year && data.month)
    ? `${data.year}年${data.month}月_entries.csv`
    : `entries_all.csv`;

  const blob = Utilities.newBlob(bom + csvContent, "text/csv", fileName);

  let folders = DriveApp.getFoldersByName(FOLDER_RECEIPTS);
  let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_RECEIPTS);

  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return { success: true, url: file.getUrl(), fileId: file.getId() };
}

/* ==========================================
   ★月次現金出納簿 Excel 出力（正式帳票版）
========================================== */

function exportMonthlyLedger(year, month) {

  const ssName = `${year}年${month}月 現金出納簿`;
  let exportSS = null;

  const existingFiles = DriveApp.getFilesByName(ssName);

  if (existingFiles.hasNext()) {
    const file = existingFiles.next();
    exportSS = SpreadsheetApp.openById(file.getId());

    const sheets = exportSS.getSheets();

    if (sheets.length > 1) {
      for (let i = 1; i < sheets.length; i++) {
        exportSS.deleteSheet(sheets[i]);
      }
      sheets[0].clear();
    } else {
      sheets[0].clear();
    }

  } else {
    exportSS = SpreadsheetApp.create(ssName);
  }

  const ws = exportSS.getActiveSheet();

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRIES);
  const data = sheet.getDataRange().getValues();
  data.shift();

  const monthly = data
    .filter(row => {
      const raw = row[2];
      if (!raw) return false;

      const d = (raw instanceof Date)
        ? raw
        : new Date(String(raw).replace(/-/g, "/"));

      return d.getFullYear() === year && (d.getMonth() + 1) === month;
    })
    .map(row => ({
      date: row[2],
      type: row[3],
      category: row[4],
      description: row[5],
      amount: Number(row[6]),
      receipt: row[7],
      driveUrl: row[8]
    }));

  ws.insertRows(1, 5);

  ws.getRange("A1:G1").merge();
  ws.getRange("A1").setValue("末吉中学校バレー部　月次現金出納簿")
    .setFontSize(16).setFontWeight("bold").setHorizontalAlignment("center");

  ws.getRange("A2").setValue(`${year}年 ${month}月分`)
    .setFontSize(12).setFontWeight("bold");

  const settings = getSettings();
  const carryover = Number(settings.carryover) || 0;

  ws.getRange("A3").setValue(`前月繰越：${carryover.toLocaleString()} 円`)
    .setFontSize(12);

  ws.getRange("A5:G5").setValues([[
    "日付", "区分", "科目", "摘要", "内訳", "金額", "領収"
  ]]).setFontWeight("bold").setBackground("#f2efe8");

  function extractDetail(desc) {
    if (!desc) return "";
    const match = desc.match(/（(.+?)）/);
    return match ? match[1] : "";
  }

  function extractMain(desc) {
    if (!desc) return "";
    return desc.replace(/（.+?）/, "");
  }

  let rowIndex = 6;

  monthly.forEach(row => {
    const raw = row.date;
    const d = (raw instanceof Date)
      ? raw
      : new Date(String(raw).replace(/-/g, "/"));

    const monthStr = d.getMonth() + 1;
    const dayStr = ("0" + d.getDate()).slice(-2);
    const dateStr = `${monthStr}/${dayStr}`;

    ws.getRange(rowIndex, 1, 1, 7).setValues([[
      dateStr,
      row.type,
      row.category,
      extractMain(row.description),
      extractDetail(row.description),
      row.amount,
      row.receipt
    ]]);

    rowIndex++;
  });

  const aggregated = aggregateMonthlyData(monthly);

  ws.getRange(rowIndex + 1, 1).setValue("【収入の科目別合計】").setFontWeight("bold");
  rowIndex += 2;

  Object.keys(aggregated.categoryIncome).forEach(cat => {
    ws.getRange(rowIndex, 1, 1, 2).setValues([[cat, aggregated.categoryIncome[cat]]]);
    rowIndex++;
  });

  ws.getRange(rowIndex + 1, 1).setValue("【支出の科目別合計】").setFontWeight("bold");
  rowIndex += 2;

  Object.keys(aggregated.categoryExpense).forEach(cat => {
    ws.getRange(rowIndex, 1, 1, 2).setValues([[cat, aggregated.categoryExpense[cat]]]);
    rowIndex++;
  });

  ws.getRange(rowIndex + 1, 1).setValue("【月次収支】").setFontWeight("bold");
  rowIndex += 2;

  ws.getRange(rowIndex, 1, 1, 2).setValues([["収入合計", aggregated.income]]); rowIndex++;
  ws.getRange(rowIndex, 1, 1, 2).setValues([["支出合計", aggregated.expense]]); rowIndex++;
  ws.getRange(rowIndex, 1, 1, 2).setValues([["当月収支", aggregated.income - aggregated.expense]]); rowIndex++;
  ws.getRange(rowIndex, 1, 1, 2).setValues([["月末残高", aggregated.endBalance]]); rowIndex++;

  ws.getRange(rowIndex + 1, 1).setValue("【監査者確認欄】").setFontWeight("bold");
  rowIndex += 2;

  ws.getRange(rowIndex, 1).setValue("監査者氏名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿");
  ws.getRange(rowIndex + 1, 1).setValue("確認日：＿＿＿＿年＿＿月＿＿日");

  rowIndex += 3;
  rowIndex += 3;

  ws.getRange(rowIndex, 1).setValue("【備考】").setFontWeight("bold");
  ws.getRange(rowIndex + 1, 1).setValue("＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿");

  const lastRow = ws.getLastRow();
  const lastCol = ws.getLastColumn();

  ws.getRange(5, 1, lastRow - 4, lastCol)
    .setBorder(true, true, true, true, true, true);

  ws.autoResizeColumns(1, lastCol);
  ws.setColumnWidths(1, lastCol, 120);

  const blob = exportSS.getBlob().setName(`${year}年${month}月_現金出納簿.xlsx`);

  let folders = DriveApp.getFoldersByName(FOLDER_RECEIPTS);
  let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_RECEIPTS);

  const fileName = `${year}年${month}月_現金出納簿.xlsx`;
  const files = folder.getFilesByName(fileName);

  while (files.hasNext()) {
    const oldFile = files.next();
    oldFile.setTrashed(true);
  }

  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    success: true,
    url: file.getUrl(),
    fileId: file.getId(),
    downloadUrl: "https://drive.google.com/uc?export=download&id=" + file.getId()
  };
}

/* ==========================================
   初期セットアップ（シート未作成時に一度だけ実行）
   ★ GASエディタの関数選択で setupSheets を選んで実行すると
     Entries / Settings / Categories を自動作成します
========================================== */

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss.getSheetByName(SHEET_ENTRIES)) {
    const sheet = ss.insertSheet(SHEET_ENTRIES);
    sheet.appendRow([
      "会計番号", "レシート番号", "日付", "区分", "科目",
      "摘要", "金額", "領収書", "画像URL", "登録日時"
    ]);
  }

  if (!ss.getSheetByName(SHEET_SETTINGS)) {
    const sheet = ss.insertSheet(SHEET_SETTINGS);
    sheet.appendRow(["キー", "値"]);
    sheet.appendRow(["password", "0000"]);
    sheet.appendRow(["carryover", 0]);
  }

  if (!ss.getSheetByName(SHEET_CATEGORIES)) {
    getCategories(); // 内部で自動作成される
  }

  return { success: true, message: "初期セットアップが完了しました" };
}

function ping() {
  return { success: true };
}

function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}