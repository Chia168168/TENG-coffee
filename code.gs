// ===================== CONFIG =====================
const SHEET_ID = '1YHK1DBXh9MXv0bkIu4QR-ikGUIv04lVJIsYEaCv6uYI';
const SHEET_NAME = 'Recipes';

function doGet(e) {
  const page = e?.parameter?.page || "index";
  const name = e?.parameter?.name || "";

  if (page === "brew") {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const rows = sheet.getDataRange().getValues();
    rows.shift(); // 移除標題列
    const found = rows.find(r => r[0] === name);

    if (!found) return HtmlService.createHtmlOutput("❌ 找不到食譜");

    const recipe = {
      name: found[0],
      coffee: found[1],
      grind: found[2],
      ratio: found[3],
      steps: JSON.parse(found[4] || "[]")
    };

    // ✅ 不再 stringify（交由 HTML 處理）
    const html = HtmlService.createTemplateFromFile("brew");
    html.recipeData = recipe;
 html.scriptHome = ScriptApp.getService().getUrl();   
    return html.evaluate()
      .setTitle(recipe.name + " 沖煮")
      .addMetaTag("viewport", "width=device-width, initial-scale=1")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // === 預設載入食譜管理頁 ===
  const html = HtmlService.createTemplateFromFile("index");
  return html.evaluate()
    .setTitle("咖啡沖煮管理")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

// === 讀取所有食譜 ===
function getRecipes() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  data.shift();
  return data.map(r => ({
    name: r[0],
    amount: r[1],
    grind: r[2],
    ratio: r[3],
    steps: JSON.parse(r[4] || "[]")
  }));
}

// === 儲存（新增 / 編輯）食譜 ===
function saveRecipe(recipe) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  data.shift();
  const idx = data.findIndex(r => r[0] === recipe.name);
  const jsonSteps = JSON.stringify(recipe.steps || []);

  if (idx >= 0) {
    sheet.getRange(idx + 2, 1, 1, 5).setValues([
      [recipe.name, recipe.amount, recipe.grind, recipe.ratio, jsonSteps]
    ]);
  } else {
    sheet.appendRow([recipe.name, recipe.amount, recipe.grind, recipe.ratio, jsonSteps]);
  }
  return true;
}

// === 刪除食譜 ===
function deleteRecipe(name) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const idx = data.findIndex(r => r[0] === name);
  if (idx >= 0) sheet.deleteRow(idx + 1);
  return true;
}

// === 獲取應用程式 URL ===
function getAppUrl() {
  return ScriptApp.getService().getUrl();
}