/**
 * AI-Powered Budget Tracker for Google Sheets (Compat v2)
 * - Detección por encabezados (robusto incluso si movés columnas)
 * - JSON mode corregido (los prompts mencionan "json")
 * - Retries 429/5xx
 * - Fallback automático a heurística si la respuesta de IA está vacía o incompleta
 * - Debug: preview, fuerza heurística, ver última respuesta
 */

var CONFIG = {
  MODEL: "gpt-4o-mini",
  OPENAI_URL: "https://api.openai.com/v1/chat/completions",
  SHEET: {
    TRANSACTIONS: "Transactions",
    CATEGORIES: "Categories"
  },
  COLS: {
    DATE: 1,
    DESCRIPTION: 2,
    AMOUNT: 3,
    TYPE: 4,
    CATEGORY: 7,
    SUBCATEGORY: 8,
    VENDOR: 9,
    IS_RECURRING: 10,
    CONFIDENCE: 11
  },
  BATCH_SIZE: 20,
  PROP_API_KEY: "OPENAI_API_KEY",
  CATEGORIES_RANGE: "A2:A",
  KEYWORDS_RANGE: "B2:C",
  MAX_RETRIES: 3,
  BACKOFF_MS: 800,
  CACHE_LAST_RESPONSE_KEY: "AI_BUDGET_TRACKER_LAST_RESPONSE"
};

var DEFAULT_CATEGORIES = [
  "Housing","Food","Groceries","Dining Out","Transportation","Utilities",
  "Subscriptions","Entertainment","Health","Education","Gifts/Donations",
  "Fees","Taxes","Income","Savings","Other"
];

/* ---------------- Menu ---------------- */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("AI Budget Tracker")
    .addItem("Set API Key", "setApiKey")
    .addItem("Test Connection", "testConnection")
    .addSeparator()
    .addItem("Classify New Rows", "classifyNewRows")
    .addItem("Re-classify Selected", "reclassifySelected")
    .addSeparator()
    .addSubMenu(
      SpreadsheetApp.getUi().createMenu("Debug")
        .addItem("Preview Classifiable Rows", "previewClassifiableRows")
        .addItem("Force Heuristic (All rows)", "forceHeuristicAll")
        .addItem("Show Last AI Response", "showLastAIResponse")
    )
    .addItem("Refresh Dashboard", "refreshAll")
    .addToUi();
}

function setApiKey() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt("OpenAI API Key", "Paste your API key (starts with 'sk-')", ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() === ui.Button.OK) {
    PropertiesService.getScriptProperties().setProperty(CONFIG.PROP_API_KEY, res.getResponseText().trim());
    ui.alert("Saved ✅");
  }
}

function testConnection() {
  var key = PropertiesService.getScriptProperties().getProperty(CONFIG.PROP_API_KEY);
  if (!key) {
    SpreadsheetApp.getUi().alert("No API key set. Use 'Set API Key' first.");
    return;
  }
  try {
    var resp = callOpenAI_(key, [
      { role: "system", content: "You are a health-check bot. Reply with OK." },
      { role: "user", content: "Ping" }
    ], { jsonMode: false });
    var txt = (resp && resp.choices && resp.choices[0] && resp.choices[0].message && resp.choices[0].message.content)
      ? resp.choices[0].message.content
      : JSON.stringify(resp);
    SpreadsheetApp.getUi().alert("OpenAI says: " + txt);
  } catch (e) {
    SpreadsheetApp.getUi().alert("Error: " + e.message);
  }
}

/* ------------- Acciones principales ------------- */

function classifyNewRows() {
  var sh = getSheet_(CONFIG.SHEET.TRANSACTIONS);
  var map = headerMap_(sh);
  var candidates = classifyUsingHeaderMap_(sh, map);

  if (!candidates.length) {
    SpreadsheetApp.getUi().alert("No rows to classify (need Description and empty Category AI).");
    return;
  }

  SpreadsheetApp.getActive().toast("Classifying " + candidates.length + " rows…", "AI Budget Tracker", 4);

  var categoryList = getCategoryList_();
  var keywordMap   = getKeywordMap_();

  batchClassify_(candidates, categoryList, keywordMap, map);
}

function reclassifySelected() {
  var sh = getSheet_(CONFIG.SHEET.TRANSACTIONS);
  var sel = sh.getActiveRange();
  if (!sel) return;

  var map = headerMap_(sh);
  var entries = buildEntriesUsingHeaderMap_(sh, map, sel.getRow(), sel.getNumRows());
  if (!entries.length) {
    SpreadsheetApp.getUi().alert("No describable rows selected.");
    return;
  }

  var categoryList = getCategoryList_();
  var keywordMap   = getKeywordMap_();
  batchClassify_(entries, categoryList, keywordMap, map, true);
}

function refreshAll() {
  SpreadsheetApp.flush();
  SpreadsheetApp.getActive().toast("Dashboard refreshed ✅", "AI Budget Tracker", 3);
}

/* ------------- Debug helpers ------------- */

function previewClassifiableRows() {
  var sh = getSheet_(CONFIG.SHEET.TRANSACTIONS);
  var map = headerMap_(sh);
  var list = classifyUsingHeaderMap_(sh, map);
  var sample = list.slice(0, 5).map(function(x){ return "#" + x.rowIndex + " → " + x.item.description; }).join("\n");
  SpreadsheetApp.getUi().alert(list.length + " row(s) would be classified.\n\nPreview:\n" + (sample || "(no rows)"));
}

function forceHeuristicAll() {
  var sh = getSheet_(CONFIG.SHEET.TRANSACTIONS);
  var map = headerMap_(sh);
  var list = classifyUsingHeaderMap_(sh, map);
  if (!list.length) {
    SpreadsheetApp.getUi().alert("No rows to classify heuristically.");
    return;
  }

  var categoryList = getCategoryList_();
  var keywordMap   = getKeywordMap_();
  var items = list.map(function(x){ return x.item; });
  var results = heuristicBatch_(items, categoryList, keywordMap);

  for (var j = 0; j < results.length; j++) {
    var res = results[j] || {};
    var rowIdx = Number(res.id);
    if (!rowIdx) rowIdx = list[j] && list[j].rowIndex;
    writeOutputs_(sh, map, rowIdx, res);
  }

  SpreadsheetApp.getActive().toast("Heuristic filled " + results.length + " rows ✅", "AI Budget Tracker", 4);
}

function showLastAIResponse() {
  var c = CacheService.getDocumentCache();
  var txt = c.get(CONFIG.CACHE_LAST_RESPONSE_KEY) || "(no cached response)";
  SpreadsheetApp.getUi().alert(txt.slice(0, 9000));
}

/* ------------- Núcleo: batching + IA ------------- */

function batchClassify_(entries, categoryList, keywordMap, headerMap, force) {
  var key = PropertiesService.getScriptProperties().getProperty(CONFIG.PROP_API_KEY);
  var sh  = getSheet_(CONFIG.SHEET.TRANSACTIONS);

  for (var i = 0; i < entries.length; i += CONFIG.BATCH_SIZE) {
    var chunk = entries.slice(i, i + CONFIG.BATCH_SIZE);

    var items = chunk.map(function(entry){
      if (entry.item) return entry.item;
      var r = entry.data;
      return {
        id: String(entry.rowIndex),
        date: toIso_(r[CONFIG.COLS.DATE - 1]),
        description: (r[CONFIG.COLS.DESCRIPTION - 1] || "").toString(),
        amount: Number(r[CONFIG.COLS.AMOUNT - 1]) || 0,
        type: (r[CONFIG.COLS.TYPE - 1] || "").toString(),
        account: (r[5 - 1] || "").toString(),
        currency: (r[6 - 1] || "").toString()
      };
    });

    // Precalcular heurística del batch (para fallback por posición)
    var heuristics = heuristicBatch_(items, categoryList, keywordMap);

    var results = null;
    if (key) {
      try {
        var sysPrompt  = buildSystemPrompt_(categoryList);
        var userPrompt = buildUserPrompt_(items);
        var resp = callOpenAI_(key, [
          { role: "system", content: sysPrompt },
          { role: "user", content: userPrompt }
        ], { jsonMode: true });

        var content = (resp && resp.choices && resp.choices[0] && resp.choices[0].message && resp.choices[0].message.content)
          ? resp.choices[0].message.content
          : "";
        CacheService.getDocumentCache().put(CONFIG.CACHE_LAST_RESPONSE_KEY, content, 3600);

        results = parseJsonBlock_(content);
      } catch (e) {
        Logger.log("AI error: " + e.message + " — using heuristic fallback for this batch");
        results = [];
      }
    } else {
      results = [];
    }

    // Escribir: si falta algún item de IA, usamos heurística en esa posición
    for (var j = 0; j < items.length; j++) {
      var res = (results && results[j]) ? results[j] : heuristics[j];
      var rowIdx = (res && res.id) ? Number(res.id) : (chunk[j] && chunk[j].rowIndex);
      if (!rowIdx) continue;
      writeOutputs_(sh, headerMap, rowIdx, res || {});
    }

    Utilities.sleep(250);
  }

  SpreadsheetApp.getActive().toast("Classification complete ✅", "AI Budget Tracker", 3);
}

function writeOutputs_(sheet, headerMap, rowIdx, res) {
  if (!rowIdx) return;

  var catCol  = headerMap["category ai"]    || CONFIG.COLS.CATEGORY;
  var subCol  = headerMap["subcategory ai"] || CONFIG.COLS.SUBCATEGORY;
  var venCol  = headerMap["vendor ai"]      || CONFIG.COLS.VENDOR;
  var recCol  = headerMap["isrecurring ai"] || headerMap["is recurring ai"] || CONFIG.COLS.IS_RECURRING;
  var confCol = headerMap["confidence ai"]  || CONFIG.COLS.CONFIDENCE;

  if (catCol)  sheet.getRange(rowIdx, catCol).setValue(res && res.category ? res.category : "");
  if (subCol)  sheet.getRange(rowIdx, subCol).setValue(res && res.subcategory ? res.subcategory : "");
  if (venCol)  sheet.getRange(rowIdx, venCol).setValue(res && res.vendor ? res.vendor : "");
  if (recCol)  sheet.getRange(rowIdx, recCol).setValue(res && res.isRecurring ? res.isRecurring : "");
  if (confCol) sheet.getRange(rowIdx, confCol).setValue((res && typeof res.confidence === "number") ? res.confidence : "");
}

/* ------------- Prompts ------------- */

function buildSystemPrompt_(categoryList) {
  var allowed = categoryList && categoryList.length ? categoryList : DEFAULT_CATEGORIES;
  var parts = [];
  parts.push("You are a precise financial transaction classifier for personal budgeting.");
  parts.push("Return strict json only.");
  parts.push("Allowed categories:");
  parts.push(JSON.stringify(allowed));
  parts.push("Rules:");
  parts.push("- If TYPE is 'Debit', it's an expense. If 'Credit', it's income/refund.");
  parts.push("- Prefer specific categories (e.g., 'Groceries' vs 'Food' when supermarket-like).");
  parts.push("- Set isRecurring to 'Yes' only if it clearly repeats (e.g., rent, subscriptions). Otherwise 'No'.");
  parts.push("- Confidence must be a number between 0 and 1.");
  parts.push("- If unsure, use 'Other' with lower confidence.");
  return parts.join("\n");
}

function buildUserPrompt_(items) {
  var parts = [];
  parts.push("Classify the following transactions. For each, respond as a json object with:");
  parts.push("{\"id\": string, \"category\": string, \"subcategory\": string, \"vendor\": string, \"isRecurring\": \"Yes\"|\"No\", \"confidence\": number}");
  parts.push("Respond as a json array only.");
  parts.push("");
  parts.push("Examples (not exhaustive):");
  parts.push("- Food: Groceries, Dining Out, Coffee, Snacks");
  parts.push("- Transportation: Ride-hailing, Fuel, Public Transport, Parking");
  parts.push("- Entertainment: Streaming, Movies, Night Out");
  parts.push("- Housing: Rent, HOA, Maintenance");
  parts.push("- Utilities: Electricity, Water, Gas, Internet, Phone");
  parts.push("- Income: Salary, Bonus, Refund");
  parts.push("");
  parts.push("Transactions:");
  parts.push(JSON.stringify(items, null, 2));
  return parts.join("\n");
}

/* ------------- Llamada a OpenAI con retries ------------- */

function callOpenAI_(apiKey, messages, opts) {
  opts = opts || {};
  var jsonMode = !!opts.jsonMode;

  var payload = {
    model: CONFIG.MODEL,
    messages: messages,
    temperature: 0.0
  };
  if (jsonMode) {
    payload.response_format = { type: "json_object" };
  }

  var options = {
    method: "post",
    contentType: "application/json",
    muteHttpExceptions: true,
    payload: JSON.stringify(payload),
    headers: { Authorization: "Bearer " + apiKey }
  };

  var lastErrTxt = "";
  for (var attempt = 0; attempt < CONFIG.MAX_RETRIES; attempt++) {
    var resp = UrlFetchApp.fetch(CONFIG.OPENAI_URL, options);
    var code = resp.getResponseCode();
    var body = resp.getContentText();

    if (code >= 200 && code < 300) {
      return JSON.parse(body);
    }

    lastErrTxt = "HTTP " + code + " - " + body;

    if (code === 429 || (code >= 500 && code < 600)) {
      var backoff = CONFIG.BACKOFF_MS * Math.pow(2, attempt);
      Utilities.sleep(backoff);
      continue;
    } else {
      break;
    }
  }

  throw new Error("OpenAI API error: " + lastErrTxt);
}

/* ------------- JSON parsing ------------- */

function parseJsonBlock_(txt) {
  if (!txt) return [];
  var jsonText = txt;

  var fence = txt.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fence) jsonText = fence[1];

  try {
    var data = JSON.parse(jsonText);
    if (data && !(data instanceof Array) && data.items && (data.items instanceof Array)) data = data.items;
    if (data instanceof Array) return data;
    return [data];
  } catch (e) {
    var arrMatch = txt.match(/\[[\s\S]*\]/);
    if (arrMatch) {
      try { return JSON.parse(arrMatch[0]); } catch (e2) {}
    }
    throw e;
  }
}

/* ------------- Heurística de respaldo ------------- */

function heuristicBatch_(items, categoryList, keywordMap) {
  return items.map(function(it){
    var desc = (it.description || "").toLowerCase();
    var category = "";

    for (var kw in keywordMap) {
      if (!kw) continue;
      if (desc.indexOf(kw) !== -1) { category = keywordMap[kw]; break; }
    }

    if (!category) {
      if (/(uber|cabify|didi|subte|metro|train|taxi|fuel|shell|ypf|nafta)/.test(desc)) category = "Transportation";
      else if (/(netflix|spotify|hbo|disney|youtube premium|openai)/.test(desc)) category = "Subscriptions";
      else if (/(carrefour|coto|jumbo|dia|walmart|kroger|aldi|mercado)/.test(desc)) category = "Groceries";
      else if (/(cafe|coffee|starbucks|latte|bakery|mcdonald|sushi|restaurant|bar|nespresso)/.test(desc)) category = "Dining Out";
      else if (/(rent|alquiler)/.test(desc)) category = "Housing";
      else if (/(electric|edesur|edenor|water|aysa|gas|internet|fibra|phone|telecom|fibertel|personal|claro|movistar)/.test(desc)) category = "Utilities";
      else if (/(gym|health|pharmacy|farmacia|osde|swiss|medic)/.test(desc)) category = "Health";
      else if (/(salary|sueldo|payroll|refund)/.test(desc) || it.type === "Credit") category = "Income";
      else category = "Other";
    }

    var isRecurring = /(netflix|spotify|hbo|disney|internet|phone|fibra|openai|rent|alquiler|gym|osde)/.test(desc) ? "Yes" : "No";

    return {
      id: it.id,
      category: category,
      subcategory: "",
      vendor: guessVendor_(it.description),
      isRecurring: isRecurring,
      confidence: 0.5
    };
  });
}

function guessVendor_(desc) {
  if (!desc) return "";
  var m = desc.match(/[A-Za-zÁÉÍÓÚÜÑáéíóúüñ][A-Za-z0-9&\-\.' ]{2,}/);
  return m ? m[0].trim().slice(0, 40) : "";
}

/* ------------- Helpers ------------- */

function getSheet_(name) {
  var s = SpreadsheetApp.getActive().getSheetByName(name);
  if (!s) throw new Error("Sheet not found: " + name);
  return s;
}

function toIso_(v) {
  try {
    if (!v) return "";
    var d = new Date(v);
    if (isNaN(d.getTime())) return "";
    var yyyy = d.getFullYear();
    var mm = ("0" + (d.getMonth() + 1)).slice(-2);
    var dd = ("0" + d.getDate()).slice(-2);
    return yyyy + "-" + mm + "-" + dd;
  } catch (e) { return ""; }
}

function getCategoryList_() {
  try {
    var sheet = getSheet_(CONFIG.SHEET.CATEGORIES);
    var vals = sheet.getRange(CONFIG.CATEGORIES_RANGE).getValues().reduce(function(acc, row){
      var v = row[0];
      if (v && String(v).trim() !== "") acc.push(String(v).trim());
      return acc;
    }, []);
    var seen = {};
    var unique = [];
    for (var i = 0; i < vals.length; i++) {
      var x = vals[i];
      if (!seen[x]) { seen[x] = true; unique.push(x); }
    }
    return unique.length ? unique : DEFAULT_CATEGORIES;
  } catch (e) {
    return DEFAULT_CATEGORIES;
  }
}

function getKeywordMap_() {
  var map = {};
  try {
    var sheet = getSheet_(CONFIG.SHEET.CATEGORIES);
    var vals = sheet.getRange(CONFIG.KEYWORDS_RANGE).getValues();
    for (var i = 0; i < vals.length; i++) {
      var kw = (vals[i][0] || "").toString().trim().toLowerCase();
      var cat = (vals[i][1] || "").toString().trim();
      if (kw && cat) map[kw] = cat;
    }
  } catch (e) {}
  return map;
}

function headerMap_(sheet) {
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  var idx = {};
  for (var i = 0; i < headers.length; i++) {
    var key = (headers[i] || "").toString().trim().toLowerCase();
    if (key) idx[key] = i + 1;
  }
  return idx;
}

function classifyUsingHeaderMap_(sheet, map) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var lastCol = sheet.getLastColumn();
  var values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  var out = [];
  var descCol = map["description"] || CONFIG.COLS.DESCRIPTION;
  var catCol  = map["category ai"] || CONFIG.COLS.CATEGORY;
  var dateCol = map["date"] || CONFIG.COLS.DATE;
  var amtCol  = map["amount"] || CONFIG.COLS.AMOUNT;
  var typeCol = map["type"] || CONFIG.COLS.TYPE;
  var accCol  = map["account"] || 5;
  var curCol  = map["currency"] || 6;

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var desc = (row[descCol - 1] || "").toString().trim();
    var cat  = (row[catCol  - 1] || "").toString().trim();
    if (!desc || cat) continue;

    var item = {
      id: String(i + 2),
      date: toIso_(row[dateCol - 1]),
      description: desc,
      amount: Number(row[amtCol - 1]) || 0,
      type: (row[typeCol - 1] || "").toString(),
      account: (row[accCol - 1] || "").toString(),
      currency: (row[curCol - 1] || "").toString()
    };
    out.push({ rowIndex: i + 2, item: item });
  }
  return out;
}

function buildEntriesUsingHeaderMap_(sheet, map, startRow, numRows) {
  var lastCol = sheet.getLastColumn();
  var values = sheet.getRange(startRow, 1, numRows, lastCol).getValues();

  var out = [];
  var descCol = map["description"] || CONFIG.COLS.DESCRIPTION;
  var dateCol = map["date"] || CONFIG.COLS.DATE;
  var amtCol  = map["amount"] || CONFIG.COLS.AMOUNT;
  var typeCol = map["type"] || CONFIG.COLS.TYPE;
  var accCol  = map["account"] || 5;
  var curCol  = map["currency"] || 6;

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var desc = (row[descCol - 1] || "").toString().trim();
    if (!desc) continue;

    var item = {
      id: String(startRow + i),
      date: toIso_(row[dateCol - 1]),
      description: desc,
      amount: Number(row[amtCol - 1]) || 0,
      type: (row[typeCol - 1] || "").toString(),
      account: (row[accCol - 1] || "").toString(),
      currency: (row[curCol - 1] || "").toString()
    };
    out.push({ rowIndex: startRow + i, item: item });
  }
  return out;
}
