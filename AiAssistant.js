// ============================================================
// 🤖 AI 表單指揮官 (Sidebar Copilot) 後端模組
// 支援 Google Gemini API (預設) 與 OpenAI 相容 API
// 所有設定變更均採「AI 提案 + 使用者預覽確認」機制，避免誤改資料
// ============================================================

const AI_VALID_QUESTION_TYPES_ = [
  "簡答",
  "段落",
  "單選",
  "多選",
  "單選(金額)",
  "單選(折扣)",
  "多選(金額)",
  "總計"
];

const AI_DEFAULT_GEMINI_MODEL_ = "gemini-4-hydrogen";

// 公用 AI 中繼站網址（填入獨立部署的 proxy/AiProxy.gs Web App URL）
// 公開模板完全不含 API Key：使用者未填個人金鑰時自動走此中繼站，填了個人金鑰則改走直連
const AI_PUBLIC_PROXY_URL_ = "https://script.google.com/macros/s/AKfycbwxhl0jam-F88Dxn4w1jf7FFwbIi8iPj1AGvxKv4hpj9BKSv-XRg8-mAG7loXmn7mLk/exec";

const AI_PROP_KEYS_ = {
  PROVIDER: "AI_COPILOT_PROVIDER",
  API_KEY: "AI_COPILOT_API_KEY",
  MODEL: "AI_COPILOT_MODEL",
  BASE_URL: "AI_COPILOT_BASE_URL"
};

/**
 * 取得公用 AI 中繼站網址（優先取 ScriptProperties，其次取 AI_PUBLIC_PROXY_URL_）
 */
function getPublicProxyUrl_() {
  try {
    const propUrl = PropertiesService.getScriptProperties().getProperty("AI_PUBLIC_PROXY_URL");
    if (propUrl && String(propUrl).trim()) {
      return String(propUrl).trim();
    }
  } catch (e) {}
  return String(AI_PUBLIC_PROXY_URL_ || "").trim();
}

/**
 * 解析目前實際生效的連線模式：
 * 1. 使用者有填個人 API Key -> direct（直連 Gemini / OpenAI）
 * 2. 未填個人 Key 且為 Gemini 且已設定中繼站網址 -> proxy（透過私人中繼站，不外洩金鑰）
 * 3. 皆無 -> none（提示使用者填寫個人 API Key）
 */
function resolveAiConnection_(provider) {
  const userKey = (PropertiesService.getUserProperties().getProperty(AI_PROP_KEYS_.API_KEY) || "").trim();
  if (userKey) {
    return { mode: "direct", apiKey: userKey, proxyUrl: "", source: "user" };
  }
  if (provider !== "openai") {
    const proxyUrl = getPublicProxyUrl_();
    if (proxyUrl) {
      return { mode: "proxy", apiKey: "", proxyUrl: proxyUrl, source: "public_proxy" };
    }
  }
  return { mode: "none", apiKey: "", proxyUrl: "", source: "none" };
}

/**
 * 正規化 Gemini 模型名稱（自動將已停用的 gemini-2.5-* 升級為目前免費可用的 gemini-4-hydrogen）
 */
function normalizeGeminiModel_(model) {
  const m = String(model || "").trim();
  if (!m || /^gemini-(1\.5|2\.0|2\.5)-/i.test(m)) {
    return AI_DEFAULT_GEMINI_MODEL_;
  }
  return m;
}

/**
 * 開啟試算表右側 AI 建表助理側邊欄
 */
function openAiSidebar() {
  const html = HtmlService.createHtmlOutputFromFile("AiSidebar")
    .setTitle("🤖 AI 表單指揮官");
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * 讀取目前使用者的 AI API 設定（存在 UserProperties，分享試算表時不會外洩金鑰）
 */
function getAiSettings() {
  const props = PropertiesService.getUserProperties();
  const provider = props.getProperty(AI_PROP_KEYS_.PROVIDER) || "gemini";
  const conn = resolveAiConnection_(provider);
  const rawModel = props.getProperty(AI_PROP_KEYS_.MODEL) || "";
  const model = provider === "openai"
    ? (rawModel || "gpt-4o-mini")
    : normalizeGeminiModel_(rawModel);
  const baseUrl = props.getProperty(AI_PROP_KEYS_.BASE_URL) || "https://api.openai.com/v1";

  let apiKeyHint = "";
  if (conn.source === "user") {
    const k = conn.apiKey;
    apiKeyHint = k.length >= 8 ? (k.slice(0, 4) + "••••" + k.slice(-4)) : "已設定個人金鑰";
  } else if (conn.source === "public_proxy") {
    apiKeyHint = "公用免費額度（中繼站）";
  }

  return {
    provider: provider,
    hasApiKey: conn.mode !== "none",
    hasPersonalKey: conn.source === "user",
    hasPublicProxy: !!getPublicProxyUrl_(),
    keySource: conn.source,
    apiKeyHint: apiKeyHint,
    model: model,
    baseUrl: baseUrl
  };
}

/**
 * 儲存目前使用者的 AI API 設定
 */
function saveAiSettings(settings) {
  if (!settings || typeof settings !== "object") {
    return { success: false, message: "設定格式錯誤" };
  }

  const props = PropertiesService.getUserProperties();
  const provider = settings.provider === "openai" ? "openai" : "gemini";
  const model = provider === "openai"
    ? (String(settings.model || "").trim() || "gpt-4o-mini")
    : normalizeGeminiModel_(settings.model);
  const baseUrl = String(settings.baseUrl || "").trim().replace(/\/+$/, "") || "https://api.openai.com/v1";

  props.setProperty(AI_PROP_KEYS_.PROVIDER, provider);
  props.setProperty(AI_PROP_KEYS_.MODEL, model);
  props.setProperty(AI_PROP_KEYS_.BASE_URL, baseUrl);

  const newKey = String(settings.apiKey || "").trim();
  if (newKey) {
    props.setProperty(AI_PROP_KEYS_.API_KEY, newKey);
  } else if (settings.clearApiKey === true) {
    props.deleteProperty(AI_PROP_KEYS_.API_KEY);
  }

  const updated = getAiSettings();
  const msg = settings.clearApiKey === true
    ? (updated.hasPublicProxy ? "✅ 已清除個人金鑰，改用公用免費額度。" : "✅ 已清除個人金鑰。")
    : "✅ AI 設定已儲存（個人金鑰僅存於您的 Google 帳號，分享試算表時不會外洩）。";

  return {
    success: true,
    message: msg,
    settings: updated
  };
}

/**
 * 掃描目前試算表進度與健康狀態，供側邊欄進度條與 AI Context 使用
 */
function getAiWorkspaceState() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const docName = ss.getName().trim();
  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd HH:mm");
  const ignoreSheets = ["表單回復", "原始名單", "導師名單", "📜 使用說明"];

  // 1. 檢查原始名單
  const rawSheet = ss.getSheetByName("原始名單");
  const rawInfo = {
    exists: !!rawSheet,
    studentCount: 0,
    classCount: 0,
    headers: [],
    hasIdInColC: false,
    warning: ""
  };

  if (rawSheet && rawSheet.getLastRow() >= 1 && rawSheet.getLastColumn() >= 1) {
    const rawData = rawSheet.getDataRange().getValues();
    rawInfo.headers = rawData[0].map(h => String(h || "").trim());
    const colCHeader = rawInfo.headers[2] || "";
    rawInfo.hasIdInColC = colCHeader.indexOf("學號") !== -1;

    const classSet = new Set();
    for (let i = 1; i < rawData.length; i++) {
      const cls = String(rawData[i][0] || "").trim();
      const name = String(rawData[i][3] || "").trim();
      const sid = String(rawData[i][2] || "").trim();
      if (cls || name || sid) {
        rawInfo.studentCount++;
        if (cls) classSet.add(cls);
      }
    }
    rawInfo.classCount = classSet.size;

    if (rawInfo.studentCount === 0) {
      rawInfo.warning = "原始名單目前只有表頭，尚未貼入學生資料（第 2 列起）。";
    } else if (!rawInfo.hasIdInColC) {
      rawInfo.warning = `原始名單 C 欄表頭目前為「${colCHeader || "空白"}」，系統預設以 C 欄作為「學號」驗證欄位，請確認格式。`;
    }
  } else {
    rawInfo.warning = "尚未建立『原始名單』分頁。";
  }

  // 2. 檢查導師名單
  const teacherSheet = ss.getSheetByName("導師名單");
  const teacherInfo = {
    exists: !!teacherSheet,
    teacherCount: 0,
    missingEmailCount: 0,
    warning: ""
  };

  if (teacherSheet && teacherSheet.getLastRow() >= 2 && teacherSheet.getLastColumn() >= 1) {
    const tData = teacherSheet.getDataRange().getValues();
    for (let i = 1; i < tData.length; i++) {
      const cls = String(tData[i][0] || "").trim();
      const email = String(tData[i][2] || "").trim();
      if (!cls) continue;
      teacherInfo.teacherCount++;
      if (!email) teacherInfo.missingEmailCount++;
    }
    if (teacherInfo.missingEmailCount > 0) {
      teacherInfo.warning = `有 ${teacherInfo.missingEmailCount} 位導師尚未填寫 Email。`;
    }
  } else if (teacherSheet) {
    teacherInfo.warning = "導師名單尚未填寫資料（第 2 列起）。";
  } else {
    teacherInfo.warning = "尚未建立『導師名單』分頁。";
  }

  // 3. 檢查表單設定與報名筆數
  const config = getFormAdminConfig();
  const respSheet = ss.getSheetByName("表單回復");
  let responseCount = 0;
  if (respSheet && respSheet.getLastRow() >= 5) {
    const ids = respSheet.getRange(5, 1, respSheet.getLastRow() - 4, 4).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || "").trim() || String(ids[i][2] || "").trim() || String(ids[i][3] || "").trim()) {
        responseCount++;
      }
    }
  }

  const formInfo = {
    exists: !!config,
    description: (config && config.description) || "",
    startTime: (config && config.startTime) || "",
    endTime: (config && config.endTime) || "",
    questions: (config && config.questions) || [],
    responseCount: responseCount
  };

  // 4. 檢查班級分頁與已匯出導師表
  const classSheetNames = ss.getSheets()
    .map(s => s.getName())
    .filter(name => ignoreSheets.indexOf(name) === -1);

  const exportedMap = getExportedSheetsMap_();
  const exportedCount = Object.keys(exportedMap).length;

  return {
    docName: docName,
    currentTime: nowStr,
    rawSheet: rawInfo,
    teacherSheet: teacherInfo,
    formConfig: formInfo,
    classSheets: {
      count: classSheetNames.length,
      names: classSheetNames.slice(0, 30)
    },
    exportedCount: exportedCount,
    settings: getAiSettings()
  };
}

/**
 * 輔助工具：建立空白的「原始名單」、「導師名單」、「表單回復」範本分頁（不覆蓋已有資料）
 */
function createTemplateSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const created = [];

  if (!ss.getSheetByName("原始名單")) {
    const s = ss.insertSheet("原始名單");
    s.getRange(1, 1, 1, 4).setValues([["班級", "座號", "學號", "姓名"]])
      .setFontWeight("bold").setBackground("#e8f0fe");
    created.push("原始名單");
  }

  if (!ss.getSheetByName("導師名單")) {
    const s = ss.insertSheet("導師名單");
    s.getRange(1, 1, 1, 3).setValues([["班級", "導師", "Email"]])
      .setFontWeight("bold").setBackground("#e8f0fe");
    created.push("導師名單");
  }

  if (!ss.getSheetByName("表單回復")) {
    const s = ss.insertSheet("表單回復");
    s.getRange(4, 1, 1, 5).setValues([["班級", "座號", "學號", "姓名", "時間"]])
      .setFontWeight("bold").setBackground("#f1f3f4");
    created.push("表單回復");
  }

  if (created.length === 0) {
    return { success: true, message: "ℹ️『原始名單』、『導師名單』與『表單回復』分頁皆已存在，未做變動。" };
  }
  return { success: true, message: `✅ 已自動建立範本分頁：${created.join("、")}（已填入標準表頭，請貼上名單資料）。` };
}

/**
 * 建構提供給 AI 的系統提示詞（含系統規則與即時試算表狀態）
 */
function buildAiSystemPrompt_(state) {
  const stateSummary = {
    docName: state.docName,
    currentTimeAsiaTaipei: state.currentTime,
    rawSheet: state.rawSheet,
    teacherSheet: state.teacherSheet,
    formConfig: state.formConfig,
    classSheetCount: state.classSheets.count,
    exportedTeacherSheetsCount: state.exportedCount
  };

  return [
    "你是「校園快速表單系統 (GAS Quick Form)」內建的 AI 表單指揮官（使用繁體中文回答）。",
    "你的任務是協助學校行政人員或老師，透過對話快速完成表單設計、修改題目、檢查名單缺漏，並引導完成整個報名與收據流程。",
    "",
    "【系統規則（請嚴格遵守）】",
    "1. 支援的 8 種題型（type 必須完全一致）：",
    "   - 簡答：單行文字輸入，options 留空字串 \"\"",
    "   - 段落：多行文字輸入，options 留空字串 \"\"",
    "   - 單選：選項以半形英文逗號分隔，如 \"葷食, 素食\"",
    "   - 多選：選項以半形英文逗號分隔，如 \"項目A, 項目B\"",
    "   - 單選(金額)：每個選項必須含半形括號金額，如 \"排骨飯(100), 雞腿飯(110), 不訂購(0)\"",
    "   - 單選(折扣)：必須「緊接在」單選(金額) 題目之後，選項含半形括號百分比，如 \"低收入戶半價(50%), 中低收8折(80%), 一般生原價(100%)\"",
    "   - 多選(金額)：每個選項必須含半形括號金額，如 \"加購飲料(20), 加購水果(30)\"",
    "   - 總計：自動計算金額的保留欄位，title 必須包含「總計」或「金額」（例如 \"應繳總計\"），options 留空字串 \"\"。只要表單中有任何含金額的題目，務必在最後加上一題 type=\"總計\"。",
    "2. 時間格式：startTime 與 endTime 若有設定，必須使用 \"yyyy-MM-ddTHH:mm\"（24 小時制，台北時間，參考 currentTimeAsiaTaipei 推算年份與日期）；若使用者沒指定時間，保留原本設定或留空字串 \"\"。",
    "3. 修改既有表單時：若使用者只說「把雞腿飯改成 120 元」或「加一題備註」，請以目前的 formConfig 為基礎進行局部修改，不要無故刪掉其他既有的題目或時間。",
    "4. 步驟與 QA 知識：",
    "   - 步驟 0：清空舊活動資料（CONFIRM_CLEAR_ALL，高風險）",
    "   - 步驟 1：準備「原始名單」（A欄班級、B欄起基本資料、C欄必須是學號）與「導師名單」（A欄班級、B欄導師、C欄Email）",
    "   - 步驟 2：設定題目、說明與開放/截止時間（UPDATE_FORM_CONFIG）",
    "   - 步驟 3：建立各班分頁與底部 SUM 公式（INIT_CLASS_SHEETS）",
    "   - 步驟 4：部署為 Web App 取得學生填報連結（Google 安全限制無法由程式自動部署，可用 SHOW_DEPLOY_GUIDE 顯示教學；若只是改題目或換新活動，原有部署連結可直接沿用，不需重新部署）",
    "   - 步驟 5：匯出各班獨立試算表並 Email 寄給導師（CONFIRM_EXPORT_EMAIL，高風險；之後學生報名或修改都會自動同步至同一份連結）",
    "   - 步驟 6：班級收據批次列印（OPEN_RECEIPT，支援上傳電子單位印章）",
    "",
    "【目前試算表即時狀態】",
    JSON.stringify(stateSummary, null, 2),
    "",
    "【輸出格式要求（必須為純 JSON 物件，不可夾雜 Markdown 圍欄以外的文字）】",
    "{",
    "  \"reply\": \"給使用者的回覆（繁體中文、清楚友善，若有缺漏步驟可順便提醒）\",",
    "  \"proposedAction\": {",
    "    \"type\": \"NONE | UPDATE_FORM_CONFIG | INIT_CLASS_SHEETS | CREATE_TEMPLATE_SHEETS | OPEN_ADMIN | OPEN_RECEIPT | SHOW_DEPLOY_GUIDE | SYNC_EXPORTED_SHEETS | CONFIRM_CLEAR_ALL | CONFIRM_EXPORT_EMAIL\",",
    "    \"title\": \"按鈕卡片的簡短標題（若 type 為 NONE 則留空）\",",
    "    \"summary\": \"說明按下確認後會做什麼事（若 type 為 NONE 則留空）\",",
    "    \"riskLevel\": \"safe | warning | danger\",",
    "    \"payload\": {",
    "      \"description\": \"僅在 UPDATE_FORM_CONFIG 時提供\",",
    "      \"startTime\": \"yyyy-MM-ddTHH:mm 或空字串\",",
    "      \"endTime\": \"yyyy-MM-ddTHH:mm 或空字串\",",
    "      \"questions\": [",
    "        { \"title\": \"題目名稱\", \"type\": \"8種合法題型之一\", \"options\": \"選項字串或空字串\" }",
    "      ]",
    "    }",
    "  }",
    "}",
    "",
    "【風險等級規則】",
    "- CONFIRM_CLEAR_ALL、CONFIRM_EXPORT_EMAIL：riskLevel 必須為 \"danger\"。",
    "- UPDATE_FORM_CONFIG、INIT_CLASS_SHEETS：若目前已有報名紀錄（responseCount > 0），riskLevel 請設為 \"warning\" 並在 summary 提醒；否則為 \"safe\"。",
    "- 僅回答問題、檢查狀態時，proposedAction.type 請設為 \"NONE\"。"
  ].join("\n");
}

/**
 * 驗證並正規化 AI 產出的 proposedAction，避免格式錯誤寫壞試算表
 */
function validateAndNormalizeProposedAction_(rawAction) {
  const fallback = { type: "NONE", title: "", summary: "", riskLevel: "safe", payload: null };
  if (!rawAction || typeof rawAction !== "object") return fallback;

  const allowedTypes = [
    "NONE",
    "UPDATE_FORM_CONFIG",
    "INIT_CLASS_SHEETS",
    "CREATE_TEMPLATE_SHEETS",
    "OPEN_ADMIN",
    "OPEN_RECEIPT",
    "SHOW_DEPLOY_GUIDE",
    "SYNC_EXPORTED_SHEETS",
    "CONFIRM_CLEAR_ALL",
    "CONFIRM_EXPORT_EMAIL"
  ];

  const type = String(rawAction.type || "NONE").trim().toUpperCase();
  if (allowedTypes.indexOf(type) === -1 || type === "NONE") {
    return fallback;
  }

  let riskLevel = String(rawAction.riskLevel || "safe").toLowerCase();
  if (["safe", "warning", "danger"].indexOf(riskLevel) === -1) {
    riskLevel = "safe";
  }
  if (type === "CONFIRM_CLEAR_ALL" || type === "CONFIRM_EXPORT_EMAIL") {
    riskLevel = "danger";
  }

  const normalized = {
    type: type,
    title: String(rawAction.title || type).trim(),
    summary: String(rawAction.summary || "").trim(),
    riskLevel: riskLevel,
    payload: null
  };

  if (type === "UPDATE_FORM_CONFIG") {
    const p = rawAction.payload && typeof rawAction.payload === "object" ? rawAction.payload : {};
    const rawQuestions = Array.isArray(p.questions) ? p.questions : [];
    const cleanQuestions = [];

    rawQuestions.forEach(q => {
      if (!q || typeof q !== "object") return;
      const title = String(q.title || "").trim();
      if (!title) return;

      let qType = String(q.type || "簡答").trim()
        .replace(/（/g, "(")
        .replace(/）/g, ")");
      if (AI_VALID_QUESTION_TYPES_.indexOf(qType) === -1) {
        qType = "簡答";
      }

      let options = "";
      if (qType !== "簡答" && qType !== "段落" && qType !== "總計") {
        options = String(q.options || "")
          .replace(/，/g, ", ")
          .replace(/、/g, ", ")
          .replace(/（/g, "(")
          .replace(/）/g, ")")
          .replace(/％/g, "%")
          .split(",")
          .map(s => s.trim())
          .filter(Boolean)
          .join(", ");
      }

      cleanQuestions.push({
        title: title,
        type: qType,
        options: options
      });
    });

    const normalizeTime = function(val) {
      const s = String(val || "").trim().replace(" ", "T");
      return /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(s) ? s : "";
    };

    normalized.payload = {
      description: String(p.description || "").trim(),
      startTime: normalizeTime(p.startTime),
      endTime: normalizeTime(p.endTime),
      questions: cleanQuestions
    };
  }

  return normalized;
}

/**
 * 從模型回應文字中安全解析 JSON
 */
function parseAiJsonResponse_(text) {
  const cleaned = String(text || "").trim()
    .replace(/^```json\s*/i, "")
    .replace(/^```\s*/i, "")
    .replace(/\s*```$/i, "")
    .trim();

  try {
    return JSON.parse(cleaned);
  } catch (e) {
    const startIdx = cleaned.indexOf("{");
    const endIdx = cleaned.lastIndexOf("}");
    if (startIdx !== -1 && endIdx > startIdx) {
      try {
        return JSON.parse(cleaned.slice(startIdx, endIdx + 1));
      } catch (e2) {}
    }
    return {
      reply: cleaned || "（AI 回傳了空白內容，請再試一次）",
      proposedAction: { type: "NONE" }
    };
  }
}

/**
 * 呼叫 Google Gemini REST API
 */
function callGeminiApi_(apiKey, model, systemPrompt, history, userMessage) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;

  const contents = [];
  (history || []).slice(-10).forEach(turn => {
    if (!turn || !turn.content) return;
    contents.push({
      role: turn.role === "assistant" ? "model" : "user",
      parts: [{ text: String(turn.content) }]
    });
  });
  contents.push({
    role: "user",
    parts: [{ text: String(userMessage) }]
  });

  const requestBody = {
    system_instruction: {
      parts: [{ text: systemPrompt }]
    },
    contents: contents,
    generationConfig: {
      temperature: 0.2,
      responseMimeType: "application/json"
    }
  };

  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const bodyText = res.getContentText();
  if (code < 200 || code >= 300) {
    let errMsg = `HTTP ${code}`;
    try {
      const errJson = JSON.parse(bodyText);
      if (errJson.error && errJson.error.message) errMsg = errJson.error.message;
    } catch (e) {}
    throw new Error(`Gemini API 呼叫失敗：${errMsg}`);
  }

  const data = JSON.parse(bodyText);
  const candidate = data.candidates && data.candidates[0];
  const parts = (candidate && candidate.content && candidate.content.parts) || [];
  const textPart = parts.find(p => p && !p.thought && typeof p.text === "string") || parts.find(p => p && typeof p.text === "string");
  const partText = textPart && textPart.text;
  if (!partText) {
    throw new Error("Gemini API 未回傳文字內容，請確認模型名稱或稍後再試。");
  }
  return partText;
}

/**
 * 呼叫 OpenAI 相容 REST API（支援 OpenAI / OpenRouter / Groq 等）
 */
function callOpenAiCompatibleApi_(apiKey, model, baseUrl, systemPrompt, history, userMessage) {
  const url = `${baseUrl.replace(/\/+$/, "")}/chat/completions`;

  const messages = [{ role: "system", content: systemPrompt }];
  (history || []).slice(-10).forEach(turn => {
    if (!turn || !turn.content) return;
    messages.push({
      role: turn.role === "assistant" ? "assistant" : "user",
      content: String(turn.content)
    });
  });
  messages.push({ role: "user", content: String(userMessage) });

  const requestBody = {
    model: model,
    temperature: 0.2,
    response_format: { type: "json_object" },
    messages: messages
  };

  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + apiKey
    },
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const bodyText = res.getContentText();
  if (code < 200 || code >= 300) {
    let errMsg = `HTTP ${code}`;
    try {
      const errJson = JSON.parse(bodyText);
      if (errJson.error && errJson.error.message) errMsg = errJson.error.message;
    } catch (e) {}
    throw new Error(`API 呼叫失敗：${errMsg}`);
  }

  const data = JSON.parse(bodyText);
  const text = data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content;
  if (!text) {
    throw new Error("AI API 未回傳文字內容，請稍後再試。");
  }
  return text;
}

/**
 * 呼叫私人 AI 中繼站（不須在公開模板內存放 API Key）
 */
function callAiProxyApi_(proxyUrl, model, systemPrompt, history, userMessage) {
  const res = UrlFetchApp.fetch(proxyUrl, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({
      appTag: "GAS_QUICK_FORM",
      model: model,
      systemPrompt: systemPrompt,
      history: (history || []).slice(-10),
      userMessage: String(userMessage)
    }),
    muteHttpExceptions: true,
    followRedirects: true
  });

  const code = res.getResponseCode();
  const bodyText = res.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error(`AI 中繼站連線失敗（HTTP ${code}），您可在右上角「⚙️ API」改填自己的免費 Gemini 金鑰。`);
  }

  let data = null;
  try {
    data = JSON.parse(bodyText);
  } catch (e) {
    throw new Error("AI 中繼站回傳格式異常，請確認中繼站是否已部署為「所有人」可存取。");
  }

  if (!data || !data.success || !data.text) {
    const err = new Error((data && data.error) || "AI 中繼站未回傳內容，請稍後再試。");
    err.needApiKey = !!(data && data.quotaExceeded);
    throw err;
  }
  return data.text;
}

/**
 * 側邊欄主入口：發送對話訊息給 AI，取得回覆與建議操作卡片
 */
function askAiAssistant(userMessage, history) {
  const msg = String(userMessage || "").trim();
  if (!msg) {
    return { success: false, error: "請輸入您的需求或問題。" };
  }

  const props = PropertiesService.getUserProperties();
  const provider = props.getProperty(AI_PROP_KEYS_.PROVIDER) || "gemini";
  const conn = resolveAiConnection_(provider);
  if (conn.mode === "none") {
    return {
      success: false,
      needApiKey: true,
      error: "尚未設定 AI API Key！請先點擊右上角「⚙️ API」輸入您的 Gemini（或 OpenAI）金鑰。"
    };
  }

  const rawModel = props.getProperty(AI_PROP_KEYS_.MODEL) || "";
  const model = provider === "openai"
    ? (rawModel || "gpt-4o-mini")
    : normalizeGeminiModel_(rawModel);
  const baseUrl = props.getProperty(AI_PROP_KEYS_.BASE_URL) || "https://api.openai.com/v1";

  try {
    const state = getAiWorkspaceState();
    const systemPrompt = buildAiSystemPrompt_(state);

    let rawText = "";
    if (conn.mode === "proxy") {
      rawText = callAiProxyApi_(conn.proxyUrl, model, systemPrompt, history, msg);
    } else if (provider === "openai") {
      rawText = callOpenAiCompatibleApi_(conn.apiKey, model, baseUrl, systemPrompt, history, msg);
    } else {
      rawText = callGeminiApi_(conn.apiKey, model, systemPrompt, history, msg);
    }

    const parsed = parseAiJsonResponse_(rawText);
    const proposedAction = validateAndNormalizeProposedAction_(parsed.proposedAction);

    return {
      success: true,
      reply: String(parsed.reply || "已完成分析。"),
      proposedAction: proposedAction,
      workspaceState: state
    };
  } catch (err) {
    return {
      success: false,
      needApiKey: !!(err && err.needApiKey),
      error: err.message || String(err)
    };
  }
}

/**
 * 執行使用者在側邊欄「確認套用」的操作
 */
function executeAiAction(action) {
  const normalized = validateAndNormalizeProposedAction_(action);
  if (normalized.type === "NONE") {
    return { success: false, message: "無可執行的操作。", workspaceState: getAiWorkspaceState() };
  }

  try {
    let result = { success: true, message: "✅ 操作已完成。" };

    switch (normalized.type) {
      case "UPDATE_FORM_CONFIG":
        if (!normalized.payload || !normalized.payload.questions || normalized.payload.questions.length === 0) {
          return { success: false, message: "❌ 題目清單為空，未寫入試算表。", workspaceState: getAiWorkspaceState() };
        }
        result = saveFormAdminConfig(normalized.payload, true);
        break;

      case "INIT_CLASS_SHEETS":
        result = initClassSheets(true);
        break;

      case "CREATE_TEMPLATE_SHEETS":
        result = createTemplateSheets_();
        break;

      case "OPEN_ADMIN":
        openAdminDialog();
        result = { success: true, message: "✅ 已開啟「設定題目與活動時間」視窗。" };
        break;

      case "OPEN_RECEIPT":
        openReceiptDialog();
        result = { success: true, message: "✅ 已開啟「班級收據批次列印」視窗。" };
        break;

      case "SHOW_DEPLOY_GUIDE":
        showStep4Instruction();
        result = { success: true, message: "✅ 已顯示 Web App 部署步驟說明。" };
        break;

      case "SYNC_EXPORTED_SHEETS": {
        const syncStats = syncAllExportedClassSheets_(false);
        if (syncStats.updated === 0 && syncStats.skipped === 0) {
          result = { success: false, message: "ℹ️ 目前尚未匯出任何導師獨立試算表。" };
        } else {
          result = {
            success: true,
            message: `✅ 導師試算表同步完成！已更新 ${syncStats.updated} 班${syncStats.skipped > 0 ? `（略過 ${syncStats.skipped} 班）` : ""}。`
          };
        }
        break;
      }

      case "CONFIRM_CLEAR_ALL":
        clearAllData();
        result = { success: true, message: "ℹ️ 已觸發清空確認視窗（請依畫面提示完成確認）。" };
        break;

      case "CONFIRM_EXPORT_EMAIL":
        exportAndEmailSheets();
        result = { success: true, message: "ℹ️ 已觸發匯出與寄信確認視窗（請依畫面提示完成確認）。" };
        break;

      default:
        result = { success: false, message: `不支援的操作類型：${normalized.type}` };
    }

    return {
      success: !!(result && result.success),
      message: (result && result.message) || "✅ 執行完成。",
      workspaceState: getAiWorkspaceState()
    };
  } catch (err) {
    return {
      success: false,
      message: "❌ 執行失敗：" + (err.message || String(err)),
      workspaceState: getAiWorkspaceState()
    };
  }
}
