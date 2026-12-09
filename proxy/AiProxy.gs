// ============================================================
// 🔐 GAS Quick Form 專屬「私人 AI 中繼站 (Proxy)」
// ------------------------------------------------------------
// 部署方式（請在全新的獨立 Apps Script 專案中使用，勿與公開試算表綁定）：
// 1. 前往 https://script.google.com 建立「新專案」，將此檔案內容完整貼上。
// 2. 點選左側「專案設定 (齒輪)」→ 最下方「指令碼屬性」→ 新增屬性：
//      屬性名稱：GEMINI_API_KEY
//      值：貼上您的 Gemini API Key（可於 Google AI Studio 申請）
//    （選填）新增屬性 DAILY_LIMIT，設定每日全站公用上限（預設 200 次）。
// 3. 點選右上角「部署」→「新增部署」→ 類型選擇「網頁應用程式」：
//      - 執行身分：我
//      - 誰可以存取：所有人
// 4. 複製產生的 Web 應用程式 URL，貼回公開模板 AiAssistant.js 的 AI_PUBLIC_PROXY_URL_。
// ============================================================

const PROXY_ALLOWED_MODELS_ = [
  "gemini-4-hydrogen",
  "gemini-3.5-flash-lite",
  "gemini-3.1-flash-lite"
];
const PROXY_DEFAULT_MODEL_ = "gemini-4-hydrogen";
const PROXY_DEFAULT_DAILY_LIMIT_ = 200;
const PROXY_MAX_USER_MSG_LEN_ = 6000;
const PROXY_MAX_SYSTEM_LEN_ = 16000;

/**
 * 健康檢查入口（瀏覽器直接開啟 Web App URL 可確認中繼站是否正常與金鑰是否已設定）
 */
function doGet() {
  const props = PropertiesService.getScriptProperties();
  const hasKey = !!(props.getProperty("GEMINI_API_KEY") || "").trim();
  const limit = parseInt(props.getProperty("DAILY_LIMIT") || String(PROXY_DEFAULT_DAILY_LIMIT_), 10) || PROXY_DEFAULT_DAILY_LIMIT_;
  const todayKey = "QUOTA_" + Utilities.formatDate(new Date(), "Asia/Taipei", "yyyyMMdd");
  const used = parseInt(props.getProperty(todayKey) || "0", 10) || 0;

  return jsonOut_({
    ok: true,
    service: "GAS_Quick_Form AI Proxy",
    keyConfigured: hasKey,
    todayUsed: used,
    dailyLimit: limit
  });
}

/**
 * 接收來自公開表單模板的 AI 請求並以私密金鑰轉發至 Gemini API
 */
function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents;
    if (!rawBody) {
      return jsonOut_({ success: false, error: "請求內容為空。" });
    }

    const req = JSON.parse(rawBody);
    if (req.appTag !== "GAS_QUICK_FORM") {
      return jsonOut_({ success: false, error: "未授權的呼叫來源。" });
    }

    const props = PropertiesService.getScriptProperties();
    const apiKey = (props.getProperty("GEMINI_API_KEY") || "").trim();
    if (!apiKey) {
      return jsonOut_({
        success: false,
        error: "中繼站尚未設定 GEMINI_API_KEY，請聯絡系統管理員或在側邊欄「⚙️ API」填入您自己的免費金鑰。"
      });
    }

    // 1. 檢查每日公用總額度（防濫用）
    const dailyLimit = parseInt(props.getProperty("DAILY_LIMIT") || String(PROXY_DEFAULT_DAILY_LIMIT_), 10) || PROXY_DEFAULT_DAILY_LIMIT_;
    const todayKey = "QUOTA_" + Utilities.formatDate(new Date(), "Asia/Taipei", "yyyyMMdd");
    const usedCount = parseInt(props.getProperty(todayKey) || "0", 10) || 0;

    if (usedCount >= dailyLimit) {
      return jsonOut_({
        success: false,
        quotaExceeded: true,
        error: `今日公用免費額度（${dailyLimit} 次）已用完！請點選右上角「⚙️ API」填入您自己在 Google AI Studio 免費申請的 Gemini API Key，即可繼續使用。`
      });
    }

    // 2. 驗證模型白名單與輸入長度
    let model = String(req.model || PROXY_DEFAULT_MODEL_).trim();
    if (PROXY_ALLOWED_MODELS_.indexOf(model) === -1) {
      model = PROXY_DEFAULT_MODEL_;
    }

    const systemPrompt = String(req.systemPrompt || "").slice(0, PROXY_MAX_SYSTEM_LEN_);
    const userMessage = String(req.userMessage || "").trim().slice(0, PROXY_MAX_USER_MSG_LEN_);
    if (!userMessage) {
      return jsonOut_({ success: false, error: "請輸入訊息內容。" });
    }

    const history = Array.isArray(req.history) ? req.history.slice(-10) : [];
    const contents = [];
    history.forEach(turn => {
      if (!turn || !turn.content) return;
      contents.push({
        role: turn.role === "assistant" ? "model" : "user",
        parts: [{ text: String(turn.content).slice(0, 3000) }]
      });
    });
    contents.push({
      role: "user",
      parts: [{ text: userMessage }]
    });

    // 3. 呼叫 Gemini API
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
    const res = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({
        system_instruction: { parts: [{ text: systemPrompt }] },
        contents: contents,
        generationConfig: {
          temperature: 0.2,
          responseMimeType: "application/json"
        }
      }),
      muteHttpExceptions: true
    });

    const code = res.getResponseCode();
    const bodyText = res.getContentText();
    if (code < 200 || code >= 300) {
      let errMsg = `HTTP ${code}`;
      try {
        const errJson = JSON.parse(bodyText);
        if (errJson.error && errJson.error.message) errMsg = errJson.error.message;
      } catch (parseErr) {}
      return jsonOut_({ success: false, error: `Gemini API 呼叫失敗：${errMsg}` });
    }

    const data = JSON.parse(bodyText);
    const candidate = data.candidates && data.candidates[0];
    const parts = (candidate && candidate.content && candidate.content.parts) || [];
    const textPart = parts.find(p => p && !p.thought && typeof p.text === "string")
      || parts.find(p => p && typeof p.text === "string");
    const partText = textPart && textPart.text;

    if (!partText) {
      return jsonOut_({ success: false, error: "Gemini API 未回傳文字內容，請稍後再試。" });
    }

    // 4. 成功後累計今日使用次數
    props.setProperty(todayKey, String(usedCount + 1));

    return jsonOut_({
      success: true,
      text: partText,
      model: model
    });
  } catch (err) {
    return jsonOut_({
      success: false,
      error: "中繼站執行錯誤：" + (err.message || String(err))
    });
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
