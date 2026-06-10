// ============================================================
// Gemini API × GAS サンプル
// スプレッドシートの内容を要約してGmailで自動送信
// ============================================================

const CONFIG = {
  GEMINI_API_KEY: "YOUR_GEMINI_API_KEY", // ← Gemini APIキーを入力
  GEMINI_MODEL: "gemini-1.5-flash",
  SHEET_NAME: "reports",                 // ← 対象シート名
  EMAIL_TO: "your@email.com",            // ← 送信先メールアドレス
  EMAIL_SUBJECT: "【自動要約】日次レポート",
};

// ============================================================
// メイン関数（トリガーで毎日自動実行 or 手動実行）
// ============================================================
function sendDailySummary() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) throw new Error(`シート「${CONFIG.SHEET_NAME}」が見つかりません`);

  const data = getSheetData(sheet);
  if (data.length === 0) {
    Logger.log("送信対象のデータがありません");
    return;
  }

  const summary = summarizeWithGemini(data);
  sendEmail(summary, data.length);
  Logger.log("送信完了: " + new Date());
}

// ============================================================
// シートからデータ取得（ヘッダー行を除く）
// ============================================================
function getSheetData(sheet) {
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const headers = rows[0];
  return rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  }).filter(row => Object.values(row).some(v => v !== ""));
}

// ============================================================
// Gemini APIで要約生成
// ============================================================
function summarizeWithGemini(data) {
  const prompt = buildPrompt(data);
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.GEMINI_MODEL}:generateContent?key=${CONFIG.GEMINI_API_KEY}`;

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0.3, maxOutputTokens: 1024 },
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  if (response.getResponseCode() !== 200) {
    throw new Error("Gemini APIエラー: " + response.getContentText());
  }

  const json = JSON.parse(response.getContentText());
  return json.candidates?.[0]?.content?.parts?.[0]?.text ?? "要約を取得できませんでした";
}

// ============================================================
// プロンプト生成
// ============================================================
function buildPrompt(data) {
  const text = data.map((row, i) =>
    `[${i + 1}] ` + Object.entries(row).map(([k, v]) => `${k}: ${v}`).join(" / ")
  ).join("\n");

  return `以下はスプレッドシートに入力されたデータです。
重要なポイントを3〜5行で簡潔に日本語で要約してください。

${text}`;
}

// ============================================================
// Gmail送信
// ============================================================
function sendEmail(summary, rowCount) {
  const body = `
日次レポート自動要約
==============================
対象件数: ${rowCount} 件
実行日時: ${new Date().toLocaleString("ja-JP")}
==============================

【Geminiによる要約】
${summary}

==============================
※このメールはGAS + Gemini APIにより自動送信されています
`.trim();

  GmailApp.sendEmail(CONFIG.EMAIL_TO, CONFIG.EMAIL_SUBJECT, body);
}

// ============================================================
// 初回セットアップ：毎朝9時に自動実行するトリガーを設定
// ============================================================
function setupTrigger() {
  // 既存トリガーを削除
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  // 毎日9:00に実行
  ScriptApp.newTrigger("sendDailySummary")
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();

  Logger.log("トリガー設定完了：毎日9時に自動実行");
}
