/**
 * formrun代替：Googleスプレッドシート＋GAS 公開問い合わせフォーム受信＆自動返信・通知スクリプト
 *
 * 自社サイトのHTML問い合わせフォーム（JSON / application/x-www-form-urlencoded 両対応）から
 * 送信された内容をGAS Webアプリ（doPost）で受け取り、以下を自動実行します。
 * 1. スパム対策（ハニーポット欄の検証＋任意のシークレットトークン検証）
 * 2. 「問い合わせ一覧」シートへ自動記録（受付ID・日時・氏名・会社名・メール・種別・内容・ステータス）
 * 3. 申込者（お客様）への自動返信メール送信（GmailApp 無料枠 / Resend API 両対応）
 * 4. 社内担当者へのメール通知＆Slack Webhook即時通知
 *
 * 外部ライブラリ不要。同梱の README.md に沿って設定してください。
 */

const SHEET_INQUIRIES = "問い合わせ一覧"
const SHEET_SETTINGS = "自動返信テンプレート"
const SHEET_LOGS = "通知ログ"

const DEFAULT_STATUS = "未対応"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("問い合わせフォーム受信")
    .addItem("1. フォーム管理シート3種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. テスト受信＆通知を実行（動作確認）", "runTestSubmission")
    .addItem("3. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addItem("4. 現在の設定（スクリプトプロパティ）を確認", "showConfigStatus")
    .addToUi()
}

/**
 * 「問い合わせ一覧」「自動返信テンプレート」「通知ログ」の3シートを初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 問い合わせ一覧
  let inqSheet = ss.getSheetByName(SHEET_INQUIRIES)
  if (!inqSheet) {
    inqSheet = ss.insertSheet(SHEET_INQUIRIES)
  }
  const inqHeaders = [
    "受付ID",
    "受付日時",
    "氏名",
    "会社名",
    "メールアドレス",
    "電話番号",
    "問い合わせ種別",
    "件名",
    "問い合わせ内容",
    "ステータス（未対応 / 対応中 / 返信待ち / 完了）",
    "担当者",
    "自動返信結果",
    "社内通知結果",
    "対応メモ",
  ]
  styleHeaderRow_(inqSheet, inqHeaders, "#0f766e")
  if (inqSheet.getLastRow() === 1) {
    const nowStr = formatDateTime_(new Date())
    inqSheet.appendRow([
      "INQ-SAMPLE-01",
      nowStr,
      "山田 太郎",
      "株式会社サンプル商事",
      "sample@example.com",
      "03-0000-0000",
      "見積依頼",
      "業務アプリ導入のお見積り相談",
      "スタッフ5名での利用を想定しています。料金目安と導入期間を教えてください。",
      DEFAULT_STATUS,
      "未割当",
      "サンプル行（未送信）",
      "サンプル行（未送信）",
      "実際のフォーム送信が届くと自動で下に追記されます",
    ])
  }
  setColumnWidths_(inqSheet, [130, 150, 120, 170, 200, 120, 130, 200, 320, 150, 100, 150, 150, 220])

  // 2. 自動返信テンプレート
  let setSheet = ss.getSheetByName(SHEET_SETTINGS)
  if (!setSheet) {
    setSheet = ss.insertSheet(SHEET_SETTINGS)
  }
  const setHeaders = ["項目キー", "設定値", "説明"]
  styleHeaderRow_(setSheet, setHeaders, "#0f766e")
  if (setSheet.getLastRow() === 1) {
    setSheet.getRange(2, 1, 3, 3).setValues([
      [
        "AUTO_REPLY_SUBJECT",
        "【お問い合わせ受付】{{name}}様（受付番号：{{id}}）",
        "申込者への自動返信メール件名（{{id}} {{name}} {{company}} {{category}} {{subject}} 対応）",
      ],
      [
        "AUTO_REPLY_BODY",
        "{{company}}\n{{name}} 様\n\nお問い合わせありがとうございます。\n以下の内容で受け付けました（受付番号：{{id}}）。\n\n■ 種別：{{category}}\n■ 件名：{{subject}}\n■ 内容：\n{{message}}\n\n通常1〜2営業日以内に担当者よりご連絡いたします。\n※本メールは自動返信です。",
        "申込者への自動返信メール本文",
      ],
      [
        "THANK_YOU_MESSAGE",
        "お問い合わせを受け付けました。受付確認メールをお送りしましたのでご確認ください。",
        "HTMLフォーム送信時に表示する完了メッセージ",
      ],
    ])
  }
  setColumnWidths_(setSheet, [190, 440, 340])

  // 3. 通知ログ
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["実行日時", "受付ID", "処理種別", "送信先 / 経路", "結果", "詳細・エラー"]
  styleHeaderRow_(logSheet, logHeaders, "#334155")
  setColumnWidths_(logSheet, [150, 130, 130, 220, 80, 340])

  SpreadsheetApp.getUi().alert(
    "フォーム管理シート3種（問い合わせ一覧／自動返信テンプレート／通知ログ）を作成しました。\n\n" +
      "次のステップ：\n" +
      "1. Apps Scriptの「デプロイ → 新しいデプロイ → ウェブアプリ」から「アクセスできるユーザー：全員」で公開\n" +
      "2. 必要に応じてスクリプトプロパティに STAFF_NOTIFY_EMAIL / SLACK_WEBHOOK_URL / RESEND_API_KEY 等を設定",
  )
}

/**
 * 疎通確認用（ブラウザでWebアプリURLを開いた時の応答）
 */
function doGet() {
  return jsonResponse_({
    ok: true,
    service: "formrun-daitai-gas-receiver",
    message: "POSTリクエストでフォームデータを受信するエンドポイントです。",
  })
}

/**
 * 公開HTMLフォームからのPOST受信（JSON / application/x-www-form-urlencoded 両対応）
 */
function doPost(e) {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(20000)) {
    return jsonResponse_({
      ok: false,
      error: "アクセスが集中しています。数秒後に再度お試しください。",
    })
  }

  try {
    const data = parseIncomingPayload_(e)

    // 1. スパム対策（ハニーポット：人間には見えない隠し項目に値が入っていたら静かに破棄）
    const honeypot = String(data.website || data._hp || "").trim()
    if (honeypot) {
      appendLog_("SPAM-BLOCKED", "スパム判定", "ハニーポット", "破棄", "隠し項目に入力あり")
      return buildSuccessOutput_(data, "SPAM-IGNORED", "受付が完了しました。")
    }

    // 2. 任意トークン検証（スクリプトプロパティ FORM_SECRET_TOKEN が設定されている場合のみ必須）
    const props = PropertiesService.getScriptProperties()
    const expectedToken = String(props.getProperty("FORM_SECRET_TOKEN") || "").trim()
    if (expectedToken) {
      const incomingToken = String(data.token || data._token || "").trim()
      if (incomingToken !== expectedToken) {
        appendLog_("TOKEN-ERR", "トークン検証", "doPost", "拒否", "トークン不一致")
        return jsonResponse_({ ok: false, error: "認証トークンが一致しません。" })
      }
    }

    // 3. 必須入力チェック
    const name = String(data.name || "").trim()
    const email = String(data.email || "").trim()
    const message = String(data.message || data.body || "").trim()

    if (!name || !email || !message) {
      return jsonResponse_({
        ok: false,
        error: "必須項目（氏名・メールアドレス・お問い合わせ内容）を入力してください。",
      })
    }
    if (!isValidEmail_(email)) {
      return jsonResponse_({
        ok: false,
        error: "メールアドレスの形式が正しくありません。",
      })
    }

    const result = processSubmission_({
      name: name,
      company: String(data.company || "").trim(),
      email: email,
      phone: String(data.phone || data.tel || "").trim(),
      category: String(data.category || data.type || "一般問い合わせ").trim(),
      subject: String(data.subject || "Webフォームからのお問い合わせ").trim(),
      message: message,
    })

    return buildSuccessOutput_(data, result.id, result.thankYouMessage)
  } catch (err) {
    const msg = err && err.message ? err.message : String(err)
    appendLog_("ERROR", "受信エラー", "doPost", "失敗", msg.slice(0, 300))
    return jsonResponse_({ ok: false, error: "送信処理中にエラーが発生しました。" })
  } finally {
    lock.releaseLock()
  }
}

/**
 * スプレッドシートのメニューから動作確認用のテスト受信を実行
 */
function runTestSubmission() {
  const ui = SpreadsheetApp.getUi()
  const props = PropertiesService.getScriptProperties()
  const testEmail = String(
    props.getProperty("TEST_RECIPIENT_EMAIL") || Session.getActiveUser().getEmail() || "",
  ).trim()

  if (!testEmail) {
    ui.alert(
      "テスト送信先のメールアドレスを取得できませんでした。\nスクリプトプロパティに TEST_RECIPIENT_EMAIL を設定してください。",
    )
    return
  }

  const confirm = ui.alert(
    "テスト受信＆通知の確認",
    `「${testEmail}」を申込者としてテスト記録を1件追加し、自動返信メール・社内通知（設定済みの場合）を実行します。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (confirm !== ui.Button.YES) return

  const result = processSubmission_({
    name: "テスト 太郎",
    company: "株式会社テスト",
    email: testEmail,
    phone: "03-1234-5678",
    category: "動作確認テスト",
    subject: "【テスト】問い合わせフォーム受信確認",
    message: "GASメニューからのテスト受信です。シート追記・自動返信・社内通知を確認しています。",
  })

  ui.alert(
    `テスト受信が完了しました。\n\n` +
      `・受付ID：${result.id}\n` +
      `・自動返信：${result.autoReplyStatus}\n` +
      `・社内通知：${result.staffNotifyStatus}`,
  )
}

/**
 * 受信データをシートへ記録し、自動返信・社内メール・Slack通知を実行
 */
function processSubmission_(record) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const inqSheet = ss.getSheetByName(SHEET_INQUIRIES)
  if (!inqSheet) {
    throw new Error(
      "シート「問い合わせ一覧」が見つかりません。先に setupSheets() を実行してください。",
    )
  }

  const now = new Date()
  const tz = Session.getScriptTimeZone()
  const id =
    "INQ-" +
    Utilities.formatDate(now, tz, "yyyyMMdd-HHmmss") +
    "-" +
    String(Math.floor(Math.random() * 900 + 100))
  const receivedAt = formatDateTime_(now)
  const settings = loadSettings_(ss)

  const vars = {
    id: id,
    receivedAt: receivedAt,
    name: record.name,
    company: record.company || "（未入力）",
    email: record.email,
    phone: record.phone || "（未入力）",
    category: record.category,
    subject: record.subject,
    message: record.message,
  }

  // 1. 申込者への自動返信メール
  let autoReplyStatus = "スキップ"
  const props = PropertiesService.getScriptProperties()
  const autoReplyEnabled =
    String(props.getProperty("AUTO_REPLY_ENABLED") || "true").toLowerCase() !== "false"
  if (autoReplyEnabled) {
    try {
      const provider = resolveProvider_()
      const replySubject = renderTemplate_(
        settings.AUTO_REPLY_SUBJECT || "【お問い合わせ受付】{{name}}様（受付番号：{{id}}）",
        vars,
      )
      const replyBody = renderTemplate_(
        settings.AUTO_REPLY_BODY ||
          "{{name}} 様\n\nお問い合わせを受け付けました（受付番号：{{id}}）。\n担当者より折り返しご連絡いたします。",
        vars,
      )
      const msgId = sendEmail_(provider, record.email, replySubject, replyBody)
      autoReplyStatus = `送信済（${provider}）`
      appendLog_(id, "自動返信", `${record.email} (${provider})`, "成功", msgId)
    } catch (err) {
      const msg = err && err.message ? err.message : String(err)
      autoReplyStatus = `失敗：${msg.slice(0, 80)}`
      appendLog_(id, "自動返信", record.email, "失敗", msg.slice(0, 300))
    }
  }

  // 2. 社内担当者へのメール通知＆Slack Webhook通知
  const staffResults = []
  const staffEmail = String(props.getProperty("STAFF_NOTIFY_EMAIL") || "").trim()
  if (staffEmail) {
    try {
      const provider = resolveProvider_()
      const staffSubject = `【新規問い合わせ】${record.category}：${record.name}様（${id}）`
      const staffBody = [
        `新しいお問い合わせが届きました。`,
        ``,
        `受付ID：${id}`,
        `受付日時：${receivedAt}`,
        `氏名：${record.name}`,
        `会社名：${record.company || "（未入力）"}`,
        `メール：${record.email}`,
        `電話番号：${record.phone || "（未入力）"}`,
        `種別：${record.category}`,
        `件名：${record.subject}`,
        `内容：`,
        record.message,
        ``,
        `スプレッドシート：${ss.getUrl()}`,
      ].join("\n")
      const msgId = sendEmail_(provider, staffEmail, staffSubject, staffBody)
      staffResults.push(`メールOK(${provider})`)
      appendLog_(id, "社内メール通知", `${staffEmail} (${provider})`, "成功", msgId)
    } catch (err) {
      const msg = err && err.message ? err.message : String(err)
      staffResults.push("メール失敗")
      appendLog_(id, "社内メール通知", staffEmail, "失敗", msg.slice(0, 300))
    }
  }

  const slackUrl = String(props.getProperty("SLACK_WEBHOOK_URL") || "").trim()
  if (slackUrl) {
    try {
      const slackText = [
        `📥 *新規お問い合わせが届きました*（${id}）`,
        `• 氏名：${record.name}（${record.company || "会社名なし"}）`,
        `• 種別：${record.category} ／ 件名：${record.subject}`,
        `• 内容：${record.message.slice(0, 200)}${record.message.length > 200 ? "..." : ""}`,
        `• シート：${ss.getUrl()}`,
      ].join("\n")
      sendSlackWebhook_(slackUrl, slackText)
      staffResults.push("Slack OK")
      appendLog_(id, "Slack通知", "Incoming Webhook", "成功", "200 OK")
    } catch (err) {
      const msg = err && err.message ? err.message : String(err)
      staffResults.push("Slack失敗")
      appendLog_(id, "Slack通知", "Incoming Webhook", "失敗", msg.slice(0, 300))
    }
  }

  const staffNotifyStatus = staffResults.length > 0 ? staffResults.join(" / ") : "通知先未設定"

  // 3. スプレッドシートへ追記
  inqSheet.appendRow([
    id,
    receivedAt,
    record.name,
    record.company,
    record.email,
    record.phone,
    record.category,
    record.subject,
    record.message,
    DEFAULT_STATUS,
    "未割当",
    autoReplyStatus,
    staffNotifyStatus,
    "",
  ])

  return {
    id: id,
    autoReplyStatus: autoReplyStatus,
    staffNotifyStatus: staffNotifyStatus,
    thankYouMessage:
      settings.THANK_YOU_MESSAGE ||
      "お問い合わせを受け付けました。自動返信メールをご確認ください。",
  }
}

/**
 * 本日のGmail残り送信枠を表示
 */
function showGmailQuota() {
  const remaining = MailApp.getRemainingDailyQuota()
  SpreadsheetApp.getUi().alert(
    `本日のGmail / MailApp 残り送信可能枠：${remaining} 通\n\n` +
      "※通常Gmailは1日100通、Google Workspaceは1日1,500通が目安です。\n" +
      "自動返信＋社内メール通知の両方をGmailで送ると1件あたり2通消費します。\n" +
      "上限を超える場合は Resend API または本家SaaS・Formbricks等をご検討ください。",
  )
}

/**
 * 現在のスクリプトプロパティ設定状況を確認（秘密値はマスク）
 */
function showConfigStatus() {
  const props = PropertiesService.getScriptProperties()
  const lines = [
    `配信方式（DELIVERY_PROVIDER）：${props.getProperty("DELIVERY_PROVIDER") || "AUTO（既定）"}`,
    `Resend APIキー：${props.getProperty("RESEND_API_KEY") ? "設定済" : "未設定（GmailAppを使用）"}`,
    `Resend送信元（RESEND_FROM）：${props.getProperty("RESEND_FROM") || "未設定"}`,
    `社内メール通知先（STAFF_NOTIFY_EMAIL）：${props.getProperty("STAFF_NOTIFY_EMAIL") || "未設定"}`,
    `Slack Webhook（SLACK_WEBHOOK_URL）：${props.getProperty("SLACK_WEBHOOK_URL") ? "設定済" : "未設定"}`,
    `トークン認証（FORM_SECRET_TOKEN）：${props.getProperty("FORM_SECRET_TOKEN") ? "有効（設定済）" : "無効（未設定）"}`,
  ]
  SpreadsheetApp.getUi().alert("現在の設定状況\n\n" + lines.join("\n"))
}

/* ==========================================================================
 * 共通ヘルパー（ペイロード解析・メール送信・Slack通知・テンプレート展開）
 * ========================================================================== */

function parseIncomingPayload_(e) {
  if (!e) return {}
  if (e.postData && e.postData.contents) {
    const contentType = String(e.postData.type || "").toLowerCase()
    if (contentType.indexOf("application/json") !== -1) {
      return JSON.parse(e.postData.contents)
    }
  }
  return e.parameter || {}
}

function buildSuccessOutput_(data, id, message) {
  const responseMode = String(data.response_mode || "").toLowerCase()
  if (responseMode === "html") {
    const safeMsg = escapeHtml_(message)
    const safeId = escapeHtml_(id)
    const html = `<!doctype html><html lang="ja"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>送信完了</title><style>body{font-family:sans-serif;max-width:560px;margin:48px auto;padding:0 16px;color:#1e293b;line-height:1.7}.box{border:1px solid #cbd5e1;border-radius:10px;padding:24px;background:#f8fafc}</style></head><body><div class="box"><h1>送信が完了しました</h1><p>${safeMsg}</p><p><strong>受付番号：${safeId}</strong></p></div></body></html>`
    return HtmlService.createHtmlOutput(html)
  }
  return jsonResponse_({
    ok: true,
    id: id,
    message: message,
  })
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function loadSettings_(ss) {
  const sheet = ss.getSheetByName(SHEET_SETTINGS)
  const map = {}
  if (!sheet || sheet.getLastRow() <= 1) return map
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
  rows.forEach((r) => {
    const k = String(r[0] || "").trim()
    if (k) map[k] = String(r[1] || "")
  })
  return map
}

function resolveProvider_() {
  const props = PropertiesService.getScriptProperties()
  const pref = String(props.getProperty("DELIVERY_PROVIDER") || "AUTO")
    .trim()
    .toUpperCase()
  if (pref === "RESEND") return "RESEND"
  if (pref === "GMAIL") return "GMAIL"
  const hasResend =
    Boolean(props.getProperty("RESEND_API_KEY")) && Boolean(props.getProperty("RESEND_FROM"))
  return hasResend ? "RESEND" : "GMAIL"
}

function sendEmail_(provider, to, subject, body) {
  if (provider === "RESEND") {
    return sendViaResend_(to, subject, body)
  }
  return sendViaGmail_(to, subject, body)
}

function sendViaGmail_(to, subject, body) {
  if (MailApp.getRemainingDailyQuota() <= 0) {
    throw new Error("本日のGmail送信上限に達しているため送信できませんでした。")
  }
  const props = PropertiesService.getScriptProperties()
  const senderName = String(props.getProperty("GMAIL_SENDER_NAME") || "").trim()
  const replyTo = String(props.getProperty("GMAIL_REPLY_TO") || "").trim()
  const options = {}
  if (senderName) options.name = senderName
  if (replyTo) options.replyTo = replyTo
  GmailApp.sendEmail(to, subject, body, options)
  return "gmail-ok"
}

function sendViaResend_(to, subject, body) {
  const props = PropertiesService.getScriptProperties()
  const apiKey = String(props.getProperty("RESEND_API_KEY") || "").trim()
  const fromAddress = String(props.getProperty("RESEND_FROM") || "").trim()
  const replyTo = String(props.getProperty("GMAIL_REPLY_TO") || "").trim()

  if (!apiKey || !fromAddress) {
    throw new Error("RESEND_API_KEY または RESEND_FROM が未設定です。")
  }

  const payload = {
    from: fromAddress,
    to: [to],
    subject: subject,
    text: body,
  }
  if (replyTo) payload.reply_to = replyTo

  const res = UrlFetchApp.fetch("https://api.resend.com/emails", {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: `Bearer ${apiKey}` },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  })
  const code = res.getResponseCode()
  const text = res.getContentText()
  if (code < 200 || code >= 300) {
    throw new Error(`Resend APIエラー (HTTP ${code}): ${text}`)
  }
  const json = JSON.parse(text)
  return json && json.id ? String(json.id) : "resend-ok"
}

function sendSlackWebhook_(webhookUrl, text) {
  const res = UrlFetchApp.fetch(webhookUrl, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({ text: text }),
    muteHttpExceptions: true,
  })
  const code = res.getResponseCode()
  if (code < 200 || code >= 300) {
    throw new Error(`Slack Webhookエラー (HTTP ${code}): ${res.getContentText()}`)
  }
}

function appendLog_(id, type, target, result, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(SHEET_LOGS)
    if (!sheet) return
    sheet.appendRow([formatDateTime_(new Date()), id, type, target, result, detail])
  } catch (e) {
    Logger.log("ログ記録エラー: " + e)
  }
}

function renderTemplate_(template, vars) {
  return String(template || "")
    .replace(/\{\{\s*id\s*\}\}/g, vars.id || "")
    .replace(/\{\{\s*receivedAt\s*\}\}/g, vars.receivedAt || "")
    .replace(/\{\{\s*name\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*company\s*\}\}/g, vars.company || "")
    .replace(/\{\{\s*email\s*\}\}/g, vars.email || "")
    .replace(/\{\{\s*phone\s*\}\}/g, vars.phone || "")
    .replace(/\{\{\s*category\s*\}\}/g, vars.category || "")
    .replace(/\{\{\s*subject\s*\}\}/g, vars.subject || "")
    .replace(/\{\{\s*message\s*\}\}/g, vars.message || "")
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || ""))
}

function escapeHtml_(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
}

function formatDateTime_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
}

function styleHeaderRow_(sheet, headers, bgColor) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
  sheet
    .getRange(1, 1, 1, headers.length)
    .setFontWeight("bold")
    .setBackground(bgColor)
    .setFontColor("#ffffff")
  sheet.setFrozenRows(1)
}

function setColumnWidths_(sheet, widths) {
  widths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w))
}
