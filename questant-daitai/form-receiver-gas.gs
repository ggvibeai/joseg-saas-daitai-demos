/**
 * Questant代替：Googleスプレッドシート＋GAS 公開アンケート受信＆リアルタイム集計・通知スクリプト
 *
 * 自社サイトのHTMLアンケートフォーム（JSON / application/x-www-form-urlencoded 両対応）から
 * 送信された回答をGAS Webアプリ（doPost）で受け取り、以下を自動実行します。
 * 1. スパム対策（ハニーポット欄の検証＋任意のシークレットトークン検証）
 * 2. 「アンケート回答」シートへ自動記録＆「集計サマリー」シートの数式で満足度・スコア分布を自動集計
 * 3. 回答者への自動お礼メール送信（メールアドレス入力時・GmailApp 無料枠 / Resend API 両対応）
 * 4. 社内担当者へのメール通知＆Slack Webhook即時通知（★1〜2の低評価は【要フォロー】強調通知）
 *
 * 外部ライブラリ不要。同梱の README.md に沿って設定してください。
 */

const SHEET_RESPONSES = "アンケート回答"
const SHEET_SUMMARY = "集計サマリー"
const SHEET_SETTINGS = "自動返信テンプレート"
const SHEET_LOGS = "通知ログ"

const DEFAULT_STATUS = "未確認"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("アンケート受信・集計")
    .addItem("1. アンケート管理シート4種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. テスト回答受信＆通知を実行（動作確認）", "runTestSubmission")
    .addItem("3. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addItem("4. 現在の設定（スクリプトプロパティ）を確認", "showConfigStatus")
    .addToUi()
}

/**
 * 「アンケート回答」「集計サマリー」「自動返信テンプレート」「通知ログ」の4シートを初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. アンケート回答
  let resSheet = ss.getSheetByName(SHEET_RESPONSES)
  if (!resSheet) {
    resSheet = ss.insertSheet(SHEET_RESPONSES)
  }
  const resHeaders = [
    "回答ID",
    "回答日時",
    "アンケート名",
    "回答者名",
    "メールアドレス",
    "属性セグメント",
    "総合満足度（1〜5）",
    "評価区分",
    "自由記述コメント",
    "対応ステータス（未確認 / 確認済 / フォロー済）",
    "自動返信結果",
    "社内通知結果",
  ]
  styleHeaderRow_(resSheet, resHeaders, "#0f766e")
  if (resSheet.getLastRow() === 1) {
    const nowStr = formatDateTime_(new Date())
    resSheet.appendRow([
      "ANS-SAMPLE-01",
      nowStr,
      "導入後30日 顧客満足度アンケート",
      "佐藤 花子",
      "sample@example.com",
      "既存顧客（法人・10名未満）",
      5,
      "高評価（★4〜5）",
      "初期導入サポートが丁寧でスムーズに運用開始できました。",
      "確認済",
      "サンプル行（未送信）",
      "サンプル行（未送信）",
    ])
    resSheet.appendRow([
      "ANS-SAMPLE-02",
      nowStr,
      "業務改善セミナー 参加後アンケート",
      "鈴木 一郎",
      "",
      "セミナー参加者",
      2,
      "要フォロー（★1〜2）",
      "後半のデモが少し駆け足でした。資料の補足があると嬉しいです。",
      DEFAULT_STATUS,
      "メール未入力（スキップ）",
      "サンプル行（未送信）",
    ])
  }
  setColumnWidths_(resSheet, [130, 150, 210, 120, 200, 180, 130, 140, 340, 160, 150, 150])

  // 2. 集計サマリー（数式で自動集計）
  let sumSheet = ss.getSheetByName(SHEET_SUMMARY)
  if (!sumSheet) {
    sumSheet = ss.insertSheet(SHEET_SUMMARY)
  }
  const sumHeaders = ["指標", "集計値", "補足"]
  styleHeaderRow_(sumSheet, sumHeaders, "#0f766e")
  sumSheet.getRange(2, 1, 9, 3).setValues([
    ["総回答数", `=COUNTA('${SHEET_RESPONSES}'!A2:A)`, "アンケート回答シートの全回答件数"],
    [
      "平均満足度（5点満点）",
      `=IFERROR(ROUND(AVERAGE('${SHEET_RESPONSES}'!G2:G), 2), 0)`,
      "総合満足度（1〜5）の平均値",
    ],
    [
      "高評価率（★4〜5）",
      `=IFERROR(COUNTIF('${SHEET_RESPONSES}'!G2:G, ">=4")/COUNTA('${SHEET_RESPONSES}'!G2:G), 0)`,
      "満足度4以上の割合",
    ],
    [
      "要フォロー件数（★1〜2）",
      `=COUNTIF('${SHEET_RESPONSES}'!G2:G, "<=2")`,
      "優先フォローが必要な低評価回答数",
    ],
    ["★5（大変満足）", `=COUNTIF('${SHEET_RESPONSES}'!G2:G, 5)`, "スコア5の件数"],
    ["★4（満足）", `=COUNTIF('${SHEET_RESPONSES}'!G2:G, 4)`, "スコア4の件数"],
    ["★3（ふつう）", `=COUNTIF('${SHEET_RESPONSES}'!G2:G, 3)`, "スコア3の件数"],
    ["★2（やや不満）", `=COUNTIF('${SHEET_RESPONSES}'!G2:G, 2)`, "スコア2の件数"],
    ["★1（不満）", `=COUNTIF('${SHEET_RESPONSES}'!G2:G, 1)`, "スコア1の件数"],
  ])
  sumSheet.getRange("B4").setNumberFormat("0.0%")
  setColumnWidths_(sumSheet, [220, 140, 340])

  // 3. 自動返信テンプレート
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
        "【ご回答ありがとうございます】{{survey}}（受付番号：{{id}}）",
        "回答者への自動お礼メール件名（{{id}} {{name}} {{survey}} {{score}} 対応）",
      ],
      [
        "AUTO_REPLY_BODY",
        "{{name}} 様\n\n「{{survey}}」へのご回答ありがとうございました（受付番号：{{id}}）。\n\n■ 総合満足度：★{{score}} / 5\n■ ご意見・コメント：\n{{message}}\n\nいただいた貴重なご意見は、今後のサービス改善に活かしてまいります。\n※本メールは自動返信です。",
        "回答者への自動お礼メール本文（メールアドレス入力時のみ送信）",
      ],
      [
        "THANK_YOU_MESSAGE",
        "アンケートへのご回答ありがとうございました。正常に受け付けました。",
        "HTMLフォーム送信時に表示する完了メッセージ",
      ],
    ])
  }
  setColumnWidths_(setSheet, [190, 440, 340])

  // 4. 通知ログ
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["実行日時", "回答ID", "処理種別", "送信先 / 経路", "結果", "詳細・エラー"]
  styleHeaderRow_(logSheet, logHeaders, "#334155")
  setColumnWidths_(logSheet, [150, 130, 130, 220, 80, 340])

  SpreadsheetApp.getUi().alert(
    "アンケート管理シート4種（アンケート回答／集計サマリー／自動返信テンプレート／通知ログ）を作成しました。\n\n" +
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
    service: "questant-daitai-gas-receiver",
    message: "POSTリクエストでアンケート回答を受信するエンドポイントです。",
  })
}

/**
 * 公開HTMLアンケートフォームからのPOST受信（JSON / application/x-www-form-urlencoded 両対応）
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
      return buildSuccessOutput_(data, "SPAM-IGNORED", "回答を受け付けました。")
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

    // 3. 入力チェック（匿名アンケートも想定し、メールは任意・満足度1〜5は必須）
    const scoreRaw = Number(data.score || data.rating || 0)
    if (!Number.isInteger(scoreRaw) || scoreRaw < 1 || scoreRaw > 5) {
      return jsonResponse_({
        ok: false,
        error: "総合満足度（1〜5の整数）を選択してください。",
      })
    }

    const email = String(data.email || "").trim()
    if (email && !isValidEmail_(email)) {
      return jsonResponse_({
        ok: false,
        error: "メールアドレスの形式が正しくありません。",
      })
    }

    const result = processSubmission_({
      survey: String(data.survey || data.category || "顧客満足度アンケート").trim(),
      name: String(data.name || data.respondent || "匿名回答").trim(),
      email: email,
      segment: String(data.segment || "一般").trim(),
      score: scoreRaw,
      message: String(data.message || data.comment || "").trim(),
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
 * スプレッドシートのメニューから動作確認用のテスト回答受信を実行
 */
function runTestSubmission() {
  const ui = SpreadsheetApp.getUi()
  const props = PropertiesService.getScriptProperties()
  const testEmail = String(
    props.getProperty("TEST_RECIPIENT_EMAIL") || Session.getActiveUser().getEmail() || "",
  ).trim()

  const confirm = ui.alert(
    "テスト回答受信＆通知の確認",
    `テスト回答を1件追加し、自動お礼メール（宛先：${testEmail || "未設定"}）・社内通知（設定済みの場合）を実行します。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (confirm !== ui.Button.YES) return

  const result = processSubmission_({
    survey: "動作確認テストアンケート",
    name: "テスト 回答者",
    email: testEmail,
    segment: "既存顧客（法人・10名未満）",
    score: 2,
    message:
      "GASメニューからのテスト回答です。★2（要フォロー）時の通知と集計サマリー反映を確認しています。",
  })

  ui.alert(
    `テスト回答の受信が完了しました。\n\n` +
      `・回答ID：${result.id}\n` +
      `・自動返信：${result.autoReplyStatus}\n` +
      `・社内通知：${result.staffNotifyStatus}\n\n` +
      "「集計サマリー」シートの数値も自動で更新されています。",
  )
}

/**
 * 回答をシートへ記録し、自動お礼メール・社内メール・Slack通知を実行
 */
function processSubmission_(record) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const resSheet = ss.getSheetByName(SHEET_RESPONSES)
  if (!resSheet) {
    throw new Error(
      "シート「アンケート回答」が見つかりません。先に setupSheets() を実行してください。",
    )
  }

  const now = new Date()
  const tz = Session.getScriptTimeZone()
  const id =
    "ANS-" +
    Utilities.formatDate(now, tz, "yyyyMMdd-HHmmss") +
    "-" +
    String(Math.floor(Math.random() * 900 + 100))
  const receivedAt = formatDateTime_(now)
  const settings = loadSettings_(ss)

  const scoreLabel =
    record.score >= 4
      ? "高評価（★4〜5）"
      : record.score <= 2
        ? "要フォロー（★1〜2）"
        : "ふつう（★3）"
  const isLowScore = record.score <= 2

  const vars = {
    id: id,
    receivedAt: receivedAt,
    survey: record.survey,
    name: record.name,
    email: record.email || "（未入力）",
    segment: record.segment,
    score: String(record.score),
    scoreLabel: scoreLabel,
    message: record.message || "（コメントなし）",
  }

  // 1. 回答者への自動お礼メール（メールアドレス入力時のみ）
  let autoReplyStatus = "メール未入力（スキップ）"
  const props = PropertiesService.getScriptProperties()
  const autoReplyEnabled =
    String(props.getProperty("AUTO_REPLY_ENABLED") || "true").toLowerCase() !== "false"
  if (autoReplyEnabled && record.email) {
    try {
      const provider = resolveProvider_()
      const replySubject = renderTemplate_(
        settings.AUTO_REPLY_SUBJECT ||
          "【ご回答ありがとうございます】{{survey}}（受付番号：{{id}}）",
        vars,
      )
      const replyBody = renderTemplate_(
        settings.AUTO_REPLY_BODY ||
          "{{name}} 様\n\nアンケートへのご回答ありがとうございました（受付番号：{{id}}）。",
        vars,
      )
      const msgId = sendEmail_(provider, record.email, replySubject, replyBody)
      autoReplyStatus = `送信済（${provider}）`
      appendLog_(id, "自動お礼メール", `${record.email} (${provider})`, "成功", msgId)
    } catch (err) {
      const msg = err && err.message ? err.message : String(err)
      autoReplyStatus = `失敗：${msg.slice(0, 80)}`
      appendLog_(id, "自動お礼メール", record.email, "失敗", msg.slice(0, 300))
    }
  } else if (!autoReplyEnabled) {
    autoReplyStatus = "自動返信オフ"
  }

  // 2. 社内担当者へのメール通知＆Slack Webhook通知
  const staffResults = []
  const alertPrefix = isLowScore ? "【要フォロー★1〜2】" : "【新規アンケート回答】"
  const staffEmail = String(props.getProperty("STAFF_NOTIFY_EMAIL") || "").trim()
  if (staffEmail) {
    try {
      const provider = resolveProvider_()
      const staffSubject = `${alertPrefix}${record.survey}（★${record.score} / ${record.name}）`
      const staffBody = [
        `新しいアンケート回答が届きました。`,
        ``,
        `回答ID：${id}`,
        `回答日時：${receivedAt}`,
        `アンケート名：${record.survey}`,
        `回答者：${record.name}（${record.segment}）`,
        `メール：${record.email || "（未入力）"}`,
        `総合満足度：★${record.score} / 5（${scoreLabel}）`,
        `コメント：`,
        record.message || "（コメントなし）",
        ``,
        `集計シート：${ss.getUrl()}`,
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
      const icon = isLowScore ? "⚠️" : "📊"
      const slackText = [
        `${icon} *${alertPrefix}*（${id}）`,
        `• アンケート：${record.survey}`,
        `• 満足度：★${record.score} / 5（${scoreLabel}）`,
        `• 回答者：${record.name}（${record.segment}）`,
        `• コメント：${(record.message || "（なし）").slice(0, 200)}`,
        `• 集計シート：${ss.getUrl()}`,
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
  resSheet.appendRow([
    id,
    receivedAt,
    record.survey,
    record.name,
    record.email,
    record.segment,
    record.score,
    scoreLabel,
    record.message,
    DEFAULT_STATUS,
    autoReplyStatus,
    staffNotifyStatus,
  ])

  return {
    id: id,
    autoReplyStatus: autoReplyStatus,
    staffNotifyStatus: staffNotifyStatus,
    thankYouMessage:
      settings.THANK_YOU_MESSAGE ||
      "アンケートへのご回答ありがとうございました。正常に受け付けました。",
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
      "回答お礼＋社内メール通知の両方をGmailで送ると1件あたり2通消費します。\n" +
      "大規模アンケートには Resend API または Formbricks・本家Questantをご検討ください。",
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
    const html = `<!doctype html><html lang="ja"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>回答完了</title><style>body{font-family:sans-serif;max-width:560px;margin:48px auto;padding:0 16px;color:#1e293b;line-height:1.7}.box{border:1px solid #cbd5e1;border-radius:10px;padding:24px;background:#f8fafc}</style></head><body><div class="box"><h1>ご回答ありがとうございました</h1><p>${safeMsg}</p><p><strong>受付番号：${safeId}</strong></p></div></body></html>`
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
    .replace(/\{\{\s*survey\s*\}\}/g, vars.survey || "")
    .replace(/\{\{\s*name\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*email\s*\}\}/g, vars.email || "")
    .replace(/\{\{\s*segment\s*\}\}/g, vars.segment || "")
    .replace(/\{\{\s*score\s*\}\}/g, vars.score || "")
    .replace(/\{\{\s*scoreLabel\s*\}\}/g, vars.scoreLabel || "")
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
