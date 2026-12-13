/**
 * 業務自動化ワークフロー実行テンプレート集（Make代替・GAS版）
 *
 * 主な機能：
 * 1. Webhook受信（doPost）：外部フォーム・SaaSからのPOST通知を受信し、シート記録＋Slack／メール通知
 * 2. 定時トリガー実行（runScheduledWorkflows）：期限リマインドや未処理タスクの定期バッチ処理（4.5分安全中断付き）
 * 3. リトライ制御（fetchWithRetry_）：HTTP 429 / 5xx や一時通信エラー時に最大3回リトライ
 * 4. 実行ログ自動記録：成功・失敗・所要時間・エラー内容を「実行ログ」シートへ毎回記録
 * 5. エラー時アラート：処理失敗時にSlackまたは指定メールアドレスへ即通知
 *
 * 前提：Google Apps Script（V8ランタイム）・外部ライブラリ不要
 */

const SHEET_SCENARIOS = "シナリオ設定"
const SHEET_WEBHOOK_INBOX = "Webhook受信箱"
const SHEET_EXECUTION_LOG = "実行ログ"

// GASの6分実行上限に対して余裕を持たせる安全中断ライン（4.5分 = 270,000ms）
const MAX_EXECUTION_MS = 270000
const DEFAULT_MAX_RETRIES = 3

/**
 * スプレッドシート起動時にカスタムメニューを追加する
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("自動化ワークフロー（Make代替）")
    .addItem("1. 初期シート3種を作成", "setupWorkflowSheets")
    .addItem("2. テスト通知（Slack／メール）を送信", "sendTestNotification")
    .addItem("3. 定時ワークフローを今すぐ実行", "runScheduledWorkflows")
    .addSeparator()
    .addItem("4. 定時トリガーを登録（1時間おき）", "registerHourlyTrigger")
    .addItem("5. 定時トリガーをすべて解除", "clearWorkflowTriggers")
    .addToUi()
}

/**
 * 初期シート（シナリオ設定・Webhook受信箱・実行ログ）を作成する
 */
function setupWorkflowSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. シナリオ設定シート
  let scenarioSheet = ss.getSheetByName(SHEET_SCENARIOS)
  if (!scenarioSheet) {
    scenarioSheet = ss.insertSheet(SHEET_SCENARIOS)
  }
  if (scenarioSheet.getLastRow() === 0) {
    scenarioSheet
      .getRange(1, 1, 1, 8)
      .setValues([
        [
          "有効",
          "シナリオID",
          "シナリオ名",
          "種別",
          "対象シートまたはURL",
          "通知先（SLACK / EMAIL / BOTH）",
          "最終実行日時",
          "メモ",
        ],
      ])
    scenarioSheet.getRange(2, 1, 2, 8).setValues([
      [
        true,
        "WF-001",
        "未処理Webhookのまとめ通知",
        "INBOX_NOTIFY",
        SHEET_WEBHOOK_INBOX,
        "BOTH",
        "",
        "Webhook受信箱のステータスが「未処理」の行をまとめて通知し「処理済」へ更新",
      ],
      [
        false,
        "WF-002",
        "外部URLヘルスチェック（例）",
        "HTTP_GET",
        "https://example.com",
        "EMAIL",
        "",
        "指定URLへGETリクエストを送り、200以外ならアラート通知（利用時は有効をTRUEへ）",
      ],
    ])
    scenarioSheet.setFrozenRows(1)
  }

  // 2. Webhook受信箱シート
  let inboxSheet = ss.getSheetByName(SHEET_WEBHOOK_INBOX)
  if (!inboxSheet) {
    inboxSheet = ss.insertSheet(SHEET_WEBHOOK_INBOX)
  }
  if (inboxSheet.getLastRow() === 0) {
    inboxSheet
      .getRange(1, 1, 1, 6)
      .setValues([
        ["受信日時", "ソース", "件名・イベント", "ステータス", "ペイロードJSON", "処理メモ"],
      ])
    inboxSheet.setFrozenRows(1)
  }

  // 3. 実行ログシート
  let logSheet = ss.getSheetByName(SHEET_EXECUTION_LOG)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_EXECUTION_LOG)
  }
  if (logSheet.getLastRow() === 0) {
    logSheet
      .getRange(1, 1, 1, 6)
      .setValues([["実行日時", "シナリオID", "種別", "結果", "所要時間(ms)", "詳細メッセージ"]])
    logSheet.setFrozenRows(1)
  }

  SpreadsheetApp.getUi().alert(
    "初期シート3種（シナリオ設定・Webhook受信箱・実行ログ）の準備が完了しました。",
  )
}

/**
 * 外部サービスからのWebhook POSTリクエストを受信する
 * デプロイ手順：Apps Script右上「デプロイ」→「新しいデプロイ」→「ウェブアプリ」
 *
 * 任意セキュリティ：
 * スクリプトプロパティに WEBHOOK_SECRET を設定した場合、
 * URLパラメータ ?token=設定値 または JSON内の token フィールドが一致しないと拒否します。
 */
function doPost(e) {
  const startedAt = Date.now()
  try {
    const props = PropertiesService.getScriptProperties()
    const expectedSecret = (props.getProperty("WEBHOOK_SECRET") || "").trim()

    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : "{}"
    let payload = {}
    try {
      payload = JSON.parse(rawBody)
    } catch (_parseErr) {
      payload = { raw: rawBody }
    }

    const queryToken = e && e.parameter && e.parameter.token ? String(e.parameter.token).trim() : ""
    const bodyToken = payload && payload.token ? String(payload.token).trim() : ""
    if (expectedSecret && queryToken !== expectedSecret && bodyToken !== expectedSecret) {
      appendExecutionLog_("WEBHOOK", "doPost", "DENIED", Date.now() - startedAt, "トークン不一致")
      return createJsonResponse_({ ok: false, error: "unauthorized" })
    }

    const source = String(payload.source || (e && e.parameter && e.parameter.source) || "external")
    const title = String(payload.title || payload.event || "Webhook受信")
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const inboxSheet = ss.getSheetByName(SHEET_WEBHOOK_INBOX)
    if (!inboxSheet) {
      throw new Error("「Webhook受信箱」シートが見つかりません。先に初期シートを作成してください。")
    }

    const nowText = formatDateTime_(new Date())
    const sanitizedPayload = Object.assign({}, payload)
    if (sanitizedPayload.token) {
      sanitizedPayload.token = "***"
    }
    inboxSheet.appendRow([
      nowText,
      source,
      title,
      "未処理",
      JSON.stringify(sanitizedPayload).slice(0, 40000),
      "",
    ])

    // 即時通知フラグ（WEBHOOK_INSTANT_NOTIFY=true）がONならその場で通知
    const instantNotify =
      (props.getProperty("WEBHOOK_INSTANT_NOTIFY") || "true").toLowerCase() === "true"
    if (instantNotify) {
      const msg = [
        "【Webhook受信通知】",
        "日時: " + nowText,
        "ソース: " + source,
        "イベント: " + title,
        "内容: " + JSON.stringify(sanitizedPayload).slice(0, 800),
      ].join("\n")
      dispatchNotification_("BOTH", "[Webhook受信] " + title, msg)
    }

    appendExecutionLog_("WEBHOOK", "doPost", "OK", Date.now() - startedAt, source + " / " + title)
    return createJsonResponse_({ ok: true, receivedAt: nowText })
  } catch (err) {
    const errMsg = err && err.message ? err.message : String(err)
    appendExecutionLog_("WEBHOOK", "doPost", "ERROR", Date.now() - startedAt, errMsg)
    notifyErrorSafely_("Webhook受信エラー", errMsg)
    return createJsonResponse_({ ok: false, error: errMsg })
  }
}

/**
 * 定時トリガーで「シナリオ設定」シートの有効シナリオを順次実行する
 * 4.5分（MAX_EXECUTION_MS）を超えた場合は安全中断し、次回トリガーへ引き継ぐ
 */
function runScheduledWorkflows() {
  const batchStartedAt = Date.now()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_SCENARIOS)
  if (!sheet || sheet.getLastRow() < 2) {
    appendExecutionLog_("BATCH", "SCHEDULE", "SKIP", 0, "有効なシナリオがありません")
    return
  }

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues()
  for (let i = 0; i < values.length; i++) {
    if (Date.now() - batchStartedAt > MAX_EXECUTION_MS) {
      appendExecutionLog_(
        "BATCH",
        "SCHEDULE",
        "PAUSED",
        Date.now() - batchStartedAt,
        "4.5分安全中断ライン到達のため次回実行へ繰り越し",
      )
      break
    }

    const rowIndex = i + 2
    const enabled = values[i][0] === true || String(values[i][0]).toUpperCase() === "TRUE"
    const scenarioId = String(values[i][1] || "WF-" + rowIndex)
    const scenarioName = String(values[i][2] || "無題シナリオ")
    const scenarioType = String(values[i][3] || "")
      .trim()
      .toUpperCase()
    const target = String(values[i][4] || "").trim()
    const notifyChannel = String(values[i][5] || "EMAIL")
      .trim()
      .toUpperCase()

    if (!enabled) {
      continue
    }

    const stepStart = Date.now()
    try {
      let summary = ""
      if (scenarioType === "INBOX_NOTIFY") {
        summary = processUnreadWebhookInbox_(ss, notifyChannel, batchStartedAt)
      } else if (scenarioType === "HTTP_GET") {
        summary = processHttpGetCheck_(scenarioName, target, notifyChannel)
      } else {
        summary = "未定義の種別です: " + scenarioType
      }

      sheet.getRange(rowIndex, 7).setValue(formatDateTime_(new Date()))
      appendExecutionLog_(scenarioId, scenarioType, "OK", Date.now() - stepStart, summary)
    } catch (err) {
      const errMsg = err && err.message ? err.message : String(err)
      appendExecutionLog_(scenarioId, scenarioType, "ERROR", Date.now() - stepStart, errMsg)
      notifyErrorSafely_("シナリオ実行エラー: " + scenarioName + " (" + scenarioId + ")", errMsg)
    }
  }
}

/**
 * Webhook受信箱の「未処理」行をまとめて通知し「処理済」に更新する
 */
function processUnreadWebhookInbox_(ss, notifyChannel, batchStartedAt) {
  const inboxSheet = ss.getSheetByName(SHEET_WEBHOOK_INBOX)
  if (!inboxSheet || inboxSheet.getLastRow() < 2) {
    return "未処理データなし"
  }

  const rows = inboxSheet.getRange(2, 1, inboxSheet.getLastRow() - 1, 6).getValues()
  const targets = []
  for (let i = 0; i < rows.length; i++) {
    if (Date.now() - batchStartedAt > MAX_EXECUTION_MS) {
      break
    }
    const status = String(rows[i][3] || "").trim()
    if (status === "未処理") {
      targets.push({
        rowIndex: i + 2,
        receivedAt: String(rows[i][0] || ""),
        source: String(rows[i][1] || ""),
        title: String(rows[i][2] || ""),
      })
    }
  }

  if (targets.length === 0) {
    return "未処理データなし"
  }

  const lines = targets.slice(0, 20).map(function (item) {
    return "- [" + item.receivedAt + "] (" + item.source + ") " + item.title
  })
  const body =
    "未処理のWebhook通知が " +
    targets.length +
    " 件あります。\n\n" +
    lines.join("\n") +
    (targets.length > 20 ? "\n…ほか " + (targets.length - 20) + " 件" : "")

  dispatchNotification_(notifyChannel, "[定時まとめ] 未処理Webhook " + targets.length + "件", body)

  const doneText = "定時通知済 (" + formatDateTime_(new Date()) + ")"
  for (let j = 0; j < targets.length; j++) {
    inboxSheet.getRange(targets[j].rowIndex, 4).setValue("処理済")
    inboxSheet.getRange(targets[j].rowIndex, 6).setValue(doneText)
  }

  return targets.length + "件を通知して処理済へ更新"
}

/**
 * 外部URLへのGETチェック（リトライ付き）
 */
function processHttpGetCheck_(scenarioName, url, notifyChannel) {
  if (!url || !/^https?:\/\//.test(url)) {
    throw new Error("対象URLが正しくありません: " + url)
  }
  const res = fetchWithRetry_(url, { method: "get", muteHttpExceptions: true }, DEFAULT_MAX_RETRIES)
  const code = res.getResponseCode()
  if (code >= 200 && code < 300) {
    return "HTTP " + code + " 正常応答 (" + url + ")"
  }
  const alertText =
    "URL応答異常を検知しました。\nシナリオ: " +
    scenarioName +
    "\nURL: " +
    url +
    "\nHTTPコード: " +
    code
  dispatchNotification_(notifyChannel, "[監視アラート] " + scenarioName, alertText)
  return "HTTP " + code + " 異常のため通知済"
}

/**
 * 指数バックオフ付きHTTPリクエスト（429 / 5xx / 一時例外時に最大maxRetries回再試行）
 */
function fetchWithRetry_(url, options, maxRetries) {
  const limit = Math.max(1, Number(maxRetries) || DEFAULT_MAX_RETRIES)
  let lastError = null

  for (let attempt = 1; attempt <= limit; attempt++) {
    try {
      const response = UrlFetchApp.fetch(url, options)
      const code = response.getResponseCode()
      if (code === 429 || code >= 500) {
        if (attempt < limit) {
          Utilities.sleep(1000 * Math.pow(2, attempt - 1))
          continue
        }
      }
      return response
    } catch (err) {
      lastError = err
      if (attempt < limit) {
        Utilities.sleep(1000 * Math.pow(2, attempt - 1))
      }
    }
  }
  throw lastError || new Error("HTTPリクエストに失敗しました: " + url)
}

/**
 * 通知チャネル（SLACK / EMAIL / BOTH）に応じて通知を送る
 */
function dispatchNotification_(channel, subject, body) {
  const normalized = String(channel || "EMAIL").toUpperCase()
  const sent = []

  if (normalized === "SLACK" || normalized === "BOTH") {
    if (notifySlack_("*" + subject + "*\n" + body)) {
      sent.push("SLACK")
    }
  }
  if (normalized === "EMAIL" || normalized === "BOTH" || sent.length === 0) {
    if (notifyEmail_(subject, body)) {
      sent.push("EMAIL")
    }
  }
  return sent
}

/**
 * Slack Incoming Webhookへ通知する（SLACK_WEBHOOK_URL未設定時はスキップ）
 */
function notifySlack_(text) {
  const webhookUrl = (
    PropertiesService.getScriptProperties().getProperty("SLACK_WEBHOOK_URL") || ""
  ).trim()
  if (!webhookUrl) {
    return false
  }
  const res = fetchWithRetry_(
    webhookUrl,
    {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ text: text }),
      muteHttpExceptions: true,
    },
    DEFAULT_MAX_RETRIES,
  )
  if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) {
    throw new Error("Slack通知に失敗しました (HTTP " + res.getResponseCode() + ")")
  }
  return true
}

/**
 * メール通知を送る（ALERT_EMAIL未設定時はスクリプト実行者のアドレスへ送信）
 */
function notifyEmail_(subject, body) {
  const props = PropertiesService.getScriptProperties()
  const recipient = (
    props.getProperty("ALERT_EMAIL") ||
    Session.getEffectiveUser().getEmail() ||
    ""
  ).trim()
  if (!recipient) {
    return false
  }
  GmailApp.sendEmail(recipient, subject, body)
  return true
}

/**
 * エラー発生時の安全通知（通知自体の失敗で例外を投げない）
 */
function notifyErrorSafely_(subject, detail) {
  try {
    dispatchNotification_("BOTH", "[GAS自動化エラー] " + subject, detail)
  } catch (_ignore) {
    // 実行ログシートに記録済みのため握りつぶす
  }
}

/**
 * テスト通知を送信する（初期設定の確認用）
 */
function sendTestNotification() {
  const nowText = formatDateTime_(new Date())
  const sent = dispatchNotification_(
    "BOTH",
    "[テスト通知] Make代替GASワークフロー",
    "テスト通知です。\n送信日時: " + nowText + "\n設定が正常に読み込まれています。",
  )
  appendExecutionLog_("TEST", "NOTIFY", "OK", 0, "送信チャネル: " + sent.join(", "))
  SpreadsheetApp.getUi().alert(
    "テスト通知を送信しました（チャネル: " + (sent.join(", ") || "なし") + "）。",
  )
}

/**
 * 1時間おきの定時トリガーを登録する（重複防止のため既存トリガーを解除してから作成）
 */
function registerHourlyTrigger() {
  clearWorkflowTriggers_(true)
  ScriptApp.newTrigger("runScheduledWorkflows").timeBased().everyHours(1).create()
  SpreadsheetApp.getUi().alert("1時間おきの定時トリガー（runScheduledWorkflows）を登録しました。")
}

/**
 * 定時トリガーをすべて解除する
 */
function clearWorkflowTriggers() {
  clearWorkflowTriggers_(false)
}

function clearWorkflowTriggers_(silent) {
  const triggers = ScriptApp.getProjectTriggers()
  let removed = 0
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "runScheduledWorkflows") {
      ScriptApp.deleteTrigger(triggers[i])
      removed++
    }
  }
  if (!silent) {
    SpreadsheetApp.getUi().alert("定時トリガーを " + removed + " 件解除しました。")
  }
}

/**
 * 実行ログシートへ1行追記する
 */
function appendExecutionLog_(scenarioId, type, status, durationMs, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    let logSheet = ss.getSheetByName(SHEET_EXECUTION_LOG)
    if (!logSheet) {
      logSheet = ss.insertSheet(SHEET_EXECUTION_LOG)
      logSheet
        .getRange(1, 1, 1, 6)
        .setValues([["実行日時", "シナリオID", "種別", "結果", "所要時間(ms)", "詳細メッセージ"]])
    }
    logSheet.appendRow([
      formatDateTime_(new Date()),
      scenarioId,
      type,
      status,
      durationMs,
      String(detail || "").slice(0, 2000),
    ])
  } catch (_ignore) {
    // ログ出力失敗時は本処理を止めない
  }
}

function createJsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function formatDateTime_(date) {
  return Utilities.formatDate(
    date,
    Session.getScriptTimeZone() || "Asia/Tokyo",
    "yyyy-MM-dd HH:mm:ss",
  )
}
