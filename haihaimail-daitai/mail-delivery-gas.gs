/**
 * 配配メール代替：Googleスプレッドシート＋GAS 法人取引先メール配信＆履歴管理スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けるだけで、
 * 「取引先リスト」「法人署名マスタ」「配信企画一覧」から、
 * 承認済みの「配信予約」案件を予約日時に自動配信し、「配信履歴ログ」へ自動記録します。
 *
 * 差し込み変数対応：{{会社名}} / {{部署}} / {{担当者名}} / {{担当営業}} / {{name}} / {{company}}
 *
 * 対応配信方式（外部ライブラリ不要）：
 * - GmailApp（無料枠：通常Gmail 1日100通／Google Workspace 1日1,500通）
 * - Resend API（公式APIキー設定時：独自ドメインSPF/DKIM/DMARC対応・法人到達率向上）
 *
 * 使い方：同梱の README.md に沿って設定してください。
 */

const SHEET_CLIENTS = "取引先リスト"
const SHEET_SIGNATURES = "法人署名マスタ"
const SHEET_CAMPAIGNS = "配信企画一覧"
const SHEET_LOGS = "配信履歴ログ"

const CLIENT_ACTIVE = "有効"
const STATUS_DRAFT = "下書き"
const STATUS_PENDING_APPROVAL = "承認待ち"
const STATUS_SCHEDULED = "配信予約"
const STATUS_SENDING = "配信中"
const STATUS_SENT = "配信済"
const STATUS_ERROR = "エラー"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("法人メール配信")
    .addItem("1. 法人配信用シート4種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 今すぐ予約チェック＆法人配信を実行", "runScheduledDeliveries")
    .addItem("3. 選択中の配信企画を自分宛にテスト送信", "testSendActiveCampaign")
    .addItem("4. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addSeparator()
    .addItem("5. 定時トリガーを登録（15分おき）", "installTrigger15Min")
    .addItem("6. 定時トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 「取引先リスト」「法人署名マスタ」「配信企画一覧」「配信履歴ログ」の4シートを初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 取引先リスト
  let clientsSheet = ss.getSheetByName(SHEET_CLIENTS)
  if (!clientsSheet) {
    clientsSheet = ss.insertSheet(SHEET_CLIENTS)
  }
  const clientHeaders = [
    "取引先ID",
    "会社名",
    "部署",
    "担当者名",
    "メールアドレス",
    "配信グループ",
    "ステータス（有効 / 配信停止 / 休眠）",
    "担当営業",
    "メモ",
  ]
  styleHeaderRow_(clientsSheet, clientHeaders, "#0f766e")
  if (clientsSheet.getLastRow() === 1) {
    clientsSheet.appendRow([
      "cl_001",
      "株式会社サンプル商事",
      "総務部",
      "山田 太郎",
      "yamada@example.co.jp",
      "既存保守クライアント",
      CLIENT_ACTIVE,
      "田中 美咲",
      "サンプル取引先（実アドレスへ書き換えてご利用ください）",
    ])
    clientsSheet.appendRow([
      "cl_002",
      "テスト製作所株式会社",
      "営業推進室",
      "鈴木 一郎",
      "suzuki@example.co.jp",
      "展示会名刺リスト",
      "配信停止",
      "田中 美咲",
      "配信停止ステータスは自動スキップされます",
    ])
  }
  setColumnWidths_(clientsSheet, [90, 200, 140, 130, 220, 170, 170, 120, 240])

  // 2. 法人署名マスタ
  let sigSheet = ss.getSheetByName(SHEET_SIGNATURES)
  if (!sigSheet) {
    sigSheet = ss.insertSheet(SHEET_SIGNATURES)
  }
  const sigHeaders = ["署名名", "署名本文（配信停止案内フッター含む）"]
  styleHeaderRow_(sigSheet, sigHeaders, "#0f766e")
  if (sigSheet.getLastRow() === 1) {
    sigSheet.appendRow([
      "営業部 標準署名",
      "----------------------------------------\n" +
        "株式会社〇〇 営業部\n" +
        "担当：{{担当営業}}\n" +
        "TEL：03-0000-0000 / Mail：info@example.co.jp\n" +
        "※今後このようなご案内が不要な場合は、本メールへ「配信停止希望」とご返信ください。\n" +
        "----------------------------------------",
    ])
  }
  setColumnWidths_(sigSheet, [180, 480])

  // 3. 配信企画一覧
  let campaignsSheet = ss.getSheetByName(SHEET_CAMPAIGNS)
  if (!campaignsSheet) {
    campaignsSheet = ss.insertSheet(SHEET_CAMPAIGNS)
  }
  const campaignHeaders = [
    "企画ID",
    "配信件名（差し込み可）",
    "対象配信グループ（ALL または グループ名）",
    "予約日時（YYYY-MM-DD HH:mm）",
    "ステータス（下書き / 承認待ち / 配信予約 / 配信済 / エラー）",
    "担当者",
    "本文（{{会社名}} / {{担当者名}} / {{部署}} 対応）",
    "署名名（法人署名マスタと一致）",
    "配信方式（AUTO / GMAIL / RESEND）",
    "対象件数",
    "送信成功数",
    "失敗数",
    "実行結果メモ",
    "実配信日時",
  ]
  styleHeaderRow_(campaignsSheet, campaignHeaders, "#0f766e")
  if (campaignsSheet.getLastRow() === 1) {
    const sampleDate = Utilities.formatDate(
      new Date(Date.now() + 60 * 60 * 1000),
      Session.getScriptTimeZone(),
      "yyyy-MM-dd HH:mm",
    )
    campaignsSheet.appendRow([
      "b2b_001",
      "【ご案内】{{会社名}}様へ新機能アップデートのお知らせ",
      "既存保守クライアント",
      sampleDate,
      STATUS_PENDING_APPROVAL,
      "田中 美咲",
      "{{会社名}}\n{{部署}} {{担当者名}} 様\n\nいつも大変お世話になっております。\n平素より格別のご高配を賜り、厚く御礼申し上げます。\n\n今月のアップデート内容およびオンライン説明会をご案内いたします。",
      "営業部 標準署名",
      "AUTO",
      "",
      "",
      "",
      "「承認待ち」では送信されません。確認後に「配信予約」へ変更してください",
      "",
    ])
  }
  setColumnWidths_(
    campaignsSheet,
    [90, 260, 180, 160, 150, 110, 380, 160, 120, 80, 90, 70, 240, 150],
  )

  // 4. 配信履歴ログ
  let logsSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = [
    "実行日時",
    "企画ID",
    "会社名",
    "担当者名",
    "宛先メールアドレス",
    "配信グループ",
    "配信方式",
    "結果",
    "メッセージID / エラー詳細",
  ]
  styleHeaderRow_(logsSheet, logHeaders, "#334155")
  setColumnWidths_(logsSheet, [150, 90, 180, 120, 220, 160, 90, 80, 320])

  SpreadsheetApp.getUi().alert(
    "法人配信用シート4種（取引先リスト／法人署名マスタ／配信企画一覧／配信履歴ログ）を作成しました。\n\n" +
      "※「承認待ち」の企画は自動送信されません。確認後にステータスを「配信予約」へ切り替えると予約日時に自動配信されます。",
  )
}

/**
 * 15分おきの定時実行トリガーを登録
 */
function installTrigger15Min() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runScheduledDeliveries").timeBased().everyMinutes(15).create()
  SpreadsheetApp.getUi().alert("15分おきの定時法人メール配信トリガーを登録しました。")
}

/**
 * 登録済みの定時トリガーを解除
 */
function removeAllTriggers() {
  removeAllTriggers_(true)
}

function removeAllTriggers_(showAlert) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "runScheduledDeliveries") {
      ScriptApp.deleteTrigger(t)
      count++
    }
  })
  if (showAlert) {
    SpreadsheetApp.getUi().alert(`定時トリガーを ${count} 件解除しました。`)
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
      "法人向けの一斉配信で独自ドメイン到達率を安定させたい場合は Resend API の併用をおすすめします。",
  )
}

/**
 * 予約日時を過ぎた「配信予約」の企画を自動配信する（トリガー実行用）
 */
function runScheduledDeliveries() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(30000)) {
    Logger.log("別の法人配信ジョブが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const clientsSheet = ss.getSheetByName(SHEET_CLIENTS)
    const sigSheet = ss.getSheetByName(SHEET_SIGNATURES)
    const campaignsSheet = ss.getSheetByName(SHEET_CAMPAIGNS)
    const logsSheet = ss.getSheetByName(SHEET_LOGS)

    if (!clientsSheet || !sigSheet || !campaignsSheet || !logsSheet) {
      throw new Error("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    }

    const lastRow = campaignsSheet.getLastRow()
    if (lastRow <= 1) return

    const clients = loadActiveClients_(clientsSheet)
    const signatures = loadSignatures_(sigSheet)
    const campaigns = campaignsSheet.getRange(2, 1, lastRow - 1, 14).getValues()
    const now = new Date()

    for (let i = 0; i < campaigns.length; i++) {
      const rowNumber = i + 2
      const row = campaigns[i]
      const status = String(row[4] || "").trim()
      if (status !== STATUS_SCHEDULED) continue

      const scheduledAt = parseScheduledDate_(row[3])
      if (!scheduledAt) {
        updateCampaignResult_(
          campaignsSheet,
          rowNumber,
          STATUS_ERROR,
          0,
          0,
          0,
          "予約日時の形式が不正です（例: 2026-12-20 10:00）",
          "",
        )
        continue
      }
      if (scheduledAt.getTime() > now.getTime()) continue

      executeCampaignRow_(campaignsSheet, logsSheet, rowNumber, row, clients, signatures)
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 「配信企画一覧」で選択中の1行を自分宛にテスト送信する
 */
function testSendActiveCampaign() {
  const ui = SpreadsheetApp.getUi()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_CAMPAIGNS)
  const sigSheet = ss.getSheetByName(SHEET_SIGNATURES)
  if (!sheet || !sigSheet) {
    ui.alert("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    return
  }

  if (ss.getActiveSheet().getName() !== SHEET_CAMPAIGNS) {
    ui.alert(`「${SHEET_CAMPAIGNS}」シートの2行目以降を選択してから実行してください。`)
    return
  }

  const activeRange = sheet.getActiveRange()
  if (!activeRange || activeRange.getRow() <= 1) {
    ui.alert("テスト送信したい配信企画の行（2行目以降）を選択してから実行してください。")
    return
  }

  const rowNumber = activeRange.getRow()
  const row = sheet.getRange(rowNumber, 1, 1, 14).getValues()[0]
  const subjectTemplate = String(row[1] || "").trim()
  const bodyTemplate = String(row[6] || "").trim()
  const sigName = String(row[7] || "").trim()
  const providerPref = String(row[8] || "AUTO").trim()

  if (!subjectTemplate || !bodyTemplate) {
    ui.alert("件名または本文が空のためテスト送信できません。")
    return
  }

  const props = PropertiesService.getScriptProperties()
  const testEmail = (
    props.getProperty("TEST_RECIPIENT_EMAIL") || Session.getActiveUser().getEmail()
  ).trim()

  if (!testEmail) {
    ui.alert(
      "テスト送信先を取得できませんでした。スクリプトプロパティに TEST_RECIPIENT_EMAIL を設定してください。",
    )
    return
  }

  const provider = resolveProvider_(providerPref)
  const confirm = ui.alert(
    "法人テスト送信の確認",
    `${rowNumber}行目の企画を「${testEmail}」宛に1通だけテスト送信します（方式：${provider}）。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (confirm !== ui.Button.YES) return

  const signatures = loadSignatures_(sigSheet)
  const sigText = sigName && signatures[sigName] ? signatures[sigName] : ""
  const fullTemplate = sigText ? `${bodyTemplate}\n\n${sigText}` : bodyTemplate

  const sampleVars = {
    company: "株式会社サンプル商事",
    department: "総務部",
    name: "山田 太郎",
    email: testEmail,
    group: String(row[2] || "ALL").trim(),
    salesOwner: String(row[5] || "担当者").trim(),
  }

  const subject = "[テスト送信] " + renderTemplate_(subjectTemplate, sampleVars)
  const body = renderTemplate_(fullTemplate, sampleVars)

  try {
    const messageId = sendEmail_(provider, testEmail, subject, body)
    ui.alert(`テスト送信が完了しました。\n宛先：${testEmail}\n方式：${provider}\nID：${messageId}`)
  } catch (err) {
    ui.alert(`テスト送信エラー：\n${err && err.message ? err.message : String(err)}`)
  }
}

/**
 * 1企画を対象グループへ一斉送信する
 */
function executeCampaignRow_(campaignsSheet, logsSheet, rowNumber, row, allClients, signatures) {
  const campaignId = String(row[0] || `b2b_${rowNumber}`).trim()
  const subjectTemplate = String(row[1] || "").trim()
  const targetGroup = String(row[2] || "ALL").trim()
  const owner = String(row[5] || "").trim()
  const bodyTemplate = String(row[6] || "").trim()
  const sigName = String(row[7] || "").trim()
  const providerPref = String(row[8] || "AUTO").trim()

  if (!subjectTemplate || !bodyTemplate) {
    updateCampaignResult_(
      campaignsSheet,
      rowNumber,
      STATUS_ERROR,
      0,
      0,
      0,
      "件名または本文が空のため送信できません。",
      "",
    )
    return
  }

  const targets = allClients.filter((c) => {
    if (!targetGroup || targetGroup.toUpperCase() === "ALL") return true
    return c.group === targetGroup
  })

  if (targets.length === 0) {
    updateCampaignResult_(
      campaignsSheet,
      rowNumber,
      STATUS_ERROR,
      0,
      0,
      0,
      `対象グループ「${targetGroup}」に有効な取引先が0件です。`,
      "",
    )
    return
  }

  const provider = resolveProvider_(providerPref)
  if (provider === "GMAIL") {
    const remaining = MailApp.getRemainingDailyQuota()
    if (remaining < targets.length) {
      updateCampaignResult_(
        campaignsSheet,
        rowNumber,
        STATUS_ERROR,
        targets.length,
        0,
        targets.length,
        `Gmail残り送信枠（${remaining}通）が対象件数（${targets.length}件）を下回るため中止しました。Resend APIへ切替をご検討ください。`,
        "",
      )
      return
    }
  }

  const sigText = sigName && signatures[sigName] ? signatures[sigName] : ""
  const fullTemplate = sigText ? `${bodyTemplate}\n\n${sigText}` : bodyTemplate

  campaignsSheet.getRange(rowNumber, 5).setValue(STATUS_SENDING)
  SpreadsheetApp.flush()

  let successCount = 0
  let failCount = 0
  let logRows = []
  let interrupted = false
  const startedMs = Date.now()
  const MAX_RUNTIME_MS = 270 * 1000 // GAS 6分上限に対して4.5分で安全中断
  const tz = Session.getScriptTimeZone()

  function flushLogs_() {
    if (logRows.length > 0) {
      logsSheet.getRange(logsSheet.getLastRow() + 1, 1, logRows.length, 9).setValues(logRows)
      logRows = []
      SpreadsheetApp.flush()
    }
  }

  for (let i = 0; i < targets.length; i++) {
    if (Date.now() - startedMs >= MAX_RUNTIME_MS) {
      interrupted = true
      break
    }
    const client = targets[i]
    const vars = {
      company: client.company,
      department: client.department,
      name: client.name,
      email: client.email,
      group: client.group,
      salesOwner: client.salesOwner || owner,
    }
    const subject = renderTemplate_(subjectTemplate, vars)
    const body = renderTemplate_(fullTemplate, vars)
    const sentAt = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss")

    try {
      const msgId = sendEmail_(provider, client.email, subject, body)
      successCount++
      logRows.push([
        sentAt,
        campaignId,
        client.company,
        client.name,
        client.email,
        client.group,
        provider,
        "成功",
        msgId,
      ])
    } catch (err) {
      failCount++
      const msg = err && err.message ? err.message : String(err)
      logRows.push([
        sentAt,
        campaignId,
        client.company,
        client.name,
        client.email,
        client.group,
        provider,
        "失敗",
        msg.slice(0, 300),
      ])
    }

    if (logRows.length >= 50) {
      flushLogs_()
    }
    Utilities.sleep(provider === "RESEND" ? 600 : 300)
  }

  flushLogs_()

  const finishedAt = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss")
  const processedCount = successCount + failCount
  const remainingCount = targets.length - processedCount
  const finalStatus = interrupted
    ? "途中中断（残りあり）"
    : failCount === 0
      ? STATUS_SENT
      : successCount > 0
        ? STATUS_SENT
        : STATUS_ERROR
  const note = interrupted
    ? `実行時間上限（4.5分）のため安全中断（処理済 ${processedCount}社／未送信 ${remainingCount}社・配信履歴ログを確認してから残りのみ再送してください）`
    : failCount === 0
      ? `${provider}で全${successCount}社への配信が完了しました`
      : `${provider}で配信完了（成功 ${successCount}件／失敗 ${failCount}件・詳細は配信履歴ログ参照）`

  updateCampaignResult_(
    campaignsSheet,
    rowNumber,
    finalStatus,
    targets.length,
    successCount,
    failCount,
    note,
    finishedAt,
  )
}

function loadActiveClients_(sheet) {
  const lastRow = sheet.getLastRow()
  if (lastRow <= 1) return []
  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues()
  const seen = {}
  const list = []

  for (let i = 0; i < values.length; i++) {
    const row = values[i]
    const email = String(row[4] || "")
      .trim()
      .toLowerCase()
    const status = String(row[6] || "").trim()
    if (!email || !email.includes("@")) continue
    if (status !== CLIENT_ACTIVE) continue
    if (seen[email]) continue
    seen[email] = true

    list.push({
      id: String(row[0] || "").trim(),
      company: String(row[1] || "").trim(),
      department: String(row[2] || "").trim(),
      name: String(row[3] || "").trim() || "ご担当者",
      email: email,
      group: String(row[5] || "").trim(),
      salesOwner: String(row[7] || "").trim(),
    })
  }
  return list
}

function loadSignatures_(sheet) {
  const lastRow = sheet.getLastRow()
  if (lastRow <= 1) return {}
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues()
  const map = {}
  values.forEach((row) => {
    const key = String(row[0] || "").trim()
    if (key) map[key] = String(row[1] || "")
  })
  return map
}

function updateCampaignResult_(
  sheet,
  rowNumber,
  status,
  targetCount,
  successCount,
  failCount,
  note,
  finishedAt,
) {
  sheet.getRange(rowNumber, 5).setValue(status)
  sheet
    .getRange(rowNumber, 10, 1, 5)
    .setValues([[targetCount, successCount, failCount, note, finishedAt]])
}

/* ==========================================================================
 * 共通ヘルパー（差し込み展開・送信プロバイダ切替：GmailApp / Resend API）
 * ========================================================================== */

function resolveProvider_(rowProvider) {
  const pref = String(rowProvider || "")
    .trim()
    .toUpperCase()
  if (pref === "RESEND") return "RESEND"
  if (pref === "GMAIL") return "GMAIL"

  const props = PropertiesService.getScriptProperties()
  const propProvider = String(props.getProperty("DELIVERY_PROVIDER") || "AUTO")
    .trim()
    .toUpperCase()
  if (propProvider === "RESEND") return "RESEND"
  if (propProvider === "GMAIL") return "GMAIL"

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
    throw new Error(
      "Resend API設定が不足しています。スクリプトプロパティに RESEND_API_KEY と RESEND_FROM を設定してください。",
    )
  }

  const payload = {
    from: fromAddress,
    to: [to],
    subject: subject,
    text: body,
  }
  if (replyTo) {
    payload.reply_to = replyTo
  }

  const response = UrlFetchApp.fetch("https://api.resend.com/emails", {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: `Bearer ${apiKey}`,
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  })

  const code = response.getResponseCode()
  const text = response.getContentText()
  if (code < 200 || code >= 300) {
    throw new Error(`Resend APIエラー (HTTP ${code}): ${text}`)
  }

  const json = JSON.parse(text)
  return json && json.id ? String(json.id) : "resend-ok"
}

function renderTemplate_(template, vars) {
  return String(template || "")
    .replace(/\{\{\s*会社名\s*\}\}/g, vars.company || "")
    .replace(/\{\{\s*company\s*\}\}/g, vars.company || "")
    .replace(/\{\{\s*部署\s*\}\}/g, vars.department || "")
    .replace(/\{\{\s*担当者名\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*name\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*担当営業\s*\}\}/g, vars.salesOwner || "")
    .replace(/\{\{\s*email\s*\}\}/g, vars.email || "")
    .replace(/\{\{\s*グループ\s*\}\}/g, vars.group || "")
}

function parseScheduledDate_(cellValue) {
  if (cellValue instanceof Date && !Number.isNaN(cellValue.getTime())) {
    return cellValue
  }
  const str = String(cellValue || "").trim()
  if (!str) return null
  const normalized = str.replace(/\//g, "-").replace(" ", "T")
  const d = new Date(normalized)
  return Number.isNaN(d.getTime()) ? null : d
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
