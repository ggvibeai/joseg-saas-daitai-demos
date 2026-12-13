/**
 * ブラストメール代替：Googleスプレッドシート＋GAS 一斉メール配信＆リスト分類スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けるだけで、
 * 「顧客リスト」シートのセグメント分類をもとに、「配信予約一覧」シートの予約日時に合わせて
 * 差し込み変数（{{name}} / {{company}} / {{email}} / {{segment}}）付きで自動一斉配信できます。
 *
 * 対応配信方式（外部ライブラリ不要）：
 * - GmailApp（無料枠：通常Gmail 1日100通／Google Workspace 1日1,500通）
 * - Resend API（公式APIキー設定時：独自ドメインSPF/DKIM対応・到達率向上）
 *
 * 使い方：同梱の README.md に沿って設定してください。
 */

const SHEET_CONTACTS = "顧客リスト"
const SHEET_CAMPAIGNS = "配信予約一覧"
const SHEET_LOGS = "配信ログ"

const CONTACT_ACTIVE = "有効"
const STATUS_DRAFT = "下書き"
const STATUS_SCHEDULED = "予約待ち"
const STATUS_SENDING = "配信中"
const STATUS_SENT = "配信済"
const STATUS_ERROR = "エラー"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("メール一斉配信")
    .addItem("1. 配信用シート3種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 今すぐ予約チェック＆一斉配信を実行", "runScheduledDeliveries")
    .addItem("3. 選択中の配信行を自分宛にテスト送信", "testSendActiveCampaign")
    .addItem("4. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addSeparator()
    .addItem("5. 定時トリガーを登録（15分おき）", "installTrigger15Min")
    .addItem("6. 定時トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 「顧客リスト」「配信予約一覧」「配信ログ」の3シートを初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 顧客リスト
  let contactsSheet = ss.getSheetByName(SHEET_CONTACTS)
  if (!contactsSheet) {
    contactsSheet = ss.insertSheet(SHEET_CONTACTS)
  }
  const contactHeaders = [
    "顧客ID",
    "氏名",
    "会社名",
    "メールアドレス",
    "セグメント",
    "ステータス（有効 / 配信停止 / バウンス）",
    "登録日",
    "メモ",
  ]
  styleHeaderRow_(contactsSheet, contactHeaders, "#0f766e")
  if (contactsSheet.getLastRow() === 1) {
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd")
    contactsSheet.appendRow([
      "c_001",
      "山田 太郎",
      "株式会社サンプル商事",
      "sample1@example.com",
      "既存取引先",
      CONTACT_ACTIVE,
      today,
      "サンプル読者（実アドレスへ書き換えてご利用ください）",
    ])
    contactsSheet.appendRow([
      "c_002",
      "佐藤 花子",
      "テスト工業株式会社",
      "sample2@example.com",
      "展示会名刺",
      "配信停止",
      today,
      "配信停止ステータスは自動スキップされます",
    ])
  }
  setColumnWidths_(contactsSheet, [90, 140, 200, 220, 150, 180, 110, 240])

  // 2. 配信予約一覧
  let campaignsSheet = ss.getSheetByName(SHEET_CAMPAIGNS)
  if (!campaignsSheet) {
    campaignsSheet = ss.insertSheet(SHEET_CAMPAIGNS)
  }
  const campaignHeaders = [
    "配信ID",
    "メール件名（差し込み可）",
    "対象セグメント（ALL または セグメント名）",
    "予約日時（YYYY-MM-DD HH:mm）",
    "ステータス（下書き / 予約待ち / 配信済 / エラー）",
    "本文（{{name}} / {{company}} / {{segment}} 対応）",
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
      "camp_001",
      "【ご案内】{{company}} {{name}}様へ今月のお知らせ",
      "既存取引先",
      sampleDate,
      STATUS_DRAFT,
      "{{company}}\n{{name}} 様\n\nいつもお世話になっております。\n対象リスト（{{segment}}）の皆様へ最新のご案内をお送りします。\n\n※配信停止をご希望の場合は、本メールへ「配信停止希望」とご返信ください。",
      "AUTO",
      "",
      "",
      "",
      "ステータスを「予約待ち」にすると予約日時に自動配信されます",
      "",
    ])
  }
  setColumnWidths_(campaignsSheet, [90, 260, 180, 160, 140, 380, 130, 80, 90, 70, 240, 150])

  // 3. 配信ログ
  let logsSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = [
    "実行日時",
    "配信ID",
    "宛先メールアドレス",
    "氏名",
    "セグメント",
    "配信方式",
    "結果",
    "メッセージID / エラー詳細",
  ]
  styleHeaderRow_(logsSheet, logHeaders, "#334155")
  setColumnWidths_(logsSheet, [150, 100, 220, 130, 140, 90, 80, 320])

  SpreadsheetApp.getUi().alert(
    "シート3種（顧客リスト／配信予約一覧／配信ログ）を作成しました。\n\n" +
      "・Gmail無料枠で試す場合：そのままテスト送信できます。\n" +
      "・Resend APIで送る場合：Apps Scriptの「プロジェクトの設定 → スクリプト プロパティ」に RESEND_API_KEY と RESEND_FROM を登録してください。",
  )
}

/**
 * 15分おきの定時実行トリガーを登録（重複防止のため既存を削除してから登録）
 */
function installTrigger15Min() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runScheduledDeliveries").timeBased().everyMinutes(15).create()
  SpreadsheetApp.getUi().alert("15分おきの定時メール配信トリガーを登録しました。")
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
      "上限を超える規模の配信には Resend API または専用配信サービスをご利用ください。",
  )
}

/**
 * 予約日時を過ぎた「予約待ち」の配信を一斉送信する（トリガー実行用）
 */
function runScheduledDeliveries() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(30000)) {
    Logger.log("別の配信ジョブが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const contactsSheet = ss.getSheetByName(SHEET_CONTACTS)
    const campaignsSheet = ss.getSheetByName(SHEET_CAMPAIGNS)
    const logsSheet = ss.getSheetByName(SHEET_LOGS)

    if (!contactsSheet || !campaignsSheet || !logsSheet) {
      throw new Error("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    }

    const lastRow = campaignsSheet.getLastRow()
    if (lastRow <= 1) return

    const contacts = loadActiveContacts_(contactsSheet)
    const campaigns = campaignsSheet.getRange(2, 1, lastRow - 1, 12).getValues()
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
          "予約日時の形式が不正です（例: 2026-12-20 09:00）",
          "",
        )
        continue
      }
      if (scheduledAt.getTime() > now.getTime()) continue

      executeCampaignRow_(campaignsSheet, logsSheet, rowNumber, row, contacts)
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 「配信予約一覧」で選択中の1行を自分宛にテスト送信する
 */
function testSendActiveCampaign() {
  const ui = SpreadsheetApp.getUi()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_CAMPAIGNS)
  if (!sheet) {
    ui.alert(`シート「${SHEET_CAMPAIGNS}」が見つかりません。`)
    return
  }

  const activeSheet = ss.getActiveSheet()
  if (activeSheet.getName() !== SHEET_CAMPAIGNS) {
    ui.alert(`「${SHEET_CAMPAIGNS}」シートの2行目以降を選択してから実行してください。`)
    return
  }

  const activeRange = sheet.getActiveRange()
  if (!activeRange || activeRange.getRow() <= 1) {
    ui.alert("テスト送信したい配信行（2行目以降）を選択してから実行してください。")
    return
  }

  const rowNumber = activeRange.getRow()
  const row = sheet.getRange(rowNumber, 1, 1, 12).getValues()[0]
  const subjectTemplate = String(row[1] || "").trim()
  const bodyTemplate = String(row[5] || "").trim()
  const providerPref = String(row[6] || "AUTO").trim()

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
      "テスト送信先メールアドレスを取得できませんでした。スクリプトプロパティに TEST_RECIPIENT_EMAIL を設定してください。",
    )
    return
  }

  const provider = resolveProvider_(providerPref)
  const confirm = ui.alert(
    "テスト送信の確認",
    `${rowNumber}行目の配信を「${testEmail}」宛に1通だけテスト送信します（方式：${provider}）。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (confirm !== ui.Button.YES) return

  const sampleVars = {
    name: "テスト太郎",
    company: "株式会社テスト",
    email: testEmail,
    segment: String(row[2] || "ALL").trim(),
  }
  const subject = "[テスト送信] " + renderTemplate_(subjectTemplate, sampleVars)
  const body = renderTemplate_(bodyTemplate, sampleVars)

  try {
    const messageId = sendEmail_(provider, testEmail, subject, body)
    ui.alert(`テスト送信が完了しました。\n宛先：${testEmail}\n方式：${provider}\nID：${messageId}`)
  } catch (err) {
    ui.alert(`テスト送信エラー：\n${err && err.message ? err.message : String(err)}`)
  }
}

/**
 * 1つの配信企画行を対象セグメントへ一斉送信する
 */
function executeCampaignRow_(campaignsSheet, logsSheet, rowNumber, row, allActiveContacts) {
  const campaignId = String(row[0] || `row_${rowNumber}`).trim()
  const subjectTemplate = String(row[1] || "").trim()
  const targetSegment = String(row[2] || "ALL").trim()
  const bodyTemplate = String(row[5] || "").trim()
  const providerPref = String(row[6] || "AUTO").trim()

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

  const targets = allActiveContacts.filter((c) => {
    if (!targetSegment || targetSegment.toUpperCase() === "ALL") return true
    return c.segment === targetSegment
  })

  if (targets.length === 0) {
    updateCampaignResult_(
      campaignsSheet,
      rowNumber,
      STATUS_ERROR,
      0,
      0,
      0,
      `対象セグメント「${targetSegment}」に有効な読者が0件です。`,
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
      logsSheet.getRange(logsSheet.getLastRow() + 1, 1, logRows.length, 8).setValues(logRows)
      logRows = []
      SpreadsheetApp.flush()
    }
  }

  for (let i = 0; i < targets.length; i++) {
    if (Date.now() - startedMs >= MAX_RUNTIME_MS) {
      interrupted = true
      break
    }

    const contact = targets[i]
    const vars = {
      name: contact.name,
      company: contact.company,
      email: contact.email,
      segment: contact.segment,
    }
    const subject = renderTemplate_(subjectTemplate, vars)
    const body = renderTemplate_(bodyTemplate, vars)
    const sentAt = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss")

    try {
      const msgId = sendEmail_(provider, contact.email, subject, body)
      successCount++
      logRows.push([
        sentAt,
        campaignId,
        contact.email,
        contact.name,
        contact.segment,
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
        contact.email,
        contact.name,
        contact.segment,
        provider,
        "失敗",
        msg.slice(0, 300),
      ])
    }

    if (logRows.length >= 50) {
      flushLogs_()
    }

    // APIレート制限・スパム誤判定回避のための短いインターバル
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
    ? `実行時間上限（4.5分）のため安全中断（処理済 ${processedCount}件／未送信 ${remainingCount}件・配信ログで送信済みを確認してから残りのみ再送してください）`
    : failCount === 0
      ? `${provider}で全${successCount}件の配信が完了しました`
      : `${provider}で配信完了（成功 ${successCount}件／失敗 ${failCount}件・詳細は配信ログ参照）`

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

function loadActiveContacts_(sheet) {
  const lastRow = sheet.getLastRow()
  if (lastRow <= 1) return []
  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues()
  const seen = {}
  const list = []

  for (let i = 0; i < values.length; i++) {
    const row = values[i]
    const email = String(row[3] || "")
      .trim()
      .toLowerCase()
    const status = String(row[5] || "").trim()
    if (!email || !email.includes("@")) continue
    if (status !== CONTACT_ACTIVE) continue
    if (seen[email]) continue
    seen[email] = true

    list.push({
      id: String(row[0] || "").trim(),
      name: String(row[1] || "").trim() || "お客様",
      company: String(row[2] || "").trim(),
      email: email,
      segment: String(row[4] || "").trim(),
    })
  }
  return list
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
    .getRange(rowNumber, 8, 1, 5)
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
    .replace(/\{\{\s*name\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*氏名\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*company\s*\}\}/g, vars.company || "")
    .replace(/\{\{\s*会社名\s*\}\}/g, vars.company || "")
    .replace(/\{\{\s*email\s*\}\}/g, vars.email || "")
    .replace(/\{\{\s*segment\s*\}\}/g, vars.segment || "")
    .replace(/\{\{\s*セグメント\s*\}\}/g, vars.segment || "")
}

function parseScheduledDate_(cellValue) {
  if (cellValue instanceof Date && !Number.isNaN(cellValue.getTime())) {
    return cellValue
  }
  const str = String(cellValue || "").trim()
  if (!str) return null
  const normalized = str.replace(/\//g, "-").replace(/\s+/, "T")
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
