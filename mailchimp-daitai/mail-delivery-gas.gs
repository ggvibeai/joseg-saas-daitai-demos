/**
 * Mailchimp代替：Googleスプレッドシート＋GAS セグメント予約配信＆配信解除受付スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付け、
 * スクリプトプロパティに Resend APIキー（またはGmail利用設定）を登録すると、
 * 以下の一連のメルマガ運用を外部ライブラリなしで自動実行できます。
 *
 * 主な機能：
 * 1. 「読者リスト」シートのタグ（セグメント）＆ステータス（配信OKのみ）で対象者を自動抽出
 * 2. 「配信予約」シートの予約日時を過ぎたキャンペーンを定時トリガーで自動一斉配信
 * 3. 配信エンジンは Resend API（推奨）または GmailApp（小規模テスト向け）を選択可能
 * 4. 配信解除（オプトアウト）受付用 doGet Webhook（HMAC署名トークン検証付き）で
 *    読者がクリックするだけで「読者リスト」のステータスを自動で「配信停止」へ更新
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_SUBSCRIBERS = "読者リスト"
const SHEET_CAMPAIGNS = "配信予約"
const SHEET_LOGS = "配信ログ"

const SUB_STATUS_ACTIVE = "配信OK"
const SUB_STATUS_UNSUB = "配信停止"
const SUB_STATUS_BOUNCE = "バウンス"

const CAMP_STATUS_DRAFT = "下書き"
const CAMP_STATUS_SCHEDULED = "予約待ち"
const CAMP_STATUS_SENT = "配信済"
const CAMP_STATUS_ERROR = "エラー"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("メルマガ配信")
    .addItem("1. シートを初期作成（読者・配信予約・ログ）", "setupSheets")
    .addSeparator()
    .addItem("2. 今すぐ予約チェック＆セグメント配信を実行", "runScheduledCampaigns")
    .addItem("3. 選択中の配信予約を自分宛てにテスト送信", "sendTestActiveCampaign")
    .addSeparator()
    .addItem("4. 定時配信トリガーを登録（15分おき）", "installTrigger15Min")
    .addItem("5. 定時配信トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 3つのシート（読者リスト・配信予約・配信ログ）を初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 読者リスト
  let subSheet = ss.getSheetByName(SHEET_SUBSCRIBERS)
  if (!subSheet) {
    subSheet = ss.insertSheet(SHEET_SUBSCRIBERS)
  }
  const subHeaders = [
    "読者ID",
    "氏名",
    "メールアドレス",
    "会社名",
    "セグメントタグ（カンマ区切り）",
    "ステータス（配信OK / 配信停止 / バウンス）",
    "登録経路",
    "最終配信日時",
    "配信停止日時",
    "メモ",
  ]
  styleHeaderRow_(subSheet, subHeaders, "#0f766e")
  if (subSheet.getLastRow() === 1) {
    subSheet.appendRow([
      "sub_001",
      "山田 太郎",
      "sample-reader@example.com",
      "株式会社サンプル商事",
      "見込み客,ウェビナー参加",
      SUB_STATUS_ACTIVE,
      "資料請求フォーム",
      "",
      "",
      "テスト用サンプル読者（本番前に削除・差し替えしてください）",
    ])
  }
  setColumnWidths_(subSheet, [100, 140, 230, 180, 220, 130, 150, 160, 160, 240])

  // 2. 配信予約
  let campSheet = ss.getSheetByName(SHEET_CAMPAIGNS)
  if (!campSheet) {
    campSheet = ss.insertSheet(SHEET_CAMPAIGNS)
  }
  const campHeaders = [
    "配信ID",
    "件名",
    "対象セグメント（空欄または「全員」で配信OK全員）",
    "予約日時（YYYY-MM-DD HH:mm）",
    "ステータス（下書き / 予約待ち / 配信済 / エラー）",
    "配信エンジン（Resend / Gmail）",
    "本文（{{name}} / {{company}} / {{unsubscribe_url}} 差し込み可）",
    "送信成功数",
    "実行結果メモ",
    "実配信日時",
  ]
  styleHeaderRow_(campSheet, campHeaders, "#0d9488")
  if (campSheet.getLastRow() === 1) {
    const sampleDate = Utilities.formatDate(
      new Date(Date.now() + 60 * 60 * 1000),
      Session.getScriptTimeZone(),
      "yyyy-MM-dd HH:mm",
    )
    campSheet.appendRow([
      "camp_001",
      "【サンプル】今月のお知らせ＆最新事例のご案内",
      "見込み客",
      sampleDate,
      CAMP_STATUS_DRAFT,
      "Resend",
      "{{company}}\n{{name}} 様\n\nいつもお世話になっております。\n今月の最新情報をお届けします。\n\n---\n配信停止はこちら：\n{{unsubscribe_url}}",
      0,
      "",
      "",
    ])
  }
  setColumnWidths_(campSheet, [100, 260, 200, 170, 120, 140, 420, 100, 260, 160])

  // 3. 配信ログ
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = [
    "実行日時",
    "配信ID",
    "宛先メールアドレス",
    "配信エンジン",
    "結果",
    "メッセージID / エラー詳細",
  ]
  styleHeaderRow_(logSheet, logHeaders, "#334155")
  setColumnWidths_(logSheet, [160, 100, 230, 110, 90, 320])

  // 配信解除トークン用の秘密鍵が未設定なら自動生成して保存
  const props = PropertiesService.getScriptProperties()
  if (!props.getProperty("UNSUBSCRIBE_SECRET")) {
    props.setProperty("UNSUBSCRIBE_SECRET", Utilities.getUuid().replace(/-/g, ""))
  }

  SpreadsheetApp.getUi().alert(
    "3つのシート（読者リスト・配信予約・配信ログ）を初期作成しました。\n\n" +
      "次は README.md に沿って Apps Script の「スクリプトプロパティ」へ Resend APIキー等を設定してください。",
  )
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

/**
 * 15分おきの定時配信トリガーを登録（重複防止あり）
 */
function installTrigger15Min() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runScheduledCampaigns").timeBased().everyMinutes(15).create()
  SpreadsheetApp.getUi().alert("15分おきの定時メルマガ配信トリガーを登録しました。")
}

/**
 * 定時配信トリガーをすべて解除
 */
function removeAllTriggers() {
  removeAllTriggers_(true)
}

function removeAllTriggers_(showAlert) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "runScheduledCampaigns") {
      ScriptApp.deleteTrigger(t)
      count++
    }
  })
  if (showAlert) {
    SpreadsheetApp.getUi().alert(`定時配信トリガーを ${count} 件解除しました。`)
  }
}

/**
 * 予約時刻を過ぎた「予約待ち」キャンペーンを順番にセグメント配信する（トリガー実行用）
 */
function runScheduledCampaigns() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(30000)) {
    Logger.log("別の配信ジョブが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const campSheet = ss.getSheetByName(SHEET_CAMPAIGNS)
    const subSheet = ss.getSheetByName(SHEET_SUBSCRIBERS)
    const logSheet = ss.getSheetByName(SHEET_LOGS)

    if (!campSheet || !subSheet || !logSheet) {
      throw new Error("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    }

    const campLastRow = campSheet.getLastRow()
    if (campLastRow <= 1) return

    const campRows = campSheet.getRange(2, 1, campLastRow - 1, 10).getValues()
    const now = new Date()

    for (let i = 0; i < campRows.length; i++) {
      const rowNumber = i + 2
      const row = campRows[i]
      const status = String(row[4] || "").trim()
      if (status !== CAMP_STATUS_SCHEDULED) continue

      const scheduledAt = parseDateCell_(row[3])
      if (!scheduledAt) {
        writeCampaignResult_(
          campSheet,
          rowNumber,
          CAMP_STATUS_ERROR,
          0,
          "予約日時の形式が不正です（例: 2026-12-20 09:00）",
          "",
        )
        continue
      }
      if (scheduledAt.getTime() > now.getTime()) {
        continue
      }

      executeCampaignRow_(ss, campSheet, subSheet, logSheet, rowNumber, row)
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 配信予約シートで選択中の1行を自分のメールアドレス宛てにテスト送信
 */
function sendTestActiveCampaign() {
  const ui = SpreadsheetApp.getUi()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const campSheet = ss.getSheetByName(SHEET_CAMPAIGNS)
  if (!campSheet) {
    ui.alert(`シート「${SHEET_CAMPAIGNS}」が見つかりません。`)
    return
  }

  const activeSheet = ss.getActiveSheet()
  if (activeSheet.getName() !== SHEET_CAMPAIGNS) {
    ui.alert(`「${SHEET_CAMPAIGNS}」シートを開いて、テストしたい行を選択してから実行してください。`)
    return
  }

  const activeRange = campSheet.getActiveRange()
  if (!activeRange || activeRange.getRow() <= 1) {
    ui.alert("テスト送信したい配信行（2行目以降）を選択してから実行してください。")
    return
  }

  const rowNumber = activeRange.getRow()
  const row = campSheet.getRange(rowNumber, 1, 1, 10).getValues()[0]
  const props = PropertiesService.getScriptProperties()
  const testEmail = props.getProperty("TEST_EMAIL") || Session.getActiveUser().getEmail()
  if (!testEmail) {
    ui.alert(
      "テスト送信先メールアドレスが取得できません。スクリプトプロパティ TEST_EMAIL を設定してください。",
    )
    return
  }

  const confirm = ui.alert(
    "テスト送信の確認",
    `${rowNumber}行目の件名「${row[1]}」を ${testEmail} 宛てに1通テスト送信します。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (confirm !== ui.Button.YES) return

  const engine = String(row[5] || "Resend").trim()
  const subject = `[テスト送信] ${String(row[1] || "").trim()}`
  const body = renderMailBody_(String(row[6] || ""), {
    name: "テスト受信者",
    company: "テスト株式会社",
    email: testEmail,
  })

  try {
    const messageId = sendEmailByEngine_(engine, testEmail, subject, body)
    ui.alert(`テスト送信が完了しました。\nエンジン：${engine}\nメッセージID：${messageId}`)
  } catch (err) {
    ui.alert(`テスト送信でエラーが発生しました：\n${err && err.message ? err.message : err}`)
  }
}

/**
 * 1つの配信予約行を対象セグメント全員へ配信する
 */
function executeCampaignRow_(ss, campSheet, subSheet, logSheet, rowNumber, campRow) {
  const campaignId = String(campRow[0] || `camp_${rowNumber}`).trim()
  const subject = String(campRow[1] || "").trim()
  const targetSegment = String(campRow[2] || "").trim()
  const engine = String(campRow[5] || "Resend").trim()
  const rawBody = String(campRow[6] || "").trim()

  if (!subject || !rawBody) {
    writeCampaignResult_(
      campSheet,
      rowNumber,
      CAMP_STATUS_ERROR,
      0,
      "件名または本文が空のため配信できません。",
      "",
    )
    return
  }

  const subLastRow = subSheet.getLastRow()
  if (subLastRow <= 1) {
    writeCampaignResult_(
      campSheet,
      rowNumber,
      CAMP_STATUS_ERROR,
      0,
      "読者リストにデータがありません。",
      "",
    )
    return
  }

  const subRows = subSheet.getRange(2, 1, subLastRow - 1, 10).getValues()
  const targets = []
  for (let i = 0; i < subRows.length; i++) {
    const sRow = subRows[i]
    const subRowNum = i + 2
    const status = String(sRow[5] || "").trim()
    const email = String(sRow[2] || "").trim()
    const tagsRaw = String(sRow[4] || "")
    if (status !== SUB_STATUS_ACTIVE || !email) continue
    if (!matchesSegment_(tagsRaw, targetSegment)) continue

    targets.push({
      rowNumber: subRowNum,
      name: String(sRow[1] || "").trim() || "ご担当者",
      email: email,
      company: String(sRow[3] || "").trim(),
    })
  }

  if (targets.length === 0) {
    writeCampaignResult_(
      campSheet,
      rowNumber,
      CAMP_STATUS_ERROR,
      0,
      `対象セグメント「${targetSegment || "全員"}」に一致する配信OK読者が0件でした。`,
      "",
    )
    return
  }

  let successCount = 0
  let errorCount = 0
  let interrupted = false
  const startedMs = Date.now()
  const MAX_RUNTIME_MS = 270 * 1000
  const lastErrors = []
  const nowStr = formatNow_()

  campSheet.getRange(rowNumber, 5).setValue("配信中")
  SpreadsheetApp.flush()
  for (let i = 0; i < targets.length; i++) {
    if (Date.now() - startedMs >= MAX_RUNTIME_MS) {
      interrupted = true
      break
    }
    const reader = targets[i]
    const renderedBody = renderMailBody_(rawBody, reader)
    try {
      const msgId = sendEmailByEngine_(engine, reader.email, subject, renderedBody)
      successCount++
      subSheet.getRange(reader.rowNumber, 8).setValue(nowStr)
      logSheet.appendRow([formatNow_(), campaignId, reader.email, engine, "成功", msgId])
    } catch (err) {
      errorCount++
      const msg = err && err.message ? err.message : String(err)
      lastErrors.push(`${reader.email}: ${msg}`)
      logSheet.appendRow([
        formatNow_(),
        campaignId,
        reader.email,
        engine,
        "失敗",
        msg.slice(0, 400),
      ])
    }
    // APIレート制限配慮（Resend無料枠は毎秒2リクエスト上限）
    Utilities.sleep(600)
  }

  const remainingCount = targets.length - (successCount + errorCount)
  const finalStatus = interrupted
    ? "途中中断（残りあり）"
    : errorCount === 0
      ? CAMP_STATUS_SENT
      : successCount > 0
        ? CAMP_STATUS_SENT
        : CAMP_STATUS_ERROR
  const note = interrupted
    ? `実行時間上限（4.5分）のため安全中断（処理済 ${successCount + errorCount} 件／未送信 ${remainingCount} 件・ログを確認してください）`
    : errorCount === 0
      ? `配信完了（成功 ${successCount} 件）`
      : `成功 ${successCount} 件 / 失敗 ${errorCount} 件（先頭エラー: ${lastErrors[0].slice(0, 180)}）`

  writeCampaignResult_(campSheet, rowNumber, finalStatus, successCount, note, formatNow_())
}

function matchesSegment_(tagsRaw, targetSegment) {
  if (!targetSegment || targetSegment === "全員" || targetSegment.toLowerCase() === "all") {
    return true
  }
  const readerTags = tagsRaw
    .split(/[,、\s]+/)
    .map((t) => t.trim())
    .filter(Boolean)
  const requiredTags = targetSegment
    .split(/[,、]+/)
    .map((t) => t.trim())
    .filter(Boolean)
  // 指定セグメントのいずれかに一致すれば対象（OR条件）
  return requiredTags.some((req) => readerTags.includes(req))
}

function renderMailBody_(template, reader) {
  const unsubscribeUrl = buildUnsubscribeUrl_(reader.email)
  let body = template
    .replace(/\{\{\s*name\s*\}\}/g, reader.name || "")
    .replace(/\{\{\s*company\s*\}\}/g, reader.company || "")
    .replace(/\{\{\s*email\s*\}\}/g, reader.email || "")

  if (/\{\{\s*unsubscribe_url\s*\}\}/.test(body)) {
    body = body.replace(
      /\{\{\s*unsubscribe_url\s*\}\}/g,
      unsubscribeUrl || "（配信停止ご希望の方は本メールへご返信ください）",
    )
  } else if (unsubscribeUrl) {
    body += `\n\n---\n配信停止をご希望の場合は、以下のURLをクリックしてください。\n${unsubscribeUrl}`
  }
  return body
}

function writeCampaignResult_(sheet, rowNumber, status, sentCount, note, sentAt) {
  sheet.getRange(rowNumber, 5).setValue(status)
  sheet.getRange(rowNumber, 8).setValue(sentCount)
  sheet.getRange(rowNumber, 9).setValue(note)
  if (sentAt) sheet.getRange(rowNumber, 10).setValue(sentAt)
}

/* ==========================================================================
 * 配信エンジン（Resend API / GmailApp）
 * 必要なスクリプトプロパティ（Resend利用時）：
 *   RESEND_API_KEY : Resend公式で発行したAPIキー（re_...）
 *   FROM_EMAIL     : 認証済みドメインの送信元アドレス（例: news@example.com）
 *   FROM_NAME      : 送信者表示名（任意、例: 株式会社サンプル）
 * ========================================================================== */

function sendEmailByEngine_(engine, toEmail, subject, plainTextBody) {
  const normalized = String(engine || "Resend")
    .trim()
    .toLowerCase()
  if (normalized === "gmail" || normalized === "gmailapp") {
    return sendViaGmail_(toEmail, subject, plainTextBody)
  }
  return sendViaResend_(toEmail, subject, plainTextBody)
}

function sendViaResend_(toEmail, subject, plainTextBody) {
  const props = PropertiesService.getScriptProperties()
  const apiKey = props.getProperty("RESEND_API_KEY")
  const fromEmail = props.getProperty("FROM_EMAIL")
  const fromName = props.getProperty("FROM_NAME") || ""
  const replyTo = props.getProperty("REPLY_TO_EMAIL") || ""

  if (!apiKey || !fromEmail) {
    throw new Error(
      "Resend設定が不足しています。スクリプトプロパティに RESEND_API_KEY と FROM_EMAIL を設定してください。",
    )
  }

  const fromHeader = fromName ? `${fromName} <${fromEmail}>` : fromEmail
  const payload = {
    from: fromHeader,
    to: [toEmail],
    subject: subject,
    text: plainTextBody,
  }
  if (replyTo) {
    payload.reply_to = replyTo
  }

  const res = UrlFetchApp.fetch("https://api.resend.com/emails", {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: `Bearer ${apiKey}`,
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  })

  const code = res.getResponseCode()
  const body = res.getContentText()
  if (code < 200 || code >= 300) {
    throw new Error(`Resend APIエラー (HTTP ${code}): ${body}`)
  }

  const json = JSON.parse(body)
  return json && json.id ? String(json.id) : "resend_ok"
}

function sendViaGmail_(toEmail, subject, plainTextBody) {
  const props = PropertiesService.getScriptProperties()
  const fromName = props.getProperty("FROM_NAME") || ""
  const replyTo = props.getProperty("REPLY_TO_EMAIL") || ""
  const options = {}
  if (fromName) options.name = fromName
  if (replyTo) options.replyTo = replyTo

  GmailApp.sendEmail(toEmail, subject, plainTextBody, options)
  return "gmail_sent"
}

/* ==========================================================================
 * 配信解除（オプトアウト）受付用 doGet Webhook
 *
 * GASをWebアプリとしてデプロイし、公開URLをスクリプトプロパティ
 * WEB_APP_URL に登録しておくと、配信メールにワンクリック配信停止URLが自動挿入されます。
 *
 * 受付URL形式：
 *   https://script.google.com/macros/s/XXXX/exec?action=unsubscribe&email=user@example.com&token=...
 * ========================================================================== */

function doGet(e) {
  const params = (e && e.parameter) || {}
  const action = String(params.action || "").trim()

  if (action !== "unsubscribe") {
    return renderHtmlPage_(
      "配信管理エンドポイント",
      "このURLはメルマガ配信停止の受付専用エンドポイントです。",
    )
  }

  const email = String(params.email || "")
    .trim()
    .toLowerCase()
  const token = String(params.token || "").trim()

  if (!email || !token) {
    return renderHtmlPage_(
      "リンクが無効です",
      "配信停止に必要なパラメータが不足しています。お手数ですが配信メールへご返信ください。",
    )
  }

  const expectedToken = computeUnsubscribeToken_(email)
  if (!expectedToken || token !== expectedToken) {
    return renderHtmlPage_(
      "認証エラー",
      "配信停止リンクの署名を確認できませんでした。最新の配信メール内リンクをご利用ください。",
    )
  }

  const updated = markSubscriberUnsubscribed_(email)
  if (updated) {
    return renderHtmlPage_(
      "配信停止を受け付けました",
      `${escapeHtml_(email)} 宛てのメルマガ配信を停止しました。今後の配信リストから自動で除外されます。`,
    )
  }
  return renderHtmlPage_(
    "配信停止済み・または未登録",
    `${escapeHtml_(email)} はすでに配信停止済み、または読者リストに登録されていませんでした。`,
  )
}

function markSubscriberUnsubscribed_(targetEmail) {
  const lock = LockService.getScriptLock()
  lock.waitLock(15000)
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const subSheet = ss.getSheetByName(SHEET_SUBSCRIBERS)
    if (!subSheet) return false

    const lastRow = subSheet.getLastRow()
    if (lastRow <= 1) return false

    const values = subSheet.getRange(2, 1, lastRow - 1, 10).getValues()
    const nowStr = formatNow_()
    let updated = false

    for (let i = 0; i < values.length; i++) {
      const email = String(values[i][2] || "")
        .trim()
        .toLowerCase()
      if (email === targetEmail) {
        const rowNum = i + 2
        subSheet.getRange(rowNum, 6).setValue(SUB_STATUS_UNSUB)
        subSheet.getRange(rowNum, 9).setValue(nowStr)
        updated = true
      }
    }
    return updated
  } finally {
    lock.releaseLock()
  }
}

function buildUnsubscribeUrl_(email) {
  const props = PropertiesService.getScriptProperties()
  const webAppUrl = String(props.getProperty("WEB_APP_URL") || "").trim()
  if (!webAppUrl || !email) return ""

  const normalizedEmail = String(email).trim().toLowerCase()
  const token = computeUnsubscribeToken_(normalizedEmail)
  const sep = webAppUrl.includes("?") ? "&" : "?"
  return `${webAppUrl}${sep}action=unsubscribe&email=${encodeURIComponent(normalizedEmail)}&token=${encodeURIComponent(token)}`
}

function computeUnsubscribeToken_(normalizedEmail) {
  const props = PropertiesService.getScriptProperties()
  let secret = props.getProperty("UNSUBSCRIBE_SECRET")
  if (!secret) {
    secret = Utilities.getUuid().replace(/-/g, "")
    props.setProperty("UNSUBSCRIBE_SECRET", secret)
  }
  const bytes = Utilities.computeHmacSha256Signature(normalizedEmail, secret)
  return bytes
    .map((b) => (b < 0 ? b + 256 : b).toString(16).padStart(2, "0"))
    .join("")
    .slice(0, 24)
}

function renderHtmlPage_(title, message) {
  const html =
    '<!doctype html><html lang="ja"><head><meta charset="UTF-8" />' +
    '<meta name="viewport" content="width=device-width, initial-scale=1.0" />' +
    `<title>${escapeHtml_(title)}</title>` +
    "<style>body{font-family:sans-serif;background:#f8fafc;color:#0f172a;padding:40px 16px;margin:0;}" +
    ".card{max-width:520px;margin:0 auto;background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:28px;box-shadow:0 4px 16px rgba(15,23,42,.06);}" +
    "h1{font-size:1.2rem;margin:0 0 12px;color:#0f766e;}p{font-size:.95rem;line-height:1.7;margin:0;}</style>" +
    `</head><body><div class="card"><h1>${escapeHtml_(title)}</h1><p>${message}</p></div></body></html>`

  return HtmlService.createHtmlOutput(html).setTitle(title)
}

function escapeHtml_(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
}

function parseDateCell_(cellValue) {
  if (cellValue instanceof Date && !Number.isNaN(cellValue.getTime())) {
    return cellValue
  }
  const str = String(cellValue || "").trim()
  if (!str) return null
  const normalized = str.replace(/\//g, "-").replace(" ", "T")
  const d = new Date(normalized)
  return Number.isNaN(d.getTime()) ? null : d
}

function formatNow_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
}
