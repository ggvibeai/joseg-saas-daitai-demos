/**
 * BowNow代替：Googleスプレッドシート＋GAS 自動リードスコアリング＆ホットリード通知スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けてWebアプリ公開すると、
 * 以下の一連の見込み客スコアリング〜営業通知〜自動フォローメール送信まで
 * 外部ライブラリなしで自動実行できます。
 *
 * 主な機能：
 * 1. Webフォーム送信（doPost）を受けて見込み客を自動登録＆スコア加算
 * 2. 資料DLリンク・メール内リンクのクリック計測（doGet リダイレクト計測）でスコア自動加算
 * 3. スコアがホットリード閾値（初期値70点）に到達したら、営業担当へ即時メール＆Slack通知
 * 4. 行動トリガーに応じた自動フォローメール送信（Resend API または GmailApp 対応）
 * 5. 定時トリガーによる「次回フォロー予定日の当日リマインド」通知
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_LEADS = "見込み客一覧"
const SHEET_RULES = "スコア加点ルール"
const SHEET_EVENTS = "行動ログ"

const DEFAULT_HOT_THRESHOLD = 70
const DEFAULT_WARM_THRESHOLD = 40

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("リードスコアリング")
    .addItem("1. シートを初期作成（見込み客・加点ルール・行動ログ）", "setupSheets")
    .addSeparator()
    .addItem("2. 選択中の見込み客へテスト加点（+20pt）", "testAddScoreActiveRow")
    .addItem("3. フォロー予定日のリマインド通知を今すぐ実行", "runDailyFollowupReminder")
    .addSeparator()
    .addItem("4. 毎朝9時のフォローリマインドトリガーを登録", "installDailyTrigger")
    .addItem("5. 定期トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 3つのシート（見込み客一覧・スコア加点ルール・行動ログ）を初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 見込み客一覧
  let leadSheet = ss.getSheetByName(SHEET_LEADS)
  if (!leadSheet) {
    leadSheet = ss.insertSheet(SHEET_LEADS)
  }
  const leadHeaders = [
    "リードID",
    "企業名",
    "担当者名",
    "メールアドレス",
    "現在スコア",
    "温度感（HOT / WARM / COLD）",
    "商談フェーズ",
    "営業担当",
    "直近アクション",
    "最終行動日時",
    "HOT通知済",
    "次回フォロー予定日（YYYY-MM-DD）",
    "商談・ヒアリングメモ",
  ]
  styleHeaderRow_(leadSheet, leadHeaders, "#0f766e")
  if (leadSheet.getLastRow() === 1) {
    leadSheet.appendRow([
      "lead_001",
      "株式会社サンプル工業",
      "吉田 健司",
      "yoshida@example.com",
      50,
      "WARM",
      "未接触",
      "営業・佐々木",
      "資料ダウンロード",
      formatNow_(),
      "",
      formatDateOnly_(new Date(Date.now() + 2 * 24 * 60 * 60 * 1000)),
      "テスト用サンプルリード（本番前に削除・差し替えしてください）",
    ])
  }
  setColumnWidths_(leadSheet, [100, 180, 130, 220, 90, 110, 130, 120, 200, 160, 90, 150, 260])

  // 2. スコア加点ルール
  let ruleSheet = ss.getSheetByName(SHEET_RULES)
  if (!ruleSheet) {
    ruleSheet = ss.insertSheet(SHEET_RULES)
  }
  const ruleHeaders = [
    "イベントコード",
    "行動トリガー名",
    "加点ポイント",
    "自動フォローメール件名（空欄なら送信しない）",
    "自動フォローメール本文（{{company}} / {{name}} 差し込み可）",
    "有効（TRUE / FALSE）",
  ]
  styleHeaderRow_(ruleSheet, ruleHeaders, "#0d9488")
  if (ruleSheet.getLastRow() === 1) {
    ruleSheet.appendRow([
      "quote_form",
      "見積・相談フォーム送信",
      40,
      "【お問い合わせ受付】ご相談ありがとうございます",
      "{{company}}\n{{name}} 様\n\nお問い合わせありがとうございます。\n担当者より1営業日以内にご連絡いたします。",
      true,
    ])
    ruleSheet.appendRow([
      "pdf_download",
      "事例PDF資料ダウンロード",
      25,
      "【資料送付】導入事例PDFをダウンロードいただきありがとうございます",
      "{{company}}\n{{name}} 様\n\n資料のダウンロードありがとうございます。\nご不明点があれば本メールへお気軽にご返信ください。",
      true,
    ])
    ruleSheet.appendRow(["pricing_click", "料金表リンククリック", 20, "", "", true])
    ruleSheet.appendRow([
      "webinar_apply",
      "ウェビナー・勉強会申込",
      30,
      "【お申込完了】ウェビナーご参加登録ありがとうございます",
      "{{company}}\n{{name}} 様\n\nウェビナーへのお申し込みありがとうございます。\n当日の参加URLは前日に改めてご案内いたします。",
      true,
    ])
  }
  setColumnWidths_(ruleSheet, [140, 200, 100, 260, 380, 110])

  // 3. 行動ログ
  let eventSheet = ss.getSheetByName(SHEET_EVENTS)
  if (!eventSheet) {
    eventSheet = ss.insertSheet(SHEET_EVENTS)
  }
  const eventHeaders = [
    "発生日時",
    "メールアドレス",
    "イベントコード",
    "行動トリガー名",
    "加点",
    "加算後スコア",
    "受付経路（form / click / manual）",
    "補足メモ",
  ]
  styleHeaderRow_(eventSheet, eventHeaders, "#334155")
  setColumnWidths_(eventSheet, [160, 220, 130, 180, 70, 100, 150, 260])

  SpreadsheetApp.getUi().alert(
    "3つのシート（見込み客一覧・スコア加点ルール・行動ログ）を初期作成しました。\n\n" +
      "次は README.md に沿ってスクリプトプロパティ（Slack Webhook / 通知先メール等）を設定し、Webアプリとしてデプロイしてください。",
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
 * 毎朝9時に「本日フォロー予定の見込み客」を営業担当へ通知するトリガーを登録
 */
function installDailyTrigger() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runDailyFollowupReminder").timeBased().everyDays(1).atHour(9).create()
  SpreadsheetApp.getUi().alert("毎朝9時のフォロー予定リマインドトリガーを登録しました。")
}

/**
 * 定期トリガーをすべて解除
 */
function removeAllTriggers() {
  removeAllTriggers_(true)
}

function removeAllTriggers_(showAlert) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "runDailyFollowupReminder") {
      ScriptApp.deleteTrigger(t)
      count++
    }
  })
  if (showAlert) {
    SpreadsheetApp.getUi().alert(`定期トリガーを ${count} 件解除しました。`)
  }
}

/* ==========================================================================
 * 1. Webフォーム送信の受付（doPost）
 *
 * JSONまたは通常のHTMLフォームPOSTを受け付けます。
 * 受け付ける項目例：
 *   email   : メールアドレス（必須）
 *   company : 企業名（任意）
 *   name    : 担当者名（任意）
 *   event   : イベントコード（既定: quote_form）
 *   memo    : 問い合わせ内容メモ（任意）
 *   token   : 簡易検証トークン（スクリプトプロパティ WEBHOOK_TOKEN 設定時のみ必須）
 * ========================================================================== */

function doPost(e) {
  try {
    const payload = parsePostPayload_(e)
    const props = PropertiesService.getScriptProperties()
    const expectedToken = String(props.getProperty("WEBHOOK_TOKEN") || "").trim()
    if (expectedToken && String(payload.token || "").trim() !== expectedToken) {
      return jsonResponse_({ ok: false, error: "unauthorized" })
    }

    const email = String(payload.email || "")
      .trim()
      .toLowerCase()
    if (!email) {
      return jsonResponse_({ ok: false, error: "email is required" })
    }

    const eventCode = String(payload.event || "quote_form").trim()
    const result = recordLeadEvent_({
      email: email,
      company: String(payload.company || "").trim(),
      name: String(payload.name || "").trim(),
      eventCode: eventCode,
      source: "form",
      memo: String(payload.memo || "").trim(),
    })

    return jsonResponse_({ ok: true, result: result })
  } catch (err) {
    const message = err && err.message ? err.message : String(err)
    return jsonResponse_({ ok: false, error: message })
  }
}

/* ==========================================================================
 * 2. 資料DL・メール内リンクのクリック計測＆リダイレクト（doGet）
 *
 * 使用例：
 *   https://script.google.com/macros/s/XXXX/exec?action=track&email=user@example.com&event=pdf_download&redirect=https%3A%2F%2Fexample.com%2Fdoc.pdf
 * ========================================================================== */

function doGet(e) {
  const params = (e && e.parameter) || {}
  const action = String(params.action || "").trim()
  const email = String(params.email || "")
    .trim()
    .toLowerCase()
  const eventCode = String(params.event || "pdf_download").trim()
  const redirectUrl = sanitizeRedirectUrl_(params.redirect)

  if (action === "track" && email) {
    try {
      recordLeadEvent_({
        email: email,
        company: String(params.company || "").trim(),
        name: String(params.name || "").trim(),
        eventCode: eventCode,
        source: "click",
        memo: redirectUrl ? `リンク遷移: ${redirectUrl}` : "クリック計測",
      })
    } catch (err) {
      Logger.log(`クリック計測エラー: ${err}`)
    }
  }

  if (redirectUrl) {
    const safeUrl = escapeHtml_(redirectUrl)
    const html =
      '<!doctype html><html lang="ja"><head><meta charset="UTF-8" />' +
      `<meta http-equiv="refresh" content="0;url=${safeUrl}" />` +
      "<title>ページへ移動中...</title></head><body>" +
      `<p>資料ページへ移動しています。自動で切り替わらない場合は <a href="${safeUrl}">こちらをクリック</a> してください。</p>` +
      `<script>try { window.top.location.replace(${JSON.stringify(redirectUrl)}) } catch (e) { window.location.replace(${JSON.stringify(redirectUrl)}) };</script>` +
      "</body></html>"
    return HtmlService.createHtmlOutput(html).setTitle("移動中")
  }

  return HtmlService.createHtmlOutput(
    '<!doctype html><html lang="ja"><head><meta charset="UTF-8" /><title>リード計測エンドポイント</title></head>' +
      '<body style="font-family:sans-serif;padding:32px;"><p>リードスコアリング計測エンドポイントは正常に稼働しています。</p></body></html>',
  )
}

/**
 * 選択中の見込み客行に対して手動テスト加点（+20pt）を実行
 */
function testAddScoreActiveRow() {
  const ui = SpreadsheetApp.getUi()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  if (ss.getActiveSheet().getName() !== SHEET_LEADS) {
    ui.alert(`「${SHEET_LEADS}」シートを開いて、テストしたい行を選択してから実行してください。`)
    return
  }

  const sheet = ss.getSheetByName(SHEET_LEADS)
  const range = sheet.getActiveRange()
  if (!range || range.getRow() <= 1) {
    ui.alert("テスト加点したい見込み客行（2行目以降）を選択してください。")
    return
  }

  const row = sheet.getRange(range.getRow(), 1, 1, 13).getValues()[0]
  const email = String(row[3] || "")
    .trim()
    .toLowerCase()
  if (!email) {
    ui.alert("選択行にメールアドレスが入力されていません。")
    return
  }

  const result = recordLeadEvent_({
    email: email,
    company: String(row[1] || "").trim(),
    name: String(row[2] || "").trim(),
    eventCode: "pricing_click",
    source: "manual",
    memo: "メニューからの手動テスト加点",
  })

  ui.alert(
    `スコアを更新しました。\n\n対象：${result.company} ${result.name}\n加算後スコア：${result.score}点（${result.temp}）\nHOT新規通知：${result.hotNotified ? "送信済み" : "対象外または通知済み"}`,
  )
}

/**
 * 見込み客イベントを記録し、スコア加算→HOT通知→自動フォローメール送信を実行
 */
function recordLeadEvent_(input) {
  const lock = LockService.getScriptLock()
  lock.waitLock(20000)

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const leadSheet = ss.getSheetByName(SHEET_LEADS)
    const ruleSheet = ss.getSheetByName(SHEET_RULES)
    const eventSheet = ss.getSheetByName(SHEET_EVENTS)

    if (!leadSheet || !ruleSheet || !eventSheet) {
      throw new Error("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    }

    const rule = findScoreRule_(ruleSheet, input.eventCode)
    const addPoints = rule ? rule.points : 10
    const actionLabel = rule ? rule.name : input.eventCode || "アクション"
    const nowStr = formatNow_()

    // 既存リード検索（メールアドレス一致）
    const lastRow = leadSheet.getLastRow()
    let targetRowNum = -1
    let existingRow = null
    if (lastRow > 1) {
      const rows = leadSheet.getRange(2, 1, lastRow - 1, 13).getValues()
      for (let i = 0; i < rows.length; i++) {
        if (
          String(rows[i][3] || "")
            .trim()
            .toLowerCase() === input.email
        ) {
          targetRowNum = i + 2
          existingRow = rows[i]
          break
        }
      }
    }

    const props = PropertiesService.getScriptProperties()
    const hotThreshold = Number(props.getProperty("HOT_THRESHOLD") || DEFAULT_HOT_THRESHOLD)
    const warmThreshold = Number(props.getProperty("WARM_THRESHOLD") || DEFAULT_WARM_THRESHOLD)

    let company =
      input.company || (existingRow ? String(existingRow[1] || "") : "") || "（会社名未登録）"
    let name = input.name || (existingRow ? String(existingRow[2] || "") : "") || "ご担当者"
    let prevScore = existingRow ? Number(existingRow[4] || 0) : 0
    let newScore = Math.min(100, Math.max(0, prevScore + addPoints))
    let temp = calcTemperature_(newScore, hotThreshold, warmThreshold)
    let alreadyHotNotified = existingRow ? String(existingRow[10] || "").trim() === "通知済" : false

    if (targetRowNum === -1) {
      const newId = `lead_${String(lastRow).padStart(3, "0")}`
      leadSheet.appendRow([
        newId,
        company,
        name,
        input.email,
        newScore,
        temp,
        "未接触",
        props.getProperty("DEFAULT_SALES_OWNER") || "未割当",
        actionLabel,
        nowStr,
        "",
        formatDateOnly_(new Date(Date.now() + 24 * 60 * 60 * 1000)),
        input.memo || "",
      ])
      targetRowNum = leadSheet.getLastRow()
    } else {
      leadSheet.getRange(targetRowNum, 2).setValue(company)
      leadSheet.getRange(targetRowNum, 3).setValue(name)
      leadSheet.getRange(targetRowNum, 5).setValue(newScore)
      leadSheet.getRange(targetRowNum, 6).setValue(temp)
      leadSheet.getRange(targetRowNum, 9).setValue(actionLabel)
      leadSheet.getRange(targetRowNum, 10).setValue(nowStr)
      if (input.memo) {
        const prevMemo = String(existingRow[12] || "").trim()
        const merged = prevMemo
          ? `${prevMemo}\n[${nowStr}] ${input.memo}`
          : `[${nowStr}] ${input.memo}`
        leadSheet.getRange(targetRowNum, 13).setValue(merged.slice(0, 1500))
      }
    }

    // 行動ログへ記録
    eventSheet.appendRow([
      nowStr,
      input.email,
      input.eventCode,
      actionLabel,
      addPoints,
      newScore,
      input.source,
      input.memo || "",
    ])

    // HOT閾値到達時に営業担当へ即時通知（未通知のリードのみ）
    let hotNotified = false
    if (newScore >= hotThreshold && !alreadyHotNotified) {
      notifySalesHotLead_({
        company: company,
        name: name,
        email: input.email,
        score: newScore,
        actionLabel: actionLabel,
        memo: input.memo || "",
      })
      leadSheet.getRange(targetRowNum, 11).setValue("通知済")
      hotNotified = true
    }

    // ルールに自動フォローメールが設定されていれば送信
    if (rule && rule.autoMailSubject && rule.autoMailBody) {
      const renderedBody = rule.autoMailBody
        .replace(/\{\{\s*company\s*\}\}/g, company)
        .replace(/\{\{\s*name\s*\}\}/g, name)
        .replace(/\{\{\s*email\s*\}\}/g, input.email)
      sendFollowupMail_(input.email, rule.autoMailSubject, renderedBody)
    }

    return {
      company: company,
      name: name,
      email: input.email,
      score: newScore,
      temp: temp,
      hotNotified: hotNotified,
    }
  } finally {
    lock.releaseLock()
  }
}

function findScoreRule_(ruleSheet, eventCode) {
  const lastRow = ruleSheet.getLastRow()
  if (lastRow <= 1) return null
  const rows = ruleSheet.getRange(2, 1, lastRow - 1, 6).getValues()
  for (let i = 0; i < rows.length; i++) {
    const code = String(rows[i][0] || "").trim()
    const enabled = rows[i][5] !== false && String(rows[i][5] || "TRUE").toUpperCase() !== "FALSE"
    if (code === eventCode && enabled) {
      return {
        code: code,
        name: String(rows[i][1] || code).trim(),
        points: Number(rows[i][2] || 0),
        autoMailSubject: String(rows[i][3] || "").trim(),
        autoMailBody: String(rows[i][4] || "").trim(),
      }
    }
  }
  return null
}

function calcTemperature_(score, hotThreshold, warmThreshold) {
  if (score >= hotThreshold) return "HOT"
  if (score >= warmThreshold) return "WARM"
  return "COLD"
}

/**
 * 毎朝9時のフォロー予定日リマインド（当日または期限超過の未受注リードを通知）
 */
function runDailyFollowupReminder() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const leadSheet = ss.getSheetByName(SHEET_LEADS)
  if (!leadSheet || leadSheet.getLastRow() <= 1) return

  const todayStr = formatDateOnly_(new Date())
  const rows = leadSheet.getRange(2, 1, leadSheet.getLastRow() - 1, 13).getValues()
  const dueLeads = []

  rows.forEach((r) => {
    const phase = String(r[6] || "").trim()
    if (phase === "受注" || phase === "見送り") return
    const nextDate = normalizeDateOnly_(r[11])
    if (nextDate && nextDate <= todayStr) {
      dueLeads.push(
        `・${r[1]} ${r[2]}様（${r[4]}点/${r[5]}）担当:${r[7] || "未割当"} 予定:${nextDate}`,
      )
    }
  })

  if (dueLeads.length === 0) return

  const text = `【本日のフォロー予定見込み客：${dueLeads.length}件】\n${dueLeads.join("\n")}`
  notifySlack_(text)
  const salesEmail = PropertiesService.getScriptProperties().getProperty("SALES_NOTIFY_EMAIL")
  if (salesEmail) {
    sendFollowupMail_(
      salesEmail,
      `【リマインド】本日フォロー予定の見込み客 ${dueLeads.length}件`,
      text,
    )
  }
}

/* ==========================================================================
 * 通知・メール送信ヘルパー（Slack Incoming Webhook / Resend API / GmailApp）
 * 必要なスクリプトプロパティ：
 *   SLACK_WEBHOOK_URL  : Slack Incoming Webhook URL（任意）
 *   SALES_NOTIFY_EMAIL : 営業担当の通知先メールアドレス（任意）
 *   RESEND_API_KEY     : Resend APIキー（任意・未設定時はGmailAppを使用）
 *   FROM_EMAIL         : Resend送信元メールアドレス（Resend利用時必須）
 *   HOT_THRESHOLD      : ホットリード判定スコア（既定: 70）
 * ========================================================================== */

function notifySalesHotLead_(lead) {
  const message =
    `🔥 ホットリード到達通知（${lead.score}点）\n` +
    `企業名：${lead.company}\n` +
    `担当者：${lead.name}\n` +
    `メール：${lead.email}\n` +
    `直近行動：${lead.actionLabel}\n` +
    (lead.memo ? `メモ：${lead.memo}\n` : "") +
    `スプレッドシートを確認し、早めのアプローチをお願いします。`

  notifySlack_(message)

  const salesEmail = PropertiesService.getScriptProperties().getProperty("SALES_NOTIFY_EMAIL")
  if (salesEmail) {
    sendFollowupMail_(
      salesEmail,
      `【HOTリード通知】${lead.company} ${lead.name}様（${lead.score}点）`,
      message,
    )
  }
}

function notifySlack_(text) {
  const webhookUrl = String(
    PropertiesService.getScriptProperties().getProperty("SLACK_WEBHOOK_URL") || "",
  ).trim()
  if (!webhookUrl) return

  UrlFetchApp.fetch(webhookUrl, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({ text: text }),
    muteHttpExceptions: true,
  })
}

function sendFollowupMail_(toEmail, subject, body) {
  const props = PropertiesService.getScriptProperties()
  const resendKey = String(props.getProperty("RESEND_API_KEY") || "").trim()
  const fromEmail = String(props.getProperty("FROM_EMAIL") || "").trim()
  const fromName = String(props.getProperty("FROM_NAME") || "").trim()

  if (resendKey && fromEmail) {
    const res = UrlFetchApp.fetch("https://api.resend.com/emails", {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: `Bearer ${resendKey}` },
      payload: JSON.stringify({
        from: fromName ? `${fromName} <${fromEmail}>` : fromEmail,
        to: [toEmail],
        subject: subject,
        text: body,
      }),
      muteHttpExceptions: true,
    })
    if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) {
      throw new Error(`Resend送信エラー (HTTP ${res.getResponseCode()}): ${res.getContentText()}`)
    }
    return
  }

  const options = fromName ? { name: fromName } : {}
  GmailApp.sendEmail(toEmail, subject, body, options)
}

function parsePostPayload_(e) {
  if (!e) return {}
  if (e.postData && e.postData.contents) {
    const contentType = String(e.postData.type || "").toLowerCase()
    if (contentType.includes("application/json")) {
      return JSON.parse(e.postData.contents)
    }
  }
  return e.parameter || {}
}

function sanitizeRedirectUrl_(url) {
  const str = String(url || "").trim()
  if (!str) return ""
  if (/^https?:\/\//i.test(str)) return str
  return ""
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function escapeHtml_(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
}

function formatNow_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
}

function formatDateOnly_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd")
}

function normalizeDateOnly_(val) {
  if (!val) return ""
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return formatDateOnly_(val)
  }
  return String(val).trim().replace(/\//g, "-").slice(0, 10)
}
