/**
 * 小規模ファネル受付＆Stripe決済リンク案内＋経過日数ステップ配信（UTAGE代替・学習／小規模検証用GAS版）
 *
 * 主な機能：
 * 1. 申込フォーム受付（doPost）：自作LPやフォームからのPOST（氏名・メール・希望コース等）を「申込者リスト」へ記録し、即時でStripe決済リンク付き案内メールを送信
 * 2. 経過日数ステップ配信（runDailyFunnelSteps）：登録日からの経過日数（0日後・1日後・3日後・7日後など）に応じてステップメールを自動配信し、進捗を自動更新
 * 3. GmailApp（無料枠） / Resend API（独自ドメインSPF/DKIM認証）の両対応（AUTO自動切替）
 * 4. 4.5分（270秒）安全中断ガード付きで、GASの6分上限による途中停止を防止
 *
 * 注意：決済完了後の自動会員サイト発行・動画保護配信・LINE＆メルマガ統合・オートウェビナーまで
 * 本業の売上の柱として一体運用する場合は、本家UTAGE（月21,670円税込）の利用を強く推奨します。
 * 本スクリプトは「まず1機能だけ小さく試す・仕組みを学ぶ」ための軽量テンプレートです。
 *
 * 前提：Google Apps Script（V8ランタイム）・外部ライブラリ不要
 */

const SHEET_LEADS = "申込者リスト"
const SHEET_STEPS = "ステップシナリオ"
const SHEET_LOGS = "配信ログ"

// GASの6分実行上限に対して余裕を持たせる安全中断ライン（4.5分 = 270,000ms）
const MAX_EXECUTION_MS = 270000

/**
 * スプレッドシート起動時にカスタムメニューを追加する
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("小規模ファネル配信（UTAGE代替）")
    .addItem("1. 初期シート3種を作成", "setupFunnelSheets")
    .addItem("2. 選択中の申込者向け次ステップを自分宛テスト送信", "sendSelectedLeadTestMail")
    .addItem("3. 経過日数ステップ配信を今すぐ実行", "runDailyFunnelSteps")
    .addSeparator()
    .addItem("4. 定時トリガーを登録（1時間おき）", "registerHourlyFunnelTrigger")
    .addItem("5. 定時トリガーを解除", "clearFunnelTriggers")
    .addToUi()
}

/**
 * 初期シート3種（申込者リスト・ステップシナリオ・配信ログ）を作成する
 */
function setupFunnelSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 申込者リスト
  let leadSheet = ss.getSheetByName(SHEET_LEADS)
  if (!leadSheet) {
    leadSheet = ss.insertSheet(SHEET_LEADS)
  }
  if (leadSheet.getLastRow() === 0) {
    leadSheet
      .getRange(1, 1, 1, 8)
      .setValues([
        [
          "申込ID",
          "登録日（YYYY-MM-DD）",
          "氏名",
          "メールアドレス",
          "シナリオ名",
          "ステータス（配信中/購入済/停止/完了）",
          "配信済ステップ通目",
          "メモ",
        ],
      ])
    const todayStr = formatDateOnly_(new Date())
    leadSheet
      .getRange(2, 1, 1, 8)
      .setValues([
        [
          "LD-0001",
          todayStr,
          "テスト 太郎",
          "test@example.com",
          "入門講座ファネル",
          "配信中",
          0,
          "サンプル行",
        ],
      ])
    leadSheet.setFrozenRows(1)
  }

  // 2. ステップシナリオ
  let stepSheet = ss.getSheetByName(SHEET_STEPS)
  if (!stepSheet) {
    stepSheet = ss.insertSheet(SHEET_STEPS)
  }
  if (stepSheet.getLastRow() === 0) {
    stepSheet
      .getRange(1, 1, 1, 6)
      .setValues([
        [
          "シナリオ名",
          "通目",
          "登録からの経過日数（0=当日）",
          "配信時刻（HH:mm）",
          "件名",
          "本文（{{name}} {{paymentUrl}} {{step}} が使えます）",
        ],
      ])
    stepSheet.getRange(2, 1, 3, 6).setValues([
      [
        "入門講座ファネル",
        1,
        0,
        "09:00",
        "【ご登録ありがとうございます】入門ガイドとお申込み案内",
        "{{name}} 様\n\nご登録ありがとうございます。\nまずはこちらから本編のご案内・お申込みページをご確認ください。\n\n■ お申込み（Stripe決済リンク）：\n{{paymentUrl}}\n\nご不明点はこのメールへそのままご返信ください。",
      ],
      [
        "入門講座ファネル",
        2,
        2,
        "10:00",
        "【2日後フォロー】よくあるご質問をまとめました",
        "{{name}} 様\n\nご登録から2日が経ちました。\nよくいただくご質問と受講の進め方をまとめました。\n\n■ お申込みページはこちら：\n{{paymentUrl}}",
      ],
      [
        "入門講座ファネル",
        3,
        5,
        "10:00",
        "【最終案内】入門講座のお申込み受付について",
        "{{name}} 様\n\n入門講座のご案内は今回が最終通となります。\nご興味のある方は下記リンクよりお申込みください。\n\n■ Stripe決済リンク：\n{{paymentUrl}}",
      ],
    ])
    stepSheet.setFrozenRows(1)
  }

  // 3. 配信ログ
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  if (logSheet.getLastRow() === 0) {
    logSheet
      .getRange(1, 1, 1, 6)
      .setValues([["送信日時", "申込ID", "宛先メール", "通目", "方式", "結果・詳細"]])
    logSheet.setFrozenRows(1)
  }

  SpreadsheetApp.getUi().alert(
    "初期シート3種（申込者リスト・ステップシナリオ・配信ログ）の作成が完了しました。",
  )
}

/**
 * 申込フォームからのPOSTを受信し、申込者リストへ登録＋Stripe決済リンク案内メールを即時送信する
 * デプロイ手順：Apps Script右上「デプロイ」→「新しいデプロイ」→「ウェブアプリ」
 *
 * 受付可能なJSON例：
 * { "name": "山田太郎", "email": "yamada@example.com", "scenario": "入門講座ファネル", "token": "任意トークン" }
 */
function doPost(e) {
  try {
    const props = PropertiesService.getScriptProperties()
    const expectedToken = (props.getProperty("FORM_SECRET_TOKEN") || "").trim()

    let data = {}
    if (e && e.postData && e.postData.contents) {
      try {
        data = JSON.parse(e.postData.contents)
      } catch (_err) {
        data = e.parameter || {}
      }
    } else if (e && e.parameter) {
      data = e.parameter
    }

    const token = String(data.token || (e && e.parameter && e.parameter.token) || "").trim()
    if (expectedToken && token !== expectedToken) {
      return createJsonResponse_({ ok: false, error: "unauthorized" })
    }

    const name = String(data.name || "").trim() || "お客様"
    const email = String(data.email || "").trim()
    const scenario = String(data.scenario || "入門講座ファネル").trim()

    if (!isValidEmail_(email)) {
      return createJsonResponse_({ ok: false, error: "invalid_email" })
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const leadSheet = ss.getSheetByName(SHEET_LEADS)
    if (!leadSheet) {
      throw new Error("「申込者リスト」シートが見つかりません。先に初期シートを作成してください。")
    }

    const leadId = "LD-" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMddHHmmss")
    const todayStr = formatDateOnly_(new Date())
    const paymentUrl = (
      props.getProperty("STRIPE_PAYMENT_LINK_URL") || "https://buy.stripe.com/your-link"
    ).trim()

    // 申込者リストへ追記（即時案内を1通目として送る場合は配信済ステップ通目を1で登録）
    const sendInstant =
      (props.getProperty("SEND_INSTANT_PAYMENT_MAIL") || "true").toLowerCase() === "true"
    let sentStep = 0

    if (sendInstant) {
      const subject = "【お申込み受付】決済リンクのご案内"
      const body = [
        name + " 様",
        "",
        "お申込みありがとうございます。",
        "以下のStripe決済リンクよりお手続きを進めてください。",
        "",
        "■ Stripe決済リンク：",
        paymentUrl,
        "",
        "ご不明点がございましたら、本メールへそのままご返信ください。",
      ].join("\n")

      const provider = sendEmailWithProvider_(email, subject, body)
      appendFunnelLog_(ss, leadId, email, "即時案内", provider, "OK (doPost受付)")
      sentStep = 1
    }

    leadSheet.appendRow([
      leadId,
      todayStr,
      name,
      email,
      scenario,
      "配信中",
      sentStep,
      "フォーム受付",
    ])
    return createJsonResponse_({ ok: true, leadId: leadId })
  } catch (err) {
    const msg = err && err.message ? err.message : String(err)
    return createJsonResponse_({ ok: false, error: msg })
  }
}

/**
 * 申込者リストを走査し、登録日からの経過日数＋配信時刻に達した次のステップメールを自動配信する
 * 4.5分（MAX_EXECUTION_MS）を超えた場合は安全中断し、次回トリガーへ引き継ぐ
 */
function runDailyFunnelSteps() {
  const startedAt = Date.now()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const leadSheet = ss.getSheetByName(SHEET_LEADS)
  const stepSheet = ss.getSheetByName(SHEET_STEPS)
  if (!leadSheet || !stepSheet || leadSheet.getLastRow() < 2 || stepSheet.getLastRow() < 2) {
    return
  }

  const scenarioMap = loadScenarioMap_(stepSheet)
  const paymentUrl = (
    PropertiesService.getScriptProperties().getProperty("STRIPE_PAYMENT_LINK_URL") ||
    "https://buy.stripe.com/your-link"
  ).trim()

  const now = new Date()
  const leads = leadSheet.getRange(2, 1, leadSheet.getLastRow() - 1, 8).getValues()
  let sentCount = 0
  let paused = false

  for (let i = 0; i < leads.length; i++) {
    if (Date.now() - startedAt > MAX_EXECUTION_MS) {
      paused = true
      appendFunnelLog_(
        ss,
        "BATCH",
        "-",
        "-",
        "-",
        "PAUSED: 4.5分安全中断ライン到達のため次回へ繰り越し",
      )
      break
    }

    const rowIndex = i + 2
    const leadId = String(leads[i][0] || "").trim()
    const regDateVal = leads[i][1]
    const name = String(leads[i][2] || "").trim() || "お客様"
    const email = String(leads[i][3] || "").trim()
    const scenarioName = String(leads[i][4] || "").trim()
    const status = String(leads[i][5] || "").trim()
    const doneStep = Number(leads[i][6]) || 0

    if (status !== "配信中" || !isValidEmail_(email)) {
      continue
    }

    const steps = scenarioMap[scenarioName]
    if (!steps || steps.length === 0) {
      continue
    }

    const nextStepNo = doneStep + 1
    const nextStep = findStep_(steps, nextStepNo)
    if (!nextStep) {
      leadSheet.getRange(rowIndex, 6).setValue("完了")
      continue
    }

    const dueTime = computeStepDueDate_(regDateVal, nextStep.daysAfter, nextStep.timeStr)
    if (!dueTime || now.getTime() < dueTime.getTime()) {
      continue
    }

    try {
      const subject = renderPlaceholders_(nextStep.subject, name, paymentUrl, nextStepNo)
      const body = renderPlaceholders_(nextStep.body, name, paymentUrl, nextStepNo)
      const provider = sendEmailWithProvider_(email, subject, body)

      leadSheet.getRange(rowIndex, 7).setValue(nextStepNo)
      const hasMore = Boolean(findStep_(steps, nextStepNo + 1))
      if (!hasMore) {
        leadSheet.getRange(rowIndex, 6).setValue("完了")
      }

      appendFunnelLog_(ss, leadId, email, nextStepNo + "通目", provider, "OK")
      sentCount++
      Utilities.sleep(300)
    } catch (err) {
      const errMsg = err && err.message ? err.message : String(err)
      appendFunnelLog_(ss, leadId, email, nextStepNo + "通目", "ERROR", errMsg)
    }
  }

  try {
    SpreadsheetApp.getUi().alert(
      "ステップ配信完了：送信 " +
        sentCount +
        " 件" +
        (paused ? "（4.5分安全中断あり。残りは次回実行で送信されます）" : ""),
    )
  } catch (_headless) {
    // 定時トリガー実行時はUIがないため無視
  }
}

/**
 * 選択中の申込者向け次ステップを自分宛（またはTEST_RECIPIENT_EMAIL宛）にテスト送信する
 */
function sendSelectedLeadTestMail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const leadSheet = ss.getSheetByName(SHEET_LEADS)
  const stepSheet = ss.getSheetByName(SHEET_STEPS)
  if (!leadSheet || !stepSheet) {
    SpreadsheetApp.getUi().alert("先に「1. 初期シート3種を作成」を実行してください。")
    return
  }

  const activeRange = ss.getActiveRange()
  const rowIndex = activeRange ? activeRange.getRow() : 2
  if (rowIndex < 2 || rowIndex > leadSheet.getLastRow()) {
    SpreadsheetApp.getUi().alert("「申込者リスト」の2行目以降を選択してから実行してください。")
    return
  }

  const row = leadSheet.getRange(rowIndex, 1, 1, 8).getValues()[0]
  const name = String(row[2] || "").trim() || "お客様"
  const scenarioName = String(row[4] || "").trim()
  const nextStepNo = (Number(row[6]) || 0) + 1

  const scenarioMap = loadScenarioMap_(stepSheet)
  const nextStep = findStep_(scenarioMap[scenarioName] || [], nextStepNo)
  if (!nextStep) {
    SpreadsheetApp.getUi().alert(
      "該当シナリオ（" + scenarioName + "）の " + nextStepNo + " 通目が見つかりません。",
    )
    return
  }

  const props = PropertiesService.getScriptProperties()
  const testEmail = (
    props.getProperty("TEST_RECIPIENT_EMAIL") ||
    Session.getEffectiveUser().getEmail() ||
    ""
  ).trim()
  if (!testEmail) {
    SpreadsheetApp.getUi().alert(
      "テスト送信先メールアドレスを取得できませんでした。スクリプトプロパティ TEST_RECIPIENT_EMAIL を設定してください。",
    )
    return
  }
  const paymentUrl = (
    props.getProperty("STRIPE_PAYMENT_LINK_URL") || "https://buy.stripe.com/your-link"
  ).trim()

  const subject = "[テスト] " + renderPlaceholders_(nextStep.subject, name, paymentUrl, nextStepNo)
  const body = renderPlaceholders_(nextStep.body, name, paymentUrl, nextStepNo)
  const provider = sendEmailWithProvider_(testEmail, subject, body)
  appendFunnelLog_(
    ss,
    String(row[0] || ""),
    testEmail,
    nextStepNo + "通目(テスト)",
    provider,
    "TEST_OK",
  )

  SpreadsheetApp.getUi().alert("テスト送信しました。\n宛先: " + testEmail + "\n方式: " + provider)
}

/**
 * メール送信（AUTO / GMAIL / RESEND）
 */
function sendEmailWithProvider_(to, subject, body) {
  const props = PropertiesService.getScriptProperties()
  const mode = (props.getProperty("DELIVERY_PROVIDER") || "AUTO").trim().toUpperCase()
  const resendKey = (props.getProperty("RESEND_API_KEY") || "").trim()
  const resendFrom = (props.getProperty("RESEND_FROM") || "").trim()

  const useResend = mode === "RESEND" || (mode === "AUTO" && resendKey !== "" && resendFrom !== "")
  if (useResend) {
    if (!resendKey || !resendFrom) {
      throw new Error("Resend利用には RESEND_API_KEY と RESEND_FROM が必要です。")
    }
    const payload = { from: resendFrom, to: [to], subject: subject, text: body }
    const replyTo = (props.getProperty("REPLY_TO") || "").trim()
    if (replyTo) {
      payload.reply_to = replyTo
    }
    const res = UrlFetchApp.fetch("https://api.resend.com/emails", {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: "Bearer " + resendKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true,
    })
    const code = res.getResponseCode()
    if (code < 200 || code >= 300) {
      throw new Error("Resend APIエラー (HTTP " + code + "): " + res.getContentText().slice(0, 300))
    }
    return "RESEND"
  }

  const options = {}
  const senderName = (props.getProperty("GMAIL_SENDER_NAME") || "").trim()
  const replyTo = (props.getProperty("REPLY_TO") || "").trim()
  if (senderName) {
    options.name = senderName
  }
  if (replyTo) {
    options.replyTo = replyTo
  }
  GmailApp.sendEmail(to, subject, body, options)
  return "GMAIL"
}

function loadScenarioMap_(stepSheet) {
  const rows = stepSheet.getRange(2, 1, stepSheet.getLastRow() - 1, 6).getValues()
  const map = {}
  for (let i = 0; i < rows.length; i++) {
    const scenario = String(rows[i][0] || "").trim()
    const stepNo = Number(rows[i][1])
    if (!scenario || !stepNo) {
      continue
    }
    if (!map[scenario]) {
      map[scenario] = []
    }
    const rawTime = rows[i][3]
    const timeStr =
      rawTime instanceof Date
        ? Utilities.formatDate(rawTime, Session.getScriptTimeZone() || "Asia/Tokyo", "HH:mm")
        : String(rawTime || "09:00").trim()
    map[scenario].push({
      stepNo: stepNo,
      daysAfter: Number(rows[i][2]) || 0,
      timeStr: timeStr,
      subject: String(rows[i][4] || ""),
      body: String(rows[i][5] || ""),
    })
  }
  return map
}

function findStep_(steps, stepNo) {
  for (let i = 0; i < steps.length; i++) {
    if (steps[i].stepNo === stepNo) {
      return steps[i]
    }
  }
  return null
}

function computeStepDueDate_(regDateVal, daysAfter, timeStr) {
  let baseDate = null
  if (regDateVal instanceof Date && !isNaN(regDateVal.getTime())) {
    baseDate = new Date(regDateVal.getFullYear(), regDateVal.getMonth(), regDateVal.getDate())
  } else {
    const m = String(regDateVal || "")
      .trim()
      .match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/)
    if (!m) {
      return null
    }
    baseDate = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]))
  }
  const tm = String(timeStr || "09:00").match(/^(\d{1,2}):(\d{2})/)
  const hh = tm ? Number(tm[1]) : 9
  const mm = tm ? Number(tm[2]) : 0
  baseDate.setDate(baseDate.getDate() + (Number(daysAfter) || 0))
  baseDate.setHours(hh, mm, 0, 0)
  return baseDate
}

function renderPlaceholders_(text, name, paymentUrl, stepNo) {
  return String(text || "")
    .split("{{name}}")
    .join(name)
    .split("{{paymentUrl}}")
    .join(paymentUrl)
    .split("{{step}}")
    .join(String(stepNo))
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || "").trim())
}

function registerHourlyFunnelTrigger() {
  clearFunnelTriggers_(true)
  ScriptApp.newTrigger("runDailyFunnelSteps").timeBased().everyHours(1).create()
  SpreadsheetApp.getUi().alert(
    "1時間おきのステップ配信トリガー（runDailyFunnelSteps）を登録しました。",
  )
}

function clearFunnelTriggers() {
  clearFunnelTriggers_(false)
}

function clearFunnelTriggers_(silent) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "runDailyFunnelSteps") {
      ScriptApp.deleteTrigger(triggers[i])
      count++
    }
  }
  if (!silent) {
    SpreadsheetApp.getUi().alert("定時トリガーを " + count + " 件解除しました。")
  }
}

function appendFunnelLog_(ss, leadId, email, stepLabel, provider, detail) {
  try {
    const logSheet = ss.getSheetByName(SHEET_LOGS)
    if (!logSheet) {
      return
    }
    logSheet.appendRow([
      Utilities.formatDate(
        new Date(),
        Session.getScriptTimeZone() || "Asia/Tokyo",
        "yyyy-MM-dd HH:mm:ss",
      ),
      leadId,
      email,
      stepLabel,
      provider,
      String(detail || "").slice(0, 1000),
    ])
  } catch (_ignore) {
    // ログ記録失敗時は本処理を止めない
  }
}

function createJsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function formatDateOnly_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone() || "Asia/Tokyo", "yyyy-MM-dd")
}
