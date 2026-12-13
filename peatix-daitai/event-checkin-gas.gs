/**
 * Peatix代替：有料・無料セミナー申込受付＆定員・キャンセル待ち自動切替＋Stripe決済リンク連携GASスクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けてWebアプリとして公開するだけで、
 * 以下の機能が月額0円（有料決済はStripe所定手数料3.6%のみ）で動きます（外部ライブラリ不要）。
 *
 * 主な機能：
 * 1. セミナー申込フォーム受信（doPost／doGet HTMLフォーム両対応）
 * 2. 定員管理＆キャンセル待ち自動切替（LockService排他制御で同時申込の定員超過を防止）
 * 3. Stripe Payment Link（決済リンク）自動誘導：有料券種では申込ID付き決済URLを画面＆メールへ自動案内
 * 4. 入金確認ステータス連携：メニュー操作またはStripe Webhook（checkout.session.completed）から入金済へ更新＆入金確定メール送信
 * 5. 申込確定・前日リマインド・終了後アンケートメール自動送信（4.5分安全中断・Gmail残り枠チェック付き）
 *
 * 使い方：同梱の README.md に沿って設定してください。
 */

const SHEET_EVENTS = "セミナー・券種設定"
const SHEET_REGISTRATIONS = "申込・入金一覧"
const SHEET_LOGS = "実行ログ"

const STATUS_CONFIRMED = "参加確定"
const STATUS_WAITLIST = "キャンセル待ち"
const STATUS_ATTENDED = "出席済"
const STATUS_CANCELLED = "キャンセル"

const PAY_FREE = "無料枠"
const PAY_UNPAID = "未入金"
const PAY_PAID = "入金済"
const PAY_WAITLIST = "キャンセル待ち"

const MAX_RUNTIME_MS = 270000 // 4.5分（GASの6分上限に対する安全マージン）
const MIN_QUOTA_RESERVE = 5

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("セミナー申込・入金管理")
    .addItem("1. セミナー管理用シート3種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 選択行を「入金済」にして参加確定メール送信", "markSelectedRowPaidAndNotify")
    .addItem("3. 選択中のキャンセル待ち行を繰り上げ案内", "promoteSelectedWaitlistRow")
    .addSeparator()
    .addItem("4. 前日リマインドメールを今すぐ実行", "sendTomorrowReminders")
    .addItem("5. 終了後アンケートメールを今すぐ実行", "sendPostEventSurveys")
    .addItem("6. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addSeparator()
    .addItem("7. 毎日朝9時の自動メールトリガーを登録", "installDailyTriggers")
    .addItem("8. 定時トリガーをすべて解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 初期シート3種を作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. セミナー・券種設定シート
  let eventsSheet = ss.getSheetByName(SHEET_EVENTS)
  if (!eventsSheet) {
    eventsSheet = ss.insertSheet(SHEET_EVENTS)
  }
  const eventHeaders = [
    "券種ID",
    "セミナー名",
    "チケット券種名",
    "開催日（YYYY-MM-DD）",
    "開催時刻",
    "税込価格（円）",
    "定員（名）",
    "Stripe決済リンクURL（無料時は空欄）",
    "会場／Zoom URL",
    "終了後アンケートURL",
    "主催者通知メール",
    "受付中（TRUE/FALSE）",
  ]
  styleHeaderRow_(eventsSheet, eventHeaders, "#0f766e")
  if (eventsSheet.getLastRow() === 1) {
    const ownerEmail = Session.getActiveUser().getEmail() || "owner@example.com"
    const nextWeek = new Date(Date.now() + 7 * 86400000)
    const dateStr = Utilities.formatDate(nextWeek, "Asia/Tokyo", "yyyy-MM-dd")
    eventsSheet.appendRow([
      "sem01_general",
      "業務サブスク見直し＆AI自作実践セミナー",
      "一般参加チケット",
      dateStr,
      "14:00〜16:00",
      5500,
      30,
      "https://buy.stripe.com/test_replace_with_your_payment_link",
      "https://zoom.us/j/0000000000（入金確認後にご案内）",
      "https://forms.gle/example-survey",
      ownerEmail,
      true,
    ])
    eventsSheet.appendRow([
      "sem01_free",
      "業務サブスク見直し＆AI自作実践セミナー",
      "会員無料招待枠",
      dateStr,
      "14:00〜16:00",
      0,
      10,
      "",
      "https://zoom.us/j/0000000000",
      "https://forms.gle/example-survey",
      ownerEmail,
      true,
    ])
  }

  // 2. 申込・入金一覧シート
  let regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (!regSheet) {
    regSheet = ss.insertSheet(SHEET_REGISTRATIONS)
  }
  const regHeaders = [
    "申込ID",
    "申込日時",
    "券種ID",
    "セミナー名",
    "チケット券種名",
    "開催日",
    "税込価格（円）",
    "氏名",
    "会社名",
    "メールアドレス",
    "申込ステータス",
    "入金ステータス",
    "支払方法（カード/銀行振込/無料）",
    "領収書宛名・事前質問メモ",
    "前日リマインド済",
    "終了後アンケート済",
  ]
  styleHeaderRow_(regSheet, regHeaders, "#1d4ed8")

  // 3. 実行ログシート
  let logsSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["日時", "種別", "申込ID", "詳細"]
  styleHeaderRow_(logsSheet, logHeaders, "#475569")

  SpreadsheetApp.getUi().alert(
    "初期シート3種を作成しました。\n「セミナー・券種設定」シートに開催日・価格・Stripe決済リンクURL（有料券種の場合）を設定してから、Webアプリとしてデプロイしてください。",
  )
}

/**
 * GETリクエスト処理
 * - ?mode=events : 受付中のセミナー券種と残席数をJSON返却
 * - パラメータなし : そのまま共有できるセミナー申込ページHTMLを返却
 */
function doGet(e) {
  const params = (e && e.parameter) || {}
  const mode = String(params.mode || "").trim()

  try {
    if (mode === "events") {
      return jsonResponse_({ ok: true, events: getActiveTicketsWithCounts_() })
    }

    return HtmlService.createHtmlOutput(buildSeminarPageHtml_())
      .setTitle("セミナー・勉強会 参加申込")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
  } catch (err) {
    appendLog_("ERROR", "", "doGet error: " + err.message)
    return jsonResponse_({ ok: false, error: "処理中にエラーが発生しました: " + err.message })
  }
}

/**
 * POSTリクエスト処理
 * 1. Stripe Webhook（type === "checkout.session.completed"）を受信した場合は入金済へ自動更新
 * 2. 通常の申込JSONを受信した場合は定員判定・キャンセル待ち自動切替＋Stripe決済リンク案内
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || "{}"
    const payload = JSON.parse(raw)

    // Stripe Webhook連携（checkout.session.completed の client_reference_id = 申込ID で突合）
    // ※GASはHTTPヘッダ（Stripe-Signature）を取得できないため、URLクエリ ?webhook_token=... と
    // スクリプトプロパティ STRIPE_WEBHOOK_TOKEN の一致を必須化（未設定時はWebhook自動確定を無効化）
    if (
      payload &&
      payload.type === "checkout.session.completed" &&
      payload.data &&
      payload.data.object
    ) {
      const expectedToken = (
        PropertiesService.getScriptProperties().getProperty("STRIPE_WEBHOOK_TOKEN") || ""
      ).trim()
      const providedToken = String((e && e.parameter && e.parameter.webhook_token) || "").trim()
      if (!expectedToken || providedToken !== expectedToken) {
        appendLog_("WARN", "", "Stripe Webhook拒否（STRIPE_WEBHOOK_TOKEN未設定または不一致）")
        return jsonResponse_({ ok: false, error: "Unauthorized webhook request" })
      }
      const sessionObj = payload.data.object
      const refId = String(sessionObj.client_reference_id || "").trim()
      const customerEmail = (sessionObj.customer_details && sessionObj.customer_details.email) || ""
      const res = markPaidByWebhook_(refId, customerEmail)
      return jsonResponse_(res)
    }

    return jsonResponse_(registerSeminarWithLock_(payload))
  } catch (err) {
    appendLog_("ERROR", "", "doPost error: " + err.message)
    return jsonResponse_({ ok: false, error: "処理に失敗しました: " + err.message })
  }
}

function apiGetTickets() {
  return { ok: true, events: getActiveTicketsWithCounts_() }
}

function apiRegisterSeminar(payload) {
  return registerSeminarWithLock_(payload)
}

/**
 * LockServiceで排他制御しつつ定員判定・キャンセル待ち自動切替・Stripe決済リンク生成
 */
function registerSeminarWithLock_(payload) {
  const ticketId = String(payload.ticketId || "").trim()
  const name = String(payload.name || "").trim()
  const company = String(payload.company || "").trim()
  const email = String(payload.email || "").trim()
  const payMethod = String(payload.payMethod || "カード").trim()
  const memo = String(payload.memo || "").trim()

  if (!ticketId || !name || !email || email.indexOf("@") === -1) {
    return { ok: false, error: "チケット券種・お名前・有効なメールアドレスを入力してください。" }
  }

  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    return { ok: false, error: "申込が集中しています。数秒おいて再度お試しください。" }
  }

  try {
    const tickets = getActiveTicketsWithCounts_()
    let ticket = null
    for (let i = 0; i < tickets.length; i++) {
      if (tickets[i].ticketId === ticketId) {
        ticket = tickets[i]
        break
      }
    }
    if (!ticket) {
      return { ok: false, error: "指定されたチケット券種は見つからないか、受付を終了しています。" }
    }

    const isWaitlist = ticket.confirmedCount >= ticket.capacity
    const regStatus = isWaitlist ? STATUS_WAITLIST : STATUS_CONFIRMED
    const isPaidTicket = ticket.price > 0
    const payStatus = isWaitlist ? PAY_WAITLIST : isPaidTicket ? PAY_UNPAID : PAY_FREE
    const resolvedMethod = isPaidTicket ? payMethod : "無料"

    const regId = "sm_" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd_HHmmss")
    const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss")

    // Stripe Payment Link に client_reference_id（申込ID）と prefilled_email を自動付与（カード払い選択時のみ）
    let paymentUrl = ""
    if (!isWaitlist && isPaidTicket && resolvedMethod === "カード" && ticket.stripeUrl) {
      const sep = ticket.stripeUrl.indexOf("?") === -1 ? "?" : "&"
      paymentUrl =
        ticket.stripeUrl +
        sep +
        "client_reference_id=" +
        encodeURIComponent(regId) +
        "&prefilled_email=" +
        encodeURIComponent(email)
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
    if (!regSheet) {
      throw new Error("「申込・入金一覧」シートが見つかりません。先に初期作成を実行してください。")
    }

    regSheet.appendRow([
      regId,
      nowStr,
      ticket.ticketId,
      ticket.seminarName,
      ticket.ticketName,
      ticket.eventDate,
      ticket.price,
      name,
      company,
      email,
      regStatus,
      payStatus,
      resolvedMethod,
      memo,
      "",
      "",
    ])

    const mailStatus = sendRegistrationEmail_({
      regId: regId,
      ticket: ticket,
      name: name,
      company: company,
      email: email,
      regStatus: regStatus,
      payStatus: payStatus,
      payMethod: resolvedMethod,
      paymentUrl: paymentUrl,
      memo: memo,
    })

    appendLog_(
      isWaitlist ? "WAITLIST" : "REGISTERED",
      regId,
      ticket.ticketId +
        " / " +
        name +
        " / " +
        regStatus +
        " / " +
        payStatus +
        " / mail=" +
        mailStatus,
    )

    return {
      ok: true,
      regId: regId,
      isWaitlist: isWaitlist,
      regStatus: regStatus,
      payStatus: payStatus,
      price: ticket.price,
      paymentUrl: paymentUrl,
      seminarName: ticket.seminarName,
      ticketName: ticket.ticketName,
      mailStatus: mailStatus,
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * Stripe Webhook（checkout.session.completed）から入金済へ自動更新＋入金確定メール送信
 */
function markPaidByWebhook_(regId, customerEmail) {
  if (!regId && !customerEmail) {
    return { ok: false, error: "突合キー（client_reference_id または email）がありません。" }
  }
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    return { ok: false, error: "ロック取得に失敗しました。" }
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(SHEET_REGISTRATIONS)
    if (!sheet || sheet.getLastRow() < 2) return { ok: false, error: "シートが空です。" }

    const rows = sheet.getDataRange().getValues()
    for (let r = rows.length - 1; r >= 1; r--) {
      const rowId = String(rows[r][0] || "").trim()
      const rowEmail = String(rows[r][9] || "")
        .trim()
        .toLowerCase()
      const payStatus = String(rows[r][11] || "").trim()

      const matched =
        (regId && rowId === regId) ||
        (!regId &&
          customerEmail &&
          rowEmail === customerEmail.toLowerCase() &&
          payStatus === PAY_UNPAID)

      if (matched) {
        if (payStatus === PAY_PAID) {
          return { ok: true, alreadyPaid: true, regId: rowId }
        }
        sheet.getRange(r + 1, 12).setValue(PAY_PAID)
        sendPaymentConfirmedEmail_(rows[r])
        appendLog_("PAID_WEBHOOK", rowId, "Stripe Webhookにより入金済へ更新＆通知完了")
        return { ok: true, regId: rowId, updated: true }
      }
    }
    return { ok: false, error: "該当する申込行が見つかりません。" }
  } finally {
    lock.releaseLock()
  }
}

/**
 * スプレッドシートの選択行を手動で「入金済」へ更新し、入金確認＆参加確定メールを送信
 */
function markSelectedRowPaidAndNotify() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getActiveSheet()
  const ui = SpreadsheetApp.getUi()

  if (sheet.getName() !== SHEET_REGISTRATIONS) {
    ui.alert("「申込・入金一覧」シートの該当行を選択してから実行してください。")
    return
  }
  const rowIdx = sheet.getActiveRange().getRow()
  if (rowIdx < 2) {
    ui.alert("データ行（2行目以降）を選択してください。")
    return
  }

  const row = sheet.getRange(rowIdx, 1, 1, 16).getValues()[0]
  sheet.getRange(rowIdx, 12).setValue(PAY_PAID)
  if (String(row[10]) === STATUS_WAITLIST) {
    sheet.getRange(rowIdx, 11).setValue(STATUS_CONFIRMED)
  }
  sendPaymentConfirmedEmail_(row)
  appendLog_("PAID_MANUAL", String(row[0]), "手動で入金済へ更新＆通知完了: " + String(row[7]))
  ui.alert(String(row[7]) + "様を「入金済」へ更新し、参加確定メールを送信しました。")
}

/**
 * キャンセル待ち行を繰り上げて参加案内（有料券種はStripe決済リンク付き）を送信
 */
function promoteSelectedWaitlistRow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getActiveSheet()
  const ui = SpreadsheetApp.getUi()

  if (sheet.getName() !== SHEET_REGISTRATIONS) {
    ui.alert("「申込・入金一覧」シートのキャンセル待ち行を選択してから実行してください。")
    return
  }
  const rowIdx = sheet.getActiveRange().getRow()
  if (rowIdx < 2) {
    ui.alert("データ行（2行目以降）を選択してください。")
    return
  }

  const row = sheet.getRange(rowIdx, 1, 1, 16).getValues()[0]
  const regId = String(row[0] || "")
  const ticketId = String(row[2] || "")
  const seminarName = String(row[3] || "")
  const ticketName = String(row[4] || "")
  const eventDate = formatDateCell_(row[5])
  const price = Number(row[6]) || 0
  const name = String(row[7] || "")
  const email = String(row[9] || "")
  const regStatus = String(row[10] || "")

  if (regStatus !== STATUS_WAITLIST) {
    ui.alert("選択行は「" + regStatus + "」です。「キャンセル待ち」の行を選択してください。")
    return
  }

  const ticket = getTicketMapById_()[ticketId] || {}
  sheet.getRange(rowIdx, 11).setValue(STATUS_CONFIRMED)
  sheet.getRange(rowIdx, 12).setValue(price > 0 ? PAY_UNPAID : PAY_FREE)

  let paymentUrl = ""
  if (price > 0 && ticket.stripeUrl) {
    const sep = ticket.stripeUrl.indexOf("?") === -1 ? "?" : "&"
    paymentUrl =
      ticket.stripeUrl +
      sep +
      "client_reference_id=" +
      encodeURIComponent(regId) +
      "&prefilled_email=" +
      encodeURIComponent(email)
  }

  if (email && MailApp.getRemainingDailyQuota() > MIN_QUOTA_RESERVE) {
    const lines = [
      name + " 様",
      "",
      "お席に空きが出たため、キャンセル待ちから繰り上げのご案内をお送りいたします。",
      "",
      "■ セミナー内容",
      "・受付番号：" + regId,
      "・セミナー：" + seminarName + "（" + ticketName + "）",
      "・日時：" + eventDate + " " + (ticket.eventTime || ""),
    ]
    if (paymentUrl) {
      lines.push("・参加費（税込）：" + price + "円")
      lines.push("・お支払いURL（Stripe決済）：" + paymentUrl)
    } else {
      lines.push("・会場／URL：" + (ticket.location || "別途ご案内"))
    }
    MailApp.sendEmail({
      to: email,
      subject: "【繰り上げのご案内】" + seminarName + "（" + eventDate + "）",
      body: lines.join("\n"),
      replyTo: ticket.ownerEmail || "",
    })
  }

  appendLog_("PROMOTE", regId, "キャンセル待ち繰り上げ通知完了: " + name)
  ui.alert(name + "様を繰り上げ、案内メールを送信しました。")
}

/**
 * 翌日開催の「参加確定（入金済または無料枠）」者へ前日リマインドメールを自動送信
 */
function sendTomorrowReminders() {
  const startedAt = new Date().getTime()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (!regSheet || regSheet.getLastRow() < 2) return

  const ticketMap = getTicketMapById_()
  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")

  const rows = regSheet.getDataRange().getValues()
  let sentCount = 0

  for (let r = 1; r < rows.length; r++) {
    if (new Date().getTime() - startedAt > MAX_RUNTIME_MS) {
      appendLog_("INFO", "", "4.5分安全中断：前日リマインド " + sentCount + "件送信")
      break
    }

    const row = rows[r]
    const regId = String(row[0] || "")
    const ticketId = String(row[2] || "")
    const seminarName = String(row[3] || "")
    const ticketName = String(row[4] || "")
    const eventDate = formatDateCell_(row[5])
    const name = String(row[7] || "")
    const email = String(row[9] || "")
    const regStatus = String(row[10] || "")
    const payStatus = String(row[11] || "")
    const reminded = String(row[14] || "")

    const isPayOk = payStatus === PAY_PAID || payStatus === PAY_FREE
    if (
      regStatus !== STATUS_CONFIRMED ||
      !isPayOk ||
      eventDate !== tomorrowStr ||
      reminded !== "" ||
      !email
    ) {
      continue
    }

    const remaining = MailApp.getRemainingDailyQuota()
    if (remaining <= MIN_QUOTA_RESERVE) {
      appendLog_("WARN", regId, "Gmail残り送信枠不足のため中断（残: " + remaining + "）")
      break
    }

    const tk = ticketMap[ticketId] || {}
    MailApp.sendEmail({
      to: email,
      subject: "【前日リマインド】明日開催：" + seminarName + "（" + eventDate + "）",
      body: [
        name + " 様",
        "",
        "明日開催の「" + seminarName + "」のリマインドをお送りいたします。",
        "",
        "■ ご参加情報",
        "・受付番号：" + regId,
        "・券種：" + ticketName,
        "・日時：" + eventDate + " " + (tk.eventTime || ""),
        "・会場／Zoom URL：" + (tk.location || "別途ご案内済み"),
        "",
        "明日お会いできるのを楽しみにしております。",
      ].join("\n"),
      replyTo: tk.ownerEmail || "",
    })

    const sentAt = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm")
    regSheet.getRange(r + 1, 15).setValue("送信済(" + sentAt + ")")
    sentCount++
    appendLog_("REMIND", regId, "前日リマインド送信完了: " + email)
  }

  appendLog_(
    "INFO",
    "",
    "前日リマインド処理終了（対象日: " + tomorrowStr + " / 送信: " + sentCount + "件）",
  )
}

/**
 * 開催翌日に「出席済」または「参加確定（入金済/無料枠）」者へ終了後アンケートを自動送信
 */
function sendPostEventSurveys() {
  const startedAt = new Date().getTime()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (!regSheet || regSheet.getLastRow() < 2) return

  const ticketMap = getTicketMapById_()
  const yesterday = new Date()
  yesterday.setDate(yesterday.getDate() - 1)
  const yesterdayStr = Utilities.formatDate(yesterday, "Asia/Tokyo", "yyyy-MM-dd")

  const rows = regSheet.getDataRange().getValues()
  let sentCount = 0

  for (let r = 1; r < rows.length; r++) {
    if (new Date().getTime() - startedAt > MAX_RUNTIME_MS) {
      appendLog_("INFO", "", "4.5分安全中断：終了後アンケート " + sentCount + "件送信")
      break
    }

    const row = rows[r]
    const regId = String(row[0] || "")
    const ticketId = String(row[2] || "")
    const seminarName = String(row[3] || "")
    const eventDate = formatDateCell_(row[5])
    const name = String(row[7] || "")
    const email = String(row[9] || "")
    const regStatus = String(row[10] || "")
    const payStatus = String(row[11] || "")
    const surveyed = String(row[15] || "")

    const isEligible =
      (regStatus === STATUS_ATTENDED || regStatus === STATUS_CONFIRMED) &&
      (payStatus === PAY_PAID || payStatus === PAY_FREE)
    if (!isEligible || eventDate !== yesterdayStr || surveyed !== "" || !email) {
      continue
    }

    const tk = ticketMap[ticketId] || {}
    if (!tk.surveyUrl) continue

    const remaining = MailApp.getRemainingDailyQuota()
    if (remaining <= MIN_QUOTA_RESERVE) {
      appendLog_("WARN", regId, "Gmail残り送信枠不足のため中断（残: " + remaining + "）")
      break
    }

    MailApp.sendEmail({
      to: email,
      subject: "【ご参加御礼＆アンケートのお願い】" + seminarName,
      body: [
        name + " 様",
        "",
        "昨日は「" + seminarName + "」へご参加いただきありがとうございました。",
        "ぜひ1分ほどでご感想をお聞かせください。",
        "",
        "■ アンケートURL",
        tk.surveyUrl,
        "",
        "今後ともよろしくお願いいたします。",
      ].join("\n"),
      replyTo: tk.ownerEmail || "",
    })

    const sentAt = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm")
    regSheet.getRange(r + 1, 16).setValue("送信済(" + sentAt + ")")
    sentCount++
    appendLog_("SURVEY", regId, "終了後アンケート送信完了: " + email)
  }

  appendLog_(
    "INFO",
    "",
    "終了後アンケート処理終了（対象日: " + yesterdayStr + " / 送信: " + sentCount + "件）",
  )
}

function runDailyEventMails() {
  sendTomorrowReminders()
  sendPostEventSurveys()
}

function sendPaymentConfirmedEmail_(row) {
  const email = String(row[9] || "").trim()
  if (!email || MailApp.getRemainingDailyQuota() <= MIN_QUOTA_RESERVE) return
  const regId = String(row[0] || "")
  const ticketId = String(row[2] || "")
  const seminarName = String(row[3] || "")
  const ticketName = String(row[4] || "")
  const eventDate = formatDateCell_(row[5])
  const name = String(row[7] || "")
  const tk = getTicketMapById_()[ticketId] || {}

  MailApp.sendEmail({
    to: email,
    subject: "【入金確認・参加確定】" + seminarName + "（" + eventDate + "）",
    body: [
      name + " 様",
      "",
      "お支払いを確認いたしました。ご参加が正式に確定いたしました。",
      "",
      "■ ご参加情報",
      "・受付番号：" + regId,
      "・セミナー：" + seminarName + "（" + ticketName + "）",
      "・日時：" + eventDate + " " + (tk.eventTime || ""),
      "・会場／Zoom URL：" + (tk.location || "前日に改めてご案内します"),
      "",
      "前日にリマインドメールもお送りいたします。",
    ].join("\n"),
    replyTo: tk.ownerEmail || "",
  })
}

function sendRegistrationEmail_(info) {
  if (MailApp.getRemainingDailyQuota() < 2) return "SKIPPED_QUOTA_LOW"

  const isWaitlist = info.regStatus === STATUS_WAITLIST
  const isPaidTicket = info.ticket.price > 0
  const subject = isWaitlist
    ? "【キャンセル待ち受付】" + info.ticket.seminarName
    : isPaidTicket
      ? "【仮受付・お支払いのご案内】" + info.ticket.seminarName
      : "【参加確定】" + info.ticket.seminarName

  const lines = [info.name + " 様", ""]
  if (isWaitlist) {
    lines.push(
      "お申し込みありがとうございます。現在満席のため「キャンセル待ち」として受け付けました。",
    )
  } else if (isPaidTicket) {
    lines.push("お申し込みありがとうございます。お支払いの完了をもって正式な参加確定となります。")
  } else {
    lines.push("お申し込みありがとうございます。以下の内容で参加が確定いたしました。")
  }

  lines.push("")
  lines.push("■ お申込内容")
  lines.push("・受付番号：" + info.regId)
  lines.push("・セミナー：" + info.ticket.seminarName)
  lines.push("・券種：" + info.ticket.ticketName + "（税込 " + info.ticket.price + "円）")
  lines.push("・日時：" + info.ticket.eventDate + " " + info.ticket.eventTime)

  if (!isWaitlist && isPaidTicket) {
    if (info.paymentUrl) {
      lines.push("・クレジットカード決済URL（Stripe）：" + info.paymentUrl)
    } else {
      lines.push(
        "・お支払い方法：" + info.payMethod + "（振込先・請求書は担当者より別途ご案内します）",
      )
    }
  } else if (!isWaitlist) {
    lines.push("・会場／Zoom URL：" + info.ticket.location)
  }

  MailApp.sendEmail({
    to: info.email,
    subject: subject,
    body: lines.join("\n"),
    replyTo: info.ticket.ownerEmail || "",
  })

  if (info.ticket.ownerEmail && info.ticket.ownerEmail !== info.email) {
    MailApp.sendEmail({
      to: info.ticket.ownerEmail,
      subject:
        "【新規申込：" +
        info.regStatus +
        "/" +
        info.payStatus +
        "】" +
        info.ticket.seminarName +
        " / " +
        info.name +
        "様",
      body: [
        "セミナーへ新しい申込がありました。",
        "",
        "・受付番号：" + info.regId,
        "・券種：" + info.ticket.ticketName + "（税込 " + info.ticket.price + "円）",
        "・申込／入金状態：" +
          info.regStatus +
          " / " +
          info.payStatus +
          "（" +
          info.payMethod +
          "）",
        "・氏名：" + info.name + (info.company ? "（" + info.company + "）" : ""),
        "・メール：" + info.email,
        "・メモ：" + (info.memo || "なし"),
      ].join("\n"),
    })
  }

  return "SENT"
}

function showGmailQuota() {
  const remaining = MailApp.getRemainingDailyQuota()
  SpreadsheetApp.getUi().alert(
    "本日のGmail残り送信可能枠：約 " +
      remaining +
      " 通\n（通常Gmailは1日100通、Google Workspaceは1日1,500通が上限目安です）",
  )
}

function installDailyTriggers() {
  removeAllTriggers_(true)
  ScriptApp.newTrigger("runDailyEventMails").timeBased().everyDays(1).atHour(9).create()
  SpreadsheetApp.getUi().alert(
    "毎日朝9時ごろに「前日リマインド」と「終了後アンケート」を自動送信するトリガーを登録しました。",
  )
}

function removeAllTriggers() {
  removeAllTriggers_(false)
}

function removeAllTriggers_(silent) {
  const triggers = ScriptApp.getProjectTriggers()
  for (let i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i])
  }
  if (!silent) {
    SpreadsheetApp.getUi().alert("定時トリガーをすべて解除しました。")
  }
}

/* ==================== 内部ヘルパー関数 ==================== */

function getTicketMapById_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_EVENTS)
  const map = {}
  if (!sheet || sheet.getLastRow() < 2) return map
  const rows = sheet.getDataRange().getValues()
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i]
    const id = String(r[0] || "").trim()
    if (!id) continue
    map[id] = {
      ticketId: id,
      seminarName: String(r[1] || "").trim(),
      ticketName: String(r[2] || "").trim(),
      eventDate: formatDateCell_(r[3]),
      eventTime: String(r[4] || "").trim(),
      price: Number(r[5]) || 0,
      capacity: Number(r[6]) || 0,
      stripeUrl: String(r[7] || "").trim(),
      location: String(r[8] || "").trim(),
      surveyUrl: String(r[9] || "").trim(),
      ownerEmail: String(r[10] || "").trim(),
      enabled: r[11] === true || String(r[11]).toUpperCase() === "TRUE",
    }
  }
  return map
}

function getActiveTicketsWithCounts_() {
  const ticketMap = getTicketMapById_()
  const counts = {}
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (regSheet && regSheet.getLastRow() >= 2) {
    const rows = regSheet.getDataRange().getValues()
    for (let i = 1; i < rows.length; i++) {
      const id = String(rows[i][2] || "").trim()
      const status = String(rows[i][10] || "").trim()
      if (!counts[id]) counts[id] = { confirmed: 0, waitlist: 0 }
      if (status === STATUS_CONFIRMED || status === STATUS_ATTENDED) {
        counts[id].confirmed++
      } else if (status === STATUS_WAITLIST) {
        counts[id].waitlist++
      }
    }
  }

  const list = []
  Object.keys(ticketMap).forEach(function (id) {
    const tk = ticketMap[id]
    if (!tk.enabled) return
    const c = counts[id] || { confirmed: 0, waitlist: 0 }
    list.push({
      ticketId: tk.ticketId,
      seminarName: tk.seminarName,
      ticketName: tk.ticketName,
      eventDate: tk.eventDate,
      eventTime: tk.eventTime,
      price: tk.price,
      capacity: tk.capacity,
      confirmedCount: c.confirmed,
      waitlistCount: c.waitlist,
      remaining: Math.max(0, tk.capacity - c.confirmed),
      stripeUrl: tk.stripeUrl,
      location: tk.location,
      surveyUrl: tk.surveyUrl,
      ownerEmail: tk.ownerEmail,
    })
  })
  return list
}

function formatDateCell_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Tokyo", "yyyy-MM-dd")
  return String(val || "").trim()
}

function styleHeaderRow_(sheet, headers, bgColor) {
  const range = sheet.getRange(1, 1, 1, headers.length)
  range.setValues([headers])
  range.setBackground(bgColor)
  range.setFontColor("#ffffff")
  range.setFontWeight("bold")
  sheet.setFrozenRows(1)
}

function appendLog_(level, regId, message) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(SHEET_LOGS)
    if (!sheet) return
    const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss")
    sheet.appendRow([nowStr, level, regId || "", message])
  } catch (e) {
    // ログ出力失敗時は本体処理を止めない
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function buildSeminarPageHtml_() {
  return [
    "<!doctype html>",
    '<html lang="ja"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">',
    "<title>セミナー・勉強会 参加申込</title>",
    "<style>",
    "body{font-family:-apple-system,BlinkMacSystemFont,'Hiragino Sans',sans-serif;background:#f8fafc;color:#0f172a;margin:0;padding:16px;}",
    ".box{max-width:560px;margin:0 auto;background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:20px;}",
    "h1{font-size:1.2rem;margin:0 0 8px;}label{display:block;font-size:.88rem;font-weight:700;margin:12px 0 4px;}",
    "input,select,textarea{width:100%;box-sizing:border-box;padding:10px;border:1px solid #cbd5e1;border-radius:8px;font-size:.95rem;}",
    ".submit-btn{margin-top:16px;width:100%;padding:12px;background:#0d9488;color:#fff;border:none;border-radius:8px;font-size:1rem;font-weight:700;cursor:pointer;}",
    ".pay-btn{display:inline-block;margin-top:10px;padding:10px 16px;background:#4f46e5;color:#fff;text-decoration:none;border-radius:8px;font-weight:700;}",
    ".msg{margin-top:12px;padding:12px;border-radius:8px;font-size:.9rem;display:none;}",
    ".msg.ok{display:block;background:#ecfdf5;color:#065f46;border:1px solid #a7f3d0;}",
    ".msg.warn{display:block;background:#fffbeb;color:#92400e;border:1px solid #fde68a;}",
    ".msg.err{display:block;background:#fef2f2;color:#991b1b;border:1px solid #fecaca;}",
    "</style></head><body><div class='box'>",
    "<h1>セミナー・勉強会 参加申込</h1>",
    "<p style='font-size:.88rem;color:#475569;margin:0 0 12px;'>アカウント登録不要。有料券種は申込後にStripe決済リンクをご案内します。</p>",
    "<label>セミナー・チケット券種</label><select id='ticketId'></select>",
    "<label>お名前（必須）</label><input type='text' id='name' placeholder='山田 太郎'>",
    "<label>会社名（任意）</label><input type='text' id='company' placeholder='株式会社サンプル'>",
    "<label>メールアドレス（必須）</label><input type='email' id='email' placeholder='yamada@example.com'>",
    "<label>お支払い方法（有料券種の場合）</label><select id='payMethod'><option value='カード'>クレジットカード（Stripe）</option><option value='銀行振込'>銀行振込・法人請求書</option></select>",
    "<label>領収書宛名・事前質問（任意）</label><textarea id='memo' rows='3'></textarea>",
    "<button class='submit-btn' id='submitBtn' type='button'>この内容で申し込む</button>",
    "<div id='msg' class='msg'></div>",
    "</div><script>",
    "const sel=document.getElementById('ticketId');const msgEl=document.getElementById('msg');",
    "function loadTickets(){google.script.run.withSuccessHandler(function(res){sel.innerHTML='';",
    "(res.events||[]).forEach(function(ev){const o=document.createElement('option');o.value=ev.ticketId;",
    "const seat=ev.remaining>0?'残席 '+ev.remaining+'名':'満席（キャンセル待ち）';",
    "const priceText=ev.price>0?'税込'+ev.price.toLocaleString()+'円':'無料';",
    "o.textContent=ev.eventDate+' '+ev.seminarName+'｜'+ev.ticketName+'（'+priceText+'／'+seat+'）';sel.appendChild(o);});}).apiGetTickets();}",
    "loadTickets();",
    "document.getElementById('submitBtn').onclick=function(){const btn=this;btn.disabled=true;btn.textContent='申込処理中...';msgEl.className='msg';",
    "google.script.run.withSuccessHandler(function(res){btn.disabled=false;btn.textContent='この内容で申し込む';",
    "if(res.ok){msgEl.className=res.isWaitlist?'msg warn':'msg ok';msgEl.innerHTML='';",
    "const p=document.createElement('div');",
    "p.textContent=res.isWaitlist?'満席のため「キャンセル待ち」で受け付けました（受付番号: '+res.regId+'）。':'申込を受け付けました（受付番号: '+res.regId+'）。メールをご確認ください。';",
    "msgEl.appendChild(p);",
    "if(res.paymentUrl){const a=document.createElement('a');a.href=res.paymentUrl;a.target='_blank';a.rel='noopener';a.className='pay-btn';a.textContent='▶ Stripe決済ページへ進む（税込'+Number(res.price).toLocaleString()+'円）';msgEl.appendChild(a);}",
    "loadTickets();}else{msgEl.className='msg err';msgEl.textContent=res.error||'申込に失敗しました。';}",
    "}).apiRegisterSeminar({ticketId:sel.value,name:document.getElementById('name').value,company:document.getElementById('company').value,email:document.getElementById('email').value,payMethod:document.getElementById('payMethod').value,memo:document.getElementById('memo').value});};",
    "</script></body></html>",
  ].join("")
}
