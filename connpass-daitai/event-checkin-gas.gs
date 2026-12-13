/**
 * connpass代替：勉強会・セミナー申込受付＆定員管理・キャンセル待ち自動切替GASスクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けてWebアプリとして公開するだけで、
 * 以下の機能が月額0円で動きます（外部ライブラリ不要）。
 *
 * 主な機能：
 * 1. セミナー・勉強会申込フォーム受信（doPost／doGet HTMLフォーム両対応）
 * 2. 定員管理＆キャンセル待ち（補欠）自動切替（LockService排他制御で同時申込の定員超過を防止）
 * 3. 申込確定／キャンセル待ち受付メール自動送信
 * 4. 前日リマインドメール＆開催終了後アンケートメール自動送信（4.5分安全中断・Gmail残り枠チェック付き）
 * 5. キャンセル発生時の補欠繰り上げ通知ヘルパー
 *
 * 使い方：同梱の README.md に沿って設定してください。
 */

const SHEET_EVENTS = "イベント・枠設定"
const SHEET_REGISTRATIONS = "参加者一覧"
const SHEET_LOGS = "実行ログ"

const STATUS_CONFIRMED = "参加確定"
const STATUS_WAITLIST = "キャンセル待ち"
const STATUS_CHECKED_IN = "チェックイン済"
const STATUS_CANCELLED = "キャンセル"

const MAX_RUNTIME_MS = 270000 // 4.5分（GASの6分上限に対する安全マージン）
const MIN_QUOTA_RESERVE = 5

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("勉強会・イベント管理")
    .addItem("1. イベント管理用シート3種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 前日リマインドメールを今すぐ実行", "sendTomorrowReminders")
    .addItem("3. 終了後アンケートメールを今すぐ実行", "sendPostEventSurveys")
    .addItem("4. 選択中の補欠行を「参加確定」へ繰り上げ通知", "promoteSelectedWaitlistRow")
    .addItem("5. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addSeparator()
    .addItem("6. 毎日朝9時の自動メールトリガーを登録", "installDailyTriggers")
    .addItem("7. 定時トリガーをすべて解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 初期シート3種を作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. イベント・枠設定シート
  let eventsSheet = ss.getSheetByName(SHEET_EVENTS)
  if (!eventsSheet) {
    eventsSheet = ss.insertSheet(SHEET_EVENTS)
  }
  const eventHeaders = [
    "イベント枠ID",
    "イベント名",
    "参加枠名",
    "開催日（YYYY-MM-DD）",
    "開催時刻",
    "定員（名）",
    "会場／オンラインURL",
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
      "ev01_onsite",
      "第10回 AIバイブコーディング勉強会",
      "現地参加枠",
      dateStr,
      "19:00〜21:00",
      15,
      "名古屋市〇〇会議室（受付18:45〜）",
      "https://forms.gle/example-survey",
      ownerEmail,
      true,
    ])
    eventsSheet.appendRow([
      "ev01_online",
      "第10回 AIバイブコーディング勉強会",
      "オンライン視聴枠",
      dateStr,
      "19:00〜21:00",
      50,
      "https://zoom.us/j/0000000000",
      "https://forms.gle/example-survey",
      ownerEmail,
      true,
    ])
  }

  // 2. 参加者一覧シート
  let regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (!regSheet) {
    regSheet = ss.insertSheet(SHEET_REGISTRATIONS)
  }
  const regHeaders = [
    "申込ID",
    "申込日時",
    "イベント枠ID",
    "イベント名",
    "参加枠名",
    "開催日",
    "氏名／ハンドル名",
    "所属・会社名",
    "メールアドレス",
    "受付ステータス",
    "事前質問・LTテーマ",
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
    "初期シート3種を作成しました。\n「イベント・枠設定」シートの開催日・定員・会場URL・アンケートURLを自社イベント用に編集してから、Webアプリとしてデプロイしてください。",
  )
}

/**
 * GETリクエスト処理
 * - ?mode=events : 受付中のイベント枠と現在の残席数・補欠数をJSON返却
 * - パラメータなし : そのまま共有できる勉強会申込ページHTMLを返却
 */
function doGet(e) {
  const params = (e && e.parameter) || {}
  const mode = String(params.mode || "").trim()

  try {
    if (mode === "events") {
      return jsonResponse_({ ok: true, events: getActiveEventsWithCounts_() })
    }

    return HtmlService.createHtmlOutput(buildRegistrationPageHtml_())
      .setTitle("勉強会・イベント参加申込")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
  } catch (err) {
    appendLog_("ERROR", "", "doGet error: " + err.message)
    return jsonResponse_({ ok: false, error: "処理中にエラーが発生しました: " + err.message })
  }
}

/**
 * POSTリクエスト処理（定員管理・キャンセル待ち自動切替）
 * JSONボディ例：
 * {
 *   "eventSlotId": "ev01_onsite",
 *   "name": "山田 太郎",
 *   "organization": "株式会社サンプル",
 *   "email": "yamada@example.com",
 *   "memo": "LT希望です"
 * }
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || "{}"
    const payload = JSON.parse(raw)
    return jsonResponse_(registerParticipantWithLock_(payload))
  } catch (err) {
    appendLog_("ERROR", "", "doPost error: " + err.message)
    return jsonResponse_({ ok: false, error: "申込処理に失敗しました: " + err.message })
  }
}

function apiGetEvents() {
  return { ok: true, events: getActiveEventsWithCounts_() }
}

function apiRegister(payload) {
  return registerParticipantWithLock_(payload)
}

/**
 * LockServiceで排他制御し、現在の確定人数と定員を比較して「参加確定」または「キャンセル待ち」を自動判定
 */
function registerParticipantWithLock_(payload) {
  const eventSlotId = String(payload.eventSlotId || "").trim()
  const name = String(payload.name || "").trim()
  const organization = String(payload.organization || "").trim()
  const email = String(payload.email || "").trim()
  const memo = String(payload.memo || "").trim()

  if (!eventSlotId || !name || !email || email.indexOf("@") === -1) {
    return { ok: false, error: "参加枠・お名前・有効なメールアドレスを入力してください。" }
  }

  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    return { ok: false, error: "申込が集中しています。数秒おいて再度お試しください。" }
  }

  try {
    const events = getActiveEventsWithCounts_()
    let targetEvent = null
    for (let i = 0; i < events.length; i++) {
      if (events[i].eventSlotId === eventSlotId) {
        targetEvent = events[i]
        break
      }
    }
    if (!targetEvent) {
      return { ok: false, error: "指定されたイベント枠は見つからないか、受付を終了しています。" }
    }

    // 同一イベント枠への重複申込をチェック（キャンセル済を除く）
    if (isDuplicateRegistration_(eventSlotId, email)) {
      return { ok: false, error: "このメールアドレスはすでに同じ参加枠へ申込済みです。" }
    }

    // 定員判定：確定＋チェックイン済の人数が定員未満なら「参加確定」、以上なら「キャンセル待ち」
    const isWaitlist = targetEvent.confirmedCount >= targetEvent.capacity
    const status = isWaitlist ? STATUS_WAITLIST : STATUS_CONFIRMED

    const regId = "ev_" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd_HHmmss")
    const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss")

    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
    if (!regSheet) {
      throw new Error("「参加者一覧」シートが見つかりません。先に初期作成を実行してください。")
    }

    regSheet.appendRow([
      regId,
      nowStr,
      targetEvent.eventSlotId,
      targetEvent.eventName,
      targetEvent.slotName,
      targetEvent.eventDate,
      name,
      organization,
      email,
      status,
      memo,
      "",
      "",
    ])

    const mailStatus = sendRegistrationEmail_({
      regId: regId,
      event: targetEvent,
      name: name,
      organization: organization,
      email: email,
      status: status,
      memo: memo,
    })

    appendLog_(
      isWaitlist ? "WAITLIST" : "CONFIRMED",
      regId,
      targetEvent.eventSlotId + " / " + name + " / status=" + status + " / mail=" + mailStatus,
    )

    return {
      ok: true,
      regId: regId,
      status: status,
      isWaitlist: isWaitlist,
      eventName: targetEvent.eventName,
      slotName: targetEvent.slotName,
      eventDate: targetEvent.eventDate,
      mailStatus: mailStatus,
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 翌日に開催されるイベントの「参加確定」者へ前日リマインドメールを自動送信
 */
function sendTomorrowReminders() {
  const startedAt = new Date().getTime()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (!regSheet || regSheet.getLastRow() < 2) return

  const eventMap = getEventMapById_()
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
    const eventSlotId = String(row[2] || "")
    const eventName = String(row[3] || "")
    const slotName = String(row[4] || "")
    const eventDate = formatDateCell_(row[5])
    const name = String(row[6] || "")
    const email = String(row[8] || "")
    const status = String(row[9] || "")
    const reminded = String(row[11] || "")

    if (status !== STATUS_CONFIRMED || eventDate !== tomorrowStr || reminded !== "" || !email) {
      continue
    }

    const remaining = MailApp.getRemainingDailyQuota()
    if (remaining <= MIN_QUOTA_RESERVE) {
      appendLog_("WARN", regId, "Gmail残り送信枠不足のため中断（残: " + remaining + "）")
      break
    }

    const ev = eventMap[eventSlotId] || {}
    const subject = "【前日リマインド】明日開催：" + eventName + "（" + eventDate + "）"
    const body = [
      name + " 様",
      "",
      "明日開催の「" + eventName + "」のリマインドをお送りいたします。",
      "",
      "■ 開催概要",
      "・受付番号：" + regId,
      "・参加枠：" + slotName,
      "・日時：" + eventDate + " " + (ev.eventTime || ""),
      "・会場／URL：" + (ev.location || "別途ご案内済み"),
      "",
      "欠席・キャンセルされる場合は、キャンセル待ちの方へお席をお譲りするため、本メールへご返信いただけますと幸いです。",
      "明日お会いできるのを楽しみにしております。",
    ].join("\n")

    MailApp.sendEmail({
      to: email,
      subject: subject,
      body: body,
      replyTo: ev.ownerEmail || "",
    })

    const sentAt = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm")
    regSheet.getRange(r + 1, 12).setValue("送信済(" + sentAt + ")")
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
 * 開催翌日に「参加確定」または「チェックイン済」の参加者へ終了後アンケートメールを自動送信
 */
function sendPostEventSurveys() {
  const startedAt = new Date().getTime()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (!regSheet || regSheet.getLastRow() < 2) return

  const eventMap = getEventMapById_()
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
    const eventSlotId = String(row[2] || "")
    const eventName = String(row[3] || "")
    const eventDate = formatDateCell_(row[5])
    const name = String(row[6] || "")
    const email = String(row[8] || "")
    const status = String(row[9] || "")
    const surveyed = String(row[12] || "")

    const isEligible = status === STATUS_CHECKED_IN || status === STATUS_CONFIRMED
    if (!isEligible || eventDate !== yesterdayStr || surveyed !== "" || !email) {
      continue
    }

    const ev = eventMap[eventSlotId] || {}
    if (!ev.surveyUrl) continue

    const remaining = MailApp.getRemainingDailyQuota()
    if (remaining <= MIN_QUOTA_RESERVE) {
      appendLog_("WARN", regId, "Gmail残り送信枠不足のため中断（残: " + remaining + "）")
      break
    }

    const subject = "【ご参加御礼＆アンケートのお願い】" + eventName
    const body = [
      name + " 様",
      "",
      "昨日は「" + eventName + "」へご参加いただきありがとうございました。",
      "今後の勉強会・テーマ企画の参考にしたく、1分ほどで終わるアンケートへご協力いただけますと幸いです。",
      "",
      "■ アンケートURL",
      ev.surveyUrl,
      "",
      "引き続きよろしくお願いいたします。",
    ].join("\n")

    MailApp.sendEmail({
      to: email,
      subject: subject,
      body: body,
      replyTo: ev.ownerEmail || "",
    })

    const sentAt = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm")
    regSheet.getRange(r + 1, 13).setValue("送信済(" + sentAt + ")")
    sentCount++
    appendLog_("SURVEY", regId, "終了後アンケート送信完了: " + email)
  }

  appendLog_(
    "INFO",
    "",
    "終了後アンケート処理終了（対象日: " + yesterdayStr + " / 送信: " + sentCount + "件）",
  )
}

/**
 * 毎日朝9時に前日リマインド＋終了後アンケートをまとめて実行するエントリポイント
 */
function runDailyEventMails() {
  sendTomorrowReminders()
  sendPostEventSurveys()
}

/**
 * 選択中の「キャンセル待ち」行を「参加確定」へ繰り上げて通知メールを送信
 */
function promoteSelectedWaitlistRow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getActiveSheet()
  const ui = SpreadsheetApp.getUi()

  if (sheet.getName() !== SHEET_REGISTRATIONS) {
    ui.alert("「参加者一覧」シートの繰り上げたい行を選択してから実行してください。")
    return
  }

  const rowIdx = sheet.getActiveRange().getRow()
  if (rowIdx < 2) {
    ui.alert("データ行（2行目以降）を選択してください。")
    return
  }

  const row = sheet.getRange(rowIdx, 1, 1, 13).getValues()[0]
  const regId = String(row[0] || "")
  const eventSlotId = String(row[2] || "")
  const eventName = String(row[3] || "")
  const slotName = String(row[4] || "")
  const eventDate = formatDateCell_(row[5])
  const name = String(row[6] || "")
  const email = String(row[8] || "")
  const status = String(row[9] || "")

  if (status !== STATUS_WAITLIST) {
    ui.alert(
      "選択行のステータスは「" + status + "」です。「キャンセル待ち」の行を選択してください。",
    )
    return
  }

  const ev = getEventMapById_()[eventSlotId] || {}
  sheet.getRange(rowIdx, 10).setValue(STATUS_CONFIRMED)

  if (email && MailApp.getRemainingDailyQuota() > MIN_QUOTA_RESERVE) {
    MailApp.sendEmail({
      to: email,
      subject: "【繰り上げ参加確定】" + eventName + "（" + eventDate + "）",
      body: [
        name + " 様",
        "",
        "キャンセルが出たため、キャンセル待ちから「参加確定」へ繰り上がりました。",
        "",
        "■ ご参加内容",
        "・受付番号：" + regId,
        "・参加枠：" + slotName,
        "・日時：" + eventDate + " " + (ev.eventTime || ""),
        "・会場／URL：" + (ev.location || "別途ご案内"),
        "",
        "ご都合が合わなくなっている場合は、本メールへご返信ください。",
      ].join("\n"),
      replyTo: ev.ownerEmail || "",
    })
  }

  appendLog_("PROMOTE", regId, "補欠繰り上げ確定＆通知完了: " + name)
  ui.alert(name + "様を「参加確定」へ繰り上げ、通知メールを送信しました。")
}

function sendRegistrationEmail_(info) {
  const remaining = MailApp.getRemainingDailyQuota()
  if (remaining < 2) return "SKIPPED_QUOTA_LOW(" + remaining + ")"

  const isWaitlist = info.status === STATUS_WAITLIST
  const subject = isWaitlist
    ? "【キャンセル待ち受付】" + info.event.eventName + "（" + info.event.eventDate + "）"
    : "【参加確定】" + info.event.eventName + "（" + info.event.eventDate + "）"

  const bodyLines = [
    info.name + " 様",
    "",
    isWaitlist
      ? "お申し込みありがとうございます。現在定員に達しているため「キャンセル待ち」として受け付けました。空きが出次第、順にご連絡いたします。"
      : "お申し込みありがとうございます。以下の内容で参加が確定いたしました。",
    "",
    "■ お申込内容",
    "・受付番号：" + info.regId,
    "・イベント：" + info.event.eventName,
    "・参加枠：" + info.event.slotName,
    "・日時：" + info.event.eventDate + " " + info.event.eventTime,
    "・会場／URL：" + (isWaitlist ? "（繰り上げ確定時にご案内します）" : info.event.location),
    "・事前質問／メモ：" + (info.memo || "なし"),
  ]

  MailApp.sendEmail({
    to: info.email,
    subject: subject,
    body: bodyLines.join("\n"),
    replyTo: info.event.ownerEmail || "",
  })

  if (info.event.ownerEmail && info.event.ownerEmail !== info.email) {
    MailApp.sendEmail({
      to: info.event.ownerEmail,
      subject:
        "【新規申込：" + info.status + "】" + info.event.eventName + " / " + info.name + "様",
      body: [
        "イベントへ新しい申込がありました。",
        "",
        "・受付番号：" + info.regId,
        "・状態：" + info.status,
        "・参加枠：" + info.event.slotName,
        "・氏名：" + info.name + (info.organization ? "（" + info.organization + "）" : ""),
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

function getEventMapById_() {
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
      eventSlotId: id,
      eventName: String(r[1] || "").trim(),
      slotName: String(r[2] || "").trim(),
      eventDate: formatDateCell_(r[3]),
      eventTime: String(r[4] || "").trim(),
      capacity: Number(r[5]) || 0,
      location: String(r[6] || "").trim(),
      surveyUrl: String(r[7] || "").trim(),
      ownerEmail: String(r[8] || "").trim(),
      enabled: r[9] === true || String(r[9]).toUpperCase() === "TRUE",
    }
  }
  return map
}

function getActiveEventsWithCounts_() {
  const eventMap = getEventMapById_()
  const counts = {}
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (regSheet && regSheet.getLastRow() >= 2) {
    const rows = regSheet.getDataRange().getValues()
    for (let i = 1; i < rows.length; i++) {
      const slotId = String(rows[i][2] || "").trim()
      const status = String(rows[i][9] || "").trim()
      if (!counts[slotId]) counts[slotId] = { confirmed: 0, waitlist: 0 }
      if (status === STATUS_CONFIRMED || status === STATUS_CHECKED_IN) {
        counts[slotId].confirmed++
      } else if (status === STATUS_WAITLIST) {
        counts[slotId].waitlist++
      }
    }
  }

  const list = []
  Object.keys(eventMap).forEach(function (id) {
    const ev = eventMap[id]
    if (!ev.enabled) return
    const c = counts[id] || { confirmed: 0, waitlist: 0 }
    list.push({
      eventSlotId: ev.eventSlotId,
      eventName: ev.eventName,
      slotName: ev.slotName,
      eventDate: ev.eventDate,
      eventTime: ev.eventTime,
      capacity: ev.capacity,
      confirmedCount: c.confirmed,
      waitlistCount: c.waitlist,
      remaining: Math.max(0, ev.capacity - c.confirmed),
      location: ev.location,
      surveyUrl: ev.surveyUrl,
      ownerEmail: ev.ownerEmail,
    })
  })
  return list
}

function isDuplicateRegistration_(eventSlotId, email) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const regSheet = ss.getSheetByName(SHEET_REGISTRATIONS)
  if (!regSheet || regSheet.getLastRow() < 2) return false
  const rows = regSheet.getDataRange().getValues()
  const targetEmail = email.toLowerCase()
  for (let i = 1; i < rows.length; i++) {
    const slotId = String(rows[i][2] || "").trim()
    const rowEmail = String(rows[i][8] || "")
      .trim()
      .toLowerCase()
    const status = String(rows[i][9] || "").trim()
    if (slotId === eventSlotId && rowEmail === targetEmail && status !== STATUS_CANCELLED) {
      return true
    }
  }
  return false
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

function buildRegistrationPageHtml_() {
  return [
    "<!doctype html>",
    '<html lang="ja"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">',
    "<title>勉強会・イベント参加申込</title>",
    "<style>",
    "body{font-family:-apple-system,BlinkMacSystemFont,'Hiragino Sans',sans-serif;background:#f8fafc;color:#0f172a;margin:0;padding:16px;}",
    ".box{max-width:560px;margin:0 auto;background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:20px;}",
    "h1{font-size:1.2rem;margin:0 0 8px;}label{display:block;font-size:.88rem;font-weight:700;margin:12px 0 4px;}",
    "input,select,textarea{width:100%;box-sizing:border-box;padding:10px;border:1px solid #cbd5e1;border-radius:8px;font-size:.95rem;}",
    ".submit-btn{margin-top:16px;width:100%;padding:12px;background:#0d9488;color:#fff;border:none;border-radius:8px;font-size:1rem;font-weight:700;cursor:pointer;}",
    ".msg{margin-top:12px;padding:10px;border-radius:8px;font-size:.9rem;display:none;}",
    ".msg.ok{display:block;background:#ecfdf5;color:#065f46;border:1px solid #a7f3d0;}",
    ".msg.warn{display:block;background:#fffbeb;color:#92400e;border:1px solid #fde68a;}",
    ".msg.err{display:block;background:#fef2f2;color:#991b1b;border:1px solid #fecaca;}",
    "</style></head><body><div class='box'>",
    "<h1>勉強会・イベント参加申込</h1>",
    "<p style='font-size:.88rem;color:#475569;margin:0 0 12px;'>アカウント登録不要で申し込めます。定員到達時は自動でキャンセル待ち受付へ切り替わります。</p>",
    "<label>参加するイベント・枠</label><select id='eventSlotId'></select>",
    "<label>お名前／ハンドル名（必須）</label><input type='text' id='name' placeholder='山田 太郎'>",
    "<label>所属・会社名（任意）</label><input type='text' id='organization' placeholder='株式会社サンプル'>",
    "<label>メールアドレス（必須）</label><input type='email' id='email' placeholder='yamada@example.com'>",
    "<label>事前質問・LT希望など（任意）</label><textarea id='memo' rows='3'></textarea>",
    "<button class='submit-btn' id='submitBtn' type='button'>この内容で申し込む</button>",
    "<div id='msg' class='msg'></div>",
    "</div><script>",
    "const sel=document.getElementById('eventSlotId');const msgEl=document.getElementById('msg');",
    "function loadEvents(){google.script.run.withSuccessHandler(function(res){sel.innerHTML='';",
    "(res.events||[]).forEach(function(ev){const o=document.createElement('option');o.value=ev.eventSlotId;",
    "const seat=ev.remaining>0?'残席 '+ev.remaining+'名':'満席（キャンセル待ち受付）';",
    "o.textContent=ev.eventDate+' '+ev.eventName+'｜'+ev.slotName+'（'+seat+'）';sel.appendChild(o);});}).apiGetEvents();}",
    "loadEvents();",
    "document.getElementById('submitBtn').onclick=function(){const btn=this;btn.disabled=true;btn.textContent='申込処理中...';msgEl.className='msg';",
    "google.script.run.withSuccessHandler(function(res){btn.disabled=false;btn.textContent='この内容で申し込む';",
    "if(res.ok){msgEl.className=res.isWaitlist?'msg warn':'msg ok';",
    "msgEl.textContent=res.isWaitlist?'満席のため「キャンセル待ち」で受け付けました（受付番号: '+res.regId+'）。メールをご確認ください。':'参加が確定しました（受付番号: '+res.regId+'）。確定メールをご確認ください。';loadEvents();}",
    "else{msgEl.className='msg err';msgEl.textContent=res.error||'申込に失敗しました。';}",
    "}).apiRegister({eventSlotId:sel.value,name:document.getElementById('name').value,organization:document.getElementById('organization').value,email:document.getElementById('email').value,memo:document.getElementById('memo').value});};",
    "</script></body></html>",
  ].join("")
}
