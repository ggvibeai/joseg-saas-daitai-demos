/**
 * RESERVA代替：Googleスプレッドシート＋GAS イベント・教室予約＆Googleカレンダー連携スクリプト
 * （定員制イベント／教室の残席管理・キャンセル待ち対応）
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付け、
 * スクリプトプロパティに CALENDAR_ID 等を設定してWebアプリ公開すると、
 * 以下を外部ライブラリ不要で自動実行します。
 *
 * 主な機能：
 * 1. doGet  : 開催枠一覧とリアルタイム残席数（定員−確定人数）・受付可否JSON取得
 * 2. doPost : LockService による定員超過＆重複申込防止＋残席カウント更新＋満席時キャンセル待ち登録
 * 3. Googleカレンダー自動連携：開催枠イベントの自動作成・参加者名簿の自動追記
 * 4. 予約確定／キャンセル待ち受付メール自動送信（申込者＋主催者通知）
 * 5. 日次トリガーによる前日リマインドメール自動送信（GmailApp）
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_EVENTS = "開催枠・定員マスタ"
const SHEET_BOOKINGS = "申込台帳"
const SHEET_LOGS = "送信ログ"

const STATUS_CONFIRMED = "参加確定"
const STATUS_WAITLIST = "キャンセル待ち"
const STATUS_CANCELED = "キャンセル"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("イベント予約（RESERVA代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. テスト申込を実行（残席更新＋カレンダー連携）", "runTestBooking")
    .addItem("3. 今すぐ前日リマインドメールを送信チェック", "sendTomorrowReminders")
    .addSeparator()
    .addItem("4. 前日リマインド日次トリガーを登録（毎日18時）", "installDailyReminderTrigger")
    .addItem("5. 定期トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 管理用3シートを作成し、ヘッダーとサンプル開催枠をセットアップ
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const nextWeek = new Date()
  nextWeek.setDate(nextWeek.getDate() + 7)
  const nextWeekStr = Utilities.formatDate(nextWeek, "Asia/Tokyo", "yyyy-MM-dd")

  // 1. 開催枠・定員マスタシート
  let eventSheet = ss.getSheetByName(SHEET_EVENTS)
  if (!eventSheet) {
    eventSheet = ss.insertSheet(SHEET_EVENTS)
  }
  const eventHeaders = [
    "開催枠ID",
    "講座・イベント名",
    "開催日",
    "開始時刻",
    "終了時刻",
    "定員",
    "確定人数",
    "残席",
    "参加費（税込）",
    "会場・Zoom案内",
    "受付中（TRUE/FALSE）",
    "カレンダーイベントID",
  ]
  styleHeaderRow_(eventSheet, eventHeaders, "#0f766e")
  if (eventSheet.getLastRow() <= 1) {
    eventSheet.getRange(2, 1, 2, eventHeaders.length).setValues([
      [
        "EV001",
        "少人数AI業務効率化ワークショップ",
        tomorrowStr,
        "14:00",
        "16:00",
        6,
        0,
        6,
        3300,
        "第1会議室（またはZoom）",
        true,
        "",
      ],
      [
        "EV002",
        "週末アロマ＆ヨガ体験教室",
        nextWeekStr,
        "10:30",
        "12:00",
        8,
        0,
        8,
        2500,
        "ひだまりスタジオA",
        true,
        "",
      ],
    ])
  }

  // 2. 申込台帳シート
  let bookingSheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!bookingSheet) {
    bookingSheet = ss.insertSheet(SHEET_BOOKINGS)
  }
  const bookingHeaders = [
    "申込ID",
    "受付日時",
    "ステータス",
    "開催枠ID",
    "講座・イベント名",
    "開催日",
    "時間帯",
    "参加人数",
    "お名前",
    "メールアドレス",
    "電話番号",
    "質問・メモ",
    "前日リマインド済",
  ]
  styleHeaderRow_(bookingSheet, bookingHeaders, "#0f766e")

  // 3. 送信ログシート
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["実行日時", "種別", "申込ID", "宛先", "結果", "詳細メッセージ"]
  styleHeaderRow_(logSheet, logHeaders, "#334155")

  SpreadsheetApp.getUi().alert(
    "セットアップ完了",
    "3つの管理シート（開催枠・定員マスタ／申込台帳／送信ログ）を作成しました。\n次にプロジェクトの設定＞スクリプトプロパティへ CALENDAR_ID と ORG_NAME を登録してください。",
    SpreadsheetApp.getUi().ButtonSet.OK,
  )
}

/**
 * Webアプリ GET：受付中の開催枠一覧とリアルタイム残席数JSONを返す
 * 例: ?eventId=EV001（省略時は全開催枠）
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {}
    const events = getOpenEventsWithSeats_()
    const targetId = params.eventId ? String(params.eventId).trim() : ""

    const filtered = targetId
      ? events.filter(function (ev) {
          return ev.eventId === targetId
        })
      : events

    return createJsonOutput_({
      ok: true,
      service: "RESERVA代替 定員制イベント・教室予約API（Googleカレンダー連携）",
      orgName: getProp_("ORG_NAME", "ひだまりカルチャー＆セミナー"),
      events: filtered,
    })
  } catch (err) {
    return createJsonOutput_({ ok: false, error: err.message })
  }
}

/**
 * Webアプリ POST：定員制イベント・教室への申込受付（LockServiceで定員超過を防止）
 * JSON例: {"eventId":"EV001","seats":1,"name":"佐藤花子","email":"test@example.com","phone":"090-0000-0000","note":"初心者です","allowWaitlist":true}
 */
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}"
    const payload = JSON.parse(raw)
    const result = registerEventBookingWithLock_(payload)
    return createJsonOutput_(result)
  } catch (err) {
    return createJsonOutput_({ ok: false, error: err.message })
  }
}

/**
 * LockServiceで同時申込の定員超過を防ぎながら残席更新・カレンダー連携・メール送信を実行
 */
function registerEventBookingWithLock_(payload) {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    return { ok: false, error: "ただいま申込が集中しています。数秒後に再度お試しください。" }
  }

  try {
    const eventId = String(payload.eventId || "").trim()
    const seats = Math.max(1, Number(payload.seats || 1))
    const name = String(payload.name || "").trim()
    const email = String(payload.email || "").trim()
    const phone = String(payload.phone || "").trim()
    const note = String(payload.note || "").trim()
    const allowWaitlist = payload.allowWaitlist !== false

    if (!eventId || !name || !email) {
      return { ok: false, error: "開催枠ID・お名前・メールアドレスは必須です。" }
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const eventSheet = ss.getSheetByName(SHEET_EVENTS)
    const bookingSheet = ss.getSheetByName(SHEET_BOOKINGS)

    const eventRowInfo = findEventRow_(eventSheet, eventId)
    if (!eventRowInfo) {
      return { ok: false, error: "指定された開催枠が見つからないか、受付終了しています。" }
    }

    // 同一開催枠・同一メールアドレスの重複申込チェック
    if (isDuplicateBooking_(bookingSheet, eventId, email)) {
      return { ok: false, error: "このメールアドレスはすでに該当の開催枠へお申込済みです。" }
    }

    // 現在の確定人数を申込台帳からリアルタイム再集計
    const confirmedCount = countConfirmedSeats_(bookingSheet, eventId)
    const remainingBefore = Math.max(0, eventRowInfo.capacity - confirmedCount)

    let status = STATUS_CONFIRMED
    if (remainingBefore < seats) {
      if (!allowWaitlist) {
        return {
          ok: false,
          error:
            "申し訳ありません。残席不足（残り" + remainingBefore + "席）のため受付できません。",
        }
      }
      status = STATUS_WAITLIST
    }

    const bookingId = "RSV-" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd-HHmmss")
    const timeRange = eventRowInfo.startTime + "〜" + eventRowInfo.endTime

    // 申込台帳へ記録
    bookingSheet.appendRow([
      bookingId,
      new Date(),
      status,
      eventId,
      eventRowInfo.title,
      eventRowInfo.dateStr,
      timeRange,
      seats,
      name,
      email,
      phone,
      note,
      "",
    ])

    // 確定時は残席更新＋Googleカレンダー予定の作成・参加者追記
    const nextConfirmed = status === STATUS_CONFIRMED ? confirmedCount + seats : confirmedCount
    const nextRemaining = Math.max(0, eventRowInfo.capacity - nextConfirmed)
    eventSheet.getRange(eventRowInfo.rowIndex, 7).setValue(nextConfirmed)
    eventSheet.getRange(eventRowInfo.rowIndex, 8).setValue(nextRemaining)

    let calendarEventId = eventRowInfo.calendarEventId
    if (status === STATUS_CONFIRMED) {
      calendarEventId = syncEventToCalendar_(eventSheet, eventRowInfo, {
        confirmedCount: nextConfirmed,
        bookingId: bookingId,
        name: name,
        seats: seats,
      })
    }

    // 確定またはキャンセル待ち受付メールを送信
    sendEventEmail_({
      orgName: getProp_("ORG_NAME", "ひだまりカルチャー＆セミナー"),
      bookingId: bookingId,
      status: status,
      event: eventRowInfo,
      seats: seats,
      remainingSeats: nextRemaining,
      name: name,
      email: email,
      phone: phone,
      note: note,
    })

    return {
      ok: true,
      bookingId: bookingId,
      status: status,
      eventId: eventId,
      eventTitle: eventRowInfo.title,
      date: eventRowInfo.dateStr,
      timeRange: timeRange,
      seats: seats,
      remainingSeats: nextRemaining,
      calendarEventId: calendarEventId,
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * Googleカレンダーに開催枠イベントを作成または更新（参加者名と残席数を反映）
 */
function syncEventToCalendar_(eventSheet, eventInfo, added) {
  const calendar = getTargetCalendar_()
  const startDate = parseDateTimeJst_(eventInfo.dateStr, eventInfo.startTime)
  const endDate = parseDateTimeJst_(eventInfo.dateStr, eventInfo.endTime)
  const titleWithCount =
    "【講座 " + added.confirmedCount + "/" + eventInfo.capacity + "名】" + eventInfo.title

  let calEvent = null
  if (eventInfo.calendarEventId) {
    try {
      calEvent = calendar.getEventById(eventInfo.calendarEventId)
    } catch (e) {
      calEvent = null
    }
  }

  const line = "- " + added.name + "様（" + added.seats + "名 / " + added.bookingId + "）"
  if (calEvent) {
    calEvent.setTitle(titleWithCount)
    const prevDesc = calEvent.getDescription() || ""
    calEvent.setDescription(prevDesc + "\n" + line)
    return calEvent.getId()
  }

  const desc = [
    "開催枠ID: " + eventInfo.eventId,
    "定員: " + eventInfo.capacity + "名 / 参加費: 税込" + eventInfo.price + "円",
    "会場・Zoom: " + eventInfo.location,
    "",
    "【申込確定者】",
    line,
  ].join("\n")

  const created = calendar.createEvent(titleWithCount, startDate, endDate, {
    location: eventInfo.location,
    description: desc,
  })
  eventSheet.getRange(eventInfo.rowIndex, 12).setValue(created.getId())
  return created.getId()
}

/**
 * 申込完了・キャンセル待ちメール送信
 */
function sendEventEmail_(data) {
  if (MailApp.getRemainingDailyQuota() <= 1) {
    appendLog_("受付メール", data.bookingId, data.email, "スキップ", "Gmail日次送信上限に到達")
    return
  }

  const isWaitlist = data.status === STATUS_WAITLIST
  const subject =
    (isWaitlist ? "【キャンセル待ち受付】" : "【参加確定】") +
    data.event.title +
    "（" +
    data.event.dateStr +
    "）"

  const body = [
    data.name + " 様",
    "",
    isWaitlist
      ? "お申込ありがとうございます。現在満席のため【キャンセル待ち】として受付いたしました。空きが出次第ご連絡いたします。"
      : "お申込ありがとうございます。以下の内容でご参加を確定いたしました。",
    "",
    "■ 申込番号：" + data.bookingId,
    "■ ステータス：" + data.status,
    "■ 講座・イベント：" + data.event.title,
    "■ 日時：" + data.event.dateStr + " " + data.event.startTime + "〜" + data.event.endTime,
    "■ 人数：" + data.seats + "名（参加費：税込" + data.event.price + "円／1名）",
    "■ 会場・ご案内：" + data.event.location,
    "■ メモ：" + (data.note || "なし"),
    "",
    "キャンセル・変更の際は本メールへご返信ください。",
    data.orgName,
  ].join("\n")

  try {
    GmailApp.sendEmail(data.email, subject, body)
    appendLog_("受付メール", data.bookingId, data.email, "成功", data.status)

    const notifyEmail = getProp_("ORG_NOTIFY_EMAIL", "")
    if (notifyEmail) {
      GmailApp.sendEmail(
        notifyEmail,
        "【新規申込：" + data.status + "】" + data.event.title + " / " + data.name + "様",
        body + "\n\n残り席数: " + data.remainingSeats + "席\n電話番号: " + data.phone,
      )
    }
  } catch (err) {
    appendLog_("受付メール", data.bookingId, data.email, "失敗", err.message)
  }
}

/**
 * 日次トリガー用：翌日開催の参加確定者へ前日リマインドメールを自動送信
 */
function sendTomorrowReminders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const bookingSheet = ss.getSheetByName(SHEET_BOOKINGS)
  const eventSheet = ss.getSheetByName(SHEET_EVENTS)
  if (!bookingSheet || bookingSheet.getLastRow() <= 1) return

  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const orgName = getProp_("ORG_NAME", "ひだまりカルチャー＆セミナー")

  const rows = bookingSheet.getRange(2, 1, bookingSheet.getLastRow() - 1, 13).getValues()
  let sentCount = 0

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i]
    const bookingId = String(row[0] || "")
    const status = String(row[2] || "")
    const eventId = String(row[3] || "")
    const title = String(row[4] || "")
    const dateVal =
      row[5] instanceof Date
        ? Utilities.formatDate(row[5], "Asia/Tokyo", "yyyy-MM-dd")
        : String(row[5] || "").trim()
    const timeRange = String(row[6] || "")
    const seats = Number(row[7] || 1)
    const name = String(row[8] || "")
    const email = String(row[9] || "")
    const reminded = String(row[12] || "")

    if (status !== STATUS_CONFIRMED || dateVal !== tomorrowStr || reminded === "送信済" || !email) {
      continue
    }
    if (MailApp.getRemainingDailyQuota() <= 1) {
      appendLog_("前日リマインド", bookingId, email, "中断", "Gmail日次送信上限に到達")
      break
    }

    const eventInfo = findEventRow_(eventSheet, eventId, true)
    const location = eventInfo ? eventInfo.location : ""

    const subject = "【明日開催のリマインド】" + title + "（" + timeRange + "）"
    const body = [
      name + " 様",
      "",
      "明日開催の講座・イベントが近づいてまいりましたのでご案内いたします。",
      "",
      "■ 申込番号：" + bookingId,
      "■ 講座・イベント：" + title,
      "■ 日時：" + tomorrowStr + " " + timeRange,
      "■ 人数：" + seats + "名",
      "■ 会場・Zoom：" + location,
      "",
      "当日お会いできるのを楽しみにしております。",
      orgName,
    ].join("\n")

    try {
      GmailApp.sendEmail(email, subject, body)
      bookingSheet.getRange(i + 2, 13).setValue("送信済")
      appendLog_("前日リマインド", bookingId, email, "成功", tomorrowStr + " " + timeRange)
      sentCount++
    } catch (err) {
      appendLog_("前日リマインド", bookingId, email, "失敗", err.message)
    }
  }

  Logger.log("前日リマインド送信件数: " + sentCount)
}

/**
 * メニューから動作確認用テスト申込を実行
 */
function runTestBooking() {
  const events = getOpenEventsWithSeats_()
  if (events.length === 0) {
    SpreadsheetApp.getUi().alert("先に「1. 管理シート一式を初期作成」を実行してください。")
    return
  }

  const myEmail = Session.getActiveUser().getEmail() || getProp_("ORG_NOTIFY_EMAIL", "")
  const target = events[0]
  const res = registerEventBookingWithLock_({
    eventId: target.eventId,
    seats: 1,
    name: "テスト参加 花子",
    email: myEmail,
    phone: "090-0000-0000",
    note: "テスト申込（動作確認用）",
    allowWaitlist: true,
  })

  SpreadsheetApp.getUi().alert(
    res.ok
      ? "テスト申込成功！\n申込ID: " +
          res.bookingId +
          "\nステータス: " +
          res.status +
          "\n残席: " +
          res.remainingSeats +
          "席\nGoogleカレンダー・開催枠マスタ・申込台帳を確認してください。"
      : "テスト申込エラー: " + res.error,
  )
}

function installDailyReminderTrigger() {
  removeAllTriggers_(true)
  ScriptApp.newTrigger("sendTomorrowReminders").timeBased().everyDays(1).atHour(18).create()
  SpreadsheetApp.getUi().alert(
    "トリガー登録完了",
    "毎日18時台に翌日開催の参加確定者へ前日リマインドメールを自動送信するトリガーを登録しました。",
    SpreadsheetApp.getUi().ButtonSet.OK,
  )
}

function removeAllTriggers() {
  removeAllTriggers_(false)
}

function removeAllTriggers_(silent) {
  const triggers = ScriptApp.getProjectTriggers()
  triggers.forEach(function (t) {
    if (t.getHandlerFunction() === "sendTomorrowReminders") {
      ScriptApp.deleteTrigger(t)
    }
  })
  if (!silent) {
    SpreadsheetApp.getUi().alert("前日リマインドの定期トリガーを解除しました。")
  }
}

/* ==================== 内部ヘルパー関数 ==================== */

function getOpenEventsWithSeats_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const eventSheet = ss.getSheetByName(SHEET_EVENTS)
  const bookingSheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!eventSheet || eventSheet.getLastRow() <= 1) return []

  const rows = eventSheet.getRange(2, 1, eventSheet.getLastRow() - 1, 12).getValues()
  return rows
    .filter(function (r) {
      return r[0] && r[10] !== false && String(r[10]).toUpperCase() !== "FALSE"
    })
    .map(function (r) {
      const eventId = String(r[0]).trim()
      const capacity = Number(r[5] || 0)
      const confirmed = countConfirmedSeats_(bookingSheet, eventId)
      const remaining = Math.max(0, capacity - confirmed)
      return {
        eventId: eventId,
        title: String(r[1]).trim(),
        dateStr: formatDateCell_(r[2]),
        startTime: formatTimeCell_(r[3]),
        endTime: formatTimeCell_(r[4]),
        capacity: capacity,
        confirmedCount: confirmed,
        remainingSeats: remaining,
        price: Number(r[8] || 0),
        location: String(r[9] || "").trim(),
        isFull: remaining <= 0,
      }
    })
}

function findEventRow_(eventSheet, eventId, includeClosed) {
  if (!eventSheet || eventSheet.getLastRow() <= 1) return null
  const rows = eventSheet.getRange(2, 1, eventSheet.getLastRow() - 1, 12).getValues()
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i]
    if (String(r[0]).trim() === eventId) {
      const isOpen = r[10] !== false && String(r[10]).toUpperCase() !== "FALSE"
      if (!includeClosed && !isOpen) return null
      return {
        rowIndex: i + 2,
        eventId: eventId,
        title: String(r[1]).trim(),
        dateStr: formatDateCell_(r[2]),
        startTime: formatTimeCell_(r[3]),
        endTime: formatTimeCell_(r[4]),
        capacity: Number(r[5] || 0),
        price: Number(r[8] || 0),
        location: String(r[9] || "").trim(),
        calendarEventId: String(r[11] || "").trim(),
      }
    }
  }
  return null
}

function countConfirmedSeats_(bookingSheet, eventId) {
  if (!bookingSheet || bookingSheet.getLastRow() <= 1) return 0
  const rows = bookingSheet.getRange(2, 1, bookingSheet.getLastRow() - 1, 8).getValues()
  let total = 0
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][3]).trim() === eventId && String(rows[i][2]).trim() === STATUS_CONFIRMED) {
      total += Number(rows[i][7] || 1)
    }
  }
  return total
}

function isDuplicateBooking_(bookingSheet, eventId, email) {
  if (!bookingSheet || bookingSheet.getLastRow() <= 1) return false
  const targetEmail = email.toLowerCase()
  const rows = bookingSheet.getRange(2, 1, bookingSheet.getLastRow() - 1, 10).getValues()
  return rows.some(function (r) {
    return (
      String(r[3]).trim() === eventId &&
      String(r[2]).trim() !== STATUS_CANCELED &&
      String(r[9] || "")
        .trim()
        .toLowerCase() === targetEmail
    )
  })
}

function getTargetCalendar_() {
  const calId = getProp_("CALENDAR_ID", "")
  if (calId) {
    const cal = CalendarApp.getCalendarById(calId)
    if (!cal) {
      throw new Error("指定されたCALENDAR_IDのカレンダーが見つかりません: " + calId)
    }
    return cal
  }
  return CalendarApp.getDefaultCalendar()
}

function formatDateCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Tokyo", "yyyy-MM-dd")
  }
  return String(val || "").trim()
}

function formatTimeCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Tokyo", "HH:mm")
  }
  return String(val || "").trim()
}

function parseDateTimeJst_(dateStr, timeStr) {
  return new Date(dateStr + "T" + timeStr + ":00+09:00")
}

function getProp_(key, fallback) {
  const val = PropertiesService.getScriptProperties().getProperty(key)
  return val !== null && val !== "" ? val : fallback
}

function appendLog_(type, bookingId, to, status, detail) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_LOGS)
  if (sheet) {
    sheet.appendRow([new Date(), type, bookingId, to, status, detail])
  }
}

function styleHeaderRow_(sheet, headers, bgColor) {
  const range = sheet.getRange(1, 1, 1, headers.length)
  range.setValues([headers])
  range.setBackground(bgColor).setFontColor("#ffffff").setFontWeight("bold")
  sheet.setFrozenRows(1)
}

function createJsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}
