/**
 * Coubic代替：Googleスプレッドシート＋GAS 教室・レッスン予約＆回数券残数管理スクリプト
 * （Googleカレンダー連携＋回数券残数カウント・残1回アラート対応）
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付け、
 * スクリプトプロパティに CALENDAR_ID 等を設定してWebアプリ公開すると、
 * 以下を外部ライブラリ不要で自動実行します。
 *
 * 主な機能：
 * 1. doGet  : 指定日・クラスの空き枠JSON取得（＋メールアドレス指定で回数券残数を照会）
 * 2. doPost : LockService によるダブルブッキング＆定員超過防止＋回数券残数チェック＆自動1回消化
 * 3. Googleカレンダー自動登録：クラス予定の自動登録＋生徒名・残回数メモの記録
 * 4. 予約確定＆回数券残数通知メール自動送信（残1回以下なら更新案内を自動追記）
 * 5. 日次トリガーによる前日リマインドメール自動送信（GmailApp）
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_CLASSES = "クラス設定"
const SHEET_TICKETS = "回数券台帳"
const SHEET_BOOKINGS = "レッスン予約台帳"
const SHEET_LOGS = "送信ログ"

const STATUS_CONFIRMED = "予約確定"
const STATUS_CANCELED = "キャンセル"

const DEFAULT_OPEN_HOUR = 9
const DEFAULT_CLOSE_HOUR = 20
const DEFAULT_SLOT_STEP_MIN = 60

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("教室予約＆回数券（Coubic代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. テスト予約を実行（回数券1回消化＋カレンダー登録）", "runTestBooking")
    .addItem("3. 今すぐ前日リマインドメールを送信チェック", "sendTomorrowReminders")
    .addSeparator()
    .addItem("4. 前日リマインド日次トリガーを登録（毎日18時）", "installDailyReminderTrigger")
    .addItem("5. 定期トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 管理用4シートを作成し、ヘッダーとサンプルデータをセットアップ
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. クラス設定シート
  let classSheet = ss.getSheetByName(SHEET_CLASSES)
  if (!classSheet) {
    classSheet = ss.insertSheet(SHEET_CLASSES)
  }
  const classHeaders = [
    "クラスID",
    "クラス名",
    "担当講師",
    "所要時間（分）",
    "定員",
    "有効（TRUE/FALSE）",
  ]
  styleHeaderRow_(classSheet, classHeaders, "#0f766e")
  if (classSheet.getLastRow() <= 1) {
    classSheet.getRange(2, 1, 3, classHeaders.length).setValues([
      ["CL001", "朝ヨガ初級 60分", "佐藤 先生", 60, 6, true],
      ["CL002", "ピラティス基礎 60分", "鈴木 先生", 60, 4, true],
      ["CL003", "パーソナル指導 60分", "高橋 先生", 60, 1, true],
    ])
  }

  // 2. 回数券台帳シート
  let ticketSheet = ss.getSheetByName(SHEET_TICKETS)
  if (!ticketSheet) {
    ticketSheet = ss.insertSheet(SHEET_TICKETS)
  }
  const ticketHeaders = [
    "会員ID",
    "会員名",
    "メールアドレス",
    "券種名",
    "総回数",
    "残り回数",
    "有効期限（YYYY-MM-DD）",
    "更新案内フラグ",
    "最終利用日",
    "指導メモ",
  ]
  styleHeaderRow_(ticketSheet, ticketHeaders, "#0f766e")
  if (ticketSheet.getLastRow() <= 1) {
    const expireDate = new Date()
    expireDate.setDate(expireDate.getDate() + 90)
    const expireStr = Utilities.formatDate(expireDate, "Asia/Tokyo", "yyyy-MM-dd")
    const myEmail = Session.getActiveUser().getEmail() || "sample@example.com"
    ticketSheet
      .getRange(2, 1, 1, ticketHeaders.length)
      .setValues([["MEM-0001", "テスト会員 さくら", myEmail, "4回券", 4, 4, expireStr, "", "", ""]])
  }

  // 3. レッスン予約台帳シート
  let bookingSheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!bookingSheet) {
    bookingSheet = ss.insertSheet(SHEET_BOOKINGS)
  }
  const bookingHeaders = [
    "予約ID",
    "受付日時",
    "ステータス",
    "レッスン日",
    "開始時刻",
    "終了時刻",
    "クラスID",
    "クラス名",
    "担当講師",
    "会員ID",
    "会員名",
    "メールアドレス",
    "利用回数券",
    "消化後残数",
    "要望・メモ",
    "カレンダーイベントID",
    "前日リマインド済",
  ]
  styleHeaderRow_(bookingSheet, bookingHeaders, "#0f766e")

  // 4. 送信ログシート
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["実行日時", "種別", "予約ID", "宛先", "結果", "詳細メッセージ"]
  styleHeaderRow_(logSheet, logHeaders, "#334155")

  SpreadsheetApp.getUi().alert(
    "セットアップ完了",
    "4つの管理シート（クラス設定・回数券台帳・レッスン予約台帳・送信ログ）を作成しました。\n次にプロジェクトの設定＞スクリプトプロパティへ CALENDAR_ID と SCHOOL_NAME を登録してください。",
    SpreadsheetApp.getUi().ButtonSet.OK,
  )
}

/**
 * Webアプリ GET：指定日・クラスの空き枠JSONと、任意で会員の回数券残数を返す
 * 例: ?date=2026-12-20&classId=CL001&email=member@example.com
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {}
    const classes = getActiveClasses_()

    if (!params.date) {
      return createJsonOutput_({
        ok: true,
        service: "Coubic代替 教室予約＆回数券管理API（Googleカレンダー連携）",
        schoolName: getProp_("SCHOOL_NAME", "サンプルヨガ＆ピラティス教室"),
        classes: classes,
        usage: "?date=YYYY-MM-DD&classId=CL001&email=任意 で空き枠と回数券残数を取得できます。",
      })
    }

    const dateStr = String(params.date).trim()
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      return createJsonOutput_({ ok: false, error: "dateはYYYY-MM-DD形式で指定してください。" })
    }

    const classId = params.classId ? String(params.classId).trim() : classes[0] ? classes[0].id : ""
    const cls = findClassById_(classes, classId)
    if (!cls) {
      return createJsonOutput_({ ok: false, error: "指定されたクラスが見つかりません。" })
    }

    const slots = getAvailableClassSlots_(dateStr, cls)
    let ticketInfo = null
    if (params.email) {
      ticketInfo = findActiveTicketByEmail_(String(params.email).trim())
    }

    return createJsonOutput_({
      ok: true,
      date: dateStr,
      lessonClass: cls,
      slots: slots,
      ticket: ticketInfo
        ? {
            memberId: ticketInfo.memberId,
            ticketName: ticketInfo.ticketName,
            remaining: ticketInfo.remaining,
            expireDate: ticketInfo.expireDate,
          }
        : null,
    })
  } catch (err) {
    return createJsonOutput_({ ok: false, error: err.message })
  }
}

/**
 * Webアプリ POST：レッスン予約受付＋回数券1回自動消化（LockServiceで衝突防止）
 * JSON例: {"date":"2026-12-20","startTime":"10:00","classId":"CL001","name":"伊藤さくら","email":"member@example.com","useTicket":true,"note":"マットレンタル希望"}
 */
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}"
    const payload = JSON.parse(raw)
    const result = createLessonBookingWithLock_(payload)
    return createJsonOutput_(result)
  } catch (err) {
    return createJsonOutput_({ ok: false, error: err.message })
  }
}

/**
 * LockServiceでダブルブッキング・定員超過・回数券の二重消化を防ぎながら予約登録を実行
 */
function createLessonBookingWithLock_(payload) {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    return { ok: false, error: "ただいま予約が集中しています。数秒後に再度お試しください。" }
  }

  try {
    const dateStr = String(payload.date || "").trim()
    const startTime = String(payload.startTime || "").trim()
    const classId = String(payload.classId || "").trim()
    const name = String(payload.name || "").trim()
    const email = String(payload.email || "").trim()
    const useTicket = payload.useTicket !== false
    const note = String(payload.note || "").trim()

    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || !/^\d{2}:\d{2}$/.test(startTime)) {
      return {
        ok: false,
        error: "レッスン日（YYYY-MM-DD）と開始時刻（HH:MM）を正しく入力してください。",
      }
    }
    if (!name || !email) {
      return { ok: false, error: "会員名とメールアドレスは必須です。" }
    }

    const classes = getActiveClasses_()
    const cls = findClassById_(classes, classId)
    if (!cls) {
      return { ok: false, error: "有効なクラスが選択されていません。" }
    }

    const startDate = parseDateTimeJst_(dateStr, startTime)
    const endDate = new Date(startDate.getTime() + cls.durationMin * 60 * 1000)

    // 1. 同一枠の定員チェック（予約台帳）
    const bookedCount = countConfirmedInSlot_(dateStr, startTime, cls.id)
    if (bookedCount >= cls.capacity) {
      return { ok: false, error: "申し訳ありません。その時間帯は定員に達しています。" }
    }

    // 2. パーソナル（定員1）の場合はGoogleカレンダー上の予定衝突もチェック
    const calendar = getTargetCalendar_()
    if (cls.capacity === 1) {
      const conflicts = calendar.getEvents(startDate, endDate)
      if (conflicts.length > 0) {
        return {
          ok: false,
          error: "申し訳ありません。その時間帯はすでに予定が入っています。別枠をお選びください。",
        }
      }
    }

    // 3. 回数券残数チェック＆1回自動消化カウント
    let memberId = "GUEST"
    let ticketName = "都度払い"
    let remainingAfter = ""
    let renewAlert = false

    if (useTicket) {
      const ticket = findActiveTicketByEmail_(email)
      if (!ticket) {
        return {
          ok: false,
          error:
            "有効な回数券が見つかりません（残数0または期限切れ）。都度払いか更新手続きをお願いします。",
        }
      }
      const nextRemaining = ticket.remaining - 1
      renewAlert = nextRemaining <= 1
      const ticketSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_TICKETS)
      ticketSheet.getRange(ticket.rowIndex, 6).setValue(nextRemaining)
      ticketSheet
        .getRange(ticket.rowIndex, 8)
        .setValue(renewAlert ? "要更新案内（残" + nextRemaining + "回）" : "")
      ticketSheet.getRange(ticket.rowIndex, 9).setValue(dateStr)

      memberId = ticket.memberId
      ticketName = ticket.ticketName
      remainingAfter = nextRemaining
    }

    const bookingId = "LSN-" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd-HHmmss")
    const endTime = Utilities.formatDate(endDate, "Asia/Tokyo", "HH:mm")
    const schoolName = getProp_("SCHOOL_NAME", "サンプルヨガ＆ピラティス教室")

    // 4. Googleカレンダーへ予定を自動登録
    const eventTitle = "【レッスン】" + cls.name + "：" + name + "様"
    const eventDesc = [
      "予約ID: " + bookingId,
      "クラス: " + cls.name + "（担当：" + cls.instructor + "）",
      "会員: " + name + "（" + memberId + "）",
      "回数券: " +
        ticketName +
        (remainingAfter !== "" ? "（消化後残り " + remainingAfter + "回）" : ""),
      "要望・メモ: " + (note || "なし"),
    ].join("\n")

    const event = calendar.createEvent(eventTitle, startDate, endDate, {
      description: eventDesc,
    })

    // 5. レッスン予約台帳へ記録
    const bookingSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_BOOKINGS)
    bookingSheet.appendRow([
      bookingId,
      new Date(),
      STATUS_CONFIRMED,
      dateStr,
      startTime,
      endTime,
      cls.id,
      cls.name,
      cls.instructor,
      memberId,
      name,
      email,
      ticketName,
      remainingAfter,
      note,
      event.getId(),
      "",
    ])

    // 6. 予約確定＆回数券残数メール送信
    sendLessonConfirmationEmail_({
      schoolName: schoolName,
      bookingId: bookingId,
      dateStr: dateStr,
      startTime: startTime,
      endTime: endTime,
      cls: cls,
      name: name,
      email: email,
      ticketName: ticketName,
      remainingAfter: remainingAfter,
      renewAlert: renewAlert,
      note: note,
    })

    return {
      ok: true,
      bookingId: bookingId,
      date: dateStr,
      startTime: startTime,
      endTime: endTime,
      className: cls.name,
      ticketName: ticketName,
      remainingAfter: remainingAfter,
      renewAlert: renewAlert,
      eventId: event.getId(),
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 指定日・クラスの空き枠を計算（定員残席＋定員1ならカレンダー空きも判定）
 */
function getAvailableClassSlots_(dateStr, cls) {
  const openHour = Number(getProp_("OPEN_HOUR", String(DEFAULT_OPEN_HOUR)))
  const closeHour = Number(getProp_("CLOSE_HOUR", String(DEFAULT_CLOSE_HOUR)))
  const stepMin = Number(getProp_("SLOT_STEP_MIN", String(DEFAULT_SLOT_STEP_MIN)))

  const dayStart = parseDateTimeJst_(dateStr, pad2_(openHour) + ":00")
  const dayEnd = parseDateTimeJst_(dateStr, pad2_(closeHour) + ":00")
  const now = new Date()

  let busyRanges = []
  if (cls.capacity === 1) {
    const calendar = getTargetCalendar_()
    busyRanges = calendar.getEvents(dayStart, dayEnd).map(function (ev) {
      return { start: ev.getStartTime().getTime(), end: ev.getEndTime().getTime() }
    })
  }

  const slots = []
  const durationMs = cls.durationMin * 60 * 1000
  for (let t = dayStart.getTime(); t + durationMs <= dayEnd.getTime(); t += stepMin * 60 * 1000) {
    const startStr = Utilities.formatDate(new Date(t), "Asia/Tokyo", "HH:mm")
    const endStr = Utilities.formatDate(new Date(t + durationMs), "Asia/Tokyo", "HH:mm")
    const isPast = t <= now.getTime()
    const booked = countConfirmedInSlot_(dateStr, startStr, cls.id)
    const remainingSeats = Math.max(0, cls.capacity - booked)
    const isBusy =
      cls.capacity === 1 &&
      busyRanges.some(function (b) {
        return t < b.end && t + durationMs > b.start
      })

    slots.push({
      startTime: startStr,
      endTime: endStr,
      remainingSeats: isBusy ? 0 : remainingSeats,
      available: !isPast && !isBusy && remainingSeats > 0,
    })
  }
  return slots
}

/**
 * 予約確定＆回数券残数メールを送信
 */
function sendLessonConfirmationEmail_(data) {
  if (MailApp.getRemainingDailyQuota() <= 1) {
    appendLog_("確定メール", data.bookingId, data.email, "スキップ", "Gmail日次送信上限に到達")
    return
  }

  const subject =
    "【レッスン予約確定】" + data.cls.name + "（" + data.dateStr + " " + data.startTime + "）"
  const ticketLine =
    data.remainingAfter !== ""
      ? "■ 回数券：" + data.ticketName + "（今回の消化後、残り " + data.remainingAfter + "回）"
      : "■ お支払い：" + data.ticketName
  const renewLine = data.renewAlert
    ? "\n※回数券の残り回数が少なくなっております。次回レッスン時に更新のご案内をいたします。"
    : ""

  const body = [
    data.name + " 様",
    "",
    data.schoolName + "のレッスンご予約ありがとうございます。以下の内容で確定いたしました。",
    "",
    "■ 予約番号：" + data.bookingId,
    "■ 日時：" + data.dateStr + " " + data.startTime + "〜" + data.endTime,
    "■ クラス：" + data.cls.name + "（担当：" + data.cls.instructor + "）",
    ticketLine,
    "■ メモ：" + (data.note || "なし"),
    renewLine,
    "",
    "キャンセル・振替のご連絡は本メールへご返信ください。",
    data.schoolName,
  ].join("\n")

  try {
    GmailApp.sendEmail(data.email, subject, body)
    appendLog_("確定メール", data.bookingId, data.email, "成功", "残数: " + data.remainingAfter)

    const notifyEmail = getProp_("SCHOOL_NOTIFY_EMAIL", "")
    if (notifyEmail) {
      GmailApp.sendEmail(
        notifyEmail,
        "【新規レッスン予約】" + data.name + "様 " + data.cls.name + " " + data.dateStr,
        body,
      )
    }
  } catch (err) {
    appendLog_("確定メール", data.bookingId, data.email, "失敗", err.message)
  }
}

/**
 * 日次トリガー用：翌日レッスンの予約確定者へ前日リマインドメールを自動送信
 */
function sendTomorrowReminders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!sheet || sheet.getLastRow() <= 1) return

  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const schoolName = getProp_("SCHOOL_NAME", "サンプルヨガ＆ピラティス教室")

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 17).getValues()
  let sentCount = 0

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i]
    const bookingId = String(row[0] || "")
    const status = String(row[2] || "")
    const dateVal =
      row[3] instanceof Date
        ? Utilities.formatDate(row[3], "Asia/Tokyo", "yyyy-MM-dd")
        : String(row[3] || "").trim()
    const startTime = formatTimeCell_(row[4])
    const endTime = formatTimeCell_(row[5])
    const className = String(row[7] || "")
    const instructor = String(row[8] || "")
    const name = String(row[10] || "")
    const email = String(row[11] || "")
    const remaining = row[13]
    const reminded = String(row[16] || "")

    if (status !== STATUS_CONFIRMED || dateVal !== tomorrowStr || reminded === "送信済" || !email) {
      continue
    }
    if (MailApp.getRemainingDailyQuota() <= 1) {
      appendLog_("前日リマインド", bookingId, email, "中断", "Gmail日次送信上限に到達")
      break
    }

    const subject = "【明日レッスンのリマインド】" + className + "（" + startTime + "〜）"
    const body = [
      name + " 様",
      "",
      "明日のレッスン予約が近づいてまいりましたのでご連絡いたします。",
      "",
      "■ 予約番号：" + bookingId,
      "■ 日時：" + tomorrowStr + " " + startTime + "〜" + endTime,
      "■ クラス：" + className + "（担当：" + instructor + "）",
      remaining !== "" ? "■ 回数券残数：残り " + remaining + "回" : "",
      "",
      "当日お会いできるのを楽しみにしております。",
      schoolName,
    ].join("\n")

    try {
      GmailApp.sendEmail(email, subject, body)
      sheet.getRange(i + 2, 17).setValue("送信済")
      appendLog_("前日リマインド", bookingId, email, "成功", tomorrowStr + " " + startTime)
      sentCount++
    } catch (err) {
      appendLog_("前日リマインド", bookingId, email, "失敗", err.message)
    }
  }

  Logger.log("前日リマインド送信件数: " + sentCount)
}

/**
 * メニューから動作確認用テスト予約を実行（回数券1回消化＋カレンダー登録）
 */
function runTestBooking() {
  const classes = getActiveClasses_()
  if (classes.length === 0) {
    SpreadsheetApp.getUi().alert("先に「1. 管理シート一式を初期作成」を実行してください。")
    return
  }

  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const dateStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const slots = getAvailableClassSlots_(dateStr, classes[0])
  const openSlot = slots.find(function (s) {
    return s.available
  })

  if (!openSlot) {
    SpreadsheetApp.getUi().alert("明日（" + dateStr + "）に空き枠が見つかりませんでした。")
    return
  }

  const myEmail = Session.getActiveUser().getEmail() || getProp_("SCHOOL_NOTIFY_EMAIL", "")
  const res = createLessonBookingWithLock_({
    date: dateStr,
    startTime: openSlot.startTime,
    classId: classes[0].id,
    name: "テスト会員 さくら",
    email: myEmail,
    useTicket: true,
    note: "テスト予約（回数券消化テスト）",
  })

  SpreadsheetApp.getUi().alert(
    res.ok
      ? "テスト予約成功！\n予約ID: " +
          res.bookingId +
          "\nクラス: " +
          res.className +
          "\n回数券残数: " +
          res.remainingAfter +
          "回\nGoogleカレンダー・回数券台帳・予約台帳を確認してください。"
      : "テスト予約エラー: " + res.error,
  )
}

function installDailyReminderTrigger() {
  removeAllTriggers_(true)
  ScriptApp.newTrigger("sendTomorrowReminders").timeBased().everyDays(1).atHour(18).create()
  SpreadsheetApp.getUi().alert(
    "トリガー登録完了",
    "毎日18時台に翌日レッスンの予約確定者へ前日リマインドメールを自動送信するトリガーを登録しました。",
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

function findActiveTicketByEmail_(email) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_TICKETS)
  if (!sheet || sheet.getLastRow() <= 1) return null

  const target = email.toLowerCase()
  const todayStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd")
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).getValues()

  for (let i = 0; i < rows.length; i++) {
    const rowEmail = String(rows[i][2] || "")
      .trim()
      .toLowerCase()
    const remaining = Number(rows[i][5] || 0)
    const expireStr =
      rows[i][6] instanceof Date
        ? Utilities.formatDate(rows[i][6], "Asia/Tokyo", "yyyy-MM-dd")
        : String(rows[i][6] || "").trim()

    if (rowEmail === target && remaining > 0 && (!expireStr || expireStr >= todayStr)) {
      return {
        rowIndex: i + 2,
        memberId: String(rows[i][0]).trim(),
        name: String(rows[i][1]).trim(),
        ticketName: String(rows[i][3]).trim(),
        remaining: remaining,
        expireDate: expireStr,
      }
    }
  }
  return null
}

function countConfirmedInSlot_(dateStr, startTime, classId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!sheet || sheet.getLastRow() <= 1) return 0

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues()
  let count = 0
  for (let i = 0; i < rows.length; i++) {
    const rowDate =
      rows[i][3] instanceof Date
        ? Utilities.formatDate(rows[i][3], "Asia/Tokyo", "yyyy-MM-dd")
        : String(rows[i][3] || "").trim()
    if (
      String(rows[i][2]).trim() === STATUS_CONFIRMED &&
      rowDate === dateStr &&
      formatTimeCell_(rows[i][4]) === startTime &&
      String(rows[i][6]).trim() === classId
    ) {
      count++
    }
  }
  return count
}

function getActiveClasses_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_CLASSES)
  if (!sheet || sheet.getLastRow() <= 1) return []

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues()
  return rows
    .filter(function (r) {
      return r[0] && r[5] !== false && String(r[5]).toUpperCase() !== "FALSE"
    })
    .map(function (r) {
      return {
        id: String(r[0]).trim(),
        name: String(r[1]).trim(),
        instructor: String(r[2]).trim(),
        durationMin: Number(r[3] || 60),
        capacity: Number(r[4] || 1),
      }
    })
}

function findClassById_(classes, classId) {
  return classes.find(function (c) {
    return c.id === classId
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

function parseDateTimeJst_(dateStr, timeStr) {
  return new Date(dateStr + "T" + timeStr + ":00+09:00")
}

function pad2_(n) {
  return String(n).padStart(2, "0")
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

function formatTimeCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Tokyo", "HH:mm")
  }
  return String(val || "").trim()
}
