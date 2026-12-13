/**
 * 個人起業家向け・日程調整＆予約ページ（Calendly / TimeRex代替）：Googleカレンダー連携GASスクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けてWebアプリとして公開するだけで、
 * 以下の機能が月額0円で動きます（外部ライブラリ不要）。
 *
 * 主な機能：
 * 1. 空き枠リアルタイム照会（doGet）：自分のGoogleカレンダーの既存予定（終日予定含む）を除外して空き枠を表示
 * 2. ダブルブッキング防止の予約確定（doPost）：LockService 排他制御＋確定直前のカレンダー再照会
 * 3. Googleカレンダー自動登録：予約確定と同時に自分のカレンダーへ予定を作成
 * 4. 確定メール＆前日リマインド自動送信：お客様と自分へ自動送信（Gmail残り枠チェック・4.5分安全中断付き）
 *
 * 使い方：同梱の README.md に沿って設定してください。
 */

const SHEET_SETTINGS = "予約メニュー設定"
const SHEET_BOOKINGS = "予約一覧"
const SHEET_LOGS = "実行ログ"

const STATUS_CONFIRMED = "確定"
const STATUS_CANCELLED = "キャンセル"

const MAX_RUNTIME_MS = 270000 // 4.5分（GASの6分上限に対する安全マージン）
const MIN_QUOTA_RESERVE = 5 // Gmail残り送信枠の安全マージン

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("ひとり用・日程調整")
    .addItem("1. 予約管理用シート3種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 明日の空き枠をテスト照会", "testFetchTomorrowSlots")
    .addItem("3. 前日リマインドメールを今すぐ実行", "sendTomorrowReminders")
    .addItem("4. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addSeparator()
    .addItem("5. 前日リマインド定時トリガーを登録（毎日朝9時）", "installDailyReminderTrigger")
    .addItem("6. 定時トリガーをすべて解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 初期シート3種を作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 予約メニュー設定シート
  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS)
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS)
  }
  const settingHeaders = [
    "メニューID",
    "メニュー名",
    "主催者名",
    "通知先メール（自分）",
    "カレンダーID（空欄=デフォルト）",
    "1枠の長さ（分）",
    "前後休憩（分）",
    "受付曜日（月火水木金）",
    "開始時刻（HH:MM）",
    "終了時刻（HH:MM）",
    "場所・会議URL",
    "有効（TRUE/FALSE）",
  ]
  styleHeaderRow_(settingsSheet, settingHeaders, "#0f766e")
  if (settingsSheet.getLastRow() === 1) {
    const ownerEmail = Session.getActiveUser().getEmail() || "you@example.com"
    settingsSheet.appendRow([
      "intro_30",
      "初回オンライン相談（30分）",
      "あなたの名前",
      ownerEmail,
      "",
      30,
      15,
      "月水金",
      "10:00",
      "16:00",
      "Zoom（前日までにURLをお送りします）",
      true,
    ])
    settingsSheet.appendRow([
      "session_60",
      "継続セッション（60分）",
      "あなたの名前",
      ownerEmail,
      "",
      60,
      15,
      "火木",
      "13:00",
      "17:00",
      "Zoom（いつものURL）",
      true,
    ])
  }

  // 2. 予約一覧シート
  let bookingsSheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!bookingsSheet) {
    bookingsSheet = ss.insertSheet(SHEET_BOOKINGS)
  }
  const bookingHeaders = [
    "予約ID",
    "申込日時",
    "ステータス",
    "メニューID",
    "メニュー名",
    "予約日",
    "開始時刻",
    "終了時刻",
    "お客様お名前",
    "お客様メール",
    "ご相談内容・メモ",
    "場所・会議URL",
    "カレンダーEventID",
    "前日リマインド済",
  ]
  styleHeaderRow_(bookingsSheet, bookingHeaders, "#1d4ed8")

  // 3. 実行ログシート
  let logsSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["日時", "種別", "予約ID", "詳細"]
  styleHeaderRow_(logsSheet, logHeaders, "#475569")

  SpreadsheetApp.getUi().alert(
    "初期シート3種を作成しました。\n「予約メニュー設定」シートの主催者名・通知先メール・会議URLを自分の情報へ書き換えてから、Webアプリとしてデプロイしてください。",
  )
}

/**
 * GETリクエスト処理
 * - ?mode=menus                         : 有効なメニュー一覧をJSON返却
 * - ?mode=slots&date=YYYY-MM-DD&menuId= : 指定日の空き枠をGoogleカレンダーからリアルタイム照会
 * - パラメータなし                       : お客様へ共有できる予約ページHTMLを返却
 */
function doGet(e) {
  const params = (e && e.parameter) || {}
  const mode = String(params.mode || "").trim()

  try {
    if (mode === "menus") {
      return jsonResponse_({ ok: true, menus: getActiveMenus_() })
    }

    if (mode === "slots") {
      const dateStr = String(params.date || "").trim()
      const menuId = String(params.menuId || "").trim()
      if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
        return jsonResponse_({ ok: false, error: "date は YYYY-MM-DD 形式で指定してください。" })
      }
      return jsonResponse_(getAvailableSlots_(dateStr, menuId))
    }

    return HtmlService.createHtmlOutput(buildBookingPageHtml_())
      .setTitle("ご予約ページ（Googleカレンダー連携）")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
  } catch (err) {
    appendLog_("ERROR", "", "doGet error: " + err.message)
    return jsonResponse_({ ok: false, error: "処理中にエラーが発生しました: " + err.message })
  }
}

/**
 * POSTリクエスト処理（LockService排他制御によるダブルブッキング防止）
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || "{}"
    const payload = JSON.parse(raw)
    return jsonResponse_(createBookingWithLock_(payload))
  } catch (err) {
    appendLog_("ERROR", "", "doPost error: " + err.message)
    return jsonResponse_({ ok: false, error: "予約処理に失敗しました: " + err.message })
  }
}

function apiGetMenus() {
  return { ok: true, menus: getActiveMenus_() }
}

function apiGetSlots(dateStr, menuId) {
  return getAvailableSlots_(dateStr, menuId)
}

function apiCreateBooking(payload) {
  return createBookingWithLock_(payload)
}

/**
 * LockServiceで排他制御しつつ、空き枠を再照会して予約確定・カレンダー登録・確定メール送信
 */
function createBookingWithLock_(payload) {
  const menuId = String(payload.menuId || "").trim()
  const dateStr = String(payload.date || "").trim()
  const startTime = String(payload.startTime || "").trim()
  const guestName = String(payload.guestName || "").trim()
  const guestEmail = String(payload.guestEmail || "").trim()
  const note = String(payload.note || "").trim()

  if (!menuId || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || !/^\d{2}:\d{2}$/.test(startTime)) {
    return { ok: false, error: "メニュー・日付・時刻の指定が正しくありません。" }
  }
  if (!guestName || !guestEmail || guestEmail.indexOf("@") === -1) {
    return { ok: false, error: "お名前と有効なメールアドレスを入力してください。" }
  }

  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    return {
      ok: false,
      error: "他の予約処理が重なっています。数秒おいて再度お試しください。",
    }
  }

  try {
    const menu = findMenuById_(menuId)
    if (!menu) {
      return { ok: false, error: "指定された予約メニューが見つかりません。" }
    }

    const slotCheck = getAvailableSlots_(dateStr, menuId)
    if (!slotCheck.ok) {
      return { ok: false, error: slotCheck.error || "空き枠の確認に失敗しました。" }
    }
    const matched = slotCheck.slots.filter(function (s) {
      return s.startTime === startTime
    })
    if (matched.length === 0) {
      return {
        ok: false,
        conflict: true,
        error: "申し訳ありません。その時間は直前に埋まりました。別の枠をお選びください。",
      }
    }

    const startDate = buildDateTime_(dateStr, startTime)
    const endDate = new Date(startDate.getTime() + menu.durationMin * 60000)
    const endTime = Utilities.formatDate(endDate, "Asia/Tokyo", "HH:mm")

    const calendar = getTargetCalendar_(menu.calendarId)
    const eventTitle = "【予約】" + menu.menuName + " / " + guestName + "様"
    const eventDesc = [
      "メニュー: " + menu.menuName,
      "お名前: " + guestName,
      "メール: " + guestEmail,
      "場所・URL: " + (menu.location || "別途ご案内"),
      "ご相談内容: " + (note || "なし"),
    ].join("\n")

    const event = calendar.createEvent(eventTitle, startDate, endDate, {
      description: eventDesc,
      location: menu.location || "",
    })

    const bookingId = "pk_" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd_HHmmss")
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const bookingsSheet = ss.getSheetByName(SHEET_BOOKINGS)
    if (!bookingsSheet) {
      throw new Error("「予約一覧」シートが見つかりません。先に初期作成を実行してください。")
    }

    const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss")
    bookingsSheet.appendRow([
      bookingId,
      nowStr,
      STATUS_CONFIRMED,
      menu.menuId,
      menu.menuName,
      dateStr,
      startTime,
      endTime,
      guestName,
      guestEmail,
      note,
      menu.location,
      event.getId(),
      "",
    ])

    const mailStatus = sendConfirmationEmails_({
      bookingId: bookingId,
      menu: menu,
      dateStr: dateStr,
      startTime: startTime,
      endTime: endTime,
      guestName: guestName,
      guestEmail: guestEmail,
      note: note,
    })

    appendLog_(
      "BOOKED",
      bookingId,
      dateStr + " " + startTime + "-" + endTime + " / " + guestName + " / mail=" + mailStatus,
    )

    return {
      ok: true,
      bookingId: bookingId,
      date: dateStr,
      startTime: startTime,
      endTime: endTime,
      menuName: menu.menuName,
      location: menu.location,
      mailStatus: mailStatus,
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * Googleカレンダーから空き枠をリアルタイム照会
 */
function getAvailableSlots_(dateStr, menuId) {
  const menus = getActiveMenus_()
  if (menus.length === 0) {
    return { ok: false, error: "有効な予約メニューが設定されていません。", slots: [] }
  }
  const menu = menuId ? findMenuById_(menuId) : menus[0]
  if (!menu) {
    return { ok: false, error: "指定されたメニューが見つかりません。", slots: [] }
  }

  const targetDate = buildDateTime_(dateStr, "00:00")
  const dayNames = ["日", "月", "火", "水", "木", "金", "土"]
  const dayChar = dayNames[targetDate.getDay()]
  if (menu.allowedDays.indexOf(dayChar) === -1) {
    return {
      ok: true,
      date: dateStr,
      menuId: menu.menuId,
      slots: [],
      reason: "受付対象外の曜日です",
    }
  }

  const dayStart = buildDateTime_(dateStr, menu.startTime)
  const dayEnd = buildDateTime_(dateStr, menu.endTime)
  if (dayEnd.getTime() <= dayStart.getTime()) {
    return { ok: true, date: dateStr, menuId: menu.menuId, slots: [] }
  }

  const calendar = getTargetCalendar_(menu.calendarId)
  const queryStart = buildDateTime_(dateStr, "00:00")
  const queryEnd = new Date(queryStart.getTime() + 24 * 60 * 60 * 1000)
  const events = calendar.getEvents(queryStart, queryEnd)

  const busyRanges = []
  for (let i = 0; i < events.length; i++) {
    const ev = events[i]
    // 終日予定（出張・休日など）がある日は安全のため終日ブロック
    if (ev.isAllDayEvent()) {
      busyRanges.push({ start: queryStart.getTime(), end: queryEnd.getTime() })
    } else {
      busyRanges.push({
        start: ev.getStartTime().getTime() - menu.bufferMin * 60000,
        end: ev.getEndTime().getTime() + menu.bufferMin * 60000,
      })
    }
  }

  const nowMs = new Date().getTime() + 60 * 60 * 1000
  const slots = []
  const stepMs = menu.durationMin * 60000
  let cursor = dayStart.getTime()

  while (cursor + stepMs <= dayEnd.getTime()) {
    const slotStart = cursor
    const slotEnd = cursor + stepMs
    if (slotStart >= nowMs) {
      let conflict = false
      for (let j = 0; j < busyRanges.length; j++) {
        if (slotStart < busyRanges[j].end && slotEnd > busyRanges[j].start) {
          conflict = true
          break
        }
      }
      if (!conflict) {
        slots.push({
          startTime: Utilities.formatDate(new Date(slotStart), "Asia/Tokyo", "HH:mm"),
          endTime: Utilities.formatDate(new Date(slotEnd), "Asia/Tokyo", "HH:mm"),
        })
      }
    }
    cursor += stepMs
  }

  return {
    ok: true,
    date: dateStr,
    menuId: menu.menuId,
    menuName: menu.menuName,
    durationMin: menu.durationMin,
    slots: slots,
  }
}

/**
 * 翌日の確定予約へ前日リマインドメールを自動送信
 */
function sendTomorrowReminders() {
  const startedAt = new Date().getTime()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!sheet || sheet.getLastRow() < 2) {
    return
  }

  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")

  const values = sheet.getDataRange().getValues()
  let sentCount = 0

  for (let r = 1; r < values.length; r++) {
    if (new Date().getTime() - startedAt > MAX_RUNTIME_MS) {
      appendLog_("INFO", "", "4.5分安全中断：リマインド送信 " + sentCount + "件")
      break
    }

    const row = values[r]
    const bookingId = String(row[0] || "")
    const status = String(row[2] || "")
    const menuName = String(row[4] || "")
    const dateVal = formatDateCell_(row[5])
    const startTime = formatTimeCell_(row[6])
    const endTime = formatTimeCell_(row[7])
    const guestName = String(row[8] || "")
    const guestEmail = String(row[9] || "")
    const location = String(row[11] || "")
    const reminded = String(row[13] || "")

    if (status !== STATUS_CONFIRMED || dateVal !== tomorrowStr || reminded !== "" || !guestEmail) {
      continue
    }

    const remaining = MailApp.getRemainingDailyQuota()
    if (remaining <= MIN_QUOTA_RESERVE) {
      appendLog_("WARN", bookingId, "Gmail残り送信枠不足のため中断（残: " + remaining + "）")
      break
    }

    const subject = "【前日のご案内】明日のご予約について（" + dateVal + " " + startTime + "〜）"
    const body = [
      guestName + " 様",
      "",
      "明日のご予約のリマインドをお送りいたします。",
      "",
      "■ ご予約内容",
      "・メニュー：" + menuName,
      "・日時：" + dateVal + " " + startTime + "〜" + endTime,
      "・場所・URL：" + (location || "別途ご案内済み"),
      "・予約番号：" + bookingId,
      "",
      "ご都合が変わった場合は、このメールへそのままご返信ください。",
      "明日お会いできるのを楽しみにしております。",
    ].join("\n")

    MailApp.sendEmail({
      to: guestEmail,
      subject: subject,
      body: body,
    })

    const sentAt = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm")
    sheet.getRange(r + 1, 14).setValue("送信済(" + sentAt + ")")
    sentCount++
    appendLog_("REMIND", bookingId, "前日リマインド送信完了: " + guestEmail)
  }

  appendLog_(
    "INFO",
    "",
    "前日リマインド処理終了（対象日: " + tomorrowStr + " / 送信: " + sentCount + "件）",
  )
}

function sendConfirmationEmails_(info) {
  const remaining = MailApp.getRemainingDailyQuota()
  if (remaining < 2) {
    return "SKIPPED_QUOTA_LOW(" + remaining + ")"
  }

  const guestSubject =
    "【ご予約確定】" + info.menu.menuName + "（" + info.dateStr + " " + info.startTime + "〜）"
  const guestBody = [
    info.guestName + " 様",
    "",
    "ご予約ありがとうございます。以下の内容でお受けいたしました。",
    "",
    "■ ご予約内容",
    "・予約番号：" + info.bookingId,
    "・メニュー：" + info.menu.menuName,
    "・日時：" + info.dateStr + " " + info.startTime + "〜" + info.endTime,
    "・場所・URL：" + (info.menu.location || "別途ご案内いたします"),
    "・ご相談内容：" + (info.note || "なし"),
    "",
    "前日に改めてリマインドメールをお送りいたします。",
    "変更やキャンセルが必要な場合は、このメールへご返信ください。",
  ].join("\n")

  MailApp.sendEmail({
    to: info.guestEmail,
    subject: guestSubject,
    body: guestBody,
    replyTo: info.menu.ownerEmail || "",
  })

  if (info.menu.ownerEmail && info.menu.ownerEmail !== info.guestEmail) {
    MailApp.sendEmail({
      to: info.menu.ownerEmail,
      subject: "【新規予約】" + info.dateStr + " " + info.startTime + " " + info.guestName + "様",
      body: [
        "新しい予約が入りました（Googleカレンダー登録済み）。",
        "",
        "・予約番号：" + info.bookingId,
        "・メニュー：" + info.menu.menuName,
        "・日時：" + info.dateStr + " " + info.startTime + "〜" + info.endTime,
        "・お名前：" + info.guestName + " 様",
        "・メール：" + info.guestEmail,
        "・ご相談内容：" + (info.note || "なし"),
      ].join("\n"),
    })
  }

  return "SENT"
}

function testFetchTomorrowSlots() {
  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const dateStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const res = getAvailableSlots_(dateStr, "")
  if (!res.ok) {
    SpreadsheetApp.getUi().alert("エラー: " + res.error)
    return
  }
  const text =
    res.slots.length > 0
      ? res.slots
          .map(function (s) {
            return s.startTime + "〜" + s.endTime
          })
          .join("\n")
      : "空き枠なし（" + (res.reason || "予定あり") + "）"
  SpreadsheetApp.getUi().alert("対象日: " + dateStr + "\nメニュー: " + res.menuName + "\n\n" + text)
}

function showGmailQuota() {
  const remaining = MailApp.getRemainingDailyQuota()
  SpreadsheetApp.getUi().alert(
    "本日のGmail残り送信可能枠：約 " +
      remaining +
      " 通\n（通常Gmailは1日100通、Google Workspaceは1日1,500通が上限目安です）",
  )
}

function installDailyReminderTrigger() {
  removeAllTriggers_(true)
  ScriptApp.newTrigger("sendTomorrowReminders").timeBased().everyDays(1).atHour(9).create()
  SpreadsheetApp.getUi().alert(
    "毎日朝9時ごろに前日リマインドを自動送信するトリガーを登録しました。",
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

function getActiveMenus_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_SETTINGS)
  if (!sheet || sheet.getLastRow() < 2) return []
  const rows = sheet.getDataRange().getValues()
  const menus = []
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i]
    const enabled = r[11] === true || String(r[11]).toUpperCase() === "TRUE"
    if (!enabled || !r[0]) continue
    menus.push({
      menuId: String(r[0]).trim(),
      menuName: String(r[1]).trim(),
      ownerName: String(r[2]).trim(),
      ownerEmail: String(r[3]).trim(),
      calendarId: String(r[4] || "").trim(),
      durationMin: Number(r[5]) || 30,
      bufferMin: Number(r[6]) || 0,
      allowedDays: String(r[7] || "月火水木金").trim(),
      startTime: formatTimeCell_(r[8]) || "10:00",
      endTime: formatTimeCell_(r[9]) || "17:00",
      location: String(r[10] || "").trim(),
    })
  }
  return menus
}

function findMenuById_(menuId) {
  const menus = getActiveMenus_()
  for (let i = 0; i < menus.length; i++) {
    if (menus[i].menuId === menuId) return menus[i]
  }
  return null
}

function getTargetCalendar_(calendarId) {
  if (calendarId) {
    const cal = CalendarApp.getCalendarById(calendarId)
    if (cal) return cal
  }
  return CalendarApp.getDefaultCalendar()
}

function buildDateTime_(dateStr, timeStr) {
  const d = dateStr.split("-")
  const t = timeStr.split(":")
  return new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), Number(t[0]), Number(t[1]), 0)
}

function formatDateCell_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Tokyo", "yyyy-MM-dd")
  return String(val || "").trim()
}

function formatTimeCell_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Tokyo", "HH:mm")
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

function appendLog_(level, bookingId, message) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(SHEET_LOGS)
    if (!sheet) return
    const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss")
    sheet.appendRow([nowStr, level, bookingId || "", message])
  } catch (e) {
    // ログ失敗時は本体処理を止めない
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function buildBookingPageHtml_() {
  return [
    "<!doctype html>",
    '<html lang="ja"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">',
    "<title>ご予約ページ</title>",
    "<style>",
    "body{font-family:-apple-system,BlinkMacSystemFont,'Hiragino Sans',sans-serif;background:#f8fafc;color:#0f172a;margin:0;padding:16px;}",
    ".box{max-width:520px;margin:0 auto;background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:20px;}",
    "h1{font-size:1.2rem;margin:0 0 8px;}label{display:block;font-size:.88rem;font-weight:700;margin:12px 0 4px;}",
    "input,select,textarea{width:100%;box-sizing:border-box;padding:10px;border:1px solid #cbd5e1;border-radius:8px;font-size:.95rem;}",
    ".slots{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px;}",
    ".slot-btn{padding:8px 12px;border:1px solid #0d9488;background:#fff;color:#0d9488;border-radius:8px;cursor:pointer;font-weight:700;}",
    ".slot-btn.active{background:#0d9488;color:#fff;}",
    ".submit-btn{margin-top:16px;width:100%;padding:12px;background:#0d9488;color:#fff;border:none;border-radius:8px;font-size:1rem;font-weight:700;cursor:pointer;}",
    ".msg{margin-top:12px;padding:10px;border-radius:8px;font-size:.9rem;display:none;}",
    ".msg.ok{display:block;background:#ecfdf5;color:#065f46;border:1px solid #a7f3d0;}",
    ".msg.err{display:block;background:#fef2f2;color:#991b1b;border:1px solid #fecaca;}",
    "</style></head><body><div class='box'>",
    "<h1>ご予約ページ</h1>",
    "<p style='font-size:.88rem;color:#475569;margin:0 0 12px;'>空き時間を選んでお申し込みください。</p>",
    "<label>メニュー</label><select id='menuId'></select>",
    "<label>ご希望日</label><input type='date' id='date'>",
    "<label>空き時間</label><div id='slots' class='slots'>日付を選択してください</div>",
    "<label>お名前（必須）</label><input type='text' id='guestName' placeholder='山田 太郎'>",
    "<label>メールアドレス（必須）</label><input type='email' id='guestEmail' placeholder='yamada@example.com'>",
    "<label>ご相談内容・メモ（任意）</label><textarea id='note' rows='3'></textarea>",
    "<button class='submit-btn' id='submitBtn' type='button'>この日時で予約を確定する</button>",
    "<div id='msg' class='msg'></div>",
    "</div><script>",
    "let selectedTime='';",
    "const dateEl=document.getElementById('date');",
    "const menuEl=document.getElementById('menuId');",
    "const slotsEl=document.getElementById('slots');",
    "const msgEl=document.getElementById('msg');",
    "dateEl.value=new Date(Date.now()+86400000).toISOString().slice(0,10);",
    "function loadSlots(){selectedTime='';slotsEl.textContent='空き枠を照会中...';",
    "google.script.run.withSuccessHandler(function(res){",
    "slotsEl.innerHTML='';if(!res.ok||!res.slots.length){slotsEl.textContent=res.reason||'この日の空き枠はありません';return;}",
    "res.slots.forEach(function(s){const b=document.createElement('button');b.type='button';b.className='slot-btn';b.textContent=s.startTime+'〜'+s.endTime;",
    "b.onclick=function(){document.querySelectorAll('.slot-btn').forEach(function(x){x.classList.remove('active');});b.classList.add('active');selectedTime=s.startTime;};",
    "slotsEl.appendChild(b);});}).apiGetSlots(dateEl.value,menuEl.value);}",
    "google.script.run.withSuccessHandler(function(res){",
    "menuEl.innerHTML='';(res.menus||[]).forEach(function(m){const o=document.createElement('option');o.value=m.menuId;o.textContent=m.menuName;menuEl.appendChild(o);});",
    "loadSlots();}).apiGetMenus();",
    "dateEl.onchange=loadSlots;menuEl.onchange=loadSlots;",
    "document.getElementById('submitBtn').onclick=function(){",
    "if(!selectedTime){msgEl.className='msg err';msgEl.textContent='空き時間を選択してください。';return;}",
    "const btn=this;btn.disabled=true;btn.textContent='予約確定処理中...';msgEl.className='msg';",
    "google.script.run.withSuccessHandler(function(res){btn.disabled=false;btn.textContent='この日時で予約を確定する';",
    "if(res.ok){msgEl.className='msg ok';msgEl.textContent='予約が確定しました（'+res.date+' '+res.startTime+'〜'+res.endTime+'）。確定メールをご確認ください。';loadSlots();}",
    "else{msgEl.className='msg err';msgEl.textContent=res.error||'予約に失敗しました。';loadSlots();}",
    "}).apiCreateBooking({menuId:menuEl.value,date:dateEl.value,startTime:selectedTime,guestName:document.getElementById('guestName').value,guestEmail:document.getElementById('guestEmail').value,note:document.getElementById('note').value});};",
    "</script></body></html>",
  ].join("")
}
