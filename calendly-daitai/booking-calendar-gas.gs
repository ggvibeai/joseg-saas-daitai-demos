/**
 * Calendly代替（小規模チーム向け）：Googleカレンダー連携・日程調整＆予約確定GASスクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けてWebアプリとして公開するだけで、
 * 以下の機能が月額0円で動きます。
 *
 * 主な機能（外部ライブラリ不要）：
 * 1. 空き枠リアルタイム照会（doGet）：Googleカレンダーの既存予定（終日予定含む）を除外して空き枠を算出
 * 2. ダブルブッキング防止の予約確定（doPost）：LockService 排他制御＋確定直前のカレンダー再照会
 * 3. Googleカレンダー自動登録：予約確定と同時に指定カレンダーへ予定を作成
 * 4. 確定メール＆前日リマインド自動送信：申込者・担当者へ自動送信（Gmail残り枠チェック・4.5分安全中断付き）
 *
 * 使い方：同梱の README.md に沿って設定してください。
 */

const SHEET_SETTINGS = "予約設定"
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
    .createMenu("日程調整・予約管理")
    .addItem("1. 予約管理用シート3種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 明日の空き枠をテスト照会（ログ確認）", "testFetchTomorrowSlots")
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

  // 1. 予約設定シート
  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS)
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS)
  }
  const settingHeaders = [
    "メニューID",
    "面談メニュー名",
    "担当者名",
    "担当者メール",
    "カレンダーID（空欄=デフォルト）",
    "所要時間（分）",
    "前後バッファ（分）",
    "受付曜日（月火水木金）",
    "開始時刻（HH:MM）",
    "終了時刻（HH:MM）",
    "オンライン会議URL／場所",
    "有効（TRUE/FALSE）",
  ]
  styleHeaderRow_(settingsSheet, settingHeaders, "#0f766e")
  if (settingsSheet.getLastRow() === 1) {
    const ownerEmail = Session.getActiveUser().getEmail() || "owner@example.com"
    settingsSheet.appendRow([
      "menu_intro30",
      "初回オンライン相談（30分）",
      "代表 太郎",
      ownerEmail,
      "",
      30,
      15,
      "月火水木金",
      "10:00",
      "17:00",
      "https://meet.google.com/xxx-xxxx-xxx（確定メールでご案内）",
      true,
    ])
    settingsSheet.appendRow([
      "menu_sales60",
      "導入ヒアリング・デモ（60分）",
      "営業 花子",
      ownerEmail,
      "",
      60,
      15,
      "火水木",
      "13:00",
      "18:00",
      "https://zoom.us/j/0000000000",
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
    "面談メニュー名",
    "担当者名",
    "予約日",
    "開始時刻",
    "終了時刻",
    "お客様氏名",
    "会社名",
    "お客様メール",
    "事前メモ・相談内容",
    "会議URL／場所",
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
    "初期シート3種を作成しました。\n「予約設定」シートの担当者メール・会議URL・受付時間帯を自社用に編集してから、Webアプリとしてデプロイしてください。",
  )
}

/**
 * GETリクエスト処理
 * - ?mode=menus                : 有効なメニュー一覧をJSON返却
 * - ?mode=slots&date=YYYY-MM-DD&menuId=xxx : 指定日の空き枠をGoogleカレンダーからリアルタイム照会してJSON返却
 * - パラメータなし              : そのまま予約受付できるHTMLページを返す
 */
function doGet(e) {
  const params = (e && e.parameter) || {}
  const mode = String(params.mode || "").trim()

  try {
    if (mode === "menus") {
      const menus = getActiveMenus_()
      return jsonResponse_({ ok: true, menus: menus })
    }

    if (mode === "slots") {
      const dateStr = String(params.date || "").trim()
      const menuId = String(params.menuId || "").trim()
      if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
        return jsonResponse_({ ok: false, error: "date は YYYY-MM-DD 形式で指定してください。" })
      }
      const result = getAvailableSlots_(dateStr, menuId)
      return jsonResponse_(result)
    }

    // パラメータなし時はそのままお客様へ共有できる予約ページHTMLを返却
    return HtmlService.createHtmlOutput(buildBookingPageHtml_())
      .setTitle("商談・面談の日程調整（Googleカレンダー連携）")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
  } catch (err) {
    appendLog_("ERROR", "", "doGet error: " + err.message)
    return jsonResponse_({ ok: false, error: "処理中にエラーが発生しました: " + err.message })
  }
}

/**
 * POSTリクエスト処理（ダブルブッキング防止の予約確定）
 * JSONボディ例：
 * {
 *   "menuId": "menu_intro30",
 *   "date": "2026-12-20",
 *   "startTime": "10:00",
 *   "guestName": "山田 太郎",
 *   "company": "株式会社サンプル",
 *   "guestEmail": "yamada@example.com",
 *   "note": "導入相談"
 * }
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || "{}"
    const payload = JSON.parse(raw)
    const result = createBookingWithLock_(payload)
    return jsonResponse_(result)
  } catch (err) {
    appendLog_("ERROR", "", "doPost error: " + err.message)
    return jsonResponse_({ ok: false, error: "予約処理に失敗しました: " + err.message })
  }
}

/**
 * HTML予約画面（google.script.run）から呼び出すラッパー関数
 */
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
 * LockServiceで排他制御しつつ、直前に空き枠を再照会してから予約確定・カレンダー登録・メール送信
 */
function createBookingWithLock_(payload) {
  const menuId = String(payload.menuId || "").trim()
  const dateStr = String(payload.date || "").trim()
  const startTime = String(payload.startTime || "").trim()
  const guestName = String(payload.guestName || "").trim()
  const company = String(payload.company || "").trim()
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
      error: "他の予約処理が集中しています。数秒おいて再度お試しください。",
    }
  }

  try {
    const menu = findMenuById_(menuId)
    if (!menu) {
      return { ok: false, error: "指定された面談メニューが見つかりません。" }
    }

    // ロック取得後に再度Googleカレンダーをリアルタイム照会してダブルブッキングを防止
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
        error: "申し訳ありません。選択された枠は直前に埋まりました。別の時間帯をお選びください。",
      }
    }

    const startDate = buildDateTime_(dateStr, startTime)
    const endDate = new Date(startDate.getTime() + menu.durationMin * 60000)
    const endTime = Utilities.formatDate(endDate, Session.getScriptTimeZone(), "HH:mm")

    // Googleカレンダーへ予定登録
    const calendar = getTargetCalendar_(menu.calendarId)
    const eventTitle =
      "【予約】" + menu.menuName + " / " + (company ? company + " " : "") + guestName + "様"
    const eventDesc = [
      "面談メニュー: " + menu.menuName,
      "担当者: " + menu.staffName,
      "お客様氏名: " + guestName,
      "会社名: " + (company || "（未入力）"),
      "メール: " + guestEmail,
      "会議URL／場所: " + (menu.location || "別途ご案内"),
      "事前メモ: " + (note || "なし"),
    ].join("\n")

    const event = calendar.createEvent(eventTitle, startDate, endDate, {
      description: eventDesc,
      location: menu.location || "",
    })

    // スプレッドシートへ予約記録
    const bookingId = "bk_" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd_HHmmss")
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
      menu.staffName,
      dateStr,
      startTime,
      endTime,
      guestName,
      company,
      guestEmail,
      note,
      menu.location,
      event.getId(),
      "",
    ])

    // 予約確定メール自動送信（お客様＋担当者）
    const mailResult = sendConfirmationEmails_({
      bookingId: bookingId,
      menu: menu,
      dateStr: dateStr,
      startTime: startTime,
      endTime: endTime,
      guestName: guestName,
      company: company,
      guestEmail: guestEmail,
      note: note,
    })

    appendLog_(
      "BOOKED",
      bookingId,
      dateStr + " " + startTime + "-" + endTime + " / " + guestName + " / mail=" + mailResult,
    )

    return {
      ok: true,
      bookingId: bookingId,
      date: dateStr,
      startTime: startTime,
      endTime: endTime,
      menuName: menu.menuName,
      location: menu.location,
      mailStatus: mailResult,
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 指定日・指定メニューの空き枠をGoogleカレンダーからリアルタイム照会
 */
function getAvailableSlots_(dateStr, menuId) {
  const menus = getActiveMenus_()
  if (menus.length === 0) {
    return { ok: false, error: "有効な面談メニューが設定されていません。", slots: [] }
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

  // Googleカレンダーの当日予定を取得（終日予定・時間帯予定の両方をチェック）
  const calendar = getTargetCalendar_(menu.calendarId)
  const queryStart = buildDateTime_(dateStr, "00:00")
  const queryEnd = new Date(queryStart.getTime() + 24 * 60 * 60 * 1000)
  const events = calendar.getEvents(queryStart, queryEnd)

  const busyRanges = []
  for (let i = 0; i < events.length; i++) {
    const ev = events[i]
    // 終日予定が入っている日は、意図しないダブルブッキングを防ぐため終日ブロック扱い
    if (ev.isAllDayEvent()) {
      busyRanges.push({ start: queryStart.getTime(), end: queryEnd.getTime() })
    } else {
      busyRanges.push({
        start: ev.getStartTime().getTime() - menu.bufferMin * 60000,
        end: ev.getEndTime().getTime() + menu.bufferMin * 60000,
      })
    }
  }

  const nowMs = new Date().getTime() + 60 * 60 * 1000 // 直前すぎる予約（1時間以内）を除外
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
 * 翌日の確定予約に対して前日リマインドメールを自動送信（定時トリガー想定）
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
      appendLog_("INFO", "", "4.5分安全中断：本日のリマインド送信 " + sentCount + "件")
      break
    }

    const row = values[r]
    const bookingId = String(row[0] || "")
    const status = String(row[2] || "")
    const menuName = String(row[4] || "")
    const staffName = String(row[5] || "")
    const dateVal = formatDateCell_(row[6])
    const startTime = formatTimeCell_(row[7])
    const endTime = formatTimeCell_(row[8])
    const guestName = String(row[9] || "")
    const guestEmail = String(row[11] || "")
    const location = String(row[13] || "")
    const reminded = String(row[15] || "")

    if (status !== STATUS_CONFIRMED || dateVal !== tomorrowStr || reminded !== "" || !guestEmail) {
      continue
    }

    const remaining = MailApp.getRemainingDailyQuota()
    if (remaining <= MIN_QUOTA_RESERVE) {
      appendLog_("WARN", bookingId, "Gmail残り送信枠不足のため中断（残: " + remaining + "）")
      break
    }

    const subject = "【前日リマインド】明日のご面談のご案内（" + dateVal + " " + startTime + "〜）"
    const body = [
      guestName + " 様",
      "",
      "お世話になっております。明日のご面談のリマインドをお送りいたします。",
      "",
      "■ ご予約内容",
      "・メニュー：" + menuName,
      "・担当：" + staffName,
      "・日時：" + dateVal + " " + startTime + "〜" + endTime,
      "・会議URL／場所：" + (location || "別途ご案内済み"),
      "・予約番号：" + bookingId,
      "",
      "ご都合が悪くなった場合は、本メールへそのままご返信ください。",
      "明日お話しできるのを楽しみにしております。",
    ].join("\n")

    MailApp.sendEmail({
      to: guestEmail,
      subject: subject,
      body: body,
    })

    const sentAt = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm")
    sheet.getRange(r + 1, 16).setValue("送信済(" + sentAt + ")")
    sentCount++
    appendLog_("REMIND", bookingId, "前日リマインド送信完了: " + guestEmail)
  }

  appendLog_(
    "INFO",
    "",
    "前日リマインド処理終了（対象日: " + tomorrowStr + " / 送信: " + sentCount + "件）",
  )
}

/**
 * 予約確定メールをお客様と担当者へ送信
 */
function sendConfirmationEmails_(info) {
  const remaining = MailApp.getRemainingDailyQuota()
  if (remaining < 2) {
    return "SKIPPED_QUOTA_LOW(" + remaining + ")"
  }

  const guestSubject =
    "【予約確定】" + info.menu.menuName + "（" + info.dateStr + " " + info.startTime + "〜）"
  const guestBody = [
    info.guestName + " 様",
    "",
    "ご予約ありがとうございます。以下の内容で日程が確定いたしました。",
    "",
    "■ ご予約内容",
    "・予約番号：" + info.bookingId,
    "・メニュー：" + info.menu.menuName,
    "・担当：" + info.menu.staffName,
    "・日時：" + info.dateStr + " " + info.startTime + "〜" + info.endTime,
    "・会議URL／場所：" + (info.menu.location || "別途ご案内いたします"),
    "・事前メモ：" + (info.note || "なし"),
    "",
    "前日に改めてリマインドメールをお送りいたします。",
    "変更やキャンセルが必要な場合は、本メールへご返信ください。",
  ].join("\n")

  MailApp.sendEmail({
    to: info.guestEmail,
    subject: guestSubject,
    body: guestBody,
    replyTo: info.menu.staffEmail || "",
  })

  if (info.menu.staffEmail && info.menu.staffEmail !== info.guestEmail) {
    const staffSubject =
      "【新規予約通知】" +
      info.dateStr +
      " " +
      info.startTime +
      " " +
      (info.company ? info.company + " " : "") +
      info.guestName +
      "様"
    const staffBody = [
      "新しい商談・面談の予約が入りました（Googleカレンダー登録済み）。",
      "",
      "・予約番号：" + info.bookingId,
      "・メニュー：" + info.menu.menuName,
      "・日時：" + info.dateStr + " " + info.startTime + "〜" + info.endTime,
      "・お客様：" + (info.company ? info.company + " / " : "") + info.guestName + " 様",
      "・メール：" + info.guestEmail,
      "・事前メモ：" + (info.note || "なし"),
    ].join("\n")

    MailApp.sendEmail({
      to: info.menu.staffEmail,
      subject: staffSubject,
      body: staffBody,
    })
  }

  return "SENT"
}

/**
 * メニューからテスト：明日の空き枠を照会してダイアログ表示
 */
function testFetchTomorrowSlots() {
  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const dateStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const res = getAvailableSlots_(dateStr, "")
  if (!res.ok) {
    SpreadsheetApp.getUi().alert("エラー: " + res.error)
    return
  }
  const listText =
    res.slots.length > 0
      ? res.slots
          .map(function (s) {
            return s.startTime + "〜" + s.endTime
          })
          .join("\n")
      : "空き枠なし（" + (res.reason || "予定あり") + "）"
  SpreadsheetApp.getUi().alert(
    "対象日: " + dateStr + "\nメニュー: " + res.menuName + "\n\n" + listText,
  )
}

/**
 * Gmail残り送信枠を表示
 */
function showGmailQuota() {
  const remaining = MailApp.getRemainingDailyQuota()
  SpreadsheetApp.getUi().alert(
    "本日のGmail残り送信可能枠：約 " +
      remaining +
      " 通\n（通常Gmailは1日100通、Google Workspaceは1日1,500通が上限目安です）",
  )
}

/**
 * 毎日朝9時に前日リマインドを実行する定時トリガーを登録
 */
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
  if (!sheet || sheet.getLastRow() < 2) {
    return []
  }
  const rows = sheet.getDataRange().getValues()
  const menus = []
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i]
    const enabled = r[11] === true || String(r[11]).toUpperCase() === "TRUE"
    if (!enabled || !r[0]) continue
    menus.push({
      menuId: String(r[0]).trim(),
      menuName: String(r[1]).trim(),
      staffName: String(r[2]).trim(),
      staffEmail: String(r[3]).trim(),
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
  const dParts = dateStr.split("-")
  const tParts = timeStr.split(":")
  return new Date(
    Number(dParts[0]),
    Number(dParts[1]) - 1,
    Number(dParts[2]),
    Number(tParts[0]),
    Number(tParts[1]),
    0,
  )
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
    // ログ出力失敗時は本体処理を止めない
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

/**
 * WebアプリURLを開いたときに表示するシンプルな公開予約ページHTML
 */
function buildBookingPageHtml_() {
  return [
    "<!doctype html>",
    '<html lang="ja"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">',
    "<title>商談・面談の日程調整</title>",
    "<style>",
    "body{font-family:-apple-system,BlinkMacSystemFont,'Hiragino Sans',sans-serif;background:#f8fafc;color:#0f172a;margin:0;padding:16px;}",
    ".box{max-width:560px;margin:0 auto;background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:20px;}",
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
    "<h1>商談・面談の日程調整</h1>",
    "<p style='font-size:.88rem;color:#475569;margin:0 0 12px;'>Googleカレンダーの空き枠をリアルタイム照会して予約できます。</p>",
    "<label>面談メニュー</label><select id='menuId'></select>",
    "<label>ご希望日</label><input type='date' id='date'>",
    "<label>空き時間</label><div id='slots' class='slots'>日付を選択してください</div>",
    "<label>お名前（必須）</label><input type='text' id='guestName' placeholder='山田 太郎'>",
    "<label>会社名（任意）</label><input type='text' id='company' placeholder='株式会社サンプル'>",
    "<label>メールアドレス（必須）</label><input type='email' id='guestEmail' placeholder='yamada@example.com'>",
    "<label>事前メモ・ご相談内容（任意）</label><textarea id='note' rows='3'></textarea>",
    "<button class='submit-btn' id='submitBtn' type='button'>この日時で予約を確定する</button>",
    "<div id='msg' class='msg'></div>",
    "</div><script>",
    "let selectedTime='';",
    "const dateEl=document.getElementById('date');",
    "const menuEl=document.getElementById('menuId');",
    "const slotsEl=document.getElementById('slots');",
    "const msgEl=document.getElementById('msg');",
    "const tomorrow=new Date(Date.now()+86400000).toISOString().slice(0,10);",
    "dateEl.value=tomorrow;",
    "function loadSlots(){selectedTime='';slotsEl.textContent='空き枠を照会中...';",
    "google.script.run.withSuccessHandler(function(res){",
    "slotsEl.innerHTML='';if(!res.ok||!res.slots.length){slotsEl.textContent=res.reason||'この日の空き枠はありません';return;}",
    "res.slots.forEach(function(s){const b=document.createElement('button');b.type='button';b.className='slot-btn';b.textContent=s.startTime+'〜'+s.endTime;",
    "b.onclick=function(){document.querySelectorAll('.slot-btn').forEach(function(x){x.classList.remove('active');});b.classList.add('active');selectedTime=s.startTime;};",
    "slotsEl.appendChild(b);});}).apiGetSlots(dateEl.value,menuEl.value);}",
    "google.script.run.withSuccessHandler(function(res){",
    "menuEl.innerHTML='';(res.menus||[]).forEach(function(m){const o=document.createElement('option');o.value=m.menuId;o.textContent=m.menuName+'（'+m.staffName+'）';menuEl.appendChild(o);});",
    "loadSlots();}).apiGetMenus();",
    "dateEl.onchange=loadSlots;menuEl.onchange=loadSlots;",
    "document.getElementById('submitBtn').onclick=function(){",
    "if(!selectedTime){msgEl.className='msg err';msgEl.textContent='空き時間を選択してください。';return;}",
    "const btn=this;btn.disabled=true;btn.textContent='予約確定処理中...';msgEl.className='msg';",
    "google.script.run.withSuccessHandler(function(res){btn.disabled=false;btn.textContent='この日時で予約を確定する';",
    "if(res.ok){msgEl.className='msg ok';msgEl.textContent='予約が確定しました（'+res.date+' '+res.startTime+'〜'+res.endTime+'）。確定メールをご確認ください。';loadSlots();}",
    "else{msgEl.className='msg err';msgEl.textContent=res.error||'予約に失敗しました。';loadSlots();}",
    "}).apiCreateBooking({menuId:menuEl.value,date:dateEl.value,startTime:selectedTime,guestName:document.getElementById('guestName').value,company:document.getElementById('company').value,guestEmail:document.getElementById('guestEmail').value,note:document.getElementById('note').value});};",
    "</script></body></html>",
  ].join("")
}
