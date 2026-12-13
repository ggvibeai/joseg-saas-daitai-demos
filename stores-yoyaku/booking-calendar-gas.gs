/**
 * STORES 予約代替：Googleスプレッドシート＋GAS 店舗予約＆Googleカレンダー連携スクリプト
 * （メニュー別所要時間・担当スタッフ指名・顧客カルテ紐付け対応）
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付け、
 * スクリプトプロパティに CALENDAR_ID 等を設定してWebアプリ公開すると、
 * 以下を外部ライブラリ不要で自動実行します。
 *
 * 主な機能：
 * 1. doGet  : 指定日・メニュー（所要時間）・担当スタッフに応じたGoogleカレンダー空き枠のリアルタイムJSON取得
 * 2. doPost : LockService によるダブルブッキング防止＋カレンダー予定自動登録＋予約台帳記録
 * 3. 顧客カルテ自動紐付け：来店回数・最終予約日・担当希望・施術メモを自動更新
 * 4. 予約確定メール自動送信（お客様＋店舗通知）
 * 5. 日次トリガーによる前日リマインドメール自動送信（GmailApp）
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_MENUS = "メニュー設定"
const SHEET_BOOKINGS = "予約台帳"
const SHEET_CUSTOMERS = "顧客カルテ"
const SHEET_LOGS = "送信ログ"

const STATUS_CONFIRMED = "予約確定"
const STATUS_CANCELED = "キャンセル"

const DEFAULT_OPEN_HOUR = 10
const DEFAULT_CLOSE_HOUR = 19
const DEFAULT_SLOT_STEP_MIN = 30
const DEFAULT_BUFFER_MIN = 15

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("店舗予約（STORES予約代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. テスト予約を実行（カレンダー登録＋カルテ紐付け）", "runTestBooking")
    .addItem("3. 今すぐ前日リマインドメールを送信チェック", "sendTomorrowReminders")
    .addSeparator()
    .addItem("4. 前日リマインド日次トリガーを登録（毎日18時）", "installDailyReminderTrigger")
    .addItem("5. 定期トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 管理用4シートを作成し、ヘッダーとサンプルメニューをセットアップ
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. メニュー設定シート
  let menuSheet = ss.getSheetByName(SHEET_MENUS)
  if (!menuSheet) {
    menuSheet = ss.insertSheet(SHEET_MENUS)
  }
  const menuHeaders = [
    "メニューID",
    "メニュー名",
    "所要時間（分）",
    "インターバル（分）",
    "料金（税込）",
    "担当スタッフ候補",
    "有効（TRUE/FALSE）",
  ]
  styleHeaderRow_(menuSheet, menuHeaders, "#0f766e")
  if (menuSheet.getLastRow() <= 1) {
    menuSheet.getRange(2, 1, 3, menuHeaders.length).setValues([
      ["M001", "全身整体 60分", 60, 15, 6600, "指名なし,佐藤,鈴木", true],
      ["M002", "骨盤調整＋ヘッドスパ 90分", 90, 15, 9900, "指名なし,佐藤,高橋", true],
      ["M003", "パーソナルヨガ 60分", 60, 15, 5500, "指名なし,高橋", true],
    ])
  }

  // 2. 予約台帳シート
  let bookingSheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!bookingSheet) {
    bookingSheet = ss.insertSheet(SHEET_BOOKINGS)
  }
  const bookingHeaders = [
    "予約ID",
    "受付日時",
    "ステータス",
    "予約日",
    "開始時刻",
    "終了時刻",
    "メニューID",
    "メニュー名",
    "所要時間（分）",
    "担当スタッフ",
    "料金（税込）",
    "顧客ID",
    "お名前",
    "メールアドレス",
    "電話番号",
    "要望・カルテメモ",
    "カレンダーイベントID",
    "前日リマインド済",
  ]
  styleHeaderRow_(bookingSheet, bookingHeaders, "#0f766e")

  // 3. 顧客カルテシート
  let customerSheet = ss.getSheetByName(SHEET_CUSTOMERS)
  if (!customerSheet) {
    customerSheet = ss.insertSheet(SHEET_CUSTOMERS)
  }
  const customerHeaders = [
    "顧客ID",
    "お名前",
    "メールアドレス",
    "電話番号",
    "累計来店・予約回数",
    "最終予約日",
    "直近メニュー",
    "前回担当スタッフ",
    "施術・体質カルテメモ",
    "登録日時",
  ]
  styleHeaderRow_(customerSheet, customerHeaders, "#0f766e")

  // 4. 送信ログシート
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["実行日時", "種別", "予約ID", "宛先", "結果", "詳細メッセージ"]
  styleHeaderRow_(logSheet, logHeaders, "#334155")

  SpreadsheetApp.getUi().alert(
    "セットアップ完了",
    "4つの管理シート（メニュー設定・予約台帳・顧客カルテ・送信ログ）を作成しました。\n次にプロジェクトの設定＞スクリプトプロパティへ CALENDAR_ID と SHOP_NAME を登録してください。",
    SpreadsheetApp.getUi().ButtonSet.OK,
  )
}

/**
 * Webアプリ GET：指定日・メニューの空き枠JSONを返す
 * 例: ?date=2026-12-20&menuId=M001
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {}
    const menus = getActiveMenus_()

    if (!params.date) {
      return createJsonOutput_({
        ok: true,
        service: "STORES予約代替 店舗予約API（Googleカレンダー連携）",
        shopName: getProp_("SHOP_NAME", "さくら整体院＆少人数ヨガ"),
        menus: menus,
        usage: "?date=YYYY-MM-DD&menuId=M001 で空き枠JSONを取得できます。",
      })
    }

    const dateStr = String(params.date).trim()
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      return createJsonOutput_({ ok: false, error: "dateはYYYY-MM-DD形式で指定してください。" })
    }

    const menuId = params.menuId ? String(params.menuId).trim() : menus[0] ? menus[0].id : ""
    const menu = findMenuById_(menus, menuId)
    if (!menu) {
      return createJsonOutput_({ ok: false, error: "指定されたメニューが見つかりません。" })
    }

    const slots = getAvailableSlots_(dateStr, menu)
    return createJsonOutput_({
      ok: true,
      date: dateStr,
      menu: menu,
      slots: slots,
    })
  } catch (err) {
    return createJsonOutput_({ ok: false, error: err.message })
  }
}

/**
 * Webアプリ POST：予約受付（LockServiceでダブルブッキング防止）
 * JSON例: {"date":"2026-12-20","startTime":"10:00","menuId":"M001","staff":"佐藤","name":"山田花子","email":"test@example.com","phone":"090-0000-0000","note":"首肩を中心に"}
 */
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}"
    const payload = JSON.parse(raw)
    const result = createBookingWithLock_(payload)
    return createJsonOutput_(result)
  } catch (err) {
    return createJsonOutput_({ ok: false, error: err.message })
  }
}

/**
 * LockServiceを使って同時予約の衝突を防ぎながら予約登録を実行
 */
function createBookingWithLock_(payload) {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    return { ok: false, error: "ただいま予約が集中しています。数秒後に再度お試しください。" }
  }

  try {
    const dateStr = String(payload.date || "").trim()
    const startTime = String(payload.startTime || "").trim()
    const menuId = String(payload.menuId || "").trim()
    const staff = String(payload.staff || "指名なし").trim()
    const name = String(payload.name || "").trim()
    const email = String(payload.email || "").trim()
    const phone = String(payload.phone || "").trim()
    const note = String(payload.note || "").trim()

    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || !/^\d{2}:\d{2}$/.test(startTime)) {
      return {
        ok: false,
        error: "予約日（YYYY-MM-DD）と開始時刻（HH:MM）を正しく入力してください。",
      }
    }
    if (!name || !email) {
      return { ok: false, error: "お名前とメールアドレスは必須です。" }
    }

    const menus = getActiveMenus_()
    const menu = findMenuById_(menus, menuId)
    if (!menu) {
      return { ok: false, error: "有効なメニューが選択されていません。" }
    }

    const startDate = parseDateTimeJst_(dateStr, startTime)
    const serviceEndDate = new Date(startDate.getTime() + menu.durationMin * 60 * 1000)
    const blockEndDate = new Date(
      startDate.getTime() + (menu.durationMin + menu.bufferMin) * 60 * 1000,
    )

    // Googleカレンダーでリアルタイム空き再確認（ダブルブッキング防止）
    const calendar = getTargetCalendar_()
    const existingEvents = calendar.getEvents(startDate, blockEndDate)
    if (existingEvents.length > 0) {
      return {
        ok: false,
        error: "申し訳ありません。その時間帯は直前に予約が埋まりました。別の日時をお選びください。",
      }
    }

    // 顧客カルテの紐付け・更新
    const customer = upsertCustomerKarte_({
      name: name,
      email: email,
      phone: phone,
      bookingDate: dateStr,
      menuName: menu.name,
      staff: staff,
      note: note,
    })

    const bookingId = "ST-" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd-HHmmss")
    const endTime = Utilities.formatDate(serviceEndDate, "Asia/Tokyo", "HH:mm")
    const shopName = getProp_("SHOP_NAME", "さくら整体院＆少人数ヨガ")

    // Googleカレンダーへ予定を自動登録（インターバル含めてブロック）
    const eventTitle = "【予約】" + name + "様（" + menu.name + "／" + staff + "）"
    const eventDesc = [
      "予約ID: " + bookingId,
      "顧客ID: " + customer.customerId + "（累計" + customer.visitCount + "回目）",
      "メニュー: " + menu.name + "（" + menu.durationMin + "分 / 税込" + menu.price + "円）",
      "担当スタッフ: " + staff,
      "お名前: " + name,
      "メール: " + email,
      "電話: " + phone,
      "カルテメモ: " + (note || "なし"),
    ].join("\n")

    const event = calendar.createEvent(eventTitle, startDate, blockEndDate, {
      description: eventDesc,
    })

    // 予約台帳シートへ記録
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const bookingSheet = ss.getSheetByName(SHEET_BOOKINGS)
    bookingSheet.appendRow([
      bookingId,
      new Date(),
      STATUS_CONFIRMED,
      dateStr,
      startTime,
      endTime,
      menu.id,
      menu.name,
      menu.durationMin,
      staff,
      menu.price,
      customer.customerId,
      name,
      email,
      phone,
      note,
      event.getId(),
      "",
    ])

    // 予約確定メール送信
    sendConfirmationEmail_({
      shopName: shopName,
      bookingId: bookingId,
      dateStr: dateStr,
      startTime: startTime,
      endTime: endTime,
      menu: menu,
      staff: staff,
      name: name,
      email: email,
      phone: phone,
      note: note,
    })

    return {
      ok: true,
      bookingId: bookingId,
      customerId: customer.customerId,
      visitCount: customer.visitCount,
      date: dateStr,
      startTime: startTime,
      endTime: endTime,
      menuName: menu.name,
      staff: staff,
      eventId: event.getId(),
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 指定日・メニューの空き枠一覧を計算
 */
function getAvailableSlots_(dateStr, menu) {
  const openHour = Number(getProp_("OPEN_HOUR", String(DEFAULT_OPEN_HOUR)))
  const closeHour = Number(getProp_("CLOSE_HOUR", String(DEFAULT_CLOSE_HOUR)))
  const stepMin = Number(getProp_("SLOT_STEP_MIN", String(DEFAULT_SLOT_STEP_MIN)))

  const dayStart = parseDateTimeJst_(dateStr, pad2_(openHour) + ":00")
  const dayEnd = parseDateTimeJst_(dateStr, pad2_(closeHour) + ":00")
  const now = new Date()

  const calendar = getTargetCalendar_()
  const events = calendar.getEvents(dayStart, dayEnd)
  const busyRanges = events.map(function (ev) {
    return { start: ev.getStartTime().getTime(), end: ev.getEndTime().getTime() }
  })

  const slots = []
  const blockMs = (menu.durationMin + menu.bufferMin) * 60 * 1000
  const serviceMs = menu.durationMin * 60 * 1000

  for (let t = dayStart.getTime(); t + serviceMs <= dayEnd.getTime(); t += stepMin * 60 * 1000) {
    const slotEnd = t + blockMs
    const isPast = t <= now.getTime()
    const isOverlap = busyRanges.some(function (b) {
      return t < b.end && slotEnd > b.start
    })

    slots.push({
      startTime: Utilities.formatDate(new Date(t), "Asia/Tokyo", "HH:mm"),
      endTime: Utilities.formatDate(new Date(t + serviceMs), "Asia/Tokyo", "HH:mm"),
      available: !isPast && !isOverlap,
    })
  }
  return slots
}

/**
 * 顧客カルテをメールアドレスまたは電話番号で検索し、自動紐付け・回数カウント更新
 */
function upsertCustomerKarte_(info) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_CUSTOMERS)
  const lastRow = sheet.getLastRow()

  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, 10).getValues()
    for (let i = 0; i < values.length; i++) {
      const rowEmail = String(values[i][2] || "")
        .trim()
        .toLowerCase()
      const rowPhone = String(values[i][3] || "").trim()
      const matchEmail = info.email && rowEmail === info.email.toLowerCase()
      const matchPhone = info.phone && rowPhone === info.phone
      if (matchEmail || matchPhone) {
        const rowIndex = i + 2
        const customerId = String(values[i][0])
        const nextCount = Number(values[i][4] || 0) + 1
        const prevMemo = String(values[i][8] || "").trim()
        const mergedMemo = info.note
          ? prevMemo
            ? prevMemo + " / " + info.bookingDate + ": " + info.note
            : info.bookingDate + ": " + info.note
          : prevMemo

        sheet.getRange(rowIndex, 2).setValue(info.name)
        if (info.email) sheet.getRange(rowIndex, 3).setValue(info.email)
        if (info.phone) sheet.getRange(rowIndex, 4).setValue(info.phone)
        sheet.getRange(rowIndex, 5).setValue(nextCount)
        sheet.getRange(rowIndex, 6).setValue(info.bookingDate)
        sheet.getRange(rowIndex, 7).setValue(info.menuName)
        sheet.getRange(rowIndex, 8).setValue(info.staff)
        sheet.getRange(rowIndex, 9).setValue(mergedMemo)

        return { customerId: customerId, visitCount: nextCount }
      }
    }
  }

  const newCustomerId = "KARTE-" + String(lastRow).padStart(4, "0")
  const initialMemo = info.note ? info.bookingDate + ": " + info.note : ""
  sheet.appendRow([
    newCustomerId,
    info.name,
    info.email,
    info.phone,
    1,
    info.bookingDate,
    info.menuName,
    info.staff,
    initialMemo,
    new Date(),
  ])
  return { customerId: newCustomerId, visitCount: 1 }
}

/**
 * 予約確定メール送信
 */
function sendConfirmationEmail_(data) {
  if (MailApp.getRemainingDailyQuota() <= 1) {
    appendLog_("確定メール", data.bookingId, data.email, "スキップ", "Gmail日次送信上限に到達")
    return
  }

  const subject =
    "【ご予約確定】" + data.shopName + "（" + data.dateStr + " " + data.startTime + "）"
  const body = [
    data.name + " 様",
    "",
    data.shopName + "のご予約ありがとうございます。以下の内容で承りました。",
    "",
    "■ 予約番号：" + data.bookingId,
    "■ 日時：" + data.dateStr + " " + data.startTime + "〜" + data.endTime,
    "■ メニュー：" +
      data.menu.name +
      "（" +
      data.menu.durationMin +
      "分 / 税込" +
      data.menu.price +
      "円）",
    "■ 担当スタッフ：" + data.staff,
    "■ ご要望メモ：" + (data.note || "なし"),
    "",
    "日時変更・キャンセルの場合は本メールへご返信ください。",
    data.shopName,
  ].join("\n")

  try {
    GmailApp.sendEmail(data.email, subject, body)
    appendLog_(
      "確定メール",
      data.bookingId,
      data.email,
      "成功",
      "残クォータ: " + MailApp.getRemainingDailyQuota(),
    )

    const notifyEmail = getProp_("SHOP_NOTIFY_EMAIL", "")
    if (notifyEmail) {
      GmailApp.sendEmail(
        notifyEmail,
        "【新規予約通知】" + data.name + "様 " + data.dateStr + " " + data.startTime,
        body + "\n\n電話番号: " + data.phone,
      )
    }
  } catch (err) {
    appendLog_("確定メール", data.bookingId, data.email, "失敗", err.message)
  }
}

/**
 * 日次トリガー用：翌日の予約確定者へ前日リマインドメールを自動送信
 */
function sendTomorrowReminders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_BOOKINGS)
  if (!sheet || sheet.getLastRow() <= 1) return

  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const shopName = getProp_("SHOP_NAME", "さくら整体院＆少人数ヨガ")

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 18).getValues()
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
    const menuName = String(row[7] || "")
    const staff = String(row[9] || "")
    const name = String(row[12] || "")
    const email = String(row[13] || "")
    const reminded = String(row[17] || "")

    if (status !== STATUS_CONFIRMED || dateVal !== tomorrowStr || reminded === "送信済" || !email) {
      continue
    }
    if (MailApp.getRemainingDailyQuota() <= 1) {
      appendLog_("前日リマインド", bookingId, email, "中断", "Gmail日次送信上限に到達")
      break
    }

    const subject = "【明日ご予約のリマインド】" + shopName + "（" + startTime + "〜）"
    const body = [
      name + " 様",
      "",
      "明日のご予約が近づいてまいりましたのでご連絡いたします。",
      "",
      "■ 予約番号：" + bookingId,
      "■ 日時：" + tomorrowStr + " " + startTime + "〜" + endTime,
      "■ メニュー：" + menuName + "（担当：" + staff + "）",
      "",
      "お気をつけてお越しくださいませ。",
      shopName,
    ].join("\n")

    try {
      GmailApp.sendEmail(email, subject, body)
      sheet.getRange(i + 2, 18).setValue("送信済")
      appendLog_("前日リマインド", bookingId, email, "成功", tomorrowStr + " " + startTime)
      sentCount++
    } catch (err) {
      appendLog_("前日リマインド", bookingId, email, "失敗", err.message)
    }
  }

  Logger.log("前日リマインド送信件数: " + sentCount)
}

/**
 * メニューから動作確認用テスト予約を実行
 */
function runTestBooking() {
  const menus = getActiveMenus_()
  if (menus.length === 0) {
    SpreadsheetApp.getUi().alert("先に「1. 管理シート一式を初期作成」を実行してください。")
    return
  }

  const tomorrow = new Date()
  tomorrow.setDate(tomorrow.getDate() + 1)
  const dateStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy-MM-dd")
  const slots = getAvailableSlots_(dateStr, menus[0])
  const openSlot = slots.find(function (s) {
    return s.available
  })

  if (!openSlot) {
    SpreadsheetApp.getUi().alert("明日（" + dateStr + "）に空き枠が見つかりませんでした。")
    return
  }

  const myEmail = Session.getActiveUser().getEmail() || getProp_("SHOP_NOTIFY_EMAIL", "")
  const res = createBookingWithLock_({
    date: dateStr,
    startTime: openSlot.startTime,
    menuId: menus[0].id,
    staff: "佐藤",
    name: "テスト予約 花子",
    email: myEmail,
    phone: "090-0000-0000",
    note: "テスト予約（動作確認用）",
  })

  SpreadsheetApp.getUi().alert(
    res.ok
      ? "テスト予約成功！\n予約ID: " +
          res.bookingId +
          "\n日時: " +
          res.date +
          " " +
          res.startTime +
          "\nGoogleカレンダー・予約台帳・顧客カルテを確認してください。"
      : "テスト予約エラー: " + res.error,
  )
}

/**
 * 毎日18時に前日リマインドメールを送るトリガーを登録
 */
function installDailyReminderTrigger() {
  removeAllTriggers_(true)
  ScriptApp.newTrigger("sendTomorrowReminders").timeBased().everyDays(1).atHour(18).create()
  SpreadsheetApp.getUi().alert(
    "トリガー登録完了",
    "毎日18時台に翌日の予約確定者へ前日リマインドメールを自動送信するトリガーを登録しました。",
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

function getActiveMenus_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_MENUS)
  if (!sheet || sheet.getLastRow() <= 1) return []

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues()
  return rows
    .filter(function (r) {
      return r[0] && r[6] !== false && String(r[6]).toUpperCase() !== "FALSE"
    })
    .map(function (r) {
      return {
        id: String(r[0]).trim(),
        name: String(r[1]).trim(),
        durationMin: Number(r[2] || 60),
        bufferMin: Number(r[3] || DEFAULT_BUFFER_MIN),
        price: Number(r[4] || 0),
        staffOptions: String(r[5] || "指名なし")
          .split(",")
          .map(function (s) {
            return s.trim()
          }),
      }
    })
}

function findMenuById_(menus, menuId) {
  return menus.find(function (m) {
    return m.id === menuId
  })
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
