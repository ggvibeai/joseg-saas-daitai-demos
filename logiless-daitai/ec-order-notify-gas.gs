/**
 * 小規模EC向け 受注CSV整形・出荷ステータス管理・送り状番号入り出荷完了メール自動送信（LOGILESS代替・GAS版）
 *
 * 主な機能：
 * 1. 初期シート4種（受注CSV貼付・出荷管理台帳・メールテンプレート・送信ログ）を自動作成
 * 2. 「受注CSV貼付」シートへ貼り付けた自社EC（Shopify / BASE / STORES等）の受注データを「出荷管理台帳」へ重複チェック付きで整形取込
 * 3. 出荷ステータスが「出荷完了」かつ送り状番号あり・メール未送信の注文へ、追跡URL付きの出荷完了メールを自動送信
 * 4. GmailApp（無料枠） / Resend API（独自ドメインSPF/DKIM認証）の両対応（AUTO自動切替）
 * 5. 4.5分（270秒）安全中断ガード付きで、GASの6分上限による途中エラーを防止
 *
 * 前提：Google Apps Script（V8ランタイム）・外部ライブラリ不要
 */

const SHEET_CSV_RAW = "受注CSV貼付"
const SHEET_ORDERS = "出荷管理台帳"
const SHEET_TEMPLATE = "メールテンプレート"
const SHEET_SEND_LOG = "送信ログ"

// GASの6分実行上限に対して余裕を持たせる安全中断ライン（4.5分 = 270,000ms）
const MAX_EXECUTION_MS = 270000

/**
 * スプレッドシート起動時にカスタムメニューを追加する
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("EC出荷管理（LOGILESS代替）")
    .addItem("1. 初期シート4種を作成", "setupEcOrderSheets")
    .addItem("2. 受注CSV貼付シートから台帳へ整形取込", "importRawCsvToOrders")
    .addSeparator()
    .addItem("3. 選択行の出荷完了メールを自分宛テスト送信", "sendSelectedOrderTestMail")
    .addItem("4. 出荷完了メールを一括自動送信（未送信分）", "sendShippingNotificationEmails")
    .addSeparator()
    .addItem("5. 1時間おき定時送信トリガーを登録", "registerHourlyShippingTrigger")
    .addItem("6. 定時トリガーを解除", "clearShippingTriggers")
    .addToUi()
}

/**
 * 初期シート4種を作成する
 */
function setupEcOrderSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 受注CSV貼付シート（ECカートから出力したCSVを貼り付ける場所）
  let rawSheet = ss.getSheetByName(SHEET_CSV_RAW)
  if (!rawSheet) {
    rawSheet = ss.insertSheet(SHEET_CSV_RAW)
  }
  if (rawSheet.getLastRow() === 0) {
    rawSheet
      .getRange(1, 1, 1, 9)
      .setValues([
        [
          "受注番号",
          "受注日",
          "購入者名",
          "メールアドレス",
          "配送先住所",
          "商品名・SKU",
          "数量",
          "合計金額",
          "梱包指示メモ",
        ],
      ])
    rawSheet.getRange(2, 1, 2, 9).setValues([
      [
        "EC-2026-0001",
        "2026-12-14",
        "山田 太郎",
        "test-customer@example.com",
        "東京都渋谷区〇〇 1-2-3",
        "オリジナルブレンド珈琲 200g（SKU-CF01）",
        2,
        3600,
        "中挽き・納品書金額記載あり",
      ],
      [
        "EC-2026-0002",
        "2026-12-14",
        "佐藤 花子",
        "test-customer2@example.com",
        "大阪府大阪市〇〇 4-5-6",
        "ギフトBOXセット（SKU-GF02）",
        1,
        5400,
        "ギフト包装・納品書金額非表示",
      ],
    ])
    rawSheet.setFrozenRows(1)
  }

  // 2. 出荷管理台帳シート
  let orderSheet = ss.getSheetByName(SHEET_ORDERS)
  if (!orderSheet) {
    orderSheet = ss.insertSheet(SHEET_ORDERS)
  }
  if (orderSheet.getLastRow() === 0) {
    orderSheet
      .getRange(1, 1, 1, 14)
      .setValues([
        [
          "受注番号",
          "受注日",
          "購入者名",
          "メールアドレス",
          "配送先住所",
          "商品名・SKU",
          "数量",
          "合計金額",
          "梱包指示メモ",
          "出荷ステータス",
          "配送会社",
          "送り状番号",
          "メール送信状態",
          "送信日時",
        ],
      ])
    orderSheet.setFrozenRows(1)
  }

  // 3. メールテンプレートシート
  let tplSheet = ss.getSheetByName(SHEET_TEMPLATE)
  if (!tplSheet) {
    tplSheet = ss.insertSheet(SHEET_TEMPLATE)
  }
  if (tplSheet.getLastRow() === 0) {
    tplSheet.getRange(1, 1, 3, 2).setValues([
      [
        "項目",
        "設定値（{{name}} {{orderId}} {{item}} {{carrier}} {{trackingNo}} {{trackingUrl}} が使えます）",
      ],
      ["件名", "【商品発送のお知らせ】ご注文番号 {{orderId}} を発送いたしました"],
      [
        "本文",
        [
          "{{name}} 様",
          "",
          "このたびは当店をご利用いただき、誠にありがとうございます。",
          "ご注文いただきました商品を本日発送いたしましたのでお知らせいたします。",
          "",
          "■ ご注文番号：{{orderId}}",
          "■ お届け商品：{{item}}",
          "■ 配送会社：{{carrier}}",
          "■ 送り状番号：{{trackingNo}}",
          "■ 配送状況の確認：{{trackingUrl}}",
          "",
          "商品到着まで今しばらくお待ちくださいませ。",
          "ご不明点がございましたら、本メールへそのままご返信ください。",
        ].join("\n"),
      ],
    ])
    tplSheet.setFrozenRows(1)
  }

  // 4. 送信ログシート
  let logSheet = ss.getSheetByName(SHEET_SEND_LOG)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_SEND_LOG)
  }
  if (logSheet.getLastRow() === 0) {
    logSheet
      .getRange(1, 1, 1, 6)
      .setValues([["送信日時", "受注番号", "宛先メール", "配信方式", "結果", "詳細メッセージ"]])
    logSheet.setFrozenRows(1)
  }

  SpreadsheetApp.getUi().alert(
    "初期シート4種（受注CSV貼付・出荷管理台帳・メールテンプレート・送信ログ）を作成しました。",
  )
}

/**
 * 「受注CSV貼付」シートの内容を「出荷管理台帳」へ重複チェック付きで整形取込する
 */
function importRawCsvToOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const rawSheet = ss.getSheetByName(SHEET_CSV_RAW)
  const orderSheet = ss.getSheetByName(SHEET_ORDERS)
  if (!rawSheet || !orderSheet) {
    SpreadsheetApp.getUi().alert("先に「1. 初期シート4種を作成」を実行してください。")
    return
  }

  if (rawSheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert("「受注CSV貼付」シートに取り込むデータがありません。")
    return
  }

  // 既存の受注番号セットを作成して二重取込を防止
  const existingIds = {}
  if (orderSheet.getLastRow() >= 2) {
    const existingRows = orderSheet.getRange(2, 1, orderSheet.getLastRow() - 1, 1).getValues()
    for (let i = 0; i < existingRows.length; i++) {
      const id = String(existingRows[i][0] || "").trim()
      if (id) {
        existingIds[id] = true
      }
    }
  }

  const rawRows = rawSheet.getRange(2, 1, rawSheet.getLastRow() - 1, 9).getValues()
  const appendRows = []
  let skipped = 0

  for (let i = 0; i < rawRows.length; i++) {
    const orderId = String(rawRows[i][0] || "").trim()
    if (!orderId) {
      continue
    }
    if (existingIds[orderId]) {
      skipped++
      continue
    }
    existingIds[orderId] = true
    appendRows.push([
      orderId,
      rawRows[i][1] || "",
      String(rawRows[i][2] || "").trim(),
      String(rawRows[i][3] || "").trim(),
      String(rawRows[i][4] || "").trim(),
      String(rawRows[i][5] || "").trim(),
      rawRows[i][6] || 1,
      rawRows[i][7] || 0,
      String(rawRows[i][8] || "").trim(),
      "出荷待ち",
      "ヤマト運輸",
      "",
      "未送信",
      "",
    ])
  }

  if (appendRows.length > 0) {
    orderSheet.getRange(orderSheet.getLastRow() + 1, 1, appendRows.length, 14).setValues(appendRows)
  }

  SpreadsheetApp.getUi().alert(
    "取込完了：新規 " +
      appendRows.length +
      " 件を追加しました（重複スキップ " +
      skipped +
      " 件）。",
  )
}

/**
 * 出荷管理台帳で選択中の行の出荷完了メールを、自分宛（またはTEST_RECIPIENT_EMAIL宛）にテスト送信する
 */
function sendSelectedOrderTestMail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const orderSheet = ss.getSheetByName(SHEET_ORDERS)
  if (!orderSheet) {
    SpreadsheetApp.getUi().alert("「出荷管理台帳」シートが見つかりません。")
    return
  }

  const activeRange = ss.getActiveRange()
  const rowIndex = activeRange ? activeRange.getRow() : 2
  if (rowIndex < 2 || rowIndex > orderSheet.getLastRow()) {
    SpreadsheetApp.getUi().alert(
      "「出荷管理台帳」のデータ行（2行目以降）を選択してから実行してください。",
    )
    return
  }

  const row = orderSheet.getRange(rowIndex, 1, 1, 14).getValues()[0]
  const props = PropertiesService.getScriptProperties()
  const testEmail = (
    props.getProperty("TEST_RECIPIENT_EMAIL") ||
    Session.getEffectiveUser().getEmail() ||
    ""
  ).trim()
  if (!testEmail) {
    SpreadsheetApp.getUi().alert(
      "テスト送信先メールアドレスを取得できませんでした。TEST_RECIPIENT_EMAIL を設定してください。",
    )
    return
  }

  const template = loadMailTemplate_(ss)
  const orderObj = buildOrderObject_(row)
  const rendered = renderShippingMail_(template, orderObj)
  const provider = sendEmailWithProvider_(testEmail, "[テスト] " + rendered.subject, rendered.body)
  appendSendLog_(ss, orderObj.orderId, testEmail, provider, "TEST_OK", "テスト送信成功")

  SpreadsheetApp.getUi().alert(
    "テスト送信が完了しました。\n宛先: " +
      testEmail +
      "\n方式: " +
      provider +
      "\n受注番号: " +
      orderObj.orderId,
  )
}

/**
 * 「出荷ステータス = 出荷完了」かつ「送り状番号あり」かつ「メール送信状態 = 未送信」の行へ一括送信する
 * 4.5分（MAX_EXECUTION_MS）を超えた場合は安全中断し、次回実行へ繰り越す
 */
function sendShippingNotificationEmails() {
  const startedAt = Date.now()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const orderSheet = ss.getSheetByName(SHEET_ORDERS)
  if (!orderSheet || orderSheet.getLastRow() < 2) {
    return
  }

  const template = loadMailTemplate_(ss)
  const rows = orderSheet.getRange(2, 1, orderSheet.getLastRow() - 1, 14).getValues()
  let sentCount = 0
  let paused = false

  for (let i = 0; i < rows.length; i++) {
    if (Date.now() - startedAt > MAX_EXECUTION_MS) {
      paused = true
      appendSendLog_(ss, "BATCH", "-", "-", "PAUSED", "4.5分安全中断ライン到達のため次回へ繰り越し")
      break
    }

    const rowIndex = i + 2
    const orderObj = buildOrderObject_(rows[i])
    const isTarget =
      orderObj.status === "出荷完了" &&
      orderObj.mailStatus === "未送信" &&
      orderObj.trackingNo !== "" &&
      isValidEmail_(orderObj.email)

    if (!isTarget) {
      continue
    }

    try {
      const rendered = renderShippingMail_(template, orderObj)
      const provider = sendEmailWithProvider_(orderObj.email, rendered.subject, rendered.body)
      const nowText = formatDateTime_(new Date())

      orderSheet.getRange(rowIndex, 13).setValue("送信済")
      orderSheet.getRange(rowIndex, 14).setValue(nowText)
      appendSendLog_(
        ss,
        orderObj.orderId,
        orderObj.email,
        provider,
        "OK",
        "送り状番号: " + orderObj.trackingNo,
      )
      sentCount++

      // 連続送信時のレート制限緩和
      Utilities.sleep(300)
    } catch (err) {
      const errMsg = err && err.message ? err.message : String(err)
      orderSheet.getRange(rowIndex, 13).setValue("送信エラー")
      appendSendLog_(ss, orderObj.orderId, orderObj.email, "ERROR", "ERROR", errMsg)
    }
  }

  try {
    SpreadsheetApp.getUi().alert(
      "出荷完了メール送信終了：成功 " +
        sentCount +
        " 件" +
        (paused ? "（4.5分安全中断あり。残りは次回実行で送信されます）" : ""),
    )
  } catch (_headless) {
    // 定時トリガー実行時はUIがないため無視
  }
}

/**
 * 配送会社に応じた追跡URLを組み立てる
 */
function buildTrackingUrl_(carrier, trackingNo) {
  const cleanNo = encodeURIComponent(String(trackingNo || "").replace(/[^0-9A-Za-z-]/g, ""))
  if (!cleanNo) {
    return ""
  }
  const c = String(carrier || "")
  if (c.indexOf("ヤマト") !== -1) {
    return "https://jizen.kuronekoyamato.co.jp/jizen/servlet/crjz.b.NQ0010?id=" + cleanNo
  }
  if (c.indexOf("佐川") !== -1) {
    return "https://k2k.sagawa-exp.co.jp/p/web/okurijosearch.do?okurijoNo=" + cleanNo
  }
  if (
    c.indexOf("日本郵便") !== -1 ||
    c.indexOf("ゆうパック") !== -1 ||
    c.indexOf("クリックポスト") !== -1
  ) {
    return (
      "https://trackings.post.japanpost.jp/services/srv/search/?requestNo1=" +
      cleanNo +
      "&search=追跡スタート"
    )
  }
  return "送り状番号: " + trackingNo
}

/**
 * メール送信（DELIVERY_PROVIDER = AUTO / GMAIL / RESEND）
 */
function sendEmailWithProvider_(to, subject, body) {
  const props = PropertiesService.getScriptProperties()
  const mode = (props.getProperty("DELIVERY_PROVIDER") || "AUTO").trim().toUpperCase()
  const resendKey = (props.getProperty("RESEND_API_KEY") || "").trim()
  const resendFrom = (props.getProperty("RESEND_FROM") || "").trim()

  const useResend = mode === "RESEND" || (mode === "AUTO" && resendKey !== "" && resendFrom !== "")
  if (useResend) {
    if (!resendKey || !resendFrom) {
      throw new Error("Resend送信には RESEND_API_KEY と RESEND_FROM の設定が必要です。")
    }
    const payload = {
      from: resendFrom,
      to: [to],
      subject: subject,
      text: body,
    }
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

function loadMailTemplate_(ss) {
  const tplSheet = ss.getSheetByName(SHEET_TEMPLATE)
  if (!tplSheet || tplSheet.getLastRow() < 3) {
    return {
      subject: "【商品発送のお知らせ】ご注文番号 {{orderId}} を発送いたしました",
      body: "{{name}} 様\n\nご注文商品（{{item}}）を発送いたしました。\n配送会社：{{carrier}}\n送り状番号：{{trackingNo}}\n{{trackingUrl}}",
    }
  }
  return {
    subject: String(tplSheet.getRange(2, 2).getValue() || ""),
    body: String(tplSheet.getRange(3, 2).getValue() || ""),
  }
}

function buildOrderObject_(row) {
  return {
    orderId: String(row[0] || "").trim(),
    orderDate: String(row[1] || "").trim(),
    name: String(row[2] || "").trim(),
    email: String(row[3] || "").trim(),
    address: String(row[4] || "").trim(),
    item: String(row[5] || "").trim(),
    qty: row[6] || 1,
    amount: row[7] || 0,
    packingNote: String(row[8] || "").trim(),
    status: String(row[9] || "").trim(),
    carrier: String(row[10] || "").trim(),
    trackingNo: String(row[11] || "").trim(),
    mailStatus: String(row[12] || "").trim(),
  }
}

function renderShippingMail_(template, orderObj) {
  const trackingUrl = buildTrackingUrl_(orderObj.carrier, orderObj.trackingNo)
  const replaceMap = {
    "{{name}}": orderObj.name,
    "{{orderId}}": orderObj.orderId,
    "{{item}}": orderObj.item,
    "{{carrier}}": orderObj.carrier,
    "{{trackingNo}}": orderObj.trackingNo,
    "{{trackingUrl}}": trackingUrl,
  }
  let subject = template.subject
  let body = template.body
  Object.keys(replaceMap).forEach(function (key) {
    const val = replaceMap[key]
    subject = subject.split(key).join(val)
    body = body.split(key).join(val)
  })
  return { subject: subject, body: body }
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || "").trim())
}

function registerHourlyShippingTrigger() {
  clearShippingTriggers_(true)
  ScriptApp.newTrigger("sendShippingNotificationEmails").timeBased().everyHours(1).create()
  SpreadsheetApp.getUi().alert("1時間おきに出荷完了メールを自動送信するトリガーを登録しました。")
}

function clearShippingTriggers() {
  clearShippingTriggers_(false)
}

function clearShippingTriggers_(silent) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "sendShippingNotificationEmails") {
      ScriptApp.deleteTrigger(triggers[i])
      count++
    }
  }
  if (!silent) {
    SpreadsheetApp.getUi().alert("定時トリガーを " + count + " 件解除しました。")
  }
}

function appendSendLog_(ss, orderId, email, provider, status, detail) {
  try {
    const logSheet = ss.getSheetByName(SHEET_SEND_LOG)
    if (!logSheet) {
      return
    }
    logSheet.appendRow([
      formatDateTime_(new Date()),
      orderId,
      email,
      provider,
      status,
      String(detail || "").slice(0, 1000),
    ])
  } catch (_ignore) {
    // ログ記録失敗で本処理を止めない
  }
}

function formatDateTime_(date) {
  return Utilities.formatDate(
    date,
    Session.getScriptTimeZone() || "Asia/Tokyo",
    "yyyy-MM-dd HH:mm:ss",
  )
}
