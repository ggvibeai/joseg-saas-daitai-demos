/**
 * チャネルトーク代替：共有問い合わせ受信箱＆Webチャット受付スクリプト（Google Apps Script）
 *
 * 【主な機能】
 * 1. 5分おきトリガーでGmail受信箱（指定ラベル・宛先）の未処理問い合わせを自動取得し、
 *    スプレッドシートの「問い合わせ台帳」へ自動起票（LockServiceで重複起票を防止）
 * 2. 自社サイト埋め込みチャットウィジェットからのPOST（doPost）を受け付け、
 *    同じく「問い合わせ台帳」へ自動起票＆Slack即時通知
 * 3. 担当者自動割当・ステータス管理（未対応 / 対応中 / 返信済 / 完了）
 * 4. メニュー「返信下書きを送信」でGmailスレッドへ返信＆二重返信防止ロック＆Slack通知
 * 5. GAS 6分上限に備えた4.5分（270秒）安全中断ガード（外部ライブラリ不要）
 *
 * 【事前設定：スクリプト プロパティ】
 * - GMAIL_SEARCH_QUERY : 取得対象クエリ（例: label:問い合わせ -label:GAS処理済）
 * - PROCESSED_LABEL    : 処理済みラベル名（既定: GAS処理済）
 * - SLACK_WEBHOOK_URL  : Slack Incoming Webhook URL（任意・未設定時は通知スキップ）
 * - WIDGET_TOKEN       : Webチャット埋め込み用の簡易共有トークン（任意）
 * - AUTO_ACK_WIDGET    : Webチャット受付時の自動確認メール送信（"true" で有効・既定はオフ）
 */

const CONFIG = {
  SHEET_TICKETS: "問い合わせ台帳",
  SHEET_ROUTING: "担当者・振分マスタ",
  SHEET_LOGS: "送受信・処理ログ",
  DEFAULT_QUERY: "label:問い合わせ -label:GAS処理済",
  DEFAULT_PROCESSED_LABEL: "GAS処理済",
  MAX_EXECUTION_MS: 270 * 1000, // 4.5分で安全中断（GAS 6分上限対策）
  MAX_THREADS_PER_RUN: 30,
  STATUS_LIST: ["未対応", "対応中", "返信済", "完了"],
}

const COL = {
  TICKET_ID: 1, // A: チケットID
  RECEIVED_AT: 2, // B: 受信日時
  CHANNEL: 3, // C: チャネル（メール / Webチャット）
  CUSTOMER_NAME: 4, // D: 顧客名
  CUSTOMER_EMAIL: 5, // E: 顧客メール
  SUBJECT: 6, // F: 件名
  BODY_SNIPPET: 7, // G: 問い合わせ本文
  ASSIGNEE: 8, // H: 担当者
  STATUS: 9, // I: ステータス（未対応/対応中/返信済/完了）
  REPLY_DRAFT: 10, // J: 返信下書き
  SEND_LOCK: 11, // K: 二重返信防止ロック（送信済日時・送信者）
  THREAD_ID: 12, // L: Gmail Thread ID
  LAST_MSG_ID: 13, // M: 最終処理Message ID
  UPDATED_AT: 14, // N: 最終更新日時
}

/**
 * スプレッドシート起動時にカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("問い合わせ受信箱（チャネルトーク代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 未処理メールを手動取込", "pollSupportInbox")
    .addItem("3. 選択行の返信下書きを送信（二重返信防止付き）", "sendSelectedReply")
    .addSeparator()
    .addItem("4. 5分おき自動取込トリガーを登録", "installTrigger")
    .addItem("5. 自動取込トリガーを解除", "removeTriggers")
    .addSeparator()
    .addItem("6. Slack通知の疎通テスト", "testSlackNotification")
    .addToUi()
}

/**
 * 1. 管理シート3種を初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 問い合わせ台帳
  let ticketSheet = ss.getSheetByName(CONFIG.SHEET_TICKETS)
  if (!ticketSheet) {
    ticketSheet = ss.insertSheet(CONFIG.SHEET_TICKETS)
  }
  if (ticketSheet.getLastRow() === 0) {
    const headers = [
      "チケットID",
      "受信日時",
      "チャネル",
      "顧客名",
      "顧客メール",
      "件名",
      "問い合わせ本文",
      "担当者",
      "ステータス",
      "返信下書き",
      "二重返信防止ロック",
      "Gmail Thread ID",
      "最終処理Message ID",
      "最終更新日時",
    ]
    ticketSheet.getRange(1, 1, 1, headers.length).setValues([headers])
    ticketSheet.setFrozenRows(1)
    ticketSheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#e6f4f1")

    // ステータス列のプルダウン入力規則
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.STATUS_LIST, true)
      .setAllowInvalid(false)
      .build()
    ticketSheet.getRange(2, COL.STATUS, 500, 1).setDataValidation(statusRule)
  }

  // 担当者・振分マスタ
  let routingSheet = ss.getSheetByName(CONFIG.SHEET_ROUTING)
  if (!routingSheet) {
    routingSheet = ss.insertSheet(CONFIG.SHEET_ROUTING)
  }
  if (routingSheet.getLastRow() === 0) {
    routingSheet
      .getRange(1, 1, 1, 4)
      .setValues([["一致キーワード（件名・本文）", "担当者名", "Slackメンション（任意）", "備考"]])
    routingSheet.setFrozenRows(1)
    routingSheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#e6f4f1")
    routingSheet.getRange(2, 1, 3, 4).setValues([
      ["返品,交換,キャンセル", "佐藤", "", "注文・返品系"],
      ["請求,領収書,決済", "鈴木", "", "経理・決済系"],
      ["*", "未割当", "", "デフォルト（どのキーワードにも一致しない場合）"],
    ])
  }

  // 送受信・処理ログ
  let logSheet = ss.getSheetByName(CONFIG.SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(CONFIG.SHEET_LOGS)
  }
  if (logSheet.getLastRow() === 0) {
    logSheet.getRange(1, 1, 1, 5).setValues([["記録日時", "種別", "チケットID", "結果", "詳細"]])
    logSheet.setFrozenRows(1)
    logSheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#e6f4f1")
  }

  writeLog("SETUP", "-", "OK", "管理シート一式の初期作成を完了しました。")
  SpreadsheetApp.getUi().alert(
    "管理シート一式を作成しました。\n次にApps Scriptの「スクリプト プロパティ」へ GMAIL_SEARCH_QUERY / SLACK_WEBHOOK_URL を設定してください。",
  )
}

/**
 * 2. 5分おきトリガー／手動実行：Gmail未処理問い合わせを自動取得して台帳起票
 */
function pollSupportInbox() {
  const startTime = Date.now()
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    writeLog("POLL", "-", "SKIP", "別プロセスが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(CONFIG.SHEET_TICKETS)
    if (!sheet) {
      throw new Error("「問い合わせ台帳」シートがありません。先に初期作成を実行してください。")
    }

    const props = PropertiesService.getScriptProperties()
    const query = props.getProperty("GMAIL_SEARCH_QUERY") || CONFIG.DEFAULT_QUERY
    const labelName = props.getProperty("PROCESSED_LABEL") || CONFIG.DEFAULT_PROCESSED_LABEL
    const processedLabel = getOrCreateLabel_(labelName)

    const routingRules = loadRoutingRules_(ss)
    const existingMap = buildThreadIndex_(sheet)

    const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS_PER_RUN)
    let createdCount = 0
    let updatedCount = 0
    let stoppedEarly = false

    for (let i = 0; i < threads.length; i++) {
      // 4.5分安全中断チェック
      if (Date.now() - startTime > CONFIG.MAX_EXECUTION_MS) {
        stoppedEarly = true
        writeLog(
          "POLL",
          "-",
          "PAUSE",
          "実行時間4.5分を超過したため安全中断しました。次回トリガーで再開します。",
        )
        break
      }

      const thread = threads[i]
      const threadId = thread.getId()
      const messages = thread.getMessages()
      if (!messages || messages.length === 0) continue

      const latestMsg = messages[messages.length - 1]
      const latestMsgId = latestMsg.getId()
      const fromRaw = latestMsg.getFrom()
      const parsedFrom = parseEmailAddress_(fromRaw)
      const subject = thread.getFirstMessageSubject() || "(件名なし)"
      const plainBody = truncateText_(latestMsg.getPlainBody() || "", 1500)
      const receivedAt = formatDateTime_(latestMsg.getDate())

      const existing = existingMap[threadId]
      if (existing) {
        // 既に同じ最新メッセージまで処理済みならスキップ（重複起票防止）
        if (existing.lastMsgId === latestMsgId) {
          thread.addLabel(processedLabel)
          continue
        }
        // 顧客からの追加返信があれば既存チケットを再オープン
        const row = existing.row
        sheet.getRange(row, COL.RECEIVED_AT).setValue(receivedAt)
        sheet.getRange(row, COL.BODY_SNIPPET).setValue(plainBody)
        sheet.getRange(row, COL.STATUS).setValue("未対応")
        sheet.getRange(row, COL.SEND_LOCK).setValue("")
        sheet.getRange(row, COL.LAST_MSG_ID).setValue(latestMsgId)
        sheet.getRange(row, COL.UPDATED_AT).setValue(formatDateTime_(new Date()))
        thread.addLabel(processedLabel)
        updatedCount++

        notifySlack_(
          "📩 既存問い合わせに顧客から追加返信がありました",
          [
            "チケットID: " + existing.ticketId,
            "顧客: " + parsedFrom.name + " <" + parsedFrom.email + ">",
            "件名: " + subject,
            "担当: " + existing.assignee,
          ].join("\n"),
        )
        continue
      }

      // 新規チケット起票
      const ticketId = generateTicketId_("CT")
      const matched = matchAssignee_(subject + "\n" + plainBody, routingRules)
      const nowStr = formatDateTime_(new Date())

      sheet.appendRow([
        ticketId,
        receivedAt,
        "メール",
        parsedFrom.name,
        parsedFrom.email,
        subject,
        plainBody,
        matched.assignee,
        "未対応",
        "",
        "",
        threadId,
        latestMsgId,
        nowStr,
      ])

      thread.addLabel(processedLabel)
      createdCount++

      notifySlack_(
        "🆕 新規問い合わせを受信しました（メール）",
        [
          (matched.mention ? matched.mention + " " : "") + "チケットID: " + ticketId,
          "顧客: " + parsedFrom.name + " <" + parsedFrom.email + ">",
          "件名: " + subject,
          "自動割当: " + matched.assignee,
          "本文抜粋: " + truncateText_(plainBody, 140),
        ].join("\n"),
      )
    }

    writeLog(
      "POLL",
      "-",
      stoppedEarly ? "PARTIAL" : "OK",
      "新規起票=" + createdCount + "件 / 再オープン=" + updatedCount + "件",
    )
  } catch (err) {
    writeLog("POLL", "-", "ERROR", String(err && err.message ? err.message : err))
    throw err
  } finally {
    lock.releaseLock()
  }
}

/**
 * Webアプリ用エンドポイント：自社サイト埋め込みチャットウィジェットからの送信を受付
 */
function doPost(e) {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(10000)) {
    return jsonResponse_({ ok: false, error: "混雑しています。数秒後に再度お試しください。" })
  }

  try {
    const props = PropertiesService.getScriptProperties()
    const expectedToken = (props.getProperty("WIDGET_TOKEN") || "").trim()

    const payload = parsePostPayload_(e)
    if (expectedToken && payload.token !== expectedToken) {
      writeLog("WIDGET", "-", "REJECT", "トークン不一致のため受付を拒否しました。")
      return jsonResponse_({ ok: false, error: "認証トークンが一致しません。" })
    }

    const name = truncateText_(String(payload.name || "").trim(), 80)
    const email = truncateText_(String(payload.email || "").trim(), 120)
    const message = truncateText_(String(payload.message || "").trim(), 1500)
    const pageUrl = truncateText_(String(payload.pageUrl || "").trim(), 300)

    if (!message) {
      return jsonResponse_({ ok: false, error: "お問い合わせ内容を入力してください。" })
    }
    if (email && email.indexOf("@") === -1) {
      return jsonResponse_({ ok: false, error: "メールアドレスの形式が正しくありません。" })
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(CONFIG.SHEET_TICKETS)
    if (!sheet) {
      throw new Error("「問い合わせ台帳」シートがありません。")
    }

    const routingRules = loadRoutingRules_(ss)
    const subject = "【Webチャット】" + truncateText_(message.replace(/\r?\n/g, " "), 40)
    const fullBody = pageUrl ? message + "\n\n送信元ページ: " + pageUrl : message
    const matched = matchAssignee_(subject + "\n" + fullBody, routingRules)
    const ticketId = generateTicketId_("WC")
    const nowStr = formatDateTime_(new Date())

    sheet.appendRow([
      ticketId,
      nowStr,
      "Webチャット",
      name || "サイト訪問者",
      email,
      subject,
      fullBody,
      matched.assignee,
      "未対応",
      "",
      "",
      "",
      "",
      nowStr,
    ])

    // 任意：顧客へ自動受付メールを送信（無料Gmail上限に配慮し既定はオフ）
    const autoAck = (props.getProperty("AUTO_ACK_WIDGET") || "").toLowerCase() === "true"
    if (autoAck && email && MailApp.getRemainingDailyQuota() > 5) {
      GmailApp.sendEmail(
        email,
        "【受付完了】お問い合わせを受け付けました（" + ticketId + "）",
        (name || "お客様") +
          " 様\n\nお問い合わせありがとうございます。以下の内容で受け付けました。\n担当者より順次ご連絡いたします。\n\n受付番号: " +
          ticketId +
          "\n内容:\n" +
          message,
      )
    }

    notifySlack_(
      "💬 Webチャットから新規問い合わせが届きました",
      [
        (matched.mention ? matched.mention + " " : "") + "チケットID: " + ticketId,
        "顧客: " + (name || "サイト訪問者") + (email ? " <" + email + ">" : "（メール未入力）"),
        "自動割当: " + matched.assignee,
        "内容: " + truncateText_(message, 160),
        pageUrl ? "URL: " + pageUrl : "",
      ]
        .filter(Boolean)
        .join("\n"),
    )

    writeLog("WIDGET", ticketId, "OK", "Webチャットから新規起票しました。")
    return jsonResponse_({ ok: true, ticketId: ticketId })
  } catch (err) {
    writeLog("WIDGET", "-", "ERROR", String(err && err.message ? err.message : err))
    return jsonResponse_({ ok: false, error: "サーバー処理でエラーが発生しました。" })
  } finally {
    lock.releaseLock()
  }
}

/**
 * 3. メニュー実行：選択行の「返信下書き」を送信（二重返信防止ロック付き）
 */
function sendSelectedReply() {
  const ui = SpreadsheetApp.getUi()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getActiveSheet()

  if (sheet.getName() !== CONFIG.SHEET_TICKETS) {
    ui.alert("「" + CONFIG.SHEET_TICKETS + "」シートで対象行を選択してから実行してください。")
    return
  }

  const row = sheet.getActiveRange().getRow()
  if (row < 2) {
    ui.alert("2行目以降のチケット行を選択してください。")
    return
  }

  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    ui.alert("別の送信または取込処理が実行中です。数秒後に再度お試しください。")
    return
  }

  const prevLock = String(sheet.getRange(row, COL.SEND_LOCK).getValue() || "")
  let lockWritten = false
  try {
    const values = sheet.getRange(row, 1, 1, COL.UPDATED_AT).getValues()[0]
    const ticketId = String(values[COL.TICKET_ID - 1] || "")
    const customerEmail = String(values[COL.CUSTOMER_EMAIL - 1] || "").trim()
    const subject = String(values[COL.SUBJECT - 1] || "")
    const assignee = String(values[COL.ASSIGNEE - 1] || "未割当")
    const status = String(values[COL.STATUS - 1] || "")
    const replyDraft = String(values[COL.REPLY_DRAFT - 1] || "").trim()
    const sendLockVal = String(values[COL.SEND_LOCK - 1] || "").trim()
    const threadId = String(values[COL.THREAD_ID - 1] || "").trim()

    if (!replyDraft) {
      ui.alert("J列「返信下書き」が空です。返信文を入力してから実行してください。")
      return
    }

    // 二重返信防止チェック
    if (status === "返信済" || status === "完了" || sendLockVal.indexOf("LOCKED:") === 0) {
      ui.alert(
        "二重返信防止ガードにより送信を中止しました。\n現在のステータス: " +
          status +
          "\n送信ロック記録: " +
          (sendLockVal || "なし") +
          "\n再送が必要な場合はK列ロックをクリアしステータスを「対応中」へ戻してください。",
      )
      return
    }

    // 1日あたりのGmail送信残枠を確認
    const remainingQuota = MailApp.getRemainingDailyQuota()
    if (remainingQuota <= 0) {
      ui.alert("本日のGmail送信上限に達しているため送信できません（残り0通）。")
      writeLog("REPLY", ticketId, "ERROR", "Gmail日次送信上限に達しました。")
      return
    }

    const confirm = ui.alert(
      "返信を送信しますか？",
      "チケットID: " +
        ticketId +
        "\n宛先: " +
        (customerEmail || "(スレッド返信)") +
        "\n件名: " +
        subject +
        "\n本日の残り送信枠: " +
        remainingQuota +
        "通\n\n--- 返信本文 ---\n" +
        truncateText_(replyDraft, 300),
      ui.ButtonSet.OK_CANCEL,
    )
    if (confirm !== ui.Button.OK) return

    // 送信ロックを先に書き込み（多重クリック防止）
    const operator = Session.getActiveUser().getEmail() || "実行ユーザー"
    const nowStr = formatDateTime_(new Date())
    sheet.getRange(row, COL.SEND_LOCK).setValue("LOCKED:" + nowStr + " (" + operator + ")")
    SpreadsheetApp.flush()

    if (threadId) {
      const thread = GmailApp.getThreadById(threadId)
      if (!thread) {
        throw new Error("対象Gmailスレッドが見つかりませんでした（Thread ID: " + threadId + "）。")
      }
      thread.reply(replyDraft)
      const refreshedMsgs = thread.getMessages()
      if (refreshedMsgs && refreshedMsgs.length > 0) {
        sheet
          .getRange(row, COL.LAST_MSG_ID)
          .setValue(refreshedMsgs[refreshedMsgs.length - 1].getId())
      }
    } else {
      if (!customerEmail) {
        throw new Error("顧客メールアドレスが空のため送信できません。")
      }
      GmailApp.sendEmail(customerEmail, "Re: " + subject, replyDraft)
    }

    sheet.getRange(row, COL.STATUS).setValue("返信済")
    sheet.getRange(row, COL.UPDATED_AT).setValue(nowStr)

    notifySlack_(
      "✅ 問い合わせへ返信を送信しました",
      [
        "チケットID: " + ticketId,
        "担当: " + assignee + " / 送信者: " + operator,
        "件名: " + subject,
      ].join("\n"),
    )

    writeLog("REPLY", ticketId, "OK", "返信を送信しました（宛先: " + customerEmail + "）。")
    ui.alert("返信を送信し、ステータスを「返信済」へ更新しました。")
  } catch (err) {
    // 送信失敗時はロックを解除
    if (lockWritten) sheet.getRange(row, COL.SEND_LOCK).setValue(prevLock)
    writeLog("REPLY", "-", "ERROR", String(err && err.message ? err.message : err))
    ui.alert("送信エラー: " + String(err && err.message ? err.message : err))
  } finally {
    lock.releaseLock()
  }
}

/**
 * 4. 5分おき自動取込トリガーを登録
 */
function installTrigger() {
  removeTriggers_(true)
  ScriptApp.newTrigger("pollSupportInbox").timeBased().everyMinutes(5).create()
  writeLog("TRIGGER", "-", "OK", "5分おき自動取込トリガーを登録しました。")
  SpreadsheetApp.getUi().alert("5分おきの自動取込トリガーを登録しました。")
}

/**
 * 5. 自動取込トリガーを解除
 */
function removeTriggers() {
  removeTriggers_(false)
}

function removeTriggers_(silent) {
  const triggers = ScriptApp.getProjectTriggers()
  let removed = 0
  triggers.forEach(function (t) {
    if (t.getHandlerFunction() === "pollSupportInbox") {
      ScriptApp.deleteTrigger(t)
      removed++
    }
  })
  writeLog("TRIGGER", "-", "OK", "自動取込トリガーを " + removed + " 件解除しました。")
  if (!silent) {
    SpreadsheetApp.getUi().alert("自動取込トリガーを " + removed + " 件解除しました。")
  }
}

/**
 * 6. Slack通知の疎通テスト
 */
function testSlackNotification() {
  const ok = notifySlack_(
    "🔔 Slack連携テスト（チャネルトーク代替GAS）",
    "スプレッドシートからのテスト通知です。このメッセージが届けばWebhook設定は正常です。",
  )
  if (ok) {
    SpreadsheetApp.getUi().alert("Slackへテスト通知を送信しました。チャンネルを確認してください。")
  } else {
    SpreadsheetApp.getUi().alert(
      "SLACK_WEBHOOK_URL が未設定または送信に失敗しました。「送受信・処理ログ」シートを確認してください。",
    )
  }
}

/* ==================== 内部ユーティリティ ==================== */

function getOrCreateLabel_(name) {
  return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name)
}

function buildThreadIndex_(sheet) {
  const lastRow = sheet.getLastRow()
  const map = {}
  if (lastRow < 2) return map
  const rows = sheet.getRange(2, 1, lastRow - 1, COL.LAST_MSG_ID).getValues()
  for (let i = 0; i < rows.length; i++) {
    const threadId = String(rows[i][COL.THREAD_ID - 1] || "").trim()
    if (!threadId) continue
    map[threadId] = {
      row: i + 2,
      ticketId: String(rows[i][COL.TICKET_ID - 1] || ""),
      assignee: String(rows[i][COL.ASSIGNEE - 1] || "未割当"),
      lastMsgId: String(rows[i][COL.LAST_MSG_ID - 1] || "").trim(),
    }
  }
  return map
}

function loadRoutingRules_(ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEET_ROUTING)
  if (!sheet || sheet.getLastRow() < 2) return []
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues()
  return rows
    .filter(function (r) {
      return String(r[0] || "").trim() !== ""
    })
    .map(function (r) {
      return {
        keywords: String(r[0])
          .split(",")
          .map(function (k) {
            return k.trim()
          })
          .filter(Boolean),
        assignee: String(r[1] || "未割当").trim(),
        mention: String(r[2] || "").trim(),
      }
    })
}

function matchAssignee_(text, rules) {
  let fallback = { assignee: "未割当", mention: "" }
  for (let i = 0; i < rules.length; i++) {
    const rule = rules[i]
    if (rule.keywords.indexOf("*") !== -1) {
      fallback = { assignee: rule.assignee, mention: rule.mention }
      continue
    }
    for (let j = 0; j < rule.keywords.length; j++) {
      if (text.indexOf(rule.keywords[j]) !== -1) {
        return { assignee: rule.assignee, mention: rule.mention }
      }
    }
  }
  return fallback
}

function parseEmailAddress_(raw) {
  const str = String(raw || "").trim()
  const match = str.match(/^(.*?)<([^>]+)>$/)
  if (match) {
    return {
      name: match[1].replace(/^["'\s]+|["'\s]+$/g, "") || match[2].trim(),
      email: match[2].trim(),
    }
  }
  return { name: str, email: str }
}

function parsePostPayload_(e) {
  if (!e) return {}
  if (e.postData && e.postData.contents) {
    try {
      return JSON.parse(e.postData.contents)
    } catch (_) {
      // JSONでない場合はフォームパラメータへフォールバック
    }
  }
  return e.parameter || {}
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function notifySlack_(title, body) {
  const url = (
    PropertiesService.getScriptProperties().getProperty("SLACK_WEBHOOK_URL") || ""
  ).trim()
  if (!url) return false
  try {
    const res = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ text: "*" + title + "*\n" + body }),
      muteHttpExceptions: true,
    })
    const code = res.getResponseCode()
    if (code >= 200 && code < 300) return true
    writeLog(
      "SLACK",
      "-",
      "ERROR",
      "HTTP " + code + ": " + truncateText_(res.getContentText(), 200),
    )
    return false
  } catch (err) {
    writeLog("SLACK", "-", "ERROR", String(err && err.message ? err.message : err))
    return false
  }
}

function writeLog(type, ticketId, result, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(CONFIG.SHEET_LOGS)
    if (!sheet) return
    sheet.appendRow([formatDateTime_(new Date()), type, ticketId, result, detail])
  } catch (_) {
    // ログ出力失敗時は主処理を止めない
  }
}

function generateTicketId_(prefix) {
  const d = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss")
  const rand = Math.floor(Math.random() * 900 + 100)
  return prefix + "-" + d + "-" + rand
}

function formatDateTime_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
}

function truncateText_(text, maxLen) {
  const s = String(text || "")
  return s.length > maxLen ? s.slice(0, maxLen) + "…" : s
}
