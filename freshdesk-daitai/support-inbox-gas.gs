/**
 * Freshdesk代替：共有問い合わせチケット台帳＆SLA期限超過アラートスクリプト（Google Apps Script）
 *
 * 【主な機能】
 * 1. 5分おきトリガーでGmail受信箱（指定ラベル・宛先）の未処理問い合わせを自動取得し、
 *    スプレッドシートの「チケット台帳」へ自動起票（LockServiceで重複起票を防止）
 * 2. 優先度（緊急 / 高 / 中 / 低）に応じたSLA初回応答期限を自動計算し、
 *    期限30分前警告および期限超過アラートをSlack Webhookへ即時通知（重複通知防止付き）
 * 3. 担当者自動割当・ステータス管理（未対応 / 対応中 / 返信済 / 完了）
 * 4. メニュー「返信下書きを送信」でGmailスレッドへ返信＆二重返信防止ロック＆Slack通知
 * 5. GAS 6分上限に備えた4.5分（270秒）安全中断ガード（外部ライブラリ不要）
 *
 * 【事前設定：スクリプト プロパティ】
 * - GMAIL_SEARCH_QUERY : 取得対象クエリ（例: label:問い合わせ -label:GAS処理済）
 * - PROCESSED_LABEL    : 処理済みラベル名（既定: GAS処理済）
 * - SLACK_WEBHOOK_URL  : Slack Incoming Webhook URL（SLAアラート・新規通知用）
 */

const CONFIG = {
  SHEET_TICKETS: "チケット台帳",
  SHEET_ROUTING: "担当者・SLAマスタ",
  SHEET_LOGS: "送受信・SLAログ",
  DEFAULT_QUERY: "label:問い合わせ -label:GAS処理済",
  DEFAULT_PROCESSED_LABEL: "GAS処理済",
  MAX_EXECUTION_MS: 270 * 1000, // 4.5分で安全中断（GAS 6分上限対策）
  MAX_THREADS_PER_RUN: 30,
  STATUS_LIST: ["未対応", "対応中", "返信済", "完了"],
  PRIORITY_LIST: ["緊急", "高", "中", "低"],
  SLA_HOURS: {
    緊急: 1,
    高: 4,
    中: 8,
    低: 24,
  },
  SLA_WARN_BEFORE_MIN: 30,
}

const COL = {
  TICKET_ID: 1, // A: チケットID
  RECEIVED_AT: 2, // B: 受信日時
  PRIORITY: 3, // C: 優先度（緊急/高/中/低）
  SLA_DUE_AT: 4, // D: SLA初回応答期限
  SLA_ALERT: 5, // E: SLA通知状態（未通知 / 警告済 / 超過通知済）
  CUSTOMER_NAME: 6, // F: 顧客名
  CUSTOMER_EMAIL: 7, // G: 顧客メール
  SUBJECT: 8, // H: 件名
  BODY_SNIPPET: 9, // I: 問い合わせ本文
  ASSIGNEE: 10, // J: 担当者
  STATUS: 11, // K: ステータス（未対応/対応中/返信済/完了）
  REPLY_DRAFT: 12, // L: 返信下書き
  SEND_LOCK: 13, // M: 二重返信防止ロック
  THREAD_ID: 14, // N: Gmail Thread ID
  LAST_MSG_ID: 15, // O: 最終処理Message ID
  UPDATED_AT: 16, // P: 最終更新日時
}

/**
 * スプレッドシート起動時にカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("チケット・SLA管理（Freshdesk代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 未処理メール取込＋SLA監視を手動実行", "pollSupportInbox")
    .addItem("3. 選択行の返信下書きを送信（二重返信防止付き）", "sendSelectedReply")
    .addItem("4. SLA期限超過のみ今すぐチェック", "checkSlaBreaches")
    .addSeparator()
    .addItem("5. 5分おき自動取込＆SLA監視トリガーを登録", "installTrigger")
    .addItem("6. 自動トリガーを解除", "removeTriggers")
    .addSeparator()
    .addItem("7. Slack通知の疎通テスト", "testSlackNotification")
    .addToUi()
}

/**
 * 1. 管理シート3種を初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  let ticketSheet = ss.getSheetByName(CONFIG.SHEET_TICKETS)
  if (!ticketSheet) {
    ticketSheet = ss.insertSheet(CONFIG.SHEET_TICKETS)
  }
  if (ticketSheet.getLastRow() === 0) {
    const headers = [
      "チケットID",
      "受信日時",
      "優先度",
      "SLA初回応答期限",
      "SLA通知状態",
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

    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.STATUS_LIST, true)
      .setAllowInvalid(false)
      .build()
    ticketSheet.getRange(2, COL.STATUS, 500, 1).setDataValidation(statusRule)

    const priorityRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.PRIORITY_LIST, true)
      .setAllowInvalid(false)
      .build()
    ticketSheet.getRange(2, COL.PRIORITY, 500, 1).setDataValidation(priorityRule)
  }

  let routingSheet = ss.getSheetByName(CONFIG.SHEET_ROUTING)
  if (!routingSheet) {
    routingSheet = ss.insertSheet(CONFIG.SHEET_ROUTING)
  }
  if (routingSheet.getLastRow() === 0) {
    routingSheet
      .getRange(1, 1, 1, 5)
      .setValues([["一致キーワード", "優先度", "担当者名", "Slackメンション（任意）", "備考"]])
    routingSheet.setFrozenRows(1)
    routingSheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#e6f4f1")
    routingSheet.getRange(2, 1, 4, 5).setValues([
      ["障害,停止,ログインできない,緊急", "緊急", "技術担当", "", "SLA 1時間"],
      ["エラー,不具合,決済エラー", "高", "技術担当", "", "SLA 4時間"],
      ["請求,領収書,解約,変更", "中", "CS担当", "", "SLA 8時間"],
      ["*", "低", "未割当", "", "デフォルト（SLA 24時間）"],
    ])
  }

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
 * 2. 5分おきトリガー／手動実行：Gmail未処理取込＋SLA期限監視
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
      throw new Error("「チケット台帳」シートがありません。先に初期作成を実行してください。")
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
      if (Date.now() - startTime > CONFIG.MAX_EXECUTION_MS) {
        stoppedEarly = true
        writeLog("POLL", "-", "PAUSE", "実行時間4.5分を超過したため安全中断しました。")
        break
      }

      const thread = threads[i]
      const threadId = thread.getId()
      const messages = thread.getMessages()
      if (!messages || messages.length === 0) continue

      const latestMsg = messages[messages.length - 1]
      const latestMsgId = latestMsg.getId()
      const parsedFrom = parseEmailAddress_(latestMsg.getFrom())
      const subject = thread.getFirstMessageSubject() || "(件名なし)"
      const plainBody = truncateText_(latestMsg.getPlainBody() || "", 1500)
      const receivedDate = latestMsg.getDate()
      const receivedAt = formatDateTime_(receivedDate)

      const existing = existingMap[threadId]
      if (existing) {
        if (existing.lastMsgId === latestMsgId) {
          thread.addLabel(processedLabel)
          continue
        }
        const row = existing.row
        const newDue = calcSlaDueDate_(receivedDate, existing.priority || "中")
        sheet.getRange(row, COL.RECEIVED_AT).setValue(receivedAt)
        sheet.getRange(row, COL.SLA_DUE_AT).setValue(formatDateTime_(newDue))
        sheet.getRange(row, COL.SLA_ALERT).setValue("未通知")
        sheet.getRange(row, COL.BODY_SNIPPET).setValue(plainBody)
        sheet.getRange(row, COL.STATUS).setValue("未対応")
        sheet.getRange(row, COL.SEND_LOCK).setValue("")
        sheet.getRange(row, COL.LAST_MSG_ID).setValue(latestMsgId)
        sheet.getRange(row, COL.UPDATED_AT).setValue(formatDateTime_(new Date()))
        thread.addLabel(processedLabel)
        updatedCount++

        notifySlack_(
          "📩 既存チケットに顧客から追加返信がありました",
          [
            "チケットID: " + existing.ticketId + "（優先度: " + existing.priority + "）",
            "新SLA期限: " + formatDateTime_(newDue),
            "顧客: " + parsedFrom.name + " <" + parsedFrom.email + ">",
            "件名: " + subject,
            "担当: " + existing.assignee,
          ].join("\n"),
        )
        continue
      }

      const ticketId = generateTicketId_("FD")
      const matched = matchRule_(subject + "\n" + plainBody, routingRules)
      const slaDueDate = calcSlaDueDate_(receivedDate, matched.priority)
      const nowStr = formatDateTime_(new Date())

      sheet.appendRow([
        ticketId,
        receivedAt,
        matched.priority,
        formatDateTime_(slaDueDate),
        "未通知",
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
        "🎫 新規チケットを起票しました（優先度: " + matched.priority + "）",
        [
          (matched.mention ? matched.mention + " " : "") + "チケットID: " + ticketId,
          "SLA期限: " + formatDateTime_(slaDueDate),
          "顧客: " + parsedFrom.name + " <" + parsedFrom.email + ">",
          "件名: " + subject,
          "自動割当: " + matched.assignee,
          "本文抜粋: " + truncateText_(plainBody, 140),
        ].join("\n"),
      )
    }

    // 続けてSLA期限超過・直前アラートを監視（残り時間がある場合のみ）
    let slaStats = { warned: 0, breached: 0 }
    if (!stoppedEarly && Date.now() - startTime < CONFIG.MAX_EXECUTION_MS) {
      slaStats = checkSlaBreachesInternal_(sheet, startTime)
    }

    writeLog(
      "POLL",
      "-",
      stoppedEarly ? "PARTIAL" : "OK",
      "新規起票=" +
        createdCount +
        "件 / 再オープン=" +
        updatedCount +
        "件 / SLA警告=" +
        slaStats.warned +
        "件 / SLA超過=" +
        slaStats.breached +
        "件",
    )
  } catch (err) {
    writeLog("POLL", "-", "ERROR", String(err && err.message ? err.message : err))
    throw err
  } finally {
    lock.releaseLock()
  }
}

/**
 * 4. SLA期限超過・直前アラートのみ単独チェック
 */
function checkSlaBreaches() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(10000)) {
    SpreadsheetApp.getUi().alert("別処理が実行中です。数秒後に再度お試しください。")
    return
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(CONFIG.SHEET_TICKETS)
    if (!sheet) throw new Error("「チケット台帳」シートがありません。")
    const stats = checkSlaBreachesInternal_(sheet, Date.now())
    writeLog("SLA", "-", "OK", "警告=" + stats.warned + "件 / 超過通知=" + stats.breached + "件")
    SpreadsheetApp.getUi().alert(
      "SLAチェック完了：期限直前警告 " +
        stats.warned +
        "件 / 期限超過アラート " +
        stats.breached +
        "件",
    )
  } finally {
    lock.releaseLock()
  }
}

function checkSlaBreachesInternal_(sheet, startTime) {
  const lastRow = sheet.getLastRow()
  let warned = 0
  let breached = 0
  if (lastRow < 2) return { warned: 0, breached: 0 }

  const nowMs = Date.now()
  const warnMs = CONFIG.SLA_WARN_BEFORE_MIN * 60 * 1000
  const rows = sheet.getRange(2, 1, lastRow - 1, COL.STATUS).getValues()

  for (let i = 0; i < rows.length; i++) {
    if (Date.now() - startTime > CONFIG.MAX_EXECUTION_MS) break

    const r = rows[i]
    const status = String(r[COL.STATUS - 1] || "")
    if (status !== "未対応" && status !== "対応中") continue

    const dueRaw = r[COL.SLA_DUE_AT - 1]
    if (!dueRaw) continue
    const dueDate =
      dueRaw instanceof Date
        ? dueRaw
        : Utilities.parseDate(
            String(dueRaw).trim().replace(/\//g, "-"),
            Session.getScriptTimeZone() || "Asia/Tokyo",
            "yyyy-MM-dd HH:mm:ss",
          )
    if (isNaN(dueDate.getTime())) continue

    const alertState = String(r[COL.SLA_ALERT - 1] || "未通知")
    const ticketId = String(r[COL.TICKET_ID - 1] || "")
    const priority = String(r[COL.PRIORITY - 1] || "中")
    const subject = String(r[COL.SUBJECT - 1] || "")
    const assignee = String(r[COL.ASSIGNEE - 1] || "未割当")
    const diffMs = dueDate.getTime() - nowMs

    if (diffMs <= 0 && alertState !== "超過通知済") {
      const overMin = Math.max(1, Math.round(Math.abs(diffMs) / 60000))
      notifySlack_(
        "🚨 【SLA期限超過アラート】初回応答が遅れています",
        [
          "チケットID: " + ticketId + "（優先度: " + priority + "）",
          "担当: " + assignee + " / ステータス: " + status,
          "SLA期限: " + formatDateTime_(dueDate) + "（約" + overMin + "分超過）",
          "件名: " + subject,
        ].join("\n"),
      )
      sheet.getRange(i + 2, COL.SLA_ALERT).setValue("超過通知済")
      sheet.getRange(i + 2, COL.SLA_DUE_AT).setBackground("#fee2e2")
      breached++
    } else if (diffMs > 0 && diffMs <= warnMs && alertState === "未通知") {
      const leftMin = Math.max(1, Math.round(diffMs / 60000))
      notifySlack_(
        "⚠️ 【SLA期限まもなく】残り約" + leftMin + "分です",
        [
          "チケットID: " + ticketId + "（優先度: " + priority + "）",
          "担当: " + assignee + " / ステータス: " + status,
          "SLA期限: " + formatDateTime_(dueDate),
          "件名: " + subject,
        ].join("\n"),
      )
      sheet.getRange(i + 2, COL.SLA_ALERT).setValue("警告済")
      sheet.getRange(i + 2, COL.SLA_DUE_AT).setBackground("#fef3c7")
      warned++
    }
  }
  return { warned: warned, breached: breached }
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
    ui.alert("別の処理が実行中です。数秒後に再度お試しください。")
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
      ui.alert("L列「返信下書き」が空です。返信文を入力してから実行してください。")
      return
    }

    if (status === "返信済" || status === "完了" || sendLockVal.indexOf("LOCKED:") === 0) {
      ui.alert(
        "二重返信防止ガードにより送信を中止しました。\n現在のステータス: " +
          status +
          "\n送信ロック記録: " +
          (sendLockVal || "なし"),
      )
      return
    }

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
      if (!customerEmail) throw new Error("顧客メールアドレスが空のため送信できません。")
      GmailApp.sendEmail(customerEmail, "Re: " + subject, replyDraft)
    }

    sheet.getRange(row, COL.STATUS).setValue("返信済")
    sheet.getRange(row, COL.SLA_DUE_AT).setBackground("#dcfce7")
    sheet.getRange(row, COL.UPDATED_AT).setValue(nowStr)

    notifySlack_(
      "✅ チケットへ返信を送信しました",
      [
        "チケットID: " + ticketId,
        "担当: " + assignee + " / 送信者: " + operator,
        "件名: " + subject,
      ].join("\n"),
    )

    writeLog("REPLY", ticketId, "OK", "返信を送信しました（宛先: " + customerEmail + "）。")
    ui.alert("返信を送信し、ステータスを「返信済」へ更新しました。")
  } catch (err) {
    if (lockWritten) sheet.getRange(row, COL.SEND_LOCK).setValue(prevLock)
    writeLog("REPLY", "-", "ERROR", String(err && err.message ? err.message : err))
    ui.alert("送信エラー: " + String(err && err.message ? err.message : err))
  } finally {
    lock.releaseLock()
  }
}

/**
 * 5. 5分おき自動取込＆SLA監視トリガーを登録
 */
function installTrigger() {
  removeTriggers_(true)
  ScriptApp.newTrigger("pollSupportInbox").timeBased().everyMinutes(5).create()
  writeLog("TRIGGER", "-", "OK", "5分おき自動取込＆SLA監視トリガーを登録しました。")
  SpreadsheetApp.getUi().alert("5分おきの自動取込＆SLA監視トリガーを登録しました。")
}

/**
 * 6. 自動トリガーを解除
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
  writeLog("TRIGGER", "-", "OK", "自動トリガーを " + removed + " 件解除しました。")
  if (!silent) {
    SpreadsheetApp.getUi().alert("自動トリガーを " + removed + " 件解除しました。")
  }
}

/**
 * 7. Slack通知の疎通テスト
 */
function testSlackNotification() {
  const ok = notifySlack_(
    "🔔 Slack連携テスト（Freshdesk代替GAS）",
    "スプレッドシートからのテスト通知です。SLAアラートと新規起票通知がこのチャンネルへ届きます。",
  )
  if (ok) {
    SpreadsheetApp.getUi().alert("Slackへテスト通知を送信しました。チャンネルを確認してください。")
  } else {
    SpreadsheetApp.getUi().alert(
      "SLACK_WEBHOOK_URL が未設定または送信に失敗しました。「送受信・SLAログ」シートを確認してください。",
    )
  }
}

/* ==================== 内部ユーティリティ ==================== */

function getOrCreateLabel_(name) {
  return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name)
}

function calcSlaDueDate_(baseDate, priority) {
  const hours = CONFIG.SLA_HOURS[priority] || CONFIG.SLA_HOURS["中"]
  return new Date(baseDate.getTime() + hours * 60 * 60 * 1000)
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
      priority: String(rows[i][COL.PRIORITY - 1] || "中"),
      assignee: String(rows[i][COL.ASSIGNEE - 1] || "未割当"),
      lastMsgId: String(rows[i][COL.LAST_MSG_ID - 1] || "").trim(),
    }
  }
  return map
}

function loadRoutingRules_(ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEET_ROUTING)
  if (!sheet || sheet.getLastRow() < 2) return []
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues()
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
        priority: String(r[1] || "中").trim(),
        assignee: String(r[2] || "未割当").trim(),
        mention: String(r[3] || "").trim(),
      }
    })
}

function matchRule_(text, rules) {
  let fallback = { priority: "中", assignee: "未割当", mention: "" }
  for (let i = 0; i < rules.length; i++) {
    const rule = rules[i]
    if (rule.keywords.indexOf("*") !== -1) {
      fallback = { priority: rule.priority, assignee: rule.assignee, mention: rule.mention }
      continue
    }
    for (let j = 0; j < rule.keywords.length; j++) {
      if (text.indexOf(rule.keywords[j]) !== -1) {
        return { priority: rule.priority, assignee: rule.assignee, mention: rule.mention }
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
