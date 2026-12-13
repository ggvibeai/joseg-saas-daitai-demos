/**
 * Re:lation代替：共有問い合わせ受信箱＆二重返信防止・承認待ちガードスクリプト（Google Apps Script）
 *
 * 【主な機能】
 * 1. 5分おきトリガーでGmail受信箱（指定ラベル・宛先）の未処理問い合わせを自動取得し、
 *    スプレッドシートの「問い合わせ台帳」へ自動起票（LockServiceで重複起票を防止）
 * 2. 担当者自動割当・ステータス管理（未対応 / 対応中 / 返信済 / 完了）
 * 3. 二重返信防止ロック（編集中ロック＋送信直前のGmailスレッド最新返信チェック）
 * 4. 承認待ちガード（承認状態が「承認待ち」「差戻し」のまま送信しようとするとブロック）
 * 5. 返信送信・承認依頼・新規受信をSlack Webhookへ即時通知（4.5分安全中断・外部ライブラリ不要）
 *
 * 【事前設定：スクリプト プロパティ】
 * - GMAIL_SEARCH_QUERY : 取得対象クエリ（例: label:問い合わせ -label:GAS処理済）
 * - PROCESSED_LABEL    : 処理済みラベル名（既定: GAS処理済）
 * - SLACK_WEBHOOK_URL  : Slack Incoming Webhook URL（任意・未設定時は通知スキップ）
 */

const CONFIG = {
  SHEET_TICKETS: "問い合わせ台帳",
  SHEET_ROUTING: "担当者・振分マスタ",
  SHEET_LOGS: "送受信・承認ログ",
  DEFAULT_QUERY: "label:問い合わせ -label:GAS処理済",
  DEFAULT_PROCESSED_LABEL: "GAS処理済",
  MAX_EXECUTION_MS: 270 * 1000, // 4.5分で安全中断（GAS 6分上限対策）
  MAX_THREADS_PER_RUN: 30,
  STATUS_LIST: ["未対応", "対応中", "返信済", "完了"],
  APPROVAL_LIST: ["不要", "承認待ち", "承認済", "差戻し"],
}

const COL = {
  TICKET_ID: 1, // A: チケットID
  RECEIVED_AT: 2, // B: 受信日時
  CHANNEL: 3, // C: チャネル（メール / フォーム転送 等）
  CUSTOMER_NAME: 4, // D: 顧客名
  CUSTOMER_EMAIL: 5, // E: 顧客メール
  SUBJECT: 6, // F: 件名
  BODY_SNIPPET: 7, // G: 本文抜粋
  ASSIGNEE: 8, // H: 担当者
  STATUS: 9, // I: ステータス（未対応/対応中/返信済/完了）
  APPROVAL_STATE: 10, // J: 承認状態（不要/承認待ち/承認済/差戻し）
  APPROVER: 11, // K: 承認者・承認日時
  REPLY_DRAFT: 12, // L: 返信下書き
  SEND_LOCK: 13, // M: 二重返信防止ロック（編集中 / 送信済）
  THREAD_ID: 14, // N: Gmail Thread ID
  LAST_MSG_ID: 15, // O: 最終処理Message ID
  UPDATED_AT: 16, // P: 最終更新日時
}

/**
 * スプレッドシート起動時にカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("共有受信箱（Re:lation代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 未処理メールを手動取込", "pollSupportInbox")
    .addItem("3. 選択行を「対応中」にして編集中ロックを取得", "lockRowForEditing")
    .addItem("4. 選択行を「承認待ち」にして上長へSlack通知", "requestApproval")
    .addItem("5. 選択行を「承認済」にする（上長用）", "approveSelectedRow")
    .addItem("6. 選択行の返信下書きを送信（二重返信防止＆承認ガード付き）", "sendSelectedReply")
    .addSeparator()
    .addItem("7. 5分おき自動取込トリガーを登録", "installTrigger")
    .addItem("8. 自動取込トリガーを解除", "removeTriggers")
    .addSeparator()
    .addItem("9. Slack通知の疎通テスト", "testSlackNotification")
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
      "チャネル",
      "顧客名",
      "顧客メール",
      "件名",
      "本文抜粋",
      "担当者",
      "ステータス",
      "承認状態",
      "承認者・承認日時",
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

    const approvalRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.APPROVAL_LIST, true)
      .setAllowInvalid(false)
      .build()
    ticketSheet.getRange(2, COL.APPROVAL_STATE, 500, 1).setDataValidation(approvalRule)
  }

  let routingSheet = ss.getSheetByName(CONFIG.SHEET_ROUTING)
  if (!routingSheet) {
    routingSheet = ss.insertSheet(CONFIG.SHEET_ROUTING)
  }
  if (routingSheet.getLastRow() === 0) {
    routingSheet
      .getRange(1, 1, 1, 5)
      .setValues([
        ["一致キーワード", "担当者名", "初期承認状態", "Slackメンション（任意）", "備考"],
      ])
    routingSheet.setFrozenRows(1)
    routingSheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#e6f4f1")
    routingSheet.getRange(2, 1, 3, 5).setValues([
      ["クレーム,返金,返品,キャンセル", "佐藤", "承認待ち", "", "重要案件は上長承認必須"],
      ["配送,納期,注文,領収書", "鈴木", "不要", "", "通常問い合わせ"],
      ["*", "未割当", "不要", "", "デフォルト"],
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
      const receivedAt = formatDateTime_(latestMsg.getDate())
      const channel = detectChannel_(subject, parsedFrom.email)

      const existing = existingMap[threadId]
      if (existing) {
        if (existing.lastMsgId === latestMsgId) {
          thread.addLabel(processedLabel)
          continue
        }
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
            "チケットID: " + existing.ticketId + "（" + channel + "）",
            "顧客: " + parsedFrom.name + " <" + parsedFrom.email + ">",
            "件名: " + subject,
            "担当: " + existing.assignee,
          ].join("\n"),
        )
        continue
      }

      const ticketId = generateTicketId_("RL")
      const matched = matchRule_(subject + "\n" + plainBody, routingRules)
      const nowStr = formatDateTime_(new Date())

      sheet.appendRow([
        ticketId,
        receivedAt,
        channel,
        parsedFrom.name,
        parsedFrom.email,
        subject,
        plainBody,
        matched.assignee,
        "未対応",
        matched.approvalState,
        "",
        "",
        "",
        threadId,
        latestMsgId,
        nowStr,
      ])

      thread.addLabel(processedLabel)
      createdCount++

      notifySlack_(
        "🆕 新規問い合わせを受信しました（" + channel + "）",
        [
          (matched.mention ? matched.mention + " " : "") + "チケットID: " + ticketId,
          "顧客: " + parsedFrom.name + " <" + parsedFrom.email + ">",
          "件名: " + subject,
          "自動割当: " + matched.assignee + "（承認状態: " + matched.approvalState + "）",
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
 * 3. 選択行を「対応中」にして編集中ロックを取得（二重対応を防止）
 */
function lockRowForEditing() {
  const ctx = getSelectedTicketRow_()
  if (!ctx) return

  const lock = LockService.getScriptLock()
  if (!lock.tryLock(10000)) {
    ctx.ui.alert("別処理が実行中です。数秒後に再度お試しください。")
    return
  }
  try {
    const curLock = String(ctx.sheet.getRange(ctx.row, COL.SEND_LOCK).getValue() || "")
    const operator = Session.getActiveUser().getEmail() || "実行ユーザー"
    if (curLock.indexOf("EDITING:") === 0 && curLock.indexOf(operator) === -1) {
      ctx.ui.alert("別の担当者が編集中です。\n現在のロック: " + curLock)
      return
    }
    if (curLock.indexOf("SENT:") === 0) {
      ctx.ui.alert("すでに返信送信済みの案件です。\n現在のロック: " + curLock)
      return
    }

    const nowStr = formatDateTime_(new Date())
    ctx.sheet.getRange(ctx.row, COL.STATUS).setValue("対応中")
    ctx.sheet.getRange(ctx.row, COL.SEND_LOCK).setValue("EDITING:" + operator + " @ " + nowStr)
    ctx.sheet.getRange(ctx.row, COL.UPDATED_AT).setValue(nowStr)
    writeLog("LOCK", ctx.ticketId, "OK", "編集中ロック取得: " + operator)
    ctx.ui.alert("チケット " + ctx.ticketId + " を「対応中」にし、編集中ロックを取得しました。")
  } finally {
    lock.releaseLock()
  }
}

/**
 * 4. 選択行を「承認待ち」にして上長へSlack通知
 */
function requestApproval() {
  const ctx = getSelectedTicketRow_()
  if (!ctx) return

  const draft = String(ctx.sheet.getRange(ctx.row, COL.REPLY_DRAFT).getValue() || "").trim()
  if (!draft) {
    ctx.ui.alert("L列「返信下書き」を入力してから承認依頼を出してください。")
    return
  }

  const operator = Session.getActiveUser().getEmail() || "実行ユーザー"
  const nowStr = formatDateTime_(new Date())
  const subject = String(ctx.sheet.getRange(ctx.row, COL.SUBJECT).getValue() || "")

  ctx.sheet.getRange(ctx.row, COL.STATUS).setValue("対応中")
  ctx.sheet.getRange(ctx.row, COL.APPROVAL_STATE).setValue("承認待ち")
  ctx.sheet.getRange(ctx.row, COL.UPDATED_AT).setValue(nowStr)

  notifySlack_(
    "📝 【承認依頼】返信下書きの確認をお願いします",
    [
      "チケットID: " + ctx.ticketId,
      "依頼者: " + operator,
      "件名: " + subject,
      "返信下書き抜粋: " + truncateText_(draft, 180),
    ].join("\n"),
  )

  writeLog(
    "APPROVAL",
    ctx.ticketId,
    "PENDING",
    "承認依頼を送信しました（依頼者: " + operator + "）。",
  )
  ctx.ui.alert("承認状態を「承認待ち」へ更新し、Slackへ通知しました。")
}

/**
 * 5. 選択行を「承認済」にする（上長用）
 */
function approveSelectedRow() {
  const ctx = getSelectedTicketRow_()
  if (!ctx) return

  const approver = Session.getActiveUser().getEmail() || "承認者"
  const nowStr = formatDateTime_(new Date())
  ctx.sheet.getRange(ctx.row, COL.APPROVAL_STATE).setValue("承認済")
  ctx.sheet.getRange(ctx.row, COL.APPROVER).setValue(approver + " (" + nowStr + ")")
  ctx.sheet.getRange(ctx.row, COL.UPDATED_AT).setValue(nowStr)

  writeLog("APPROVAL", ctx.ticketId, "APPROVED", "承認済にしました（承認者: " + approver + "）。")
  ctx.ui.alert("チケット " + ctx.ticketId + " を「承認済」に更新しました。送信可能になりました。")
}

/**
 * 6. メニュー実行：選択行の返信下書きを送信（二重返信防止＆承認待ちガード付き）
 */
function sendSelectedReply() {
  const ctx = getSelectedTicketRow_()
  if (!ctx) return

  const lock = LockService.getScriptLock()
  if (!lock.tryLock(15000)) {
    ctx.ui.alert("別の送信または取込処理が実行中です。数秒後に再度お試しください。")
    return
  }

  const prevLock = String(sheet.getRange(row, COL.SEND_LOCK).getValue() || "")
  let lockWritten = false
  try {
    const values = ctx.sheet.getRange(ctx.row, 1, 1, COL.UPDATED_AT).getValues()[0]
    const ticketId = String(values[COL.TICKET_ID - 1] || "")
    const customerEmail = String(values[COL.CUSTOMER_EMAIL - 1] || "").trim()
    const subject = String(values[COL.SUBJECT - 1] || "")
    const assignee = String(values[COL.ASSIGNEE - 1] || "未割当")
    const status = String(values[COL.STATUS - 1] || "")
    const approvalState = String(values[COL.APPROVAL_STATE - 1] || "不要")
    const replyDraft = String(values[COL.REPLY_DRAFT - 1] || "").trim()
    const sendLockVal = String(values[COL.SEND_LOCK - 1] || "").trim()
    const threadId = String(values[COL.THREAD_ID - 1] || "").trim()
    const lastMsgId = String(values[COL.LAST_MSG_ID - 1] || "").trim()

    if (!replyDraft) {
      ctx.ui.alert("L列「返信下書き」が空です。返信文を入力してから実行してください。")
      return
    }

    // 承認待ちガード
    if (approvalState === "承認待ち" || approvalState === "差戻し") {
      ctx.ui.alert(
        "承認待ちガードにより送信をブロックしました。\n現在の承認状態: " +
          approvalState +
          "\n上長が「承認済」へ更新してから再実行してください。",
      )
      writeLog(
        "REPLY",
        ticketId,
        "BLOCKED",
        "承認状態が「" + approvalState + "」のため送信をブロックしました。",
      )
      return
    }

    // シート上の二重返信防止チェック
    if (status === "返信済" || status === "完了" || sendLockVal.indexOf("SENT:") === 0) {
      ctx.ui.alert(
        "二重返信防止ガードにより送信を中止しました。\nステータス: " +
          status +
          "\n送信ロック: " +
          (sendLockVal || "なし"),
      )
      return
    }

    // Gmailスレッド側の最新メッセージ検査（他スタッフの直接返信を検知）
    let thread = null
    if (threadId) {
      thread = GmailApp.getThreadById(threadId)
      if (!thread) {
        throw new Error("対象Gmailスレッドが見つかりませんでした（Thread ID: " + threadId + "）。")
      }
      const msgs = thread.getMessages()
      const currentLatest = msgs[msgs.length - 1]
      if (lastMsgId && currentLatest.getId() !== lastMsgId) {
        ctx.ui.alert(
          "二重返信防止ガード：取り込み後にGmailスレッドへ新しいメール（別スタッフの返信または顧客の再返信）が追加されています。\n先にGmailスレッドを確認してください。",
        )
        writeLog(
          "REPLY",
          ticketId,
          "BLOCKED",
          "スレッド最新Message ID不一致のため送信を中止しました。",
        )
        return
      }
    }

    const remainingQuota = MailApp.getRemainingDailyQuota()
    if (remainingQuota <= 0) {
      ctx.ui.alert("本日のGmail送信上限に達しているため送信できません（残り0通）。")
      writeLog("REPLY", ticketId, "ERROR", "Gmail日次送信上限に達しました。")
      return
    }

    const confirm = ctx.ui.alert(
      "返信を送信しますか？",
      "チケットID: " +
        ticketId +
        "\n宛先: " +
        (customerEmail || "(スレッド返信)") +
        "\n承認状態: " +
        approvalState +
        "\n本日の残り送信枠: " +
        remainingQuota +
        "通\n\n--- 返信本文 ---\n" +
        truncateText_(replyDraft, 300),
      ctx.ui.ButtonSet.OK_CANCEL,
    )
    if (confirm !== ctx.ui.Button.OK) return

    const operator = Session.getActiveUser().getEmail() || "実行ユーザー"
    const nowStr = formatDateTime_(new Date())
    ctx.sheet.getRange(ctx.row, COL.SEND_LOCK).setValue("SENT:" + nowStr + " (" + operator + ")")
    SpreadsheetApp.flush()

    if (thread) {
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

    ctx.sheet.getRange(ctx.row, COL.STATUS).setValue("返信済")
    ctx.sheet.getRange(ctx.row, COL.UPDATED_AT).setValue(nowStr)

    notifySlack_(
      "✅ 共有受信箱から返信を送信しました",
      [
        "チケットID: " + ticketId,
        "担当: " + assignee + " / 送信者: " + operator + " / 承認: " + approvalState,
        "件名: " + subject,
      ].join("\n"),
    )

    writeLog("REPLY", ticketId, "OK", "返信を送信しました（宛先: " + customerEmail + "）。")
    ctx.ui.alert("返信を送信し、ステータスを「返信済」へ更新しました。")
  } catch (err) {
    ctx.sheet.getRange(ctx.row, COL.SEND_LOCK).setValue("")
    writeLog("REPLY", ctx.ticketId, "ERROR", String(err && err.message ? err.message : err))
    ctx.ui.alert("送信エラー: " + String(err && err.message ? err.message : err))
  } finally {
    lock.releaseLock()
  }
}

/**
 * 7. 5分おき自動取込トリガーを登録
 */
function installTrigger() {
  removeTriggers_(true)
  ScriptApp.newTrigger("pollSupportInbox").timeBased().everyMinutes(5).create()
  writeLog("TRIGGER", "-", "OK", "5分おき自動取込トリガーを登録しました。")
  SpreadsheetApp.getUi().alert("5分おきの自動取込トリガーを登録しました。")
}

/**
 * 8. 自動取込トリガーを解除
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
 * 9. Slack通知の疎通テスト
 */
function testSlackNotification() {
  const ok = notifySlack_(
    "🔔 Slack連携テスト（Re:lation代替GAS）",
    "スプレッドシートからのテスト通知です。新規受信・承認依頼・返信完了通知がこのチャンネルへ届きます。",
  )
  if (ok) {
    SpreadsheetApp.getUi().alert("Slackへテスト通知を送信しました。チャンネルを確認してください。")
  } else {
    SpreadsheetApp.getUi().alert(
      "SLACK_WEBHOOK_URL が未設定または送信に失敗しました。「送受信・承認ログ」シートを確認してください。",
    )
  }
}

/* ==================== 内部ユーティリティ ==================== */

function detectChannel_(subject, email) {
  const s = (subject + " " + email).toLowerCase()
  if (s.indexOf("rakuten") !== -1 || s.indexOf("楽天") !== -1) return "ECモール（楽天）"
  if (s.indexOf("amazon") !== -1 || s.indexOf("yahoo") !== -1) return "ECモール"
  if (s.indexOf("フォーム") !== -1 || s.indexOf("noreply") !== -1) return "フォーム通知"
  return "メール"
}

function getSelectedTicketRow_() {
  const ui = SpreadsheetApp.getUi()
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet()
  if (sheet.getName() !== CONFIG.SHEET_TICKETS) {
    ui.alert("「" + CONFIG.SHEET_TICKETS + "」シートで対象行を選択してから実行してください。")
    return null
  }
  const row = sheet.getActiveRange().getRow()
  if (row < 2) {
    ui.alert("2行目以降のチケット行を選択してください。")
    return null
  }
  const ticketId = String(sheet.getRange(row, COL.TICKET_ID).getValue() || "")
  return { ui: ui, sheet: sheet, row: row, ticketId: ticketId }
}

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
        assignee: String(r[1] || "未割当").trim(),
        approvalState: String(r[2] || "不要").trim(),
        mention: String(r[3] || "").trim(),
      }
    })
}

function matchRule_(text, rules) {
  let fallback = { assignee: "未割当", approvalState: "不要", mention: "" }
  for (let i = 0; i < rules.length; i++) {
    const rule = rules[i]
    if (rule.keywords.indexOf("*") !== -1) {
      fallback = {
        assignee: rule.assignee,
        approvalState: rule.approvalState,
        mention: rule.mention,
      }
      continue
    }
    for (let j = 0; j < rule.keywords.length; j++) {
      if (text.indexOf(rule.keywords[j]) !== -1) {
        return {
          assignee: rule.assignee,
          approvalState: rule.approvalState,
          mention: rule.mention,
        }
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
