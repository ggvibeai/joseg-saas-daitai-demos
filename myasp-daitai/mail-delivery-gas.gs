/**
 * MyASP（マイスピー）代替：Googleスプレッドシート＋GAS ステップメール＆一斉配信スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けるだけで、
 * 「読者リスト」の登録日からの経過日数と配信時刻をもとに「ステップシナリオ」を自動送信し、
 * 配信済ステップ通目・最終配信日時・完了ステータスを自動更新します。
 * あわせて「一斉配信予約」シートからのスポット予約配信にも対応しています。
 *
 * 差し込み変数対応：{{name}} / {{company}} / {{email}} / {{scenario}} / {{step}}
 *
 * 対応配信方式（外部ライブラリ不要）：
 * - GmailApp（無料枠：通常Gmail 1日100通／Google Workspace 1日1,500通）
 * - Resend API（公式APIキー設定時：独自ドメインSPF/DKIM対応・到達率向上）
 *
 * 使い方：同梱の README.md に沿って設定してください。
 */

const SHEET_READERS = "読者リスト"
const SHEET_STEPS = "ステップシナリオ"
const SHEET_BROADCASTS = "一斉配信予約"
const SHEET_LOGS = "ステップ配信ログ"

const READER_ACTIVE = "配信中"
const READER_DONE = "完了"
const BROADCAST_DRAFT = "下書き"
const BROADCAST_SCHEDULED = "予約待ち"
const BROADCAST_SENT = "配信済"
const BROADCAST_ERROR = "エラー"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("ステップメール自動配信")
    .addItem("1. ステップ配信用シート4種を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 今すぐステップメール＆予約一斉配信を実行", "runAllDeliveries")
    .addItem("3. 選択中の読者向け次ステップを自分宛テスト送信", "testSendSelectedReaderStep")
    .addItem("4. 本日のGmail残り送信枠を確認", "showGmailQuota")
    .addSeparator()
    .addItem("5. 定時トリガーを登録（1時間おき）", "installTriggerHourly")
    .addItem("6. 定時トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 4シート（読者リスト／ステップシナリオ／一斉配信予約／ステップ配信ログ）を初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const tz = Session.getScriptTimeZone()
  const today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd")

  // 1. 読者リスト
  let readersSheet = ss.getSheetByName(SHEET_READERS)
  if (!readersSheet) {
    readersSheet = ss.insertSheet(SHEET_READERS)
  }
  const readerHeaders = [
    "読者ID",
    "氏名",
    "会社名",
    "メールアドレス",
    "割当シナリオ",
    "登録日（YYYY-MM-DD）",
    "ステータス（配信中 / 完了 / 商談化 / 停止）",
    "配信済ステップ通目",
    "最終配信日時",
    "登録経路",
    "タグ",
    "メモ",
  ]
  styleHeaderRow_(readersSheet, readerHeaders, "#0f766e")
  if (readersSheet.getLastRow() === 1) {
    readersSheet.appendRow([
      "r_001",
      "佐藤 健一",
      "株式会社サンライズ工業",
      "sato@example.co.jp",
      "資料請求後7日間ステップ",
      today,
      READER_ACTIVE,
      0,
      "",
      "無料PDF資料請求",
      "法人, 見積興味",
      "サンプル読者（実アドレスへ書き換えてご利用ください）",
    ])
    readersSheet.appendRow([
      "r_002",
      "高橋 美優",
      "合同会社テストラボ",
      "takahashi@example.co.jp",
      "資料請求後7日間ステップ",
      today,
      "停止",
      1,
      "",
      "セミナー申込",
      "配信停止希望",
      "「停止」「商談化」「完了」はステップ自動送信の対象外です",
    ])
  }
  setColumnWidths_(readersSheet, [80, 130, 190, 220, 190, 140, 160, 120, 150, 140, 150, 240])

  // 2. ステップシナリオ
  let stepsSheet = ss.getSheetByName(SHEET_STEPS)
  if (!stepsSheet) {
    stepsSheet = ss.insertSheet(SHEET_STEPS)
  }
  const stepHeaders = [
    "シナリオ名",
    "通目（1,2,3...）",
    "登録からの経過日数（0=当日, 1=翌日）",
    "配信時刻（HH:mm）",
    "件名（差し込み可）",
    "本文（{{name}} / {{company}} / {{step}} 対応）",
    "配信方式（AUTO / GMAIL / RESEND）",
    "有効（ON / OFF）",
  ]
  styleHeaderRow_(stepsSheet, stepHeaders, "#0f766e")
  if (stepsSheet.getLastRow() === 1) {
    stepsSheet.appendRow([
      "資料請求後7日間ステップ",
      1,
      0,
      "09:00",
      "【資料のお届け】{{name}}様、ご請求ありがとうございます",
      "{{company}}\n{{name}} 様\n\n資料をご請求いただきありがとうございます（{{step}}通目）。\nまずはチェックシートをご確認ください。\n\n※配信停止をご希望の場合は、本メールへ「配信停止」とご返信ください。",
      "AUTO",
      "ON",
    ])
    stepsSheet.appendRow([
      "資料請求後7日間ステップ",
      2,
      1,
      "18:00",
      "【導入で失敗しやすい3つの共通点】{{name}}様へ",
      "{{company}}\n{{name}} 様\n\n昨日お送りした資料はご覧いただけましたでしょうか（{{step}}通目）。\n今日は小さな会社がよくつまずくポイントを3つに絞ってお伝えします。\n\n※配信停止をご希望の場合は、本メールへ「配信停止」とご返信ください。",
      "AUTO",
      "ON",
    ])
    stepsSheet.appendRow([
      "資料請求後7日間ステップ",
      3,
      3,
      "18:00",
      "【削減事例】固定費を月3万円下げた手順（{{name}}様）",
      "{{company}}\n{{name}} 様\n\nご登録から3日目のご案内です（{{step}}通目）。\n実際に業務サブスクを見直した事例をまとめました。個別のご相談も返信で承っております。\n\n※配信停止をご希望の場合は、本メールへ「配信停止」とご返信ください。",
      "AUTO",
      "ON",
    ])
  }
  setColumnWidths_(stepsSheet, [190, 100, 170, 120, 260, 400, 130, 90])

  // 3. 一斉配信予約
  let broadcastsSheet = ss.getSheetByName(SHEET_BROADCASTS)
  if (!broadcastsSheet) {
    broadcastsSheet = ss.insertSheet(SHEET_BROADCASTS)
  }
  const broadcastHeaders = [
    "配信ID",
    "メール件名（差し込み可）",
    "対象シナリオ（ALL または シナリオ名）",
    "予約日時（YYYY-MM-DD HH:mm）",
    "ステータス（下書き / 予約待ち / 配信済 / エラー）",
    "本文（{{name}} / {{company}} 対応）",
    "配信方式（AUTO / GMAIL / RESEND）",
    "送信成功数",
    "失敗数",
    "実行結果メモ",
    "実配信日時",
  ]
  styleHeaderRow_(broadcastsSheet, broadcastHeaders, "#0f766e")
  if (broadcastsSheet.getLastRow() === 1) {
    const sampleDate = Utilities.formatDate(
      new Date(Date.now() + 2 * 60 * 60 * 1000),
      tz,
      "yyyy-MM-dd HH:mm",
    )
    broadcastsSheet.appendRow([
      "bc_001",
      "【臨時ご案内】今月のオンライン勉強会のお知らせ（{{name}}様）",
      "ALL",
      sampleDate,
      BROADCAST_DRAFT,
      "{{company}}\n{{name}} 様\n\nいつもメルマガをお読みいただきありがとうございます。\n今月の勉強会日程をご案内いたします。",
      "AUTO",
      "",
      "",
      "ステータスを「予約待ち」にすると予約日時に自動配信されます",
      "",
    ])
  }
  setColumnWidths_(broadcastsSheet, [90, 260, 190, 160, 140, 380, 130, 90, 70, 240, 150])

  // 4. ステップ配信ログ
  let logsSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = [
    "実行日時",
    "種別",
    "読者ID",
    "宛先メールアドレス",
    "シナリオ名 / 配信ID",
    "通目",
    "配信方式",
    "結果",
    "メッセージID / エラー詳細",
  ]
  styleHeaderRow_(logsSheet, logHeaders, "#334155")
  setColumnWidths_(logsSheet, [150, 80, 90, 220, 190, 70, 90, 80, 320])

  SpreadsheetApp.getUi().alert(
    "ステップ配信用シート4種（読者リスト／ステップシナリオ／一斉配信予約／ステップ配信ログ）を作成しました。\n\n" +
      "・登録日からの経過日数と配信時刻に達した「配信中」読者へ、自動で次の通目を送信します。\n" +
      "・Resend APIで送る場合は、スクリプトプロパティに RESEND_API_KEY と RESEND_FROM を登録してください。",
  )
}

/**
 * 1時間おきの定時トリガーを登録（ステップメール＋一斉予約配信の両方を巡回）
 */
function installTriggerHourly() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runAllDeliveries").timeBased().everyHours(1).create()
  SpreadsheetApp.getUi().alert("1時間おきのステップメール＆予約配信トリガーを登録しました。")
}

/**
 * 登録済みの定時トリガーを解除
 */
function removeAllTriggers() {
  removeAllTriggers_(true)
}

function removeAllTriggers_(showAlert) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "runAllDeliveries") {
      ScriptApp.deleteTrigger(t)
      count++
    }
  })
  if (showAlert) {
    SpreadsheetApp.getUi().alert(`定時トリガーを ${count} 件解除しました。`)
  }
}

/**
 * 本日のGmail残り送信枠を表示
 */
function showGmailQuota() {
  const remaining = MailApp.getRemainingDailyQuota()
  SpreadsheetApp.getUi().alert(
    `本日のGmail / MailApp 残り送信可能枠：${remaining} 通\n\n` +
      "※通常Gmailは1日100通、Google Workspaceは1日1,500通が目安です。\n" +
      "読者数が増えてきた場合は Resend API への切り替え、または専用IP配信スタンドをご検討ください。",
  )
}

/**
 * ステップメール自動送信と予約一斉配信をまとめて実行する（トリガー実行用）
 */
function runAllDeliveries() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(30000)) {
    Logger.log("別の配信ジョブが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const readersSheet = ss.getSheetByName(SHEET_READERS)
    const stepsSheet = ss.getSheetByName(SHEET_STEPS)
    const broadcastsSheet = ss.getSheetByName(SHEET_BROADCASTS)
    const logsSheet = ss.getSheetByName(SHEET_LOGS)

    if (!readersSheet || !stepsSheet || !broadcastsSheet || !logsSheet) {
      throw new Error("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    }

    runStepMails_(readersSheet, stepsSheet, logsSheet)
    runScheduledBroadcasts_(readersSheet, broadcastsSheet, logsSheet)
  } finally {
    lock.releaseLock()
  }
}

/**
 * 登録日からの経過日数と配信時刻を判定して、次のステップ通目を自動送信する
 */
function runStepMails_(readersSheet, stepsSheet, logsSheet) {
  const startedMs = Date.now()
  const MAX_RUNTIME_MS = 270 * 1000
  const readersLastRow = readersSheet.getLastRow()
  if (readersLastRow <= 1) return

  const scenarioMap = loadStepScenarios_(stepsSheet)
  const readers = readersSheet.getRange(2, 1, readersLastRow - 1, 12).getValues()
  const now = new Date()
  const tz = Session.getScriptTimeZone()
  const logRows = []

  for (let i = 0; i < readers.length; i++) {
    const rowNumber = i + 2
    const row = readers[i]
    const status = String(row[6] || "").trim()
    if (status !== READER_ACTIVE) continue

    const readerId = String(row[0] || `r_${rowNumber}`).trim()
    const name = String(row[1] || "").trim() || "お客様"
    const company = String(row[2] || "").trim()
    const email = String(row[3] || "")
      .trim()
      .toLowerCase()
    const scenarioName = String(row[4] || "").trim()
    const registeredDate = parseDateOnly_(row[5])
    const sentStepNo = Number(row[7] || 0)

    if (!email || !email.includes("@") || !scenarioName || !registeredDate) continue

    const steps = scenarioMap[scenarioName]
    if (!steps || steps.length === 0) continue

    // 次に送るべきステップ（配信済通目より大きい最初の有効ステップ）を探す
    const nextStep = steps.find((s) => s.stepNo > sentStepNo)
    if (!nextStep) {
      readersSheet.getRange(rowNumber, 7).setValue(READER_DONE)
      continue
    }

    const dueAt = computeStepDueDate_(registeredDate, nextStep.daysAfter, nextStep.sendTime)
    if (dueAt.getTime() > now.getTime()) continue

    const provider = resolveProvider_(nextStep.providerPref)
    if (provider === "GMAIL" && MailApp.getRemainingDailyQuota() <= 0) {
      Logger.log("Gmailの本日の送信枠上限に達したため、ステップ配信を一時中断しました。")
      break
    }

    const vars = {
      name: name,
      company: company,
      email: email,
      scenario: scenarioName,
      step: String(nextStep.stepNo),
    }
    const subject = renderTemplate_(nextStep.subject, vars)
    const body = renderTemplate_(nextStep.body, vars)
    const sentAt = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss")

    try {
      const msgId = sendEmail_(provider, email, subject, body)
      const hasMoreSteps = steps.some((s) => s.stepNo > nextStep.stepNo)
      readersSheet.getRange(rowNumber, 8).setValue(nextStep.stepNo)
      readersSheet.getRange(rowNumber, 9).setValue(sentAt)
      if (!hasMoreSteps) {
        readersSheet.getRange(rowNumber, 7).setValue(READER_DONE)
      }

      logRows.push([
        sentAt,
        "ステップ",
        readerId,
        email,
        scenarioName,
        nextStep.stepNo,
        provider,
        "成功",
        msgId,
      ])
    } catch (err) {
      const msg = err && err.message ? err.message : String(err)
      logRows.push([
        sentAt,
        "ステップ",
        readerId,
        email,
        scenarioName,
        nextStep.stepNo,
        provider,
        "失敗",
        msg.slice(0, 300),
      ])
    }

    if (logRows.length >= 50) {
      logsSheet.getRange(logsSheet.getLastRow() + 1, 1, logRows.length, 9).setValues(logRows)
      logRows.length = 0
      SpreadsheetApp.flush()
    }
    Utilities.sleep(provider === "RESEND" ? 600 : 300)
  }

  if (logRows.length > 0) {
    logsSheet.getRange(logsSheet.getLastRow() + 1, 1, logRows.length, 9).setValues(logRows)
  }
}

/**
 * 「一斉配信予約」シートの予約日時経過分を送信する
 */
function runScheduledBroadcasts_(readersSheet, broadcastsSheet, logsSheet) {
  const startedMs = Date.now()
  const MAX_RUNTIME_MS = 270 * 1000
  const bcLastRow = broadcastsSheet.getLastRow()
  if (bcLastRow <= 1) return

  const readersLastRow = readersSheet.getLastRow()
  if (readersLastRow <= 1) return

  const allReaders = readersSheet
    .getRange(2, 1, readersLastRow - 1, 12)
    .getValues()
    .map((r, idx) => ({
      id: String(r[0] || `r_${idx + 2}`).trim(),
      name: String(r[1] || "").trim() || "お客様",
      company: String(r[2] || "").trim(),
      email: String(r[3] || "")
        .trim()
        .toLowerCase(),
      scenario: String(r[4] || "").trim(),
      status: String(r[6] || "").trim(),
    }))
    .filter(
      (r) => r.email && r.email.includes("@") && r.status !== "停止" && r.status !== "配信停止",
    )

  const rows = broadcastsSheet.getRange(2, 1, bcLastRow - 1, 11).getValues()
  const now = new Date()
  const tz = Session.getScriptTimeZone()

  for (let i = 0; i < rows.length; i++) {
    const rowNumber = i + 2
    const row = rows[i]
    if (String(row[4] || "").trim() !== BROADCAST_SCHEDULED) continue

    const scheduledAt = parseScheduledDate_(row[3])
    if (!scheduledAt) {
      broadcastsSheet.getRange(rowNumber, 5).setValue(BROADCAST_ERROR)
      broadcastsSheet
        .getRange(rowNumber, 10)
        .setValue("予約日時の形式が不正です（例: 2026-12-20 18:00）")
      continue
    }
    if (scheduledAt.getTime() > now.getTime()) continue

    const bcId = String(row[0] || `bc_${rowNumber}`).trim()
    const subjectTemplate = String(row[1] || "").trim()
    const targetScenario = String(row[2] || "ALL").trim()
    const bodyTemplate = String(row[5] || "").trim()
    const provider = resolveProvider_(String(row[6] || "AUTO").trim())

    const targets = deduplicateByEmail_(
      allReaders.filter((r) => {
        if (!targetScenario || targetScenario.toUpperCase() === "ALL") return true
        return r.scenario === targetScenario
      }),
    )

    if (targets.length === 0) {
      broadcastsSheet.getRange(rowNumber, 5).setValue(BROADCAST_ERROR)
      broadcastsSheet.getRange(rowNumber, 10).setValue("送信対象の有効読者が0件です。")
      continue
    }

    if (provider === "GMAIL" && MailApp.getRemainingDailyQuota() < targets.length) {
      broadcastsSheet.getRange(rowNumber, 5).setValue(BROADCAST_ERROR)
      broadcastsSheet
        .getRange(rowNumber, 10)
        .setValue(`Gmail残枠不足のため中止（対象 ${targets.length}件）`)
      continue
    }

    let successCount = 0
    let failCount = 0
    const logRows = []

    for (let j = 0; j < targets.length; j++) {
      const reader = targets[j]
      const vars = {
        name: reader.name,
        company: reader.company,
        email: reader.email,
        scenario: reader.scenario,
        step: "一斉",
      }
      const subject = renderTemplate_(subjectTemplate, vars)
      const body = renderTemplate_(bodyTemplate, vars)
      const sentAt = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss")

      try {
        const msgId = sendEmail_(provider, reader.email, subject, body)
        successCount++
        logRows.push([sentAt, "一斉", reader.id, reader.email, bcId, "-", provider, "成功", msgId])
      } catch (err) {
        failCount++
        const msg = err && err.message ? err.message : String(err)
        logRows.push([
          sentAt,
          "一斉",
          reader.id,
          reader.email,
          bcId,
          "-",
          provider,
          "失敗",
          msg.slice(0, 300),
        ])
      }
      Utilities.sleep(provider === "RESEND" ? 600 : 300)
    }

    if (logRows.length > 0) {
      logsSheet.getRange(logsSheet.getLastRow() + 1, 1, logRows.length, 9).setValues(logRows)
    }

    const finishedAt = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss")
    const finalStatus =
      failCount === 0 ? BROADCAST_SENT : successCount > 0 ? BROADCAST_SENT : BROADCAST_ERROR
    broadcastsSheet.getRange(rowNumber, 5).setValue(finalStatus)
    broadcastsSheet
      .getRange(rowNumber, 8, 1, 4)
      .setValues([
        [
          successCount,
          failCount,
          `${provider}で配信完了（成功 ${successCount}／失敗 ${failCount}）`,
          finishedAt,
        ],
      ])
  }
}

/**
 * 「読者リスト」で選択中の読者の「次ステップ」を自分宛に1通テスト送信する
 */
function testSendSelectedReaderStep() {
  const ui = SpreadsheetApp.getUi()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const readersSheet = ss.getSheetByName(SHEET_READERS)
  const stepsSheet = ss.getSheetByName(SHEET_STEPS)

  if (!readersSheet || !stepsSheet) {
    ui.alert("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    return
  }
  if (ss.getActiveSheet().getName() !== SHEET_READERS) {
    ui.alert(`「${SHEET_READERS}」シートの2行目以降を選択してから実行してください。`)
    return
  }

  const range = readersSheet.getActiveRange()
  if (!range || range.getRow() <= 1) {
    ui.alert("テスト対象にしたい読者の行（2行目以降）を選択してから実行してください。")
    return
  }

  const row = readersSheet.getRange(range.getRow(), 1, 1, 12).getValues()[0]
  const scenarioName = String(row[4] || "").trim()
  const sentStepNo = Number(row[7] || 0)
  const scenarioMap = loadStepScenarios_(stepsSheet)
  const steps = scenarioMap[scenarioName] || []
  const nextStep = steps.find((s) => s.stepNo > sentStepNo)

  if (!nextStep) {
    ui.alert(`シナリオ「${scenarioName}」に未送信の次ステップがありません。`)
    return
  }

  const props = PropertiesService.getScriptProperties()
  const testEmail = (
    props.getProperty("TEST_RECIPIENT_EMAIL") || Session.getActiveUser().getEmail()
  ).trim()

  if (!testEmail) {
    ui.alert(
      "テスト送信先を取得できませんでした。スクリプトプロパティに TEST_RECIPIENT_EMAIL を設定してください。",
    )
    return
  }

  const provider = resolveProvider_(nextStep.providerPref)
  const confirm = ui.alert(
    "ステップメール・テスト送信の確認",
    `シナリオ「${scenarioName}」の ${nextStep.stepNo}通目を「${testEmail}」宛にテスト送信します（方式：${provider}）。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (confirm !== ui.Button.YES) return

  const vars = {
    name: String(row[1] || "テスト太郎").trim(),
    company: String(row[2] || "株式会社テスト").trim(),
    email: testEmail,
    scenario: scenarioName,
    step: String(nextStep.stepNo),
  }
  const subject = "[テスト送信] " + renderTemplate_(nextStep.subject, vars)
  const body = renderTemplate_(nextStep.body, vars)

  try {
    const msgId = sendEmail_(provider, testEmail, subject, body)
    ui.alert(`テスト送信が完了しました。\n宛先：${testEmail}\n方式：${provider}\nID：${msgId}`)
  } catch (err) {
    ui.alert(`テスト送信エラー：\n${err && err.message ? err.message : String(err)}`)
  }
}

/* ==========================================================================
 * シナリオ読み込み・日時判定・送信プロバイダ共通処理
 * ========================================================================== */

function loadStepScenarios_(sheet) {
  const lastRow = sheet.getLastRow()
  if (lastRow <= 1) return {}
  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues()
  const map = {}

  for (let i = 0; i < values.length; i++) {
    const row = values[i]
    const scenarioName = String(row[0] || "").trim()
    const stepNo = Number(row[1])
    const daysAfter = Number(row[2])
    const sendTime = formatSendTime_(row[3])
    const subject = String(row[4] || "").trim()
    const body = String(row[5] || "").trim()
    const providerPref = String(row[6] || "AUTO").trim()
    const enabled = String(row[7] || "ON")
      .trim()
      .toUpperCase()

    if (!scenarioName || Number.isNaN(stepNo) || Number.isNaN(daysAfter)) continue
    if (enabled === "OFF" || enabled === "FALSE" || enabled === "無効") continue
    if (!subject || !body) continue

    if (!map[scenarioName]) map[scenarioName] = []
    map[scenarioName].push({
      stepNo: stepNo,
      daysAfter: daysAfter,
      sendTime: sendTime,
      subject: subject,
      body: body,
      providerPref: providerPref,
    })
  }

  Object.keys(map).forEach((k) => {
    map[k].sort((a, b) => a.stepNo - b.stepNo)
  })
  return map
}

function formatSendTime_(cellValue) {
  if (cellValue instanceof Date && !Number.isNaN(cellValue.getTime())) {
    return Utilities.formatDate(cellValue, Session.getScriptTimeZone(), "HH:mm")
  }
  const str = String(cellValue || "09:00").trim()
  return /^\d{1,2}:\d{2}$/.test(str) ? str : "09:00"
}

function parseDateOnly_(cellValue) {
  if (cellValue instanceof Date && !Number.isNaN(cellValue.getTime())) {
    return new Date(cellValue.getFullYear(), cellValue.getMonth(), cellValue.getDate())
  }
  const str = String(cellValue || "").trim()
  if (!str) return null
  const normalized = str.replace(/\//g, "-")
  const parts = normalized.split("T")[0].split(" ")[0].split("-")
  if (parts.length !== 3) return null
  const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]))
  return Number.isNaN(d.getTime()) ? null : d
}

function computeStepDueDate_(registeredDate, daysAfter, sendTimeStr) {
  const parts = String(sendTimeStr || "09:00").split(":")
  const hh = Number(parts[0] || 9)
  const mm = Number(parts[1] || 0)
  return new Date(
    registeredDate.getFullYear(),
    registeredDate.getMonth(),
    registeredDate.getDate() + daysAfter,
    hh,
    mm,
    0,
    0,
  )
}

function deduplicateByEmail_(readers) {
  const seen = {}
  return readers.filter((r) => {
    if (seen[r.email]) return false
    seen[r.email] = true
    return true
  })
}

function resolveProvider_(rowProvider) {
  const pref = String(rowProvider || "")
    .trim()
    .toUpperCase()
  if (pref === "RESEND") return "RESEND"
  if (pref === "GMAIL") return "GMAIL"

  const props = PropertiesService.getScriptProperties()
  const propProvider = String(props.getProperty("DELIVERY_PROVIDER") || "AUTO")
    .trim()
    .toUpperCase()
  if (propProvider === "RESEND") return "RESEND"
  if (propProvider === "GMAIL") return "GMAIL"

  const hasResend =
    Boolean(props.getProperty("RESEND_API_KEY")) && Boolean(props.getProperty("RESEND_FROM"))
  return hasResend ? "RESEND" : "GMAIL"
}

function sendEmail_(provider, to, subject, body) {
  if (provider === "RESEND") {
    return sendViaResend_(to, subject, body)
  }
  return sendViaGmail_(to, subject, body)
}

function sendViaGmail_(to, subject, body) {
  const props = PropertiesService.getScriptProperties()
  const senderName = String(props.getProperty("GMAIL_SENDER_NAME") || "").trim()
  const replyTo = String(props.getProperty("GMAIL_REPLY_TO") || "").trim()

  const options = {}
  if (senderName) options.name = senderName
  if (replyTo) options.replyTo = replyTo

  GmailApp.sendEmail(to, subject, body, options)
  return "gmail-ok"
}

function sendViaResend_(to, subject, body) {
  const props = PropertiesService.getScriptProperties()
  const apiKey = String(props.getProperty("RESEND_API_KEY") || "").trim()
  const fromAddress = String(props.getProperty("RESEND_FROM") || "").trim()
  const replyTo = String(props.getProperty("GMAIL_REPLY_TO") || "").trim()

  if (!apiKey || !fromAddress) {
    throw new Error(
      "Resend API設定が不足しています。スクリプトプロパティに RESEND_API_KEY と RESEND_FROM を設定してください。",
    )
  }

  const payload = {
    from: fromAddress,
    to: [to],
    subject: subject,
    text: body,
  }
  if (replyTo) {
    payload.reply_to = replyTo
  }

  const response = UrlFetchApp.fetch("https://api.resend.com/emails", {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: `Bearer ${apiKey}`,
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  })

  const code = response.getResponseCode()
  const text = response.getContentText()
  if (code < 200 || code >= 300) {
    throw new Error(`Resend APIエラー (HTTP ${code}): ${text}`)
  }

  const json = JSON.parse(text)
  return json && json.id ? String(json.id) : "resend-ok"
}

function renderTemplate_(template, vars) {
  return String(template || "")
    .replace(/\{\{\s*name\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*氏名\s*\}\}/g, vars.name || "")
    .replace(/\{\{\s*company\s*\}\}/g, vars.company || "")
    .replace(/\{\{\s*会社名\s*\}\}/g, vars.company || "")
    .replace(/\{\{\s*email\s*\}\}/g, vars.email || "")
    .replace(/\{\{\s*scenario\s*\}\}/g, vars.scenario || "")
    .replace(/\{\{\s*シナリオ\s*\}\}/g, vars.scenario || "")
    .replace(/\{\{\s*step\s*\}\}/g, vars.step || "")
    .replace(/\{\{\s*通目\s*\}\}/g, vars.step || "")
}

function parseScheduledDate_(cellValue) {
  if (cellValue instanceof Date && !Number.isNaN(cellValue.getTime())) {
    return cellValue
  }
  const str = String(cellValue || "").trim()
  if (!str) return null
  const normalized = str.replace(/\//g, "-").replace(" ", "T")
  const d = new Date(normalized)
  return Number.isNaN(d.getTime()) ? null : d
}

function styleHeaderRow_(sheet, headers, bgColor) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
  sheet
    .getRange(1, 1, 1, headers.length)
    .setFontWeight("bold")
    .setBackground(bgColor)
    .setFontColor("#ffffff")
  sheet.setFrozenRows(1)
}

function setColumnWidths_(sheet, widths) {
  widths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w))
}
