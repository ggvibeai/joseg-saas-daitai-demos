/**
 * エルメ（L Message）代替：Googleスプレッドシート＋GAS LINE配信シナリオ＆タグ分類・自動応答スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付け、
 * スクリプトプロパティに LINE_CHANNEL_ACCESS_TOKEN を設定してWebアプリ公開すると、
 * LINE Messaging API の公式Webhookを受け取り以下を自動実行します。
 *
 * 主な機能（外部ライブラリ不要）：
 * 1. 友だち追加（follow）時のプロフィール取得・リード台帳自動記録・初期シナリオ割当・あいさつ返信
 * 2. キーワード自動応答＋属性タグ自動付与＋適用シナリオ自動切替
 * 3. 簡易診断分岐（「診断」送信 → 1〜3の選択で属性タグ分類＆該当シナリオへ自動切替）
 * 4. 5分おきトリガーによるシナリオ別ステップ配信（Push Message API・{{name}}差し込み対応）
 * 5. 配信・Webhookログの自動記録
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_FRIENDS = "友だち・リード台帳"
const SHEET_SCENARIOS = "配信シナリオ設定"
const SHEET_RULES = "自動応答・タグ分類ルール"
const SHEET_LOGS = "配信・Webhookログ"

const STATUS_NEW = "新規"
const STATUS_STEP_ACTIVE = "ステップ配信中"
const STATUS_STEP_DONE = "配信完了"
const STATUS_STOPPED = "停止"

const DEFAULT_SCENARIO_NAME = "初回登録7日間ステップ"
const DIAGNOSIS_KEYWORD = "診断"

const LINE_REPLY_ENDPOINT = "https://api.line.me/v2/bot/message/reply"
const LINE_PUSH_ENDPOINT = "https://api.line.me/v2/bot/message/push"
const LINE_PROFILE_ENDPOINT = "https://api.line.me/v2/bot/profile/"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("LINE配信シナリオ（エルメ代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 今すぐシナリオ配信チェックを実行", "runScenarioDelivery")
    .addItem("3. 選択中の友だちへテスト送信（Push）", "testPushSelectedFriend")
    .addSeparator()
    .addItem("4. シナリオ配信トリガーを登録（5分おき）", "installTrigger5Min")
    .addItem("5. 定期トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * Webアプリ疎通確認用（ブラウザでデプロイURLを開いたときの応答）
 */
function doGet() {
  return ContentService.createTextOutput(
    "LINE Webhook GAS (L Message代替) is running.",
  ).setMimeType(ContentService.MimeType.TEXT)
}

/**
 * 管理用4シートを作成し、ヘッダーとサンプルデータをセットアップ
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 友だち・リード台帳
  let friendsSheet = ss.getSheetByName(SHEET_FRIENDS)
  if (!friendsSheet) {
    friendsSheet = ss.insertSheet(SHEET_FRIENDS)
  }
  const friendHeaders = [
    "LINEユーザーID",
    "表示名",
    "本名・会社名",
    "流入経路",
    "付与タグ",
    "適用シナリオ",
    "現在ステップ",
    "ステータス",
    "次回配信予定日時",
    "診断状態",
    "メモ",
    "更新日時",
  ]
  styleHeaderRow_(friendsSheet, friendHeaders, "#0f766e")
  friendsSheet.setColumnWidth(1, 240)
  friendsSheet.setColumnWidth(2, 160)
  friendsSheet.setColumnWidth(3, 180)
  friendsSheet.setColumnWidth(4, 130)
  friendsSheet.setColumnWidth(5, 200)
  friendsSheet.setColumnWidth(6, 190)
  friendsSheet.setColumnWidth(7, 100)
  friendsSheet.setColumnWidth(8, 130)
  friendsSheet.setColumnWidth(9, 160)
  friendsSheet.setColumnWidth(10, 110)
  friendsSheet.setColumnWidth(11, 240)
  friendsSheet.setColumnWidth(12, 150)

  // 2. 配信シナリオ設定
  let scenarioSheet = ss.getSheetByName(SHEET_SCENARIOS)
  if (!scenarioSheet) {
    scenarioSheet = ss.insertSheet(SHEET_SCENARIOS)
  }
  const scenarioHeaders = [
    "シナリオ名",
    "ステップ番号",
    "配信タイミング（開始後日数）",
    "対象タグ（空欄は全対象）",
    "配信本文（{{name}}差し込み可）",
    "有効（TRUE/FALSE）",
    "メモ",
  ]
  styleHeaderRow_(scenarioSheet, scenarioHeaders, "#0f766e")
  if (scenarioSheet.getLastRow() === 1) {
    scenarioSheet.getRange(2, 1, 5, 7).setValues([
      [
        DEFAULT_SCENARIO_NAME,
        1,
        1,
        "",
        "{{name}}さん、ご登録ありがとうございます！\nまずは導入事例と活用ポイントをまとめましたのでご覧ください。",
        true,
        "登録1日目に配信",
      ],
      [
        DEFAULT_SCENARIO_NAME,
        2,
        3,
        "",
        "{{name}}さん、3日目のお届けです！\n「診断」と送ると、自社に合う運用タイプを30秒でチェックできます。",
        true,
        "登録3日目に配信",
      ],
      [
        DEFAULT_SCENARIO_NAME,
        3,
        7,
        "",
        "{{name}}さん、個別相談のご案内です。\nご希望の方は「相談」と返信してください。",
        true,
        "登録7日目に配信",
      ],
      [
        "セミナー参加者フォロー",
        1,
        1,
        "セミナー参加",
        "{{name}}さん、セミナーご参加ありがとうございました！\n特典資料と録画リンクをお送りします。",
        true,
        "セミナー参加タグ向け・1日目",
      ],
      [
        "セミナー参加者フォロー",
        2,
        3,
        "セミナー参加",
        "{{name}}さん、実践してみてつまずいた点はございませんか？\n個別相談は「相談」と返信いただければ候補日時をお送りします。",
        true,
        "セミナー参加タグ向け・3日目",
      ],
    ])
  }
  scenarioSheet.setColumnWidth(1, 200)
  scenarioSheet.setColumnWidth(2, 100)
  scenarioSheet.setColumnWidth(3, 180)
  scenarioSheet.setColumnWidth(4, 170)
  scenarioSheet.setColumnWidth(5, 380)
  scenarioSheet.setColumnWidth(6, 110)
  scenarioSheet.setColumnWidth(7, 220)

  // 3. 自動応答・タグ分類ルール
  let rulesSheet = ss.getSheetByName(SHEET_RULES)
  if (!rulesSheet) {
    rulesSheet = ss.insertSheet(SHEET_RULES)
  }
  const ruleHeaders = [
    "種別（あいさつ / キーワード）",
    "トリガーキーワード",
    "返信メッセージ（{{name}}差し込み可）",
    "自動付与タグ",
    "適用シナリオ切替（空欄は維持）",
    "有効（TRUE/FALSE）",
  ]
  styleHeaderRow_(rulesSheet, ruleHeaders, "#0f766e")
  if (rulesSheet.getLastRow() === 1) {
    rulesSheet.getRange(2, 1, 3, 6).setValues([
      [
        "あいさつ",
        "",
        "{{name}}さん、友だち追加ありがとうございます！\n「診断」と送るとおすすめコースを案内します。個別相談は「相談」と返信してください。",
        "新規登録",
        DEFAULT_SCENARIO_NAME,
        true,
      ],
      [
        "キーワード",
        "セミナー",
        "{{name}}さん、セミナー特典のお受け取りありがとうございます！\n専用フォローシナリオへ切り替えました。",
        "セミナー参加",
        "セミナー参加者フォロー",
        true,
      ],
      [
        "キーワード",
        "相談",
        "{{name}}さん、個別相談のご希望ありがとうございます！\nご都合のよい日時候補を2〜3つ返信してください。",
        "個別相談希望",
        "",
        true,
      ],
    ])
  }
  rulesSheet.setColumnWidth(1, 180)
  rulesSheet.setColumnWidth(2, 150)
  rulesSheet.setColumnWidth(3, 380)
  rulesSheet.setColumnWidth(4, 150)
  rulesSheet.setColumnWidth(5, 200)
  rulesSheet.setColumnWidth(6, 110)

  // 4. 配信・Webhookログ
  let logsSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["日時", "種別", "LINEユーザーID", "結果", "詳細"]
  styleHeaderRow_(logsSheet, logHeaders, "#334155")
  logsSheet.setColumnWidth(1, 160)
  logsSheet.setColumnWidth(2, 140)
  logsSheet.setColumnWidth(3, 240)
  logsSheet.setColumnWidth(4, 100)
  logsSheet.setColumnWidth(5, 420)

  SpreadsheetApp.getUi().alert(
    "管理シート一式を作成しました。\n\n" +
      "次は Apps Script の「プロジェクトの設定 → スクリプト プロパティ」に\n" +
      "LINE_CHANNEL_ACCESS_TOKEN を登録し、Webアプリとしてデプロイしてください。",
  )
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

/**
 * LINE Messaging API からの Webhook を受け取るエンドポイント
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput("OK")
    }
    const payload = JSON.parse(e.postData.contents)
    const events = payload.events || []

    for (let i = 0; i < events.length; i++) {
      handleLineEvent_(events[i])
    }
  } catch (err) {
    appendLog_("Webhookエラー", "", "ERROR", err && err.message ? err.message : String(err))
  }
  return ContentService.createTextOutput("OK")
}

/**
 * 個別のLINEイベントを処理
 */
function handleLineEvent_(event) {
  const userId = event && event.source && event.source.userId ? String(event.source.userId) : ""
  if (!userId) return

  if (event.type === "follow") {
    handleFollowEvent_(userId, event.replyToken)
    return
  }

  if (event.type === "unfollow") {
    updateFriendStatus_(userId, STATUS_STOPPED)
    appendLog_("unfollow", userId, "OK", "ステータスを停止へ更新")
    return
  }

  if (event.type === "message" && event.message && event.message.type === "text") {
    const text = String(event.message.text || "").trim()
    handleTextMessage_(userId, text, event.replyToken)
  }
}

/**
 * 友だち追加（follow）時の処理：プロフィール取得 → リード台帳記録 → 初期シナリオ開始 → あいさつ返信
 */
function handleFollowEvent_(userId, replyToken) {
  const displayName = fetchLineDisplayName_(userId) || "友だち"
  const rules = loadRules_()
  const greetRule = rules.find((r) => r.type === "あいさつ" && r.enabled)

  const initialTag = greetRule && greetRule.addTag ? greetRule.addTag : "新規登録"
  const scenarioName =
    greetRule && greetRule.switchScenario ? greetRule.switchScenario : DEFAULT_SCENARIO_NAME

  const scenarios = loadScenarios_()
  const firstStep = getNextScenarioStep_(scenarios, scenarioName, 0, [initialTag])
  const nextSendAt = firstStep ? addDays_(new Date(), firstStep.delayDays) : null

  upsertFriend_(userId, {
    displayName: displayName,
    source: "LINE公式追加",
    addTags: [initialTag],
    scenarioName: scenarioName,
    currentStep: 0,
    status: firstStep ? STATUS_STEP_ACTIVE : STATUS_NEW,
    nextSendAt: nextSendAt,
  })

  if (greetRule && greetRule.body && replyToken) {
    replyLineMessage_(replyToken, renderTemplate_(greetRule.body, displayName))
    appendLog_("follow", userId, "OK", `あいさつ送信＋シナリオ開始（${scenarioName}）`)
  } else {
    appendLog_("follow", userId, "OK", `リード台帳登録（${displayName}）`)
  }
}

/**
 * テキストメッセージ受信時の処理：簡易診断（タグ分類＆シナリオ切替）→ キーワード自動応答
 */
function handleTextMessage_(userId, text, replyToken) {
  const friend = ensureFriendRecord_(userId)
  const displayName = friend.displayName || "友だち"

  // 1. 簡易診断（属性分類＆シナリオ分岐）
  if (text === DIAGNOSIS_KEYWORD) {
    setDiagnosisState_(friend.rowNumber, "回答待ち")
    const prompt =
      `${displayName}さん、興味・目的別の簡易診断です！\n` +
      "いま一番近い番号（1〜3）を1文字だけ返信してください。\n\n" +
      "1：まずは基本ノウハウ・事例を知りたい\n" +
      "2：セミナーや体験会に参加したい\n" +
      "3：具体的な導入・個別相談をしたい"
    replyLineMessage_(replyToken, prompt)
    appendLog_("簡易診断", userId, "OK", "質問送信")
    return
  }

  if (friend.diagState === "回答待ち" && /^[1-3]$/.test(text)) {
    const branch = resolveDiagnosisBranch_(text)
    const updatedTags = addTagsToFriend_(friend.rowNumber, friend.tags, branch.tags)
    setDiagnosisState_(friend.rowNumber, "完了")

    if (branch.scenarioName) {
      switchFriendScenario_(friend.rowNumber, branch.scenarioName, updatedTags)
    }

    const replyText =
      `${displayName}さん、ご回答ありがとうございます！\n\n` +
      `【分類結果】${branch.label}\n` +
      `付与タグ：${branch.tags.join(" / ")}\n\n` +
      `${branch.message}`
    replyLineMessage_(replyToken, replyText)
    appendLog_("簡易診断", userId, "OK", `選択=${text} / タグ=${branch.tags.join(",")}`)
    return
  }

  // 2. キーワード自動応答＋タグ付与＋シナリオ切替
  const rules = loadRules_()
  const matched = rules.find(
    (r) => r.type === "キーワード" && r.enabled && r.keyword && text.indexOf(r.keyword) !== -1,
  )
  if (matched) {
    let updatedTags = friend.tags
    if (matched.addTag) {
      updatedTags = addTagsToFriend_(friend.rowNumber, friend.tags, [matched.addTag])
    }
    if (matched.switchScenario) {
      switchFriendScenario_(friend.rowNumber, matched.switchScenario, updatedTags)
    }
    if (matched.body && replyToken) {
      replyLineMessage_(replyToken, renderTemplate_(matched.body, displayName))
    }
    appendLog_("キーワード応答", userId, "OK", `一致: ${matched.keyword}`)
  }
}

function resolveDiagnosisBranch_(choice) {
  if (choice === "2") {
    return {
      label: "セミナー・体験会コース",
      tags: ["診断完了", "セミナー参加"],
      scenarioName: "セミナー参加者フォロー",
      message:
        "最新のセミナー日程と特典資料を順次お届けします。参加希望の場合は「セミナー」と返信してください。",
    }
  }
  if (choice === "3") {
    return {
      label: "個別相談・短期導入コース",
      tags: ["診断完了", "個別相談希望"],
      scenarioName: "",
      message:
        "個別相談をご希望ですね！ご都合のよい日時候補を2〜3つ返信いただければ担当よりご案内します。",
    }
  }
  return {
    label: "基本ノウハウ・事例コース",
    tags: ["診断完了", "情報収集"],
    scenarioName: DEFAULT_SCENARIO_NAME,
    message: "初回登録7日間ステップで、現場の活用事例とコスト見直しの手順を順番にお届けします！",
  }
}

/**
 * 5分おきトリガーで実行するシナリオ別ステップ配信（Push Message API）
 */
function runScenarioDelivery() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(30000)) {
    Logger.log("別のシナリオ配信ジョブが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(SHEET_FRIENDS)
    if (!sheet || sheet.getLastRow() <= 1) return

    const scenarios = loadScenarios_()
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 12).getValues()
    const now = new Date()

    for (let i = 0; i < values.length; i++) {
      const rowNumber = i + 2
      const row = values[i]
      const userId = String(row[0] || "").trim()
      const displayName = String(row[1] || "友だち").trim()
      const tags = splitTags_(row[4])
      const scenarioName = String(row[5] || "").trim()
      const currentStep = Number(row[6] || 0)
      const status = String(row[7] || "").trim()
      const nextSendAt = parseDate_(row[8])

      if (!userId || !scenarioName || status !== STATUS_STEP_ACTIVE) continue
      if (!nextSendAt || nextSendAt.getTime() > now.getTime()) continue

      const stepRule = getNextScenarioStep_(scenarios, scenarioName, currentStep, tags)
      if (!stepRule) {
        sheet.getRange(rowNumber, 8).setValue(STATUS_STEP_DONE)
        sheet.getRange(rowNumber, 9).setValue("")
        sheet.getRange(rowNumber, 12).setValue(formatDateTime_(now))
        continue
      }

      try {
        pushLineMessage_(userId, renderTemplate_(stepRule.body, displayName))

        const followingStep = getNextScenarioStep_(scenarios, scenarioName, stepRule.stepNo, tags)
        sheet.getRange(rowNumber, 7).setValue(stepRule.stepNo)
        sheet.getRange(rowNumber, 12).setValue(formatDateTime_(now))

        if (followingStep) {
          const diffDays = Math.max(1, followingStep.delayDays - stepRule.delayDays)
          sheet.getRange(rowNumber, 9).setValue(formatDateTime_(addDays_(now, diffDays)))
        } else {
          sheet.getRange(rowNumber, 8).setValue(STATUS_STEP_DONE)
          sheet.getRange(rowNumber, 9).setValue("")
        }

        appendLog_(
          "シナリオ配信",
          userId,
          "OK",
          `${scenarioName} / Step ${stepRule.stepNo} 送信成功`,
        )
      } catch (err) {
        const msg = err && err.message ? err.message : String(err)
        appendLog_("シナリオ配信", userId, "ERROR", msg.slice(0, 400))
      }
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * 選択中の友だち1名へテストPush送信
 */
function testPushSelectedFriend() {
  const ui = SpreadsheetApp.getUi()
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  if (!sheet) {
    ui.alert(`シート「${SHEET_FRIENDS}」が見つかりません。`)
    return
  }

  const activeRange = sheet.getActiveRange()
  if (!activeRange || activeRange.getRow() <= 1) {
    ui.alert("テスト送信したい友だち行（2行目以降）を選択してから実行してください。")
    return
  }

  const rowNumber = activeRange.getRow()
  const row = sheet.getRange(rowNumber, 1, 1, 2).getValues()[0]
  const userId = String(row[0] || "").trim()
  const displayName = String(row[1] || "友だち").trim()
  if (!userId) {
    ui.alert("A列の LINEユーザーID が空のため送信できません。")
    return
  }

  const confirm = ui.alert(
    "テストPush送信の確認",
    `${displayName}（${userId}）へテストメッセージを1通送信します。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (confirm !== ui.Button.YES) return

  pushLineMessage_(
    userId,
    `${displayName}さん、Googleスプレッドシート＋GAS（エルメ代替）からのテスト送信です。`,
  )
  appendLog_("テストPush", userId, "OK", "手動テスト送信成功")
  ui.alert("テスト送信が完了しました。LINE側で受信を確認してください。")
}

/**
 * 5分おきのシナリオ配信トリガーを登録
 */
function installTrigger5Min() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runScenarioDelivery").timeBased().everyMinutes(5).create()
  SpreadsheetApp.getUi().alert("5分おきのシナリオ配信トリガーを登録しました。")
}

/**
 * 登録済みトリガーをすべて解除
 */
function removeAllTriggers() {
  removeAllTriggers_(true)
}

function removeAllTriggers_(showAlert) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "runScenarioDelivery") {
      ScriptApp.deleteTrigger(t)
      count++
    }
  })
  if (showAlert) {
    SpreadsheetApp.getUi().alert(`定期トリガーを ${count} 件解除しました。`)
  }
}

/* ==========================================================================
 * LINE Messaging API 通信ヘルパー
 * 必要なスクリプトプロパティ：
 *   LINE_CHANNEL_ACCESS_TOKEN
 * ========================================================================== */

function getLineAccessToken_() {
  const token = PropertiesService.getScriptProperties().getProperty("LINE_CHANNEL_ACCESS_TOKEN")
  if (!token) {
    throw new Error("スクリプトプロパティに LINE_CHANNEL_ACCESS_TOKEN が設定されていません。")
  }
  return token
}

function replyLineMessage_(replyToken, text) {
  if (!replyToken || !text) return
  const token = getLineAccessToken_()
  const res = UrlFetchApp.fetch(LINE_REPLY_ENDPOINT, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: `Bearer ${token}` },
    payload: JSON.stringify({
      replyToken: replyToken,
      messages: [{ type: "text", text: String(text).slice(0, 5000) }],
    }),
    muteHttpExceptions: true,
  })
  const code = res.getResponseCode()
  if (code < 200 || code >= 300) {
    throw new Error(`LINE Reply APIエラー (HTTP ${code}): ${res.getContentText()}`)
  }
}

function pushLineMessage_(userId, text) {
  const token = getLineAccessToken_()
  const res = UrlFetchApp.fetch(LINE_PUSH_ENDPOINT, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: `Bearer ${token}` },
    payload: JSON.stringify({
      to: userId,
      messages: [{ type: "text", text: String(text).slice(0, 5000) }],
    }),
    muteHttpExceptions: true,
  })
  const code = res.getResponseCode()
  if (code < 200 || code >= 300) {
    throw new Error(`LINE Push APIエラー (HTTP ${code}): ${res.getContentText()}`)
  }
}

function fetchLineDisplayName_(userId) {
  try {
    const token = getLineAccessToken_()
    const res = UrlFetchApp.fetch(LINE_PROFILE_ENDPOINT + encodeURIComponent(userId), {
      method: "get",
      headers: { Authorization: `Bearer ${token}` },
      muteHttpExceptions: true,
    })
    if (res.getResponseCode() !== 200) return ""
    const json = JSON.parse(res.getContentText())
    return json && json.displayName ? String(json.displayName) : ""
  } catch (_) {
    return ""
  }
}

/* ==========================================================================
 * スプレッドシート読み書きヘルパー
 * ========================================================================== */

function loadScenarios_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SCENARIOS)
  if (!sheet || sheet.getLastRow() <= 1) return []
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues()
  return rows.map((r) => ({
    scenarioName: String(r[0] || "").trim(),
    stepNo: Number(r[1] || 0),
    delayDays: Number(r[2] || 1),
    targetTag: String(r[3] || "").trim(),
    body: String(r[4] || "").trim(),
    enabled: r[5] === true || String(r[5]).toUpperCase() === "TRUE",
  }))
}

function loadRules_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RULES)
  if (!sheet || sheet.getLastRow() <= 1) return []
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues()
  return rows.map((r) => ({
    type: String(r[0] || "").trim(),
    keyword: String(r[1] || "").trim(),
    body: String(r[2] || "").trim(),
    addTag: String(r[3] || "").trim(),
    switchScenario: String(r[4] || "").trim(),
    enabled: r[5] === true || String(r[5]).toUpperCase() === "TRUE",
  }))
}

function getNextScenarioStep_(scenarios, scenarioName, currentStepNo, friendTags) {
  const candidates = scenarios
    .filter((s) => {
      if (!s.enabled || s.scenarioName !== scenarioName) return false
      if (s.stepNo <= currentStepNo) return false
      if (s.targetTag && friendTags.indexOf(s.targetTag) === -1) return false
      return true
    })
    .sort((a, b) => a.stepNo - b.stepNo)
  return candidates.length > 0 ? candidates[0] : null
}

function findFriendRow_(sheet, userId) {
  const lastRow = sheet.getLastRow()
  if (lastRow <= 1) return -1
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues()
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || "").trim() === userId) {
      return i + 2
    }
  }
  return -1
}

function ensureFriendRecord_(userId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  let rowNumber = findFriendRow_(sheet, userId)
  if (rowNumber === -1) {
    const name = fetchLineDisplayName_(userId) || "友だち"
    rowNumber = upsertFriend_(userId, {
      displayName: name,
      source: "メッセージ受信",
      addTags: ["新規登録"],
      scenarioName: DEFAULT_SCENARIO_NAME,
      currentStep: 0,
      status: STATUS_NEW,
      nextSendAt: null,
    })
  }
  const row = sheet.getRange(rowNumber, 1, 1, 12).getValues()[0]
  return {
    rowNumber: rowNumber,
    userId: String(row[0] || ""),
    displayName: String(row[1] || "友だち"),
    tags: splitTags_(row[4]),
    scenarioName: String(row[5] || ""),
    status: String(row[7] || ""),
    diagState: String(row[9] || ""),
  }
}

function upsertFriend_(userId, data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  const existingRow = findFriendRow_(sheet, userId)
  const nowStr = formatDateTime_(new Date())

  if (existingRow === -1) {
    sheet.appendRow([
      userId,
      data.displayName || "友だち",
      "",
      data.source || "LINE公式追加",
      (data.addTags || []).join(" / "),
      data.scenarioName || "",
      data.currentStep || 0,
      data.status || STATUS_STEP_ACTIVE,
      data.nextSendAt ? formatDateTime_(data.nextSendAt) : "",
      "",
      "",
      nowStr,
    ])
    return sheet.getLastRow()
  }

  const currentTags = splitTags_(sheet.getRange(existingRow, 5).getValue())
  const merged = mergeTags_(currentTags, data.addTags || [])
  sheet.getRange(existingRow, 2).setValue(data.displayName || "友だち")
  sheet.getRange(existingRow, 5).setValue(merged.join(" / "))
  if (data.scenarioName) sheet.getRange(existingRow, 6).setValue(data.scenarioName)
  sheet.getRange(existingRow, 8).setValue(data.status || STATUS_STEP_ACTIVE)
  if (data.nextSendAt) sheet.getRange(existingRow, 9).setValue(formatDateTime_(data.nextSendAt))
  sheet.getRange(existingRow, 12).setValue(nowStr)
  return existingRow
}

function switchFriendScenario_(rowNumber, scenarioName, friendTags) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  const scenarios = loadScenarios_()
  const firstStep = getNextScenarioStep_(scenarios, scenarioName, 0, friendTags)
  const now = new Date()

  sheet.getRange(rowNumber, 6).setValue(scenarioName)
  sheet.getRange(rowNumber, 7).setValue(0)
  if (firstStep) {
    sheet.getRange(rowNumber, 8).setValue(STATUS_STEP_ACTIVE)
    sheet.getRange(rowNumber, 9).setValue(formatDateTime_(addDays_(now, firstStep.delayDays)))
  } else {
    sheet.getRange(rowNumber, 8).setValue(STATUS_NEW)
    sheet.getRange(rowNumber, 9).setValue("")
  }
  sheet.getRange(rowNumber, 12).setValue(formatDateTime_(now))
}

function updateFriendStatus_(userId, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  if (!sheet) return
  const rowNumber = findFriendRow_(sheet, userId)
  if (rowNumber !== -1) {
    sheet.getRange(rowNumber, 8).setValue(status)
    sheet.getRange(rowNumber, 12).setValue(formatDateTime_(new Date()))
  }
}

function setDiagnosisState_(rowNumber, state) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  sheet.getRange(rowNumber, 10).setValue(state)
  sheet.getRange(rowNumber, 12).setValue(formatDateTime_(new Date()))
}

function addTagsToFriend_(rowNumber, currentTags, newTags) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  const merged = mergeTags_(currentTags, newTags)
  sheet.getRange(rowNumber, 5).setValue(merged.join(" / "))
  sheet.getRange(rowNumber, 12).setValue(formatDateTime_(new Date()))
  return merged
}

function appendLog_(type, userId, result, detail) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOGS)
    if (!sheet) return
    sheet.appendRow([formatDateTime_(new Date()), type, userId, result, detail])
  } catch (_) {
    // ログ書き込み失敗時はメイン処理を止めない
  }
}

function renderTemplate_(template, displayName) {
  return String(template || "").replace(/\{\{name\}\}/g, displayName || "友だち")
}

function splitTags_(value) {
  return String(value || "")
    .split("/")
    .map((s) => s.trim())
    .filter(Boolean)
}

function mergeTags_(baseTags, addTags) {
  const set = {}
  const list = []
  baseTags.concat(addTags || []).forEach((tag) => {
    const t = String(tag || "").trim()
    if (t && !set[t]) {
      set[t] = true
      list.push(t)
    }
  })
  return list
}

function addDays_(date, days) {
  return new Date(date.getTime() + Number(days || 0) * 24 * 60 * 60 * 1000)
}

function parseDate_(val) {
  if (val instanceof Date && !Number.isNaN(val.getTime())) return val
  const str = String(val || "").trim()
  if (!str) return null
  const d = new Date(str.replace(/\//g, "-").replace(" ", "T"))
  return Number.isNaN(d.getTime()) ? null : d
}

function formatDateTime_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
}
