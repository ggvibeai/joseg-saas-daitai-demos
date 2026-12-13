/**
 * Lステップ代替：Googleスプレッドシート＋GAS LINE公式アカウント自動応答＆ステップ配信スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付け、
 * スクリプトプロパティに LINE_CHANNEL_ACCESS_TOKEN を設定してWebアプリ公開すると、
 * LINE Messaging API の公式Webhookを受け取り以下を自動実行します。
 *
 * 主な機能（外部ライブラリ不要）：
 * 1. 友だち追加（follow）時のプロフィール取得・台帳自動記録・あいさつ返信
 * 2. キーワード自動応答＋自動タグ付与
 * 3. 3問の簡易診断分岐（「診断」と送信 → 1〜3で回答 → 自動タグ判定＆結果案内）
 * 4. 5分おきトリガーによるステップ配信（Push Message API・{{name}}差し込み対応）
 * 5. 配信・Webhookログの自動記録
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_FRIENDS = "友だち・タグ台帳"
const SHEET_RULES = "ステップ文面・自動応答"
const SHEET_LOGS = "配信・Webhookログ"

const STATUS_ACTIVE = "配信中"
const STATUS_DONE = "ステップ完了"
const STATUS_BLOCKED = "ブロック/解除"

const LINE_REPLY_ENDPOINT = "https://api.line.me/v2/bot/message/reply"
const LINE_PUSH_ENDPOINT = "https://api.line.me/v2/bot/message/push"
const LINE_PROFILE_ENDPOINT = "https://api.line.me/v2/bot/profile/"

const DIAGNOSIS_KEYWORD = "診断"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("LINE自動応答（Lステップ代替）")
    .addItem("1. 管理シート一式を初期作成", "setupSheets")
    .addSeparator()
    .addItem("2. 今すぐステップ配信チェックを実行", "runStepDelivery")
    .addItem("3. 選択中の友だちへテスト送信（Push）", "testPushSelectedFriend")
    .addSeparator()
    .addItem("4. ステップ配信トリガーを登録（5分おき）", "installTrigger5Min")
    .addItem("5. 定期トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * Webアプリ疎通確認用（ブラウザでデプロイURLを開いたときの応答）
 */
function doGet() {
  return ContentService.createTextOutput(
    "LINE Webhook GAS (Lステップ代替) is running.",
  ).setMimeType(ContentService.MimeType.TEXT)
}

/**
 * 管理用3シートを作成し、ヘッダーとサンプルルールをセットアップ
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. 友だち・タグ台帳シート
  let friendsSheet = ss.getSheetByName(SHEET_FRIENDS)
  if (!friendsSheet) {
    friendsSheet = ss.insertSheet(SHEET_FRIENDS)
  }
  const friendHeaders = [
    "LINEユーザーID",
    "LINE表示名",
    "ステータス",
    "流入経路",
    "付与タグ",
    "診断ステップ",
    "診断回答ログ",
    "登録日時",
    "最終ステップ番号",
    "次回配信予定日時",
    "メモ",
  ]
  styleHeaderRow_(friendsSheet, friendHeaders, "#0f766e")
  friendsSheet.setColumnWidth(1, 240)
  friendsSheet.setColumnWidth(2, 160)
  friendsSheet.setColumnWidth(3, 120)
  friendsSheet.setColumnWidth(4, 130)
  friendsSheet.setColumnWidth(5, 200)
  friendsSheet.setColumnWidth(6, 110)
  friendsSheet.setColumnWidth(7, 160)
  friendsSheet.setColumnWidth(8, 150)
  friendsSheet.setColumnWidth(9, 120)
  friendsSheet.setColumnWidth(10, 160)
  friendsSheet.setColumnWidth(11, 240)

  // 2. ステップ文面・自動応答シート
  let rulesSheet = ss.getSheetByName(SHEET_RULES)
  if (!rulesSheet) {
    rulesSheet = ss.insertSheet(SHEET_RULES)
  }
  const ruleHeaders = [
    "種別（あいさつ / キーワード / ステップ）",
    "トリガー（キーワード または 登録後経過日数）",
    "ステップ番号",
    "対象タグ（空欄は全友だち対象）",
    "本文（{{name}}差し込み可）",
    "自動付与タグ",
    "有効（TRUE/FALSE）",
    "メモ",
  ]
  styleHeaderRow_(rulesSheet, ruleHeaders, "#0f766e")
  if (rulesSheet.getLastRow() === 1) {
    rulesSheet.getRange(2, 1, 6, 8).setValues([
      [
        "あいさつ",
        "",
        0,
        "",
        "{{name}}さん、友だち追加ありがとうございます！\n「診断」と送ると、3問の簡易診断でおすすめの案内をお届けします。",
        "新規友だち",
        true,
        "友だち追加（follow）時に自動返信",
      ],
      [
        "キーワード",
        "料金",
        0,
        "",
        "{{name}}さん、お問い合わせありがとうございます！\n最新の料金プランは公式サイトからご確認いただけます。",
        "料金興味",
        true,
        "「料金」を含むメッセージで自動応答＋タグ付与",
      ],
      [
        "キーワード",
        "予約",
        0,
        "",
        "{{name}}さん、ご予約希望ありがとうございます！\nご希望の日時候補を2〜3つ返信してください。",
        "予約検討",
        true,
        "「予約」を含むメッセージで自動応答＋タグ付与",
      ],
      [
        "ステップ",
        1,
        1,
        "",
        "{{name}}さん、ご登録から1日が経ちました！\nよくあるご質問と活用事例をまとめましたのでご覧ください。",
        "",
        true,
        "登録1日後に自動Push配信",
      ],
      [
        "ステップ",
        3,
        2,
        "新規友だち",
        "{{name}}さん、その後のご状況はいかがでしょうか？\n「診断」と送っていただくと、ぴったりのプランをご案内できます。",
        "",
        true,
        "登録3日後に自動Push配信",
      ],
      [
        "ステップ",
        7,
        3,
        "",
        "{{name}}さん、個別相談のご案内です！\nご希望の方は「予約」と返信してください。",
        "",
        true,
        "登録7日後に自動Push配信",
      ],
    ])
  }
  rulesSheet.setColumnWidth(1, 210)
  rulesSheet.setColumnWidth(2, 180)
  rulesSheet.setColumnWidth(3, 100)
  rulesSheet.setColumnWidth(4, 180)
  rulesSheet.setColumnWidth(5, 380)
  rulesSheet.setColumnWidth(6, 150)
  rulesSheet.setColumnWidth(7, 110)
  rulesSheet.setColumnWidth(8, 220)

  // 3. 配信・Webhookログシート
  let logsSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logsSheet) {
    logsSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = ["日時", "種別", "LINEユーザーID", "結果", "詳細"]
  styleHeaderRow_(logsSheet, logHeaders, "#334155")
  logsSheet.setColumnWidth(1, 160)
  logsSheet.setColumnWidth(2, 130)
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
    updateFriendStatus_(userId, STATUS_BLOCKED)
    appendLog_("unfollow", userId, "OK", "ブロック/解除を記録")
    return
  }

  if (event.type === "message" && event.message && event.message.type === "text") {
    const text = String(event.message.text || "").trim()
    handleTextMessage_(userId, text, event.replyToken)
  }
}

/**
 * 友だち追加（follow）時の処理：プロフィール取得 → 台帳記録 → あいさつ返信
 */
function handleFollowEvent_(userId, replyToken) {
  const profileName = fetchLineDisplayName_(userId) || "友だち"
  const rules = loadRules_()
  const greetRule = rules.find((r) => r.type === "あいさつ" && r.enabled)
  const initialTag = greetRule && greetRule.addTag ? greetRule.addTag : "新規友だち"

  const firstStep = getNextStepRule_(rules, 0, [initialTag])
  const nextSendAt = firstStep ? addDays_(new Date(), firstStep.delayDays) : null

  upsertFriend_(userId, {
    displayName: profileName,
    status: firstStep ? STATUS_ACTIVE : STATUS_DONE,
    source: "LINE公式追加",
    addTags: [initialTag],
    diagStep: "",
    diagAnswers: "",
    lastStepNo: 0,
    nextSendAt: nextSendAt,
  })

  if (greetRule && greetRule.body && replyToken) {
    const message = renderTemplate_(greetRule.body, profileName)
    replyLineMessage_(replyToken, message)
    appendLog_("follow", userId, "OK", `あいさつ送信（${profileName}）`)
  } else {
    appendLog_("follow", userId, "OK", `台帳登録のみ（${profileName}）`)
  }
}

/**
 * テキストメッセージ受信時の処理：簡易診断分岐 → キーワード応答
 */
function handleTextMessage_(userId, text, replyToken) {
  const friend = ensureFriendRecord_(userId)
  const displayName = friend.displayName || "友だち"

  // 1. 簡易診断の開始または進行
  if (text === DIAGNOSIS_KEYWORD) {
    updateDiagnosisState_(friend.rowNumber, "Q1", "")
    const q1 =
      `${displayName}さん、簡易診断を始めます！（全3問）\n\n` +
      "【Q1】一番知りたいテーマを番号で返信してください。\n" +
      "1：集客・新規獲得\n" +
      "2：リピート・顧客管理\n" +
      "3：業務の自動化・時短"
    replyLineMessage_(replyToken, q1)
    appendLog_("簡易診断", userId, "OK", "Q1送信")
    return
  }

  if (friend.diagStep === "Q1" && /^[1-3]$/.test(text)) {
    updateDiagnosisState_(friend.rowNumber, "Q2", `Q1=${text}`)
    const q2 =
      "ありがとうございます！続いて第2問です。\n\n" +
      "【Q2】現在の運用規模に近い番号を返信してください。\n" +
      "1：これから準備・個人運用\n" +
      "2：スタッフ数名〜小規模店舗\n" +
      "3：複数拠点・本格導入を検討"
    replyLineMessage_(replyToken, q2)
    appendLog_("簡易診断", userId, "OK", `Q1=${text} → Q2送信`)
    return
  }

  if (friend.diagStep === "Q2" && /^[1-3]$/.test(text)) {
    const answers = `${friend.diagAnswers}, Q2=${text}`
    updateDiagnosisState_(friend.rowNumber, "Q3", answers)
    const q3 =
      "最後の質問です！\n\n" +
      "【Q3】導入・改善したい時期を番号で返信してください。\n" +
      "1：今すぐ取り組みたい\n" +
      "2：1〜3か月以内\n" +
      "3：まずは情報収集"
    replyLineMessage_(replyToken, q3)
    appendLog_("簡易診断", userId, "OK", `Q2=${text} → Q3送信`)
    return
  }

  if (friend.diagStep === "Q3" && /^[1-3]$/.test(text)) {
    const finalAnswers = `${friend.diagAnswers}, Q3=${text}`
    const result = evaluateDiagnosis_(finalAnswers)
    addTagsToFriend_(friend.rowNumber, friend.tags, result.tags)
    updateDiagnosisState_(friend.rowNumber, "完了", finalAnswers)

    const resultMsg =
      `${displayName}さん、診断ありがとうございました！\n\n` +
      `【診断結果】${result.title}\n` +
      `付与タグ：${result.tags.join(" / ")}\n\n` +
      `${result.advice}`
    replyLineMessage_(replyToken, resultMsg)
    appendLog_("簡易診断", userId, "OK", `完了（${result.tags.join(" / ")}）`)
    return
  }

  // 2. キーワード自動応答
  const rules = loadRules_()
  const matched = rules.find(
    (r) => r.type === "キーワード" && r.enabled && r.trigger && text.indexOf(r.trigger) !== -1,
  )
  if (matched) {
    if (matched.addTag) {
      addTagsToFriend_(friend.rowNumber, friend.tags, [matched.addTag])
    }
    if (matched.body && replyToken) {
      replyLineMessage_(replyToken, renderTemplate_(matched.body, displayName))
    }
    appendLog_("キーワード応答", userId, "OK", `一致: ${matched.trigger}`)
  }
}

/**
 * 簡易診断の回答からタグと案内文を判定
 */
function evaluateDiagnosis_(answersText) {
  const tags = ["診断完了"]
  let title = "スモールスタート・軽量自動化プラン向き"
  let advice =
    "まずは無料枠＋スプレッドシート連携から始め、反応を見ながら必要な機能だけ追加するのがおすすめです。個別相談をご希望なら「予約」と返信してください。"

  if (answersText.indexOf("Q1=1") !== -1) {
    tags.push("集客関心")
  } else if (answersText.indexOf("Q1=2") !== -1) {
    tags.push("リピート関心")
  } else if (answersText.indexOf("Q1=3") !== -1) {
    tags.push("自動化関心")
  }

  if (answersText.indexOf("Q3=1") !== -1) {
    tags.push("今すぐ検討")
    title = "短期導入・個別相談おすすめタイプ"
    advice =
      "今すぐの改善をご希望ですね！現状の課題をヒアリングして最短ルートをご案内できます。「予約」と返信いただければ候補日時をお送りします。"
  }

  return { title: title, tags: tags, advice: advice }
}

/**
 * 5分おきトリガーで実行するステップ配信（Push Message API）
 */
function runStepDelivery() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(30000)) {
    Logger.log("別のステップ配信ジョブが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(SHEET_FRIENDS)
    if (!sheet || sheet.getLastRow() <= 1) return

    const rules = loadRules_()
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 11).getValues()
    const now = new Date()

    for (let i = 0; i < values.length; i++) {
      const rowNumber = i + 2
      const row = values[i]
      const userId = String(row[0] || "").trim()
      const displayName = String(row[1] || "友だち").trim()
      const status = String(row[2] || "").trim()
      const tags = splitTags_(row[4])
      const registeredAt = parseDate_(row[7]) || now
      const lastStepNo = Number(row[8] || 0)
      const nextSendAt = parseDate_(row[9])

      if (!userId || status !== STATUS_ACTIVE) continue
      if (!nextSendAt || nextSendAt.getTime() > now.getTime()) continue

      const targetRule = getNextStepRule_(rules, lastStepNo, tags)
      if (!targetRule) {
        sheet.getRange(rowNumber, 3).setValue(STATUS_DONE)
        sheet.getRange(rowNumber, 10).setValue("")
        continue
      }

      try {
        const body = renderTemplate_(targetRule.body, displayName)
        pushLineMessage_(userId, body)

        if (targetRule.addTag) {
          addTagsToFriend_(rowNumber, tags, [targetRule.addTag])
        }

        const updatedTags = targetRule.addTag ? mergeTags_(tags, [targetRule.addTag]) : tags
        const followingRule = getNextStepRule_(rules, targetRule.stepNo, updatedTags)

        sheet.getRange(rowNumber, 9).setValue(targetRule.stepNo)
        if (followingRule) {
          const nextDate = addDays_(registeredAt, followingRule.delayDays)
          sheet.getRange(rowNumber, 10).setValue(formatDateTime_(nextDate))
        } else {
          sheet.getRange(rowNumber, 3).setValue(STATUS_DONE)
          sheet.getRange(rowNumber, 10).setValue("")
        }

        appendLog_("ステップ配信", userId, "OK", `Step ${targetRule.stepNo} 送信成功`)
      } catch (err) {
        const msg = err && err.message ? err.message : String(err)
        appendLog_("ステップ配信", userId, "ERROR", msg.slice(0, 400))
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

  pushLineMessage_(userId, `${displayName}さん、Googleスプレッドシート＋GASからのテスト送信です。`)
  appendLog_("テストPush", userId, "OK", "手動テスト送信成功")
  ui.alert("テスト送信が完了しました。LINE側で受信を確認してください。")
}

/**
 * 5分おきのステップ配信トリガーを登録
 */
function installTrigger5Min() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runStepDelivery").timeBased().everyMinutes(5).create()
  SpreadsheetApp.getUi().alert("5分おきのステップ配信トリガーを登録しました。")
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
    if (t.getHandlerFunction() === "runStepDelivery") {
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

function loadRules_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RULES)
  if (!sheet || sheet.getLastRow() <= 1) return []
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues()
  return rows.map((r) => ({
    type: String(r[0] || "").trim(),
    trigger: String(r[1] || "").trim(),
    delayDays: Number(r[1] || 0),
    stepNo: Number(r[2] || 0),
    targetTag: String(r[3] || "").trim(),
    body: String(r[4] || "").trim(),
    addTag: String(r[5] || "").trim(),
    enabled: r[6] === true || String(r[6]).toUpperCase() === "TRUE",
  }))
}

function getNextStepRule_(rules, currentStepNo, friendTags) {
  const candidates = rules
    .filter((r) => {
      if (r.type !== "ステップ" || !r.enabled) return false
      if (r.stepNo <= currentStepNo) return false
      if (r.targetTag && friendTags.indexOf(r.targetTag) === -1) return false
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
      status: STATUS_ACTIVE,
      source: "メッセージ受信",
      addTags: ["新規友だち"],
      diagStep: "",
      diagAnswers: "",
      lastStepNo: 0,
      nextSendAt: null,
    })
  }
  const row = sheet.getRange(rowNumber, 1, 1, 11).getValues()[0]
  return {
    rowNumber: rowNumber,
    userId: String(row[0] || ""),
    displayName: String(row[1] || "友だち"),
    status: String(row[2] || ""),
    tags: splitTags_(row[4]),
    diagStep: String(row[5] || ""),
    diagAnswers: String(row[6] || ""),
  }
}

function upsertFriend_(userId, data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  const existingRow = findFriendRow_(sheet, userId)
  const nowStr = formatDateTime_(new Date())

  if (existingRow === -1) {
    const newRow = [
      userId,
      data.displayName || "友だち",
      data.status || STATUS_ACTIVE,
      data.source || "LINE公式追加",
      (data.addTags || []).join(" / "),
      data.diagStep || "",
      data.diagAnswers || "",
      nowStr,
      data.lastStepNo || 0,
      data.nextSendAt ? formatDateTime_(data.nextSendAt) : "",
      "",
    ]
    sheet.appendRow(newRow)
    return sheet.getLastRow()
  }

  const currentTags = splitTags_(sheet.getRange(existingRow, 5).getValue())
  const merged = mergeTags_(currentTags, data.addTags || [])
  sheet.getRange(existingRow, 2).setValue(data.displayName || "友だち")
  sheet.getRange(existingRow, 3).setValue(data.status || STATUS_ACTIVE)
  sheet.getRange(existingRow, 5).setValue(merged.join(" / "))
  if (data.nextSendAt) {
    sheet.getRange(existingRow, 10).setValue(formatDateTime_(data.nextSendAt))
  }
  return existingRow
}

function updateFriendStatus_(userId, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  if (!sheet) return
  const rowNumber = findFriendRow_(sheet, userId)
  if (rowNumber !== -1) {
    sheet.getRange(rowNumber, 3).setValue(status)
  }
}

function updateDiagnosisState_(rowNumber, step, answers) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  sheet.getRange(rowNumber, 6).setValue(step)
  sheet.getRange(rowNumber, 7).setValue(answers)
}

function addTagsToFriend_(rowNumber, currentTags, newTags) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_FRIENDS)
  const merged = mergeTags_(currentTags, newTags)
  sheet.getRange(rowNumber, 5).setValue(merged.join(" / "))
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
