/**
 * Buffer代替：Googleスプレッドシート＋GAS 定時自動投稿スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付け、
 * スクリプトプロパティに各SNSの公式APIキーを設定すると、
 * 「ステータス＝予約待ち」かつ「予約日時 ≦ 現在時刻」の投稿を自動で送信します。
 *
 * 対応SNS：
 * - X（旧Twitter）: X API v2（OAuth 1.0a 署名付き・外部ライブラリ不要）
 * - Threads       : Threads API（Meta Graph API）
 * - Instagram     : Instagram Graph API（ビジネス／クリエイターアカウント・公開画像URL必須）
 *
 * 使い方：README.md の手順に沿って設定してください。
 */

const SHEET_NAME = "予約投稿一覧"
const STATUS_DRAFT = "下書き"
const STATUS_SCHEDULED = "予約待ち"
const STATUS_PUBLISHED = "投稿済"
const STATUS_ERROR = "エラー"

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("SNS自動投稿")
    .addItem("1. 予約投稿シートを初期作成", "setupSheet")
    .addSeparator()
    .addItem("2. 今すぐ予約チェック＆自動投稿を実行", "runScheduledPosts")
    .addItem("3. 選択中の1行だけテスト投稿", "testPostActiveRow")
    .addSeparator()
    .addItem("4. 定時トリガーを登録（15分おき）", "installTrigger15Min")
    .addItem("5. 定時トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 「予約投稿一覧」シートを作成し、ヘッダーとサンプル行をセットアップ
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  let sheet = ss.getSheetByName(SHEET_NAME)
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME)
  }

  const headers = [
    "ID",
    "タイトル（管理メモ）",
    "チャネル（X / Threads / Instagram）",
    "予約日時（YYYY-MM-DD HH:mm）",
    "ステータス（下書き / 予約待ち / 投稿済 / エラー）",
    "本文",
    "ハッシュタグ",
    "画像URL（Instagram必須・公開URL）",
    "実行結果メモ",
    "実投稿日時",
    "投稿ID",
  ]

  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
  sheet
    .getRange(1, 1, 1, headers.length)
    .setFontWeight("bold")
    .setBackground("#0f766e")
    .setFontColor("#ffffff")
  sheet.setFrozenRows(1)

  if (sheet.getLastRow() === 1) {
    const sampleDate = Utilities.formatDate(
      new Date(Date.now() + 60 * 60 * 1000),
      Session.getScriptTimeZone(),
      "yyyy-MM-dd HH:mm",
    )
    sheet.appendRow([
      "post_001",
      "サンプル投稿（ステータスを「予約待ち」にすると自動で投稿されます）",
      "X",
      sampleDate,
      STATUS_DRAFT,
      "Googleスプレッドシート＋GASからX API v2で自動投稿するテストです。",
      "#AI活用 #業務効率化",
      "",
      "",
      "",
      "",
    ])
  }

  sheet.setColumnWidth(1, 100)
  sheet.setColumnWidth(2, 220)
  sheet.setColumnWidth(3, 130)
  sheet.setColumnWidth(4, 160)
  sheet.setColumnWidth(5, 120)
  sheet.setColumnWidth(6, 360)
  sheet.setColumnWidth(7, 200)
  sheet.setColumnWidth(8, 220)
  sheet.setColumnWidth(9, 240)
  sheet.setColumnWidth(10, 150)
  sheet.setColumnWidth(11, 180)

  SpreadsheetApp.getUi().alert(
    `シート「${SHEET_NAME}」を準備しました。\n\n` +
      "次は Apps Script の「プロジェクトの設定 → スクリプト プロパティ」に各SNSの公式APIキーを登録してください。",
  )
}

/**
 * 15分おきの定時実行トリガーを登録（既存の同名トリガーは重複防止のため削除）
 */
function installTrigger15Min() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runScheduledPosts").timeBased().everyMinutes(15).create()
  SpreadsheetApp.getUi().alert("15分おきの定時自動投稿トリガーを登録しました。")
}

/**
 * 登録済みの自動投稿トリガーをすべて解除
 */
function removeAllTriggers() {
  removeAllTriggers_(true)
}

function removeAllTriggers_(showAlert) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "runScheduledPosts") {
      ScriptApp.deleteTrigger(t)
      count++
    }
  })
  if (showAlert) {
    SpreadsheetApp.getUi().alert(`定時トリガーを ${count} 件解除しました。`)
  }
}

/**
 * 予約時刻を過ぎた「予約待ち」の投稿を順番に自動投稿する（トリガー実行用）
 */
function runScheduledPosts() {
  const lock = LockService.getScriptLock()
  if (!lock.tryLock(30000)) {
    Logger.log("別の自動投稿ジョブが実行中のためスキップしました。")
    return
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const sheet = ss.getSheetByName(SHEET_NAME)
    if (!sheet) {
      throw new Error(
        `シート「${SHEET_NAME}」が見つかりません。先に setupSheet() を実行してください。`,
      )
    }

    const lastRow = sheet.getLastRow()
    if (lastRow <= 1) return

    const values = sheet.getRange(2, 1, lastRow - 1, 11).getValues()
    const now = new Date()

    for (let i = 0; i < values.length; i++) {
      const rowNumber = i + 2
      const row = values[i]
      const status = String(row[4] || "").trim()
      if (status !== STATUS_SCHEDULED) continue

      const scheduledAt = parseScheduledDate_(row[3])
      if (!scheduledAt) {
        writeRowResult_(
          sheet,
          rowNumber,
          STATUS_ERROR,
          "予約日時の形式が不正です（例: 2026-12-20 09:00）",
          "",
          "",
        )
        continue
      }
      if (scheduledAt.getTime() > now.getTime()) {
        continue
      }

      processSingleRow_(sheet, rowNumber, row)
    }
  } finally {
    lock.releaseLock()
  }
}

/**
 * スプレッドシートで現在選択している1行だけをテスト投稿する
 */
function testPostActiveRow() {
  const ui = SpreadsheetApp.getUi()
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME)
  if (!sheet) {
    ui.alert(`シート「${SHEET_NAME}」が見つかりません。`)
    return
  }

  const activeRange = sheet.getActiveRange()
  if (!activeRange || activeRange.getRow() <= 1) {
    ui.alert("テスト投稿したいデータ行（2行目以降）を選択してから実行してください。")
    return
  }

  const rowNumber = activeRange.getRow()
  const row = sheet.getRange(rowNumber, 1, 1, 11).getValues()[0]
  const channel = String(row[2] || "").trim()
  const res = ui.alert(
    "テスト投稿の確認",
    `${rowNumber}行目（チャネル：${channel}）を今すぐ本番SNSへ投稿します。よろしいですか？`,
    ui.ButtonSet.YES_NO,
  )
  if (res !== ui.Button.YES) return

  processSingleRow_(sheet, rowNumber, row)
  ui.alert(`${rowNumber}行目の投稿処理が完了しました。I〜K列の結果を確認してください。`)
}

/**
 * 1行分の投稿処理を実行してシートへ結果を書き戻す
 */
function processSingleRow_(sheet, rowNumber, row) {
  const channel = String(row[2] || "").trim()
  const body = String(row[5] || "").trim()
  const hashtags = String(row[6] || "").trim()
  const imageUrl = String(row[7] || "").trim()
  const text = composePostText_(body, hashtags)

  if (!text) {
    writeRowResult_(sheet, rowNumber, STATUS_ERROR, "本文が空のため投稿できません。", "", "")
    return
  }

  try {
    let postId = ""
    const normalized = channel.toLowerCase()

    if (normalized === "x" || normalized === "twitter") {
      postId = postToX_(text)
    } else if (normalized === "threads") {
      postId = postToThreads_(text, imageUrl)
    } else if (normalized === "instagram" || normalized === "ig") {
      postId = postToInstagram_(text, imageUrl)
    } else {
      throw new Error(
        `未対応のチャネルです: "${channel}"（X / Threads / Instagram を指定してください）`,
      )
    }

    const publishedAt = Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      "yyyy-MM-dd HH:mm:ss",
    )
    writeRowResult_(sheet, rowNumber, STATUS_PUBLISHED, "自動投稿成功", publishedAt, postId)
  } catch (err) {
    const message = err && err.message ? err.message : String(err)
    writeRowResult_(sheet, rowNumber, STATUS_ERROR, message.slice(0, 500), "", "")
  }
}

function writeRowResult_(sheet, rowNumber, status, note, publishedAt, postId) {
  sheet.getRange(rowNumber, 5).setValue(status)
  sheet.getRange(rowNumber, 9).setValue(note)
  if (publishedAt) sheet.getRange(rowNumber, 10).setValue(publishedAt)
  if (postId) sheet.getRange(rowNumber, 11).setValue(postId)
}

function composePostText_(body, hashtags) {
  if (!hashtags) return body
  return `${body}\n\n${hashtags}`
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

/* ==========================================================================
 * 1. X（旧Twitter）API v2 投稿（OAuth 1.0a 署名付き・ライブラリ不要）
 * 必要なスクリプトプロパティ：
 *   X_API_KEY
 *   X_API_SECRET
 *   X_ACCESS_TOKEN
 *   X_ACCESS_TOKEN_SECRET
 * ========================================================================== */

function postToX_(text) {
  const props = PropertiesService.getScriptProperties()
  const consumerKey = props.getProperty("X_API_KEY")
  const consumerSecret = props.getProperty("X_API_SECRET")
  const accessToken = props.getProperty("X_ACCESS_TOKEN")
  const accessTokenSecret = props.getProperty("X_ACCESS_TOKEN_SECRET")

  if (!consumerKey || !consumerSecret || !accessToken || !accessTokenSecret) {
    throw new Error(
      "X APIキーが未設定です。スクリプトプロパティに X_API_KEY / X_API_SECRET / X_ACCESS_TOKEN / X_ACCESS_TOKEN_SECRET を設定してください。",
    )
  }

  const endpoint = "https://api.x.com/2/tweets"
  const authHeader = buildOAuth1Header_(
    "POST",
    endpoint,
    consumerKey,
    consumerSecret,
    accessToken,
    accessTokenSecret,
  )

  const response = UrlFetchApp.fetch(endpoint, {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: authHeader,
    },
    payload: JSON.stringify({ text: text }),
    muteHttpExceptions: true,
  })

  const code = response.getResponseCode()
  const body = response.getContentText()
  if (code < 200 || code >= 300) {
    throw new Error(`X APIエラー (HTTP ${code}): ${body}`)
  }

  const json = JSON.parse(body)
  return json && json.data && json.data.id ? String(json.data.id) : ""
}

function buildOAuth1Header_(method, url, consumerKey, consumerSecret, token, tokenSecret) {
  const nonce = Utilities.getUuid().replace(/-/g, "")
  const timestamp = String(Math.floor(Date.now() / 1000))

  const oauthParams = {
    oauth_consumer_key: consumerKey,
    oauth_nonce: nonce,
    oauth_signature_method: "HMAC-SHA1",
    oauth_timestamp: timestamp,
    oauth_token: token,
    oauth_version: "1.0",
  }

  const paramString = Object.keys(oauthParams)
    .sort()
    .map((k) => `${rfc3986_(k)}=${rfc3986_(oauthParams[k])}`)
    .join("&")

  const baseString = [method.toUpperCase(), rfc3986_(url), rfc3986_(paramString)].join("&")
  const signingKey = `${rfc3986_(consumerSecret)}&${rfc3986_(tokenSecret)}`

  const rawSignature = Utilities.computeHmacSignature(
    Utilities.MacAlgorithm.HMAC_SHA_1,
    baseString,
    signingKey,
  )
  oauthParams.oauth_signature = Utilities.base64Encode(rawSignature)

  const headerPairs = Object.keys(oauthParams)
    .sort()
    .map((k) => `${rfc3986_(k)}="${rfc3986_(oauthParams[k])}"`)
    .join(", ")

  return `OAuth ${headerPairs}`
}

function rfc3986_(str) {
  return encodeURIComponent(String(str)).replace(
    /[!'()*]/g,
    (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`,
  )
}

/* ==========================================================================
 * 2. Threads API 投稿（Meta Graph API）
 * 必要なスクリプトプロパティ：
 *   THREADS_USER_ID
 *   THREADS_ACCESS_TOKEN
 * ========================================================================== */

function postToThreads_(text, imageUrl) {
  const props = PropertiesService.getScriptProperties()
  const userId = props.getProperty("THREADS_USER_ID")
  const accessToken = props.getProperty("THREADS_ACCESS_TOKEN")

  if (!userId || !accessToken) {
    throw new Error(
      "Threads APIキーが未設定です。スクリプトプロパティに THREADS_USER_ID / THREADS_ACCESS_TOKEN を設定してください。",
    )
  }

  // Step 1: コンテナ作成
  const createUrl = `https://graph.threads.net/v1.0/${encodeURIComponent(userId)}/threads`
  const createPayload = {
    media_type: imageUrl ? "IMAGE" : "TEXT",
    text: text,
    access_token: accessToken,
  }
  if (imageUrl) {
    createPayload.image_url = imageUrl
  }

  const createRes = UrlFetchApp.fetch(createUrl, {
    method: "post",
    payload: createPayload,
    muteHttpExceptions: true,
  })
  const createCode = createRes.getResponseCode()
  const createBody = createRes.getContentText()
  if (createCode < 200 || createCode >= 300) {
    throw new Error(`Threads コンテナ作成エラー (HTTP ${createCode}): ${createBody}`)
  }

  const creationId = JSON.parse(createBody).id
  if (!creationId) {
    throw new Error(`Threads creation_id の取得に失敗しました: ${createBody}`)
  }

  // 画像付きの場合は処理待ちのため数秒待機
  if (imageUrl) {
    Utilities.sleep(3000)
  }

  // Step 2: 公開
  const publishUrl = `https://graph.threads.net/v1.0/${encodeURIComponent(userId)}/threads_publish`
  const publishRes = UrlFetchApp.fetch(publishUrl, {
    method: "post",
    payload: {
      creation_id: creationId,
      access_token: accessToken,
    },
    muteHttpExceptions: true,
  })
  const publishCode = publishRes.getResponseCode()
  const publishBody = publishRes.getContentText()
  if (publishCode < 200 || publishCode >= 300) {
    throw new Error(`Threads 公開エラー (HTTP ${publishCode}): ${publishBody}`)
  }

  const publishJson = JSON.parse(publishBody)
  return publishJson && publishJson.id ? String(publishJson.id) : String(creationId)
}

/* ==========================================================================
 * 3. Instagram Graph API 投稿（ビジネス／クリエイターアカウント・公開画像URL必須）
 * 必要なスクリプトプロパティ：
 *   IG_USER_ID
 *   IG_ACCESS_TOKEN
 * ========================================================================== */

function postToInstagram_(caption, imageUrl) {
  const props = PropertiesService.getScriptProperties()
  const igUserId = props.getProperty("IG_USER_ID")
  const accessToken = props.getProperty("IG_ACCESS_TOKEN")

  if (!igUserId || !accessToken) {
    throw new Error(
      "Instagram APIキーが未設定です。スクリプトプロパティに IG_USER_ID / IG_ACCESS_TOKEN を設定してください。",
    )
  }
  if (!imageUrl) {
    throw new Error("Instagram Graph API での投稿には公開アクセス可能な画像URL（H列）が必須です。")
  }

  // Step 1: メディアコンテナ作成
  const createUrl = `https://graph.facebook.com/v21.0/${encodeURIComponent(igUserId)}/media`
  const createRes = UrlFetchApp.fetch(createUrl, {
    method: "post",
    payload: {
      image_url: imageUrl,
      caption: caption,
      access_token: accessToken,
    },
    muteHttpExceptions: true,
  })
  const createCode = createRes.getResponseCode()
  const createBody = createRes.getContentText()
  if (createCode < 200 || createCode >= 300) {
    throw new Error(`Instagram メディア作成エラー (HTTP ${createCode}): ${createBody}`)
  }

  const creationId = JSON.parse(createBody).id
  if (!creationId) {
    throw new Error(`Instagram creation_id の取得に失敗しました: ${createBody}`)
  }

  Utilities.sleep(3000)

  // Step 2: 公開
  const publishUrl = `https://graph.facebook.com/v21.0/${encodeURIComponent(igUserId)}/media_publish`
  const publishRes = UrlFetchApp.fetch(publishUrl, {
    method: "post",
    payload: {
      creation_id: creationId,
      access_token: accessToken,
    },
    muteHttpExceptions: true,
  })
  const publishCode = publishRes.getResponseCode()
  const publishBody = publishRes.getContentText()
  if (publishCode < 200 || publishCode >= 300) {
    throw new Error(`Instagram 公開エラー (HTTP ${publishCode}): ${publishBody}`)
  }

  const publishJson = JSON.parse(publishBody)
  return publishJson && publishJson.id ? String(publishJson.id) : String(creationId)
}
