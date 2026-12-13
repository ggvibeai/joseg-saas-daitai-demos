/**
 * 会議音声の自動文字起こし＆AI要約・ToDo抽出スクリプト（Notta代替）
 *
 * 仕組み：
 * 1. Googleドライブの指定フォルダ（未処理フォルダ）へ会議音声（m4a / mp3 / wav / webm）を保存
 * 2. 5分おきトリガーで本スクリプトが未処理音声を検出し、Gemini API（公式無料枠あり）へ送信
 * 3. 文字起こし全文・要約・決定事項・宿題（ToDo）を自動抽出し、スプレッドシートへ追記
 * 4. 処理済み音声ファイルは「処理済」フォルダへ自動移動（二重処理防止）
 *
 * 必要なスクリプトプロパティ（Apps Script → プロジェクトの設定 → スクリプトプロパティ）：
 * - GEMINI_API_KEY       : Google AI Studio（https://aistudio.google.com/apikey）で発行したAPIキー
 * - INPUT_FOLDER_ID      : 会議音声を入れるGoogleドライブフォルダのID
 * - DONE_FOLDER_ID       : 処理完了後に音声を移動するGoogleドライブフォルダのID
 * - NOTIFY_EMAIL         : （任意）要約完了メールの送信先アドレス
 * - GEMINI_MODEL         : （任意）既定は gemini-2.5-flash
 */

const SHEET_NAME = "議事録自動抽出ログ"
const MAX_FILE_BYTES = 18 * 1024 * 1024 // Apps Script inlineData上限を考慮した安全枠（約18MB）
const SUPPORTED_MIME = {
  mp3: "audio/mpeg",
  m4a: "audio/mp4",
  wav: "audio/wav",
  webm: "audio/webm",
  ogg: "audio/ogg",
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("議事録AI自動化")
    .addItem("1. 議事録シートを初期作成", "setupMinutesSheet")
    .addItem("2. 未処理フォルダの音声を今すぐ文字起こし", "processPendingAudioFiles")
    .addItem("3. 5分おきの自動監視トリガーを設定", "installTrigger")
    .addItem("4. 自動監視トリガーを停止", "removeTriggers")
    .addToUi()
}

function setupMinutesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  let sheet = ss.getSheetByName(SHEET_NAME)
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME)
  }
  const headers = [
    "処理日時",
    "音声ファイル名",
    "会議タイトル案",
    "要約（3行）",
    "決定事項",
    "宿題（ToDo）",
    "文字起こし全文",
    "ドライブURL",
  ]
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
  sheet.setFrozenRows(1)
  SpreadsheetApp.getUi().alert("シート「" + SHEET_NAME + "」を準備しました。")
}

function installTrigger() {
  removeTriggers()
  ScriptApp.newTrigger("processPendingAudioFiles").timeBased().everyMinutes(5).create()
  SpreadsheetApp.getUi().alert("5分おきの自動文字起こしトリガーを設定しました。")
}

function removeTriggers() {
  const triggers = ScriptApp.getProjectTriggers()
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "processPendingAudioFiles") {
      ScriptApp.deleteTrigger(t)
    }
  })
}

function processPendingAudioFiles() {
  const props = PropertiesService.getScriptProperties()
  const apiKey = props.getProperty("GEMINI_API_KEY")
  const inputFolderId = props.getProperty("INPUT_FOLDER_ID")
  const doneFolderId = props.getProperty("DONE_FOLDER_ID")
  const notifyEmail = props.getProperty("NOTIFY_EMAIL") || ""
  const model = props.getProperty("GEMINI_MODEL") || "gemini-2.5-flash"

  if (!apiKey || !inputFolderId || !doneFolderId) {
    throw new Error(
      "スクリプトプロパティ（GEMINI_API_KEY / INPUT_FOLDER_ID / DONE_FOLDER_ID）を設定してください。",
    )
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = ss.getSheetByName(SHEET_NAME)
  if (!sheet) {
    throw new Error("先にメニューから「1. 議事録シートを初期作成」を実行してください。")
  }

  const inputFolder = DriveApp.getFolderById(inputFolderId)
  const doneFolder = DriveApp.getFolderById(doneFolderId)
  const files = inputFolder.getFiles()

  while (files.hasNext()) {
    const file = files.next()
    const name = file.getName()
    const ext = (name.split(".").pop() || "").toLowerCase()
    const mimeType = SUPPORTED_MIME[ext]
    if (!mimeType) continue

    const size = file.getSize()
    if (size > MAX_FILE_BYTES) {
      Logger.log("サイズ超過のためスキップ（18MB超）: " + name)
      continue
    }

    const base64Audio = Utilities.base64Encode(file.getBlob().getBytes())
    const parsed = callGeminiAudioTranscribe(apiKey, model, mimeType, base64Audio)

    const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss")
    sheet.appendRow([
      nowStr,
      name,
      parsed.title || name,
      parsed.summary || "",
      (parsed.decisions || []).join("\n"),
      (parsed.todos || []).join("\n"),
      parsed.transcript || "",
      file.getUrl(),
    ])

    // 処理済フォルダへ移動
    file.moveTo(doneFolder)

    if (notifyEmail) {
      MailApp.sendEmail({
        to: notifyEmail,
        subject: "【自動議事録完了】" + (parsed.title || name),
        body:
          "音声ファイルの文字起こし・要約が完了しました。\n\n" +
          "■ 会議タイトル案\n" +
          (parsed.title || name) +
          "\n\n■ 要約\n" +
          (parsed.summary || "") +
          "\n\n■ 決定事項\n" +
          (parsed.decisions || []).join("\n") +
          "\n\n■ 宿題（ToDo）\n" +
          (parsed.todos || []).join("\n") +
          "\n\n■ スプレッドシート\n" +
          ss.getUrl(),
      })
    }
  }
}

function callGeminiAudioTranscribe(apiKey, model, mimeType, base64Audio) {
  const url =
    "https://generativelanguage.googleapis.com/v1beta/models/" +
    encodeURIComponent(model) +
    ":generateContent?key=" +
    encodeURIComponent(apiKey)

  const prompt = [
    "以下の会議音声を日本語で正確に文字起こしし、指定のJSON形式のみで返してください。",
    "JSONキー：",
    '- "title": 会議内容を表す簡潔なタイトル（25文字以内）',
    '- "summary": 会議の要約（3行以内）',
    '- "decisions": 決定事項の配列（文字列配列）',
    '- "todos": 宿題・次回アクションの配列（担当者・期限が分かれば併記）',
    '- "transcript": 発言を自然な日本語に整えた文字起こし全文',
  ].join("\n")

  const payload = {
    contents: [
      {
        parts: [
          { text: prompt },
          {
            inline_data: {
              mime_type: mimeType,
              data: base64Audio,
            },
          },
        ],
      },
    ],
    generationConfig: {
      responseMimeType: "application/json",
    },
  }

  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  })

  const code = res.getResponseCode()
  if (code < 200 || code >= 300) {
    throw new Error("Gemini APIエラー（HTTP " + code + "）: " + res.getContentText().slice(0, 300))
  }

  const body = JSON.parse(res.getContentText())
  const text =
    body.candidates &&
    body.candidates[0] &&
    body.candidates[0].content &&
    body.candidates[0].content.parts &&
    body.candidates[0].content.parts[0] &&
    body.candidates[0].content.parts[0].text
  if (!text) {
    throw new Error("Gemini APIから空の応答が返りました。")
  }
  return JSON.parse(text)
}
