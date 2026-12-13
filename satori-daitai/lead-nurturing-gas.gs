/**
 * SATORI代替：Googleスプレッドシート＋GAS 実名リード育成＆MQL自動通知スクリプト
 *
 * 自分のGoogleスプレッドシートにこのコードを貼り付けてWebアプリ公開すると、
 * 実名リードの獲得経路記録・行動スコア加算・MQL（商談候補）自動昇格・
 * 営業担当への即時メール/Slack通知・見込み客への自動フォローメール送信まで
 * 外部ライブラリなしで自動実行できます。
 *
 * 主な機能：
 * 1. Webフォーム送信（doPost）を受けて獲得チャネル付きで実名リードを自動登録＆お礼メール送信
 * 2. 資料DL・メルマガ内リンクのクリック計測（doGet リダイレクト計測）でスコア＆タッチ回数を自動加算
 * 3. スコアがMQL閾値（初期値70点）に到達したら自動で「MQL（商談候補）」へ昇格し、
 *    営業担当へ即時メール＆Slack Incoming Webhook通知を送信
 * 4. 定時トリガーで「最終接触から一定日数経過した育成中リード」のフォロー漏れを通知
 *
 * 使い方：同梱の README.md の手順に沿って設定してください。
 */

const SHEET_LEADS = "リード育成台帳"
const SHEET_RULES = "育成ルール・スコア設定"
const SHEET_LOGS = "ナーチャリングログ"

const STAGE_INITIAL = "初回獲得"
const STAGE_NURTURING = "育成中"
const STAGE_MQL = "MQL（商談候補）"
const STAGE_HANDED = "営業引渡済"
const STAGE_HOLD = "保留・休眠"

const DEFAULT_MQL_THRESHOLD = 70
const DEFAULT_STALE_DAYS = 7

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("リード育成自動化")
    .addItem("1. シートを初期作成（リード台帳・育成ルール・ログ）", "setupSheets")
    .addSeparator()
    .addItem("2. 選択中のリードへテスト行動加点（資料DL +25pt）", "testClickEventActiveRow")
    .addItem("3. 未接触リードのフォローリマインドを今すぐ実行", "runStaleLeadReminder")
    .addSeparator()
    .addItem("4. 毎朝9時のフォロー漏れチェックトリガーを登録", "installDailyTrigger")
    .addItem("5. 定期トリガーを解除", "removeAllTriggers")
    .addToUi()
}

/**
 * 3つのシート（リード育成台帳・育成ルール・ナーチャリングログ）を初期作成
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()

  // 1. リード育成台帳
  let leadSheet = ss.getSheetByName(SHEET_LEADS)
  if (!leadSheet) {
    leadSheet = ss.insertSheet(SHEET_LEADS)
  }
  const leadHeaders = [
    "リードID",
    "企業名",
    "氏名",
    "メールアドレス",
    "獲得チャネル",
    "育成ステージ",
    "スコア",
    "累計タッチ回数",
    "関心テーマ",
    "最終接触日（YYYY-MM-DD）",
    "担当者",
    "MQL通知済",
    "ナーチャリング履歴・次の一手",
  ]
  styleHeaderRow_(leadSheet, leadHeaders, "#0f766e")
  if (leadSheet.getLastRow() === 1) {
    leadSheet.appendRow([
      "nur_001",
      "株式会社ホライズン企画",
      "森田 剛",
      "morita@example.com",
      "SEO記事内ホワイトペーパーDL",
      STAGE_NURTURING,
      50,
      2,
      "業務サブスク削減・社内DX",
      formatDateOnly_(new Date()),
      "マーケ・原田",
      "",
      "テスト用サンプルリード（本番前に削除・差し替えしてください）",
    ])
  }
  setColumnWidths_(leadSheet, [100, 180, 130, 220, 200, 140, 80, 110, 180, 150, 120, 100, 280])

  // 2. 育成ルール・スコア設定
  let ruleSheet = ss.getSheetByName(SHEET_RULES)
  if (!ruleSheet) {
    ruleSheet = ss.insertSheet(SHEET_RULES)
  }
  const ruleHeaders = [
    "イベントコード",
    "行動・施策名",
    "加点ポイント",
    "自動フォローメール件名（空欄なら送信しない）",
    "自動フォローメール本文（{{company}} / {{name}} / {{channel}} 差し込み可）",
    "有効（TRUE / FALSE）",
  ]
  styleHeaderRow_(ruleSheet, ruleHeaders, "#0d9488")
  if (ruleSheet.getLastRow() === 1) {
    ruleSheet.appendRow([
      "wp_download",
      "ホワイトペーパー資料DL",
      25,
      "【資料のお届け】ダウンロードありがとうございます",
      "{{company}}\n{{name}} 様\n\n資料のダウンロードありがとうございます（経路：{{channel}}）。\n導入事例や費用シミュレーションもご用意しておりますので、ご関心があればお気軽にご返信ください。",
      true,
    ])
    ruleSheet.appendRow([
      "webinar_apply",
      "ウェビナー・オンライン勉強会申込",
      30,
      "【受付完了】ウェビナーお申し込みありがとうございます",
      "{{company}}\n{{name}} 様\n\nウェビナーへのお申し込みありがとうございます。\n視聴URLは開催前日に改めてお送りいたします。",
      true,
    ])
    ruleSheet.appendRow(["case_study_click", "導入事例・料金リンククリック", 20, "", "", true])
    ruleSheet.appendRow([
      "consult_form",
      "個別相談・見積フォーム送信",
      45,
      "【ご相談受付】お問い合わせありがとうございます",
      "{{company}}\n{{name}} 様\n\n個別相談のお申し込みありがとうございます。\n担当より日程候補を1営業日以内にご連絡いたします。",
      true,
    ])
  }
  setColumnWidths_(ruleSheet, [140, 220, 100, 260, 400, 110])

  // 3. ナーチャリングログ
  let logSheet = ss.getSheetByName(SHEET_LOGS)
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS)
  }
  const logHeaders = [
    "発生日時",
    "メールアドレス",
    "イベントコード",
    "獲得チャネル",
    "加点",
    "加算後スコア",
    "受付経路（form / click / manual）",
    "詳細メモ",
  ]
  styleHeaderRow_(logSheet, logHeaders, "#334155")
  setColumnWidths_(logSheet, [160, 220, 140, 180, 70, 100, 150, 260])

  SpreadsheetApp.getUi().alert(
    "3つのシート（リード育成台帳・育成ルール・ナーチャリングログ）を初期作成しました。\n\n" +
      "次は README.md に沿ってスクリプトプロパティ（Slack Webhook / 通知先メール等）を設定し、Webアプリとしてデプロイしてください。",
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

function setColumnWidths_(sheet, widths) {
  widths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w))
}

/**
 * 毎朝9時に「最終接触から一定日数経過した育成中リード」を通知するトリガーを登録
 */
function installDailyTrigger() {
  removeAllTriggers_(false)
  ScriptApp.newTrigger("runStaleLeadReminder").timeBased().everyDays(1).atHour(9).create()
  SpreadsheetApp.getUi().alert("毎朝9時の未接触リードフォローチェックトリガーを登録しました。")
}

/**
 * 定期トリガーをすべて解除
 */
function removeAllTriggers() {
  removeAllTriggers_(true)
}

function removeAllTriggers_(showAlert) {
  const triggers = ScriptApp.getProjectTriggers()
  let count = 0
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "runStaleLeadReminder") {
      ScriptApp.deleteTrigger(t)
      count++
    }
  })
  if (showAlert) {
    SpreadsheetApp.getUi().alert(`定期トリガーを ${count} 件解除しました。`)
  }
}

/* ==========================================================================
 * 1. Webフォーム送信の受付（doPost）
 *
 * 受け付ける項目例：
 *   email   : メールアドレス（必須）
 *   company : 企業名（任意）
 *   name    : 氏名（任意）
 *   channel : 獲得チャネル（例: SEO比較資料DL / 共催ウェビナー）
 *   topic   : 関心テーマ（任意）
 *   event   : イベントコード（既定: wp_download）
 *   memo    : 補足メモ（任意）
 *   token   : 簡易検証トークン（スクリプトプロパティ WEBHOOK_TOKEN 設定時のみ必須）
 * ========================================================================== */

function doPost(e) {
  try {
    const payload = parsePostPayload_(e)
    const props = PropertiesService.getScriptProperties()
    const expectedToken = String(props.getProperty("WEBHOOK_TOKEN") || "").trim()
    if (expectedToken && String(payload.token || "").trim() !== expectedToken) {
      return jsonResponse_({ ok: false, error: "unauthorized" })
    }

    const email = String(payload.email || "")
      .trim()
      .toLowerCase()
    if (!email) {
      return jsonResponse_({ ok: false, error: "email is required" })
    }

    const result = processNurturingEvent_({
      email: email,
      company: String(payload.company || "").trim(),
      name: String(payload.name || "").trim(),
      channel: String(payload.channel || "Webフォーム").trim(),
      topic: String(payload.topic || "").trim(),
      eventCode: String(payload.event || "wp_download").trim(),
      source: "form",
      memo: String(payload.memo || "").trim(),
    })

    return jsonResponse_({ ok: true, result: result })
  } catch (err) {
    const message = err && err.message ? err.message : String(err)
    return jsonResponse_({ ok: false, error: message })
  }
}

/* ==========================================================================
 * 2. 資料DL・メール内リンクのクリック計測＆リダイレクト（doGet）
 *
 * 使用例：
 *   https://script.google.com/macros/s/XXXX/exec?action=click&email=user@example.com&event=case_study_click&redirect=https%3A%2F%2Fexample.com%2Fcase.pdf
 * ========================================================================== */

function doGet(e) {
  const params = (e && e.parameter) || {}
  const action = String(params.action || "").trim()
  const email = String(params.email || "")
    .trim()
    .toLowerCase()
  const eventCode = String(params.event || "case_study_click").trim()
  const redirectUrl = sanitizeRedirectUrl_(params.redirect)

  if ((action === "click" || action === "track") && email) {
    try {
      processNurturingEvent_({
        email: email,
        company: String(params.company || "").trim(),
        name: String(params.name || "").trim(),
        channel: String(params.channel || "").trim(),
        topic: String(params.topic || "").trim(),
        eventCode: eventCode,
        source: "click",
        memo: redirectUrl ? `リンク遷移: ${redirectUrl}` : "クリック計測",
      })
    } catch (err) {
      Logger.log(`クリック計測エラー: ${err}`)
    }
  }

  if (redirectUrl) {
    const safeUrl = escapeHtml_(redirectUrl)
    const html =
      '<!doctype html><html lang="ja"><head><meta charset="UTF-8" />' +
      `<meta http-equiv="refresh" content="0;url=${safeUrl}" />` +
      "<title>ページへ移動中...</title></head><body>" +
      `<p>ページへ移動しています。自動で切り替わらない場合は <a href="${safeUrl}">こちらをクリック</a> してください。</p>` +
      `<script>try { window.top.location.replace(${JSON.stringify(redirectUrl)}) } catch (e) { window.location.replace(${JSON.stringify(redirectUrl)}) };</script>` +
      "</body></html>"
    return HtmlService.createHtmlOutput(html).setTitle("移動中")
  }

  return HtmlService.createHtmlOutput(
    '<!doctype html><html lang="ja"><head><meta charset="UTF-8" /><title>リード育成計測エンドポイント</title></head>' +
      '<body style="font-family:sans-serif;padding:32px;"><p>実名リード育成計測エンドポイントは正常に稼働しています。</p></body></html>',
  )
}

/**
 * 選択中のリード行へテスト行動加点（wp_download）を実行
 */
function testClickEventActiveRow() {
  const ui = SpreadsheetApp.getUi()
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  if (ss.getActiveSheet().getName() !== SHEET_LEADS) {
    ui.alert(`「${SHEET_LEADS}」シートを開いて、テストしたい行を選択してから実行してください。`)
    return
  }

  const sheet = ss.getSheetByName(SHEET_LEADS)
  const range = sheet.getActiveRange()
  if (!range || range.getRow() <= 1) {
    ui.alert("テスト加点したいリード行（2行目以降）を選択してください。")
    return
  }

  const row = sheet.getRange(range.getRow(), 1, 1, 13).getValues()[0]
  const email = String(row[3] || "")
    .trim()
    .toLowerCase()
  if (!email) {
    ui.alert("選択行にメールアドレスが入力されていません。")
    return
  }

  const result = processNurturingEvent_({
    email: email,
    company: String(row[1] || "").trim(),
    name: String(row[2] || "").trim(),
    channel: String(row[4] || "").trim(),
    topic: String(row[8] || "").trim(),
    eventCode: "wp_download",
    source: "manual",
    memo: "メニューからの手動テスト加点",
  })

  ui.alert(
    `育成スコアを更新しました。\n\n対象：${result.company} ${result.name}\n加算後スコア：${result.score}点\n現在ステージ：${result.stage}\nMQL新規通知：${result.mqlNotified ? "送信済み" : "対象外または通知済み"}`,
  )
}

/**
 * 実名リードイベントを記録し、スコア加算→ステージ昇格→MQL通知→自動フォローメール送信を実行
 */
function processNurturingEvent_(input) {
  const lock = LockService.getScriptLock()
  lock.waitLock(20000)

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const leadSheet = ss.getSheetByName(SHEET_LEADS)
    const ruleSheet = ss.getSheetByName(SHEET_RULES)
    const logSheet = ss.getSheetByName(SHEET_LOGS)

    if (!leadSheet || !ruleSheet || !logSheet) {
      throw new Error("必要なシートが見つかりません。先に setupSheets() を実行してください。")
    }

    const rule = findNurturingRule_(ruleSheet, input.eventCode)
    const addPoints = rule ? rule.points : 10
    const actionLabel = rule ? rule.name : input.eventCode || "アクション"
    const nowStr = formatNow_()
    const todayStr = formatDateOnly_(new Date())

    const lastRow = leadSheet.getLastRow()
    let targetRowNum = -1
    let existingRow = null
    if (lastRow > 1) {
      const rows = leadSheet.getRange(2, 1, lastRow - 1, 13).getValues()
      for (let i = 0; i < rows.length; i++) {
        if (
          String(rows[i][3] || "")
            .trim()
            .toLowerCase() === input.email
        ) {
          targetRowNum = i + 2
          existingRow = rows[i]
          break
        }
      }
    }

    const props = PropertiesService.getScriptProperties()
    const mqlThreshold = Number(props.getProperty("MQL_THRESHOLD") || DEFAULT_MQL_THRESHOLD)

    const company =
      input.company || (existingRow ? String(existingRow[1] || "") : "") || "（会社名未登録）"
    const name = input.name || (existingRow ? String(existingRow[2] || "") : "") || "ご担当者"
    const channel =
      (existingRow && String(existingRow[4] || "").trim()) || input.channel || "Webフォーム"
    const topic = input.topic || (existingRow ? String(existingRow[8] || "") : "")
    const prevScore = existingRow ? Number(existingRow[6] || 0) : 0
    const newScore = Math.min(100, Math.max(0, prevScore + addPoints))
    const newTouch = (existingRow ? Number(existingRow[7] || 0) : 0) + 1
    const prevStage = existingRow ? String(existingRow[5] || STAGE_INITIAL).trim() : STAGE_INITIAL
    const alreadyMqlNotified = existingRow
      ? String(existingRow[11] || "").trim() === "通知済"
      : false

    // スコアに応じたステージ自動昇格（営業引渡済・保留は維持）
    let nextStage = prevStage
    if (prevStage !== STAGE_HANDED && prevStage !== STAGE_HOLD) {
      if (newScore >= mqlThreshold) {
        nextStage = STAGE_MQL
      } else if (newTouch >= 2 || prevStage === STAGE_NURTURING) {
        nextStage = STAGE_NURTURING
      } else {
        nextStage = STAGE_INITIAL
      }
    }

    const historyLine = `[${todayStr}] ${actionLabel} (+${addPoints}pt)${input.memo ? ` / ${input.memo}` : ""}`

    if (targetRowNum === -1) {
      const newId = `nur_${String(lastRow).padStart(3, "0")}`
      leadSheet.appendRow([
        newId,
        company,
        name,
        input.email,
        channel,
        nextStage,
        newScore,
        newTouch,
        topic,
        todayStr,
        props.getProperty("DEFAULT_OWNER") || "マーケ担当",
        "",
        historyLine,
      ])
      targetRowNum = leadSheet.getLastRow()
    } else {
      leadSheet.getRange(targetRowNum, 2).setValue(company)
      leadSheet.getRange(targetRowNum, 3).setValue(name)
      leadSheet.getRange(targetRowNum, 5).setValue(channel)
      leadSheet.getRange(targetRowNum, 6).setValue(nextStage)
      leadSheet.getRange(targetRowNum, 7).setValue(newScore)
      leadSheet.getRange(targetRowNum, 8).setValue(newTouch)
      if (topic) leadSheet.getRange(targetRowNum, 9).setValue(topic)
      leadSheet.getRange(targetRowNum, 10).setValue(todayStr)
      const prevMemo = String(existingRow[12] || "").trim()
      const merged = prevMemo ? `${prevMemo}\n${historyLine}` : historyLine
      leadSheet.getRange(targetRowNum, 13).setValue(merged.slice(0, 1500))
    }

    // ナーチャリングログへ記録
    logSheet.appendRow([
      nowStr,
      input.email,
      input.eventCode,
      channel,
      addPoints,
      newScore,
      input.source,
      input.memo || actionLabel,
    ])

    // MQL閾値到達時に営業担当へ即時通知（未通知リードのみ）
    let mqlNotified = false
    if (newScore >= mqlThreshold && !alreadyMqlNotified) {
      notifySalesMqlLead_({
        company: company,
        name: name,
        email: input.email,
        channel: channel,
        score: newScore,
        touchCount: newTouch,
        actionLabel: actionLabel,
        topic: topic,
      })
      leadSheet.getRange(targetRowNum, 12).setValue("通知済")
      mqlNotified = true
    }

    // ルールに自動フォローメールが設定されていれば送信
    if (rule && rule.autoMailSubject && rule.autoMailBody) {
      const renderedBody = rule.autoMailBody
        .replace(/\{\{\s*company\s*\}\}/g, company)
        .replace(/\{\{\s*name\s*\}\}/g, name)
        .replace(/\{\{\s*channel\s*\}\}/g, channel)
        .replace(/\{\{\s*email\s*\}\}/g, input.email)
      sendFollowupMail_(input.email, rule.autoMailSubject, renderedBody)
    }

    return {
      company: company,
      name: name,
      email: input.email,
      score: newScore,
      stage: nextStage,
      mqlNotified: mqlNotified,
    }
  } finally {
    lock.releaseLock()
  }
}

function findNurturingRule_(ruleSheet, eventCode) {
  const lastRow = ruleSheet.getLastRow()
  if (lastRow <= 1) return null
  const rows = ruleSheet.getRange(2, 1, lastRow - 1, 6).getValues()
  for (let i = 0; i < rows.length; i++) {
    const code = String(rows[i][0] || "").trim()
    const enabled = rows[i][5] !== false && String(rows[i][5] || "TRUE").toUpperCase() !== "FALSE"
    if (code === eventCode && enabled) {
      return {
        code: code,
        name: String(rows[i][1] || code).trim(),
        points: Number(rows[i][2] || 0),
        autoMailSubject: String(rows[i][3] || "").trim(),
        autoMailBody: String(rows[i][4] || "").trim(),
      }
    }
  }
  return null
}

/**
 * 最終接触日から一定日数（既定7日）以上空いた「初回獲得／育成中」リードを通知
 */
function runStaleLeadReminder() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const leadSheet = ss.getSheetByName(SHEET_LEADS)
  if (!leadSheet || leadSheet.getLastRow() <= 1) return

  const props = PropertiesService.getScriptProperties()
  const staleDays = Number(props.getProperty("STALE_DAYS") || DEFAULT_STALE_DAYS)
  const cutoff = new Date(Date.now() - staleDays * 24 * 60 * 60 * 1000)
  const cutoffStr = formatDateOnly_(cutoff)

  const rows = leadSheet.getRange(2, 1, leadSheet.getLastRow() - 1, 13).getValues()
  const staleList = []

  rows.forEach((r) => {
    const stage = String(r[5] || "").trim()
    if (stage !== STAGE_INITIAL && stage !== STAGE_NURTURING) return
    const lastContact = normalizeDateOnly_(r[9])
    if (lastContact && lastContact <= cutoffStr) {
      staleList.push(
        `・${r[1]} ${r[2]}様（${r[6]}点 / 経路:${r[4]} / 最終接触:${lastContact}）担当:${r[10] || "未割当"}`,
      )
    }
  })

  if (staleList.length === 0) return

  const text = `【育成フォロー漏れ注意：${staleDays}日以上未接触のリード ${staleList.length}件】\n${staleList.join("\n")}`
  notifySlack_(text)
  const salesEmail = props.getProperty("SALES_NOTIFY_EMAIL")
  if (salesEmail) {
    sendFollowupMail_(
      salesEmail,
      `【育成リマインド】${staleDays}日以上未接触のリード ${staleList.length}件`,
      text,
    )
  }
}

/* ==========================================================================
 * 通知・メール送信ヘルパー（Slack Incoming Webhook / Resend API / GmailApp）
 * ========================================================================== */

function notifySalesMqlLead_(lead) {
  const message =
    `🌱 MQL（商談候補）到達通知（${lead.score}点 / タッチ${lead.touchCount}回）\n` +
    `企業名：${lead.company}\n` +
    `氏名：${lead.name}\n` +
    `メール：${lead.email}\n` +
    `獲得チャネル：${lead.channel}\n` +
    (lead.topic ? `関心テーマ：${lead.topic}\n` : "") +
    `直近行動：${lead.actionLabel}\n` +
    `営業担当への引き渡し・個別フォローをご検討ください。`

  notifySlack_(message)

  const salesEmail = PropertiesService.getScriptProperties().getProperty("SALES_NOTIFY_EMAIL")
  if (salesEmail) {
    sendFollowupMail_(
      salesEmail,
      `【MQL到達通知】${lead.company} ${lead.name}様（${lead.score}点）`,
      message,
    )
  }
}

function notifySlack_(text) {
  const webhookUrl = String(
    PropertiesService.getScriptProperties().getProperty("SLACK_WEBHOOK_URL") || "",
  ).trim()
  if (!webhookUrl) return

  UrlFetchApp.fetch(webhookUrl, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({ text: text }),
    muteHttpExceptions: true,
  })
}

function sendFollowupMail_(toEmail, subject, body) {
  const props = PropertiesService.getScriptProperties()
  const resendKey = String(props.getProperty("RESEND_API_KEY") || "").trim()
  const fromEmail = String(props.getProperty("FROM_EMAIL") || "").trim()
  const fromName = String(props.getProperty("FROM_NAME") || "").trim()

  if (resendKey && fromEmail) {
    const res = UrlFetchApp.fetch("https://api.resend.com/emails", {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: `Bearer ${resendKey}` },
      payload: JSON.stringify({
        from: fromName ? `${fromName} <${fromEmail}>` : fromEmail,
        to: [toEmail],
        subject: subject,
        text: body,
      }),
      muteHttpExceptions: true,
    })
    if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) {
      throw new Error(`Resend送信エラー (HTTP ${res.getResponseCode()}): ${res.getContentText()}`)
    }
    return
  }

  const options = fromName ? { name: fromName } : {}
  GmailApp.sendEmail(toEmail, subject, body, options)
}

function parsePostPayload_(e) {
  if (!e) return {}
  if (e.postData && e.postData.contents) {
    const contentType = String(e.postData.type || "").toLowerCase()
    if (contentType.includes("application/json")) {
      return JSON.parse(e.postData.contents)
    }
  }
  return e.parameter || {}
}

function sanitizeRedirectUrl_(url) {
  const str = String(url || "").trim()
  if (!str) return ""
  if (/^https?:\/\//i.test(str)) return str
  return ""
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  )
}

function escapeHtml_(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
}

function formatNow_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
}

function formatDateOnly_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd")
}

function normalizeDateOnly_(val) {
  if (!val) return ""
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return formatDateOnly_(val)
  }
  return String(val).trim().replace(/\//g, "-").slice(0, 10)
}
