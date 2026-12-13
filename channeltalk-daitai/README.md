# FAQ即検索＆共有問い合わせ受信箱一式（チャネルトーク代替）

このフォルダには、チャネルトークの代替として使える **「管理画面（UIサンプル）」** と、自分のGoogleスプレッドシート＋GAS（Google Apps Script）に配置するだけで **Gmail未処理問い合わせの5分おき自動取込・Webチャット受付（`doPost`）・担当者自動割当・二重返信防止ロック付き返信・Slack即時通知まで実動作するスクリプト一式** を同梱しています。

---

## 同梱ファイル一覧

| ファイル                              | 役割                                                                                                                    |
| ------------------------------------- | ----------------------------------------------------------------------------------------------------------------------- |
| `index.html` / `app.js` / `style.css` | ブラウザでそのまま動く管理画面（UIサンプル）。FAQ即検索、定型返信文面ビルダー、問い合わせ対応台帳、CSV/JSON出力に対応   |
| `support-inbox-gas.gs`                | Googleスプレッドシート＋GASで動かす共有問い合わせ受信箱＆Webチャット受付スクリプト（外部ライブラリ不要・4.5分安全中断） |
| `README.md`                           | GAS・Slack Webhook・Webチャット埋め込み手順、上限・制約、4択損得ライン表（本ファイル）                                  |

> **Web体験版（UIサンプル）との違いについて**
> ブログ上で公開しているWeb体験版（`https://ob.ggvibeai.com/static/demo/channeltalk-daitai/`）は、ソースコードを入手して使う際の **UI（管理画面）サンプル** です。公開Webページのため安全上APIキーやWebhook URLは入力できず、入力データはお使いのブラウザ内（または選んだPCフォルダ）だけに保存され外部送信は一切行いません。実際のメール自動取込・Webチャット受付・返信送信・Slack通知を動かす場合は、このフォルダの `support-inbox-gas.gs` をご自身のGoogle環境へ配置してご利用ください。

---

## パート1：管理画面（UIサンプル）の使い方

1. このフォルダ内の `index.html` をブラウザで開きます（ダブルクリックで動作します）。
2. 「🔍 FAQ即検索＆返信文面ビルダー」で定型回答の検索と文面作成を試し、「📥 問い合わせ対応台帳」でステータス管理の操作感を確認します。
3. 「⚙️ データ管理」からCSV／JSON出力ができ、パート2のスプレッドシート運用への移行やバックアップに活用できます。

---

## パート2：自分のGoogle環境で実動作させる手順（Gmail＋GAS＋Slack＋Webチャット）

### ステップ1：Googleスプレッドシートへ `support-inbox-gas.gs` を配置する

1. 新しい [Googleスプレッドシート](https://sheets.new/) を作成します。
2. メニューの **「拡張機能」→「Apps Script」** を開き、初期の `コード.gs` を消して `support-inbox-gas.gs` の中身を丸ごと貼り付けて保存します。
3. スプレッドシートを再読み込みし、上部メニュー **「問い合わせ受信箱（チャネルトーク代替）」→「1. 管理シート一式を初期作成」** を実行します（初回のみGoogleの権限承認が必要です）。
   - `問い合わせ台帳` / `担当者・振分マスタ` / `送受信・処理ログ` の3シートが自動作成されます。

### ステップ2：Gmailの受信ラベルとSlack Incoming Webhookを用意する

1. Gmail側で問い合わせメールに自動付与するラベル（例：`問い合わせ`）を作成し、フィルタで `to:support@自社ドメイン` 等へ自動付与するよう設定します。
2. Slack通知を使う場合は、[Slack Incoming Webhooks 公式ドキュメント](https://api.slack.com/messaging/webhooks) の手順に沿ってSlackアプリを作成し、通知先チャンネルの **Webhook URL** を発行します（不要な場合は空欄のままで動作します）。

### ステップ3：スクリプト プロパティを設定する

1. Apps Script 左メニューの **「プロジェクトの設定」（歯車アイコン）→「スクリプト プロパティを追加」** を開きます。
2. 以下のプロパティを登録して保存します。
   - `GMAIL_SEARCH_QUERY`：例 `label:問い合わせ -label:GAS処理済`
   - `PROCESSED_LABEL`：`GAS処理済`（省略可）
   - `SLACK_WEBHOOK_URL`：ステップ2で発行したWebhook URL（任意）
   - `WIDGET_TOKEN`：Webチャット埋め込み用の任意の英数字文字列（任意・スパム対策）
   - `AUTO_ACK_WIDGET`：Webチャット受付時の自動確認メールを送る場合のみ `true`（既定はオフ）

### ステップ4：5分おき自動取込トリガーを登録して動作確認する

1. スプレッドシートの上部メニュー **「問い合わせ受信箱（チャネルトーク代替）」→「6. Slack通知の疎通テスト」** で通知を確認します。
2. 同メニュー **「2. 未処理メールを手動取込」** を実行し、`問い合わせ台帳` へ自動起票されることを確認します。
3. 同メニュー **「4. 5分おき自動取込トリガーを登録」** を実行すれば、以後は5分ごとに自動で未処理問い合わせを起票します。
4. 返信するときはJ列「返信下書き」に文面を入力し、対象行を選択してメニュー **「3. 選択行の返信下書きを送信（二重返信防止付き）」** を実行します。

### ステップ5（任意）：自社サイトへ最小チャットウィジェットを埋め込む（`doPost`）

1. Apps Script 右上の **「デプロイ」→「新しいデプロイ」** で **「ウェブアプリ」** を選び、以下で公開します。
   - 次のユーザーとして実行：**自分**
   - アクセスできるユーザー：**全員**
2. 発行された **ウェブアプリURL**（`https://script.google.com/macros/s/.../exec`）を、以下の最小HTMLサンプルの `GAS_ENDPOINT` に貼り付けて自社サイトへ設置します。

```html
<!-- 最小埋め込みチャットウィジェット（チャネルトーク代替GAS用） -->
<button
  id="chat-open-btn"
  style="position:fixed;right:20px;bottom:20px;z-index:9999;padding:12px 16px;border-radius:999px;border:none;background:#0d9488;color:#fff;font-weight:700;cursor:pointer;"
>
  💬 お問い合わせ
</button>
<div
  id="chat-box"
  style="display:none;position:fixed;right:20px;bottom:76px;z-index:9999;width:300px;background:#fff;border:1px solid #cbd5e1;border-radius:12px;box-shadow:0 8px 24px rgba(0,0,0,0.15);padding:14px;font-family:sans-serif;"
>
  <div style="font-weight:700;margin-bottom:8px;">お問い合わせフォーム</div>
  <input
    id="cw-name"
    placeholder="お名前"
    style="width:100%;box-sizing:border-box;margin-bottom:6px;padding:8px;border:1px solid #cbd5e1;border-radius:6px;"
  />
  <input
    id="cw-email"
    type="email"
    placeholder="メールアドレス"
    style="width:100%;box-sizing:border-box;margin-bottom:6px;padding:8px;border:1px solid #cbd5e1;border-radius:6px;"
  />
  <textarea
    id="cw-msg"
    rows="3"
    placeholder="ご質問内容をご入力ください"
    style="width:100%;box-sizing:border-box;margin-bottom:8px;padding:8px;border:1px solid #cbd5e1;border-radius:6px;"
  ></textarea>
  <button
    id="cw-send"
    style="width:100%;padding:9px;border:none;border-radius:6px;background:#0d9488;color:#fff;font-weight:700;cursor:pointer;"
  >
    送信する
  </button>
  <div id="cw-status" style="margin-top:6px;font-size:12px;color:#334155;"></div>
</div>
<script>
  const GAS_ENDPOINT = "https://script.google.com/macros/s/あなたのデプロイID/exec"
  const WIDGET_TOKEN = "" // スクリプトプロパティ WIDGET_TOKEN と一致させる（未設定なら空）
  document.getElementById("chat-open-btn").onclick = () => {
    const box = document.getElementById("chat-box")
    box.style.display = box.style.display === "none" ? "block" : "none"
  }
  document.getElementById("cw-send").onclick = async () => {
    const status = document.getElementById("cw-status")
    const message = document.getElementById("cw-msg").value.trim()
    if (!message) {
      status.textContent = "内容を入力してください。"
      return
    }
    status.textContent = "送信中..."
    try {
      await fetch(GAS_ENDPOINT, {
        method: "POST",
        mode: "no-cors",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({
          token: WIDGET_TOKEN,
          name: document.getElementById("cw-name").value.trim(),
          email: document.getElementById("cw-email").value.trim(),
          message,
          pageUrl: location.href,
        }),
      })
      status.textContent = "送信しました。担当者よりご連絡します。"
      document.getElementById("cw-msg").value = ""
    } catch (e) {
      status.textContent = "送信に失敗しました。時間をおいてお試しください。"
    }
  }
</script>
```

> **Webチャット方式の注意点**：GASの `doPost` は「非同期の受付（送信→スプレッドシート起票→メール等で返信）」です。ページ上でリアルタイムに会話が往復するWebSocket型チャット（チャネルトーク本家やChatwoot）とは異なります。

---

## パート3：GASの制約・Gmail送信上限と4択損得ライン

### GAS・Gmailの仕様上の制約と注意点

- **GAS 1回の実行時間上限（6分）**：本スクリプトは4.5分（270秒）で安全中断し、次回トリガーで再開する設計です。ただし同時アクセス集中時や大量メール一括処理には向きません。
- **Gmailの1日送信上限**：無料 `@gmail.com` は **1日100通まで**、Google Workspace有料版は **1日1,500通まで** です（Google公式クォータ）。自動受付メールや返信数が上限に近い場合はWorkspaceまたは別手段へ移行してください。
- **権限・監査・個人情報**：スプレッドシート共有権限の管理ミスに注意し、決済情報や要配慮個人情報のやり取りには使わないでください。

### 規模・要件別の4択損得ライン表

| 選択肢                                              | 向いている規模・要件                                                                           | 月額コスト目安                                                                                        | 主な制約・保守ハードル                                                                                                                                                 |
| --------------------------------------------------- | ---------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **① Gmail共有ラベル／Googleグループ（共同トレイ）** | 1〜2名・1日数件の最小問い合わせ対応                                                            | **0円**（Workspace利用時は既存契約内）                                                                | 担当者割当や二重返信防止・分析はほぼ手動                                                                                                                               |
| **② 本フォルダのGAS＋スプレッドシート**             | 2〜5名の少人数チーム・1日数十件のメール／非同期Webチャット受付                                 | **0円**                                                                                               | リアルタイム双方向チャット不可／GAS 6分上限／無料Gmail 1日100通上限                                                                                                    |
| **③ GitHub OSS「Chatwoot」（`chatwoot/chatwoot`）** | リアルタイムWebチャット・メール・SNS統合受信箱＋ヘルプセンターを席数課金なしで運用したいチーム | **月1,500〜3,000円前後**（推奨VPS 2〜4vCPU / 4〜8GB RAM）                                             | Community EditionはMITライセンス・エージェント数/会話数無制限。Docker/VPS構築・アップデート・SMTP設定は自己責任（高度なRBAC/SSO/SLA等の `enterprise/` 配下は商用契約） |
| **④ 本家チャネルトークを残す**                      | 電話CTI・AIエージェント（ALF）・EC購入履歴連動ポップアップ・厳格な権限・保守ゼロを重視         | **無料＋ 0円 / Startup 月20,000円（税別・年契約・創業3年以内）〜 / Business以上は要見積＋AI従量課金** | 席数・AI従量・マーケティング機能拡張で固定費が上がりやすい                                                                                                             |
