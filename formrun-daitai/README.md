# 問い合わせ対応ボード＆公開フォーム受信GAS一式（formrun代替）

このフォルダには、formrunの代替として使える **「問い合わせ対応ボード（UIサンプル）」** と、自分のGoogleスプレッドシート＋GAS（Google Apps Script）へ配置するだけで **自社サイトの公開HTMLフォームから受信→スプレッドシート自動記録→スパム対策→自動返信メール→社内メール＆Slack即時通知まで実際に動くスクリプト一式** を同梱しています。

---

## 同梱ファイル一覧

| ファイル                              | 役割                                                                                                                                                                                                                                                            |
| ------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `index.html` / `app.js` / `style.css` | ブラウザでそのまま動く問い合わせ対応ボード（UIサンプル）。未対応／対応中／返信待ち／完了の4列カンバン、返信テンプレート管理、CSV／JSONバックアップに対応                                                                                                        |
| `form-receiver-gas.gs`                | Googleスプレッドシート＋GAS Webアプリ（`doPost`）で動かす公開フォーム受信スクリプト（JSON / `application/x-www-form-urlencoded` 両対応・ハニーポット＆任意トークン検証・GmailApp / Resend API 自動返信・社内メール＆Slack Webhook即時通知・外部ライブラリ不要） |
| `README.md`                           | GAS Webアプリ公開手順・最小HTMLフォーム例・公式API直リンク・制約・4択損得ライン表（本ファイル）                                                                                                                                                                 |

> **Web体験版との違いについて**
> ブログ上で公開しているWeb体験版（`https://ob.ggvibeai.com/static/demo/formrun-daitai/`）は、ソースコードを入手して使う際の **UI（管理画面）サンプル** です。公開Webページのため安全上、外部送信やAPIキー入力はできず、入力データはお使いのブラウザ内（localStorage／PCフォルダ）にのみ保存されます。自社サイトから24時間お客さんの問い合わせを受信・自動返信・Slack通知したい場合は、本フォルダの `form-receiver-gas.gs` を自分のGoogle環境へ配置してご利用ください。

---

## パート1：問い合わせ対応ボード（UIサンプル）の使い方

1. このフォルダ内の `index.html` をブラウザで開きます（ダブルクリックでそのまま動きます）。
2. 電話・メール・LINE・店頭で受けた問い合わせの代理入力、担当者切替、差し込み変数付き返信テンプレートのコピー、Excel対応CSV／JSONバックアップを試せます。

---

## パート2：自分の環境で「公開問い合わせフォーム受信〜自動返信・Slack通知」を動かす手順

### ステップ1：Googleスプレッドシートへ `form-receiver-gas.gs` を貼り付ける

1. 新しい [Googleスプレッドシート](https://sheets.new/) を作成します。
2. メニューの **「拡張機能」→「Apps Script」** を開き、初期の `コード.gs` を消して `form-receiver-gas.gs` を丸ごと貼り付けて保存します。
3. スプレッドシートを再読み込みし、上部メニュー **「問い合わせフォーム受信」→「1. フォーム管理シート3種を初期作成」** を実行します（初回のみGoogleの権限承認が必要です）。
   - `問い合わせ一覧`：受付ID・日時・氏名・会社名・メール・種別・件名・内容・ステータス（未対応／対応中／返信待ち／完了）・担当者・通知結果を自動記録
   - `自動返信テンプレート`：申込者へ送る自動返信メールの件名・本文・完了メッセージをシート上で編集可能
   - `通知ログ`：自動返信・社内メール・Slack通知・スパム破棄の実行履歴を記録

### ステップ2：通知先・公式APIキーを設定する（任意）

Apps Script左メニューの **「プロジェクトの設定」→「スクリプト プロパティ」** に必要な項目を登録します。

- **Resend APIキー取得（公式）**：[Resend API Keys](https://resend.com/api-keys) ／ 独自ドメイン認証：[Resend Domains](https://resend.com/domains)
- **Slack通知URL取得（公式）**：[Slack Incoming Webhooks](https://api.slack.com/messaging/webhooks)

| プロパティ名           | 必須／任意    | 設定例・説明                                                                         |
| ---------------------- | ------------- | ------------------------------------------------------------------------------------ |
| `STAFF_NOTIFY_EMAIL`   | 推奨（任意）  | 社内担当者の通知先メールアドレス（例：`support@yourdomain.co.jp`）                   |
| `SLACK_WEBHOOK_URL`    | 任意          | Slack Incoming Webhook URL（`https://hooks.slack.com/services/...`）                 |
| `RESEND_API_KEY`       | Resend利用時  | ResendのAPIキー（`re_xxxxxxxxx`）。未設定時は自動で `GmailApp` を使用                |
| `RESEND_FROM`          | Resend利用時  | 認証済みドメインの送信元（例：`株式会社〇〇 <support@yourdomain.co.jp>`）            |
| `DELIVERY_PROVIDER`    | 任意          | `AUTO`（既定）／`GMAIL`／`RESEND`                                                    |
| `GMAIL_SENDER_NAME`    | 任意（Gmail） | GmailApp送信時の差出人表示名                                                         |
| `GMAIL_REPLY_TO`       | 任意          | 返信先メールアドレス                                                                 |
| `FORM_SECRET_TOKEN`    | 任意（推奨）  | 簡易スパム対策用の任意トークン文字列（HTMLフォームの隠し項目 `_token` と一致させる） |
| `AUTO_REPLY_ENABLED`   | 任意          | `true`（既定）で申込者へ自動返信、`false` で自動返信オフ                             |
| `TEST_RECIPIENT_EMAIL` | 任意          | メニューのテスト受信で使う宛先（未設定時は実行者のGoogleアカウント宛）               |

設定後、スプレッドシートの上部メニュー **「問い合わせフォーム受信」→「2. テスト受信＆通知を実行（動作確認）」** を実行し、シート追記・自動返信・Slack通知が動くことを確認してください。

### ステップ3：GAS Webアプリとして公開する（`全員` 公開）

1. Apps Script画面右上の **「デプロイ」→「新しいデプロイ」** をクリックします。
2. 種類の選択（歯車アイコン）から **「ウェブアプリ」** を選びます。
3. 以下のように設定して **「デプロイ」** を押します。
   - **次のユーザーとして実行**：`自分`
   - **アクセスできるユーザー**：`全員`（自社サイトの訪問者がGoogleログインなしで送信するため）
4. 発行された **ウェブアプリのURL（`https://script.google.com/macros/s/.../exec`）** をコピーします。

※コードを修正した場合は、「デプロイを管理」→「新しいバージョン」で再デプロイすると反映されます。

### ステップ4：自社サイトへ貼る最小HTMLフォーム例

発行したGAS WebアプリURLを `action`（または `fetch` 先）に設定します。ハニーポット欄（`name="website"`）は人間には見えない隠し項目で、ボットが入力すると自動で破棄されます。

```html
<form
  action="https://script.google.com/macros/s/あなたのデプロイID/exec"
  method="POST"
  style="max-width:520px;display:grid;gap:12px;"
>
  <!-- HTML画面で完了表示したい場合は response_mode=html を指定（省略時はJSON返却） -->
  <input type="hidden" name="response_mode" value="html" />
  <!-- FORM_SECRET_TOKEN を設定した場合のみ同じ値を指定 -->
  <input type="hidden" name="_token" value="" />
  <!-- スパム対策ハニーポット（人間は入力しない） -->
  <div style="position:absolute;left:-9999px;" aria-hidden="true">
    <label>Website <input type="text" name="website" tabindex="-1" autocomplete="off" /></label>
  </div>

  <label>お名前（必須）<input type="text" name="name" required /></label>
  <label>会社名<input type="text" name="company" /></label>
  <label>メールアドレス（必須）<input type="email" name="email" required /></label>
  <label>電話番号<input type="tel" name="phone" /></label>
  <label>
    お問い合わせ種別
    <select name="category">
      <option value="見積依頼">見積依頼</option>
      <option value="サービス相談">サービス相談</option>
      <option value="サポート">サポート</option>
      <option value="その他">その他</option>
    </select>
  </label>
  <label>件名<input type="text" name="subject" /></label>
  <label>お問い合わせ内容（必須）<textarea name="message" rows="5" required></textarea></label>
  <button type="submit">送信する</button>
</form>
```

---

## GASの制約・無料枠の上限・実務上の注意点

- **実行時間・同時実行制限**（[Google Apps Script クォータ公式](https://developers.google.com/apps-script/guides/services/quotas)）：
  - 1回の実行は **最大6分**、ユーザー単位の **同時実行は30件まで** です。テレビ放映や広告バズで1秒間に数十件同時送信が来る規模には不向きです。
- **自動返信・通知メールの1日送信上限**（[Google Workspace での Gmail 送信制限](https://support.google.com/a/answer/166852)）：
  - 無料の個人Gmail（`@gmail.com`）は **1日100通**、Google Workspaceは **1日1,500通** が目安です。申込者への自動返信＋社内メール通知の両方を `GmailApp` で送ると **1件あたり2通消費（無料Gmailで1日約50件が上限）** になります。
  - 無料 `@gmail.com` からの自動返信は迷惑メール判定されやすいため、本番運用では独自ドメイン認証済みの **Resend API**（無料枠：1日100通・月3,000通／Pro：月USD 20で月50,000通）の利用を推奨します。
- **スパム対策の限界**：本スクリプトのハニーポット＋任意トークンは簡易対策です。本格的なボット攻撃を防ぐには、Cloudflare Turnstile や Google reCAPTCHA の併用、または本家SaaS・Formbricks等の利用を検討してください。
- **ファイル添付・決済非対応**：履歴書や画像ファイルの受け取り、クレジットカード決済が必要な場合は本家SaaSを利用してください。

---

## 4択損得ライン表（Googleフォーム・配布GAS・GitHub OSS・本家formrun）

| 選択肢                                  | 月額目安                                                   | 向いている規模・要件                                                                                           | 強み・保守ハードル                                                                                                       |
| --------------------------------------- | ---------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------ |
| **① Googleフォーム**                    | **0円**                                                    | 月数件〜数十件、見た目や独自ドメインにこだわらない                                                             | 設定5分で運用開始・スパム対策もGoogle任せ。細かいHTMLカスタマイズや自社デザイン統一は不可                                |
| **② 本フォルダのGAS（＋Resend）**       | **0円**（Resend Pro時は月USD 20）                          | 月10〜300件程度、自社サイトのデザインに馴染むフォーム＋スプレッドシート管理＋Slack通知を0円で回したい          | VPS不要・データ自社管理。GAS制約（1回6分・同時実行30件・無料Gmail 1日100通上限）と簡易スパム対策の範囲内で運用           |
| **③ GitHub OSS「Formbricks」＋安いVPS** | **月約500〜1,000円**（VPS実費）                            | 月数百〜数千件、回答数無制限・条件分岐・綺麗なUIを自社サーバーで持ちたい                                       | `formbricks/formbricks`（AGPLv3コア）はツール代0円で回答数無制限。ただしDocker／VPS構築・SSL・アップデート保守は自己責任 |
| **④ 本家formrunを残す**                 | **月14,278円〜28,380円（税込）**（STARTER / PROFESSIONAL） | 複数拠点・大人数での二重返信防止ロック、ツール内メール送受信、reCAPTCHA、ISO 27001準拠のセキュリティ要件が必要 | 保守ゼロでチーム対応とメール到達率・セキュリティ認証を丸投げできる                                                       |
