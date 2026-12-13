# アンケート作成・回答集計ダッシュボード＆公開回答受信GAS一式（Questant代替）

このフォルダには、Questantの代替として使える **「アンケート回答集計ダッシュボード（UIサンプル）」** と、自分のGoogleスプレッドシート＋GAS（Google Apps Script）へ配置するだけで **自社サイトの公開アンケートフォームから回答受信→スプレッドシート自動記録＆リアルタイム集計→スパム対策→自動お礼メール→社内メール＆Slack即時通知（低評価★1〜2は要フォロー強調）まで実際に動くスクリプト一式** を同梱しています。

---

## 同梱ファイル一覧

| ファイル                              | 役割                                                                                                                                                                                                                                                                                        |
| ------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `index.html` / `app.js` / `style.css` | ブラウザでそのまま動くアンケート回答集計ダッシュボード（UIサンプル）。平均満足度・高評価率・要フォロー件数のKPI、スコア分布グラフ、CSV／JSONバックアップに対応                                                                                                                              |
| `form-receiver-gas.gs`                | Googleスプレッドシート＋GAS Webアプリ（`doPost`）で動かす公開アンケート受信＆集計スクリプト（JSON / `application/x-www-form-urlencoded` 両対応・ハニーポット＆任意トークン検証・自動集計サマリー・GmailApp / Resend API お礼メール・社内メール＆Slack Webhook即時通知・外部ライブラリ不要） |
| `README.md`                           | GAS Webアプリ公開手順・最小HTMLアンケートフォーム例・公式API直リンク・制約・4択損得ライン表（本ファイル）                                                                                                                                                                                   |

> **Web体験版との違いについて**
> ブログ上で公開しているWeb体験版（`https://ob.ggvibeai.com/static/demo/questant-daitai/`）は、ソースコードを入手して使う際の **UI（管理画面）サンプル** です。公開Webページのため安全上、外部送信やAPIキー入力はできず、入力データはお使いのブラウザ内（localStorage）にのみ保存されます。自社サイトやセミナー後QRコードから直接アンケート回答を集め、スプレッドシート集計・自動お礼メール・Slack通知まで動かしたい場合は、本フォルダの `form-receiver-gas.gs` を自分のGoogle環境へ配置してご利用ください。

---

## パート1：アンケート回答集計ダッシュボード（UIサンプル）の使い方

1. このフォルダ内の `index.html` をブラウザで開きます（ダブルクリックでそのまま動きます）。
2. アンケート企画マスタ・属性セグメントの編集、紙や電話で受けた回答の登録、スコア分布バーの確認、Excel対応CSV／JSONバックアップを試せます。

---

## パート2：自分の環境で「公開アンケート受信〜自動集計・通知」を動かす手順

### ステップ1：Googleスプレッドシートへ `form-receiver-gas.gs` を貼り付ける

1. 新しい [Googleスプレッドシート](https://sheets.new/) を作成します。
2. メニューの **「拡張機能」→「Apps Script」** を開き、初期の `コード.gs` を消して `form-receiver-gas.gs` を丸ごと貼り付けて保存します。
3. スプレッドシートを再読み込みし、上部メニュー **「アンケート受信・集計」→「1. アンケート管理シート4種を初期作成」** を実行します（初回のみGoogleの権限承認が必要です）。
   - `アンケート回答`：回答ID・日時・アンケート名・回答者名・メール・属性・総合満足度（1〜5）・評価区分・コメント・対応ステータスを自動記録
   - `集計サマリー`：総回答数・平均満足度・高評価率（★4〜5）・要フォロー件数（★1〜2）・★1〜★5別件数を数式で自動集計
   - `自動返信テンプレート`：メールアドレス入力者へ送るお礼メール件名・本文・完了メッセージを編集可能
   - `通知ログ`：自動お礼メール・社内通知・スパム破棄の実行履歴を記録

### ステップ2：通知先・公式APIキーを設定する（任意）

Apps Script左メニューの **「プロジェクトの設定」→「スクリプト プロパティ」** に必要な項目を登録します。

- **Resend APIキー取得（公式）**：[Resend API Keys](https://resend.com/api-keys) ／ 独自ドメイン認証：[Resend Domains](https://resend.com/domains)
- **Slack通知URL取得（公式）**：[Slack Incoming Webhooks](https://api.slack.com/messaging/webhooks)

| プロパティ名           | 必須／任意    | 設定例・説明                                                                             |
| ---------------------- | ------------- | ---------------------------------------------------------------------------------------- |
| `STAFF_NOTIFY_EMAIL`   | 推奨（任意）  | 社内担当者の通知先メールアドレス（★1〜2の回答は件名に `【要フォロー★1〜2】` が付きます） |
| `SLACK_WEBHOOK_URL`    | 任意          | Slack Incoming Webhook URL（`https://hooks.slack.com/services/...`）                     |
| `RESEND_API_KEY`       | Resend利用時  | ResendのAPIキー（`re_xxxxxxxxx`）。未設定時は自動で `GmailApp` を使用                    |
| `RESEND_FROM`          | Resend利用時  | 認証済みドメインの送信元（例：`株式会社〇〇 <survey@yourdomain.co.jp>`）                 |
| `DELIVERY_PROVIDER`    | 任意          | `AUTO`（既定）／`GMAIL`／`RESEND`                                                        |
| `GMAIL_SENDER_NAME`    | 任意（Gmail） | GmailApp送信時の差出人表示名                                                             |
| `GMAIL_REPLY_TO`       | 任意          | 返信先メールアドレス                                                                     |
| `FORM_SECRET_TOKEN`    | 任意（推奨）  | 簡易スパム対策用の任意トークン文字列（HTMLフォームの隠し項目 `_token` と一致させる）     |
| `AUTO_REPLY_ENABLED`   | 任意          | `true`（既定）でメール入力者へ自動お礼メール、`false` でオフ                             |
| `TEST_RECIPIENT_EMAIL` | 任意          | メニューのテスト受信で使う宛先（未設定時は実行者のGoogleアカウント宛）                   |

設定後、スプレッドシートの上部メニュー **「アンケート受信・集計」→「2. テスト回答受信＆通知を実行（動作確認）」** を実行し、`アンケート回答` への追記・`集計サマリー` の自動更新・通知を確認してください。

### ステップ3：GAS Webアプリとして公開する（`全員` 公開）

1. Apps Script画面右上の **「デプロイ」→「新しいデプロイ」** をクリックします。
2. 種類の選択（歯車アイコン）から **「ウェブアプリ」** を選びます。
3. 以下のように設定して **「デプロイ」** を押します。
   - **次のユーザーとして実行**：`自分`
   - **アクセスできるユーザー**：`全員`（回答者がGoogleログインなしで送信するため）
4. 発行された **ウェブアプリのURL（`https://script.google.com/macros/s/.../exec`）** をコピーします。

### ステップ4：自社サイトへ貼る最小HTMLアンケートフォーム例

```html
<form
  action="https://script.google.com/macros/s/あなたのデプロイID/exec"
  method="POST"
  style="max-width:520px;display:grid;gap:12px;"
>
  <input type="hidden" name="response_mode" value="html" />
  <input type="hidden" name="survey" value="導入後30日 顧客満足度アンケート" />
  <input type="hidden" name="_token" value="" />
  <!-- スパム対策ハニーポット（人間は入力しない） -->
  <div style="position:absolute;left:-9999px;" aria-hidden="true">
    <label>Website <input type="text" name="website" tabindex="-1" autocomplete="off" /></label>
  </div>

  <label>お名前（任意・匿名可）<input type="text" name="name" placeholder="匿名可" /></label>
  <label>メールアドレス（任意・お礼メール送付先）<input type="email" name="email" /></label>
  <label>
    属性
    <select name="segment">
      <option value="既存顧客（法人・10名未満）">既存顧客（法人・10名未満）</option>
      <option value="既存顧客（個人事業主）">既存顧客（個人事業主）</option>
      <option value="セミナー参加者">セミナー参加者</option>
    </select>
  </label>
  <label>
    総合満足度（必須）
    <select name="score" required>
      <option value="5">★5（大変満足）</option>
      <option value="4">★4（満足）</option>
      <option value="3">★3（ふつう）</option>
      <option value="2">★2（やや不満）</option>
      <option value="1">★1（不満）</option>
    </select>
  </label>
  <label>ご意見・改善要望<textarea name="message" rows="4"></textarea></label>
  <button type="submit">回答を送信する</button>
</form>
```

---

## GASの制約・無料枠の上限・実務上の注意点

- **実行時間・同時実行制限**（[Google Apps Script クォータ公式](https://developers.google.com/apps-script/guides/services/quotas)）：
  - 1回の実行は **最大6分**、ユーザー単位の **同時実行は30件まで** です。セミナー会場で数百人が一斉に同じ秒に送信するような場合はアクセス集中で弾かれる可能性があります（その場合は Googleフォーム または Formbricks 等の利用を推奨）。
- **自動返信・通知メールの1日送信上限**（[Google Workspace での Gmail 送信制限](https://support.google.com/a/answer/166852)）：
  - 無料の個人Gmail（`@gmail.com`）は **1日100通**、Google Workspaceは **1日1,500通** が目安です。回答お礼＋社内メール通知の両方を `GmailApp` で送ると **1件あたり2通消費（無料Gmailで1日約50件が上限）** になります。
  - 無料 `@gmail.com` からの自動返信は迷惑メール判定されやすいため、本番では独自ドメイン認証済みの **Resend API**（無料枠：1日100通・月3,000通／Pro：月USD 20で月50,000通）の利用、または匿名アンケートで自動返信オフ（`AUTO_REPLY_ENABLED=false`）＋Slack通知のみにする運用が安全です。
- **高度な条件分岐・パネル調査は対象外**：複雑な多重ロジック分岐や、マクロミル等の外部モニターへのパネル調査が必要な場合は本家Questantを残してください。

---

## 4択損得ライン表（Googleフォーム・配布GAS・GitHub OSS・本家Questant）

| 選択肢                                  | 料金目安                                                         | 向いている規模・要件                                                                    | 強み・保守ハードル                                                                                                       |
| --------------------------------------- | ---------------------------------------------------------------- | --------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------ |
| **① Googleフォーム**                    | **0円**                                                          | 月数件〜数百件、セミナー会場での同時回答、デザインにこだわらない                        | 設定5分で運用開始・高負荷でも落ちない・スプレッドシート自動連携。自社デザイン統一や細かいHTML調整は不可                  |
| **② 本フォルダのGAS（＋Resend）**       | **0円**（Resend Pro時は月USD 20）                                | 月10〜300件程度、自社サイトに馴染むアンケート＋自動集計＋低評価Slack通知を0円で回したい | VPS不要・データ自社管理。GAS制約（1回6分・同時実行30件・無料Gmail 1日100通上限）の範囲内で運用                           |
| **③ GitHub OSS「Formbricks」＋安いVPS** | **月約500〜1,000円**（VPS実費）                                  | 月数百〜数千件、回答数無制限・条件分岐・綺麗なアンケートUIを自社サーバーで持ちたい      | `formbricks/formbricks`（AGPLv3コア）はツール代0円で回答数無制限。ただしDocker／VPS構築・SSL・アップデート保守は自己責任 |
| **④ 本家Questantを残す**                | **年額55,000円〜217,800円（税込）**（月換算約4,583円〜18,150円） | マクロミルモニターへの外部パネル調査、専門設問テンプレ・クロス集計を保守ゼロで使いたい  | リサーチ大手固有のモニター配信と自動レポート機能を保守不要で利用できる                                                   |
