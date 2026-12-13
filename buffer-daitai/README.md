# SNS予約投稿カレンダー＆定時自動投稿一式（Buffer代替）

このフォルダには、Bufferの代替として使える **「管理画面（UIサンプル）」** と、自分のGoogleスプレッドシート＋GAS（Google Apps Script）に置いて公式APIキーを設定するだけで **実際に定時自動投稿まで動くスクリプト一式** を同梱しています。

---

## 同梱ファイル一覧

| ファイル | 役割 |
| --- | --- |
| `index.html` / `app.js` / `style.css` | ブラウザでそのまま動く管理画面（UIサンプル）。下書き作成・文字数カウント・チャネル管理・ハッシュタグ登録・CSV/JSON出力に対応 |
| `auto-post-gas.gs` | Googleスプレッドシート＋GASで動かす定時自動投稿スクリプト（**X API v2 / Threads API / Instagram Graph API** 対応・外部ライブラリ不要） |
| `README.md` | 公式APIキー取得ページへのリンク付き設定手順（本ファイル） |

> **Web体験版との違いについて**
> ブログ上で公開しているWeb体験版（`https://ggvibeai.com/blog/static/demo/buffer-daitai/`）は、ソースコードを入手して使う際の **UI（管理画面）サンプル** です。公開Webページのため安全上APIキーは入力できません。自動投稿まで実際に動かす場合は、このフォルダの `auto-post-gas.gs` を自分のGoogle環境へ配置してご利用ください。

---

## パート1：管理画面（UIサンプル）の使い方

1. このフォルダ内の `index.html` をブラウザで開きます（ダブルクリックでそのまま動きます）。
2. 「投稿作成・編集」で各SNSの文字数上限をチェックしながら下書き・予約案を作成します。
3. 「データ管理・CSV出力」からCSVをダウンロードすれば、そのままパート2のスプレッドシートへ取り込んで自動投稿へ回せます。

---

## パート2：自分の環境で「定時自動投稿」まで動かす手順（Googleスプレッドシート＋GAS）

### ステップ1：各SNSの公式APIキーを取得する

自動投稿したいSNSの公式開発者ポータルからAPIキー・アクセストークンを発行します。

- **X（旧Twitter）API v2**
  - 公式ポータル：[X Developer Portal](https://developer.x.com/en/portal/dashboard)
  - 取得する値（アプリ権限を **Read and write** にして発行）：
    1. `API Key`（Consumer Key）
    2. `API Key Secret`（Consumer Secret）
    3. `Access Token`
    4. `Access Token Secret`
- **Threads API（Meta公式）**
  - 公式ポータル：[Meta for Developers](https://developers.facebook.com/)
  - アプリを作成し「Threads API」ユースケースを追加して、長期アクセストークン（`threads_basic` / `threads_content_publish` 権限）と `Threads User ID` を取得します。
  - 公式ドキュメント：[Threads API ドキュメント（Meta）](https://developers.facebook.com/docs/threads)
- **Instagram Graph API（Meta公式・ビジネス／クリエイターアカウント必須）**
  - 公式ポータル：[Meta for Developers](https://developers.facebook.com/)
  - InstagramプロアカウントとFacebookページを連携し、Instagram Graph APIのアクセストークンと `Instagram Business Account ID` を取得します（※Instagram APIは公開アクセス可能な画像URLが必須です）。
  - 公式ドキュメント：[Instagram API ドキュメント（Meta）](https://developers.facebook.com/docs/instagram-platform)
- **LinkedIn等へ拡張したい場合（参考）**
  - 公式ポータル：[LinkedIn Developer Portal](https://www.linkedin.com/developers/)

### ステップ2：Googleスプレッドシートに `auto-post-gas.gs` を貼り付ける

1. 新しい [Googleスプレッドシート](https://sheets.new/) を作成します。
2. メニューの **「拡張機能」→「Apps Script」** を開きます。
3. 初期表示の `コード.gs` の中身をすべて消し、このフォルダの `auto-post-gas.gs` の中身を丸ごと貼り付けて保存（Cmd+S / Ctrl+S）します。
4. スプレッドシートの画面を再読み込みすると、上部メニューに **「SNS自動投稿」** が表示されます。
5. **「SNS自動投稿」→「1. 予約投稿シートを初期作成」** をクリックし、初回のみGoogleアカウントの実行権限を許可します。

### ステップ3：スクリプトプロパティに公式APIキーを登録する

APIキーはコード内に直接書かず、Apps Scriptの安全な保管場所（スクリプトプロパティ）へ登録します。

1. Apps Script画面の左メニュー **「プロジェクトの設定」（歯車アイコン）** を開きます。
2. 下部の **「スクリプト プロパティ」→「スクリプト プロパティを追加」** から、使いたいSNSのキーを登録します。

| SNS | プロパティ名 | 入れる値 |
| --- | --- | --- |
| X | `X_API_KEY` | Consumer Key（API Key） |
| X | `X_API_SECRET` | Consumer Secret（API Key Secret） |
| X | `X_ACCESS_TOKEN` | Access Token（Read and write権限） |
| X | `X_ACCESS_TOKEN_SECRET` | Access Token Secret |
| Threads | `THREADS_USER_ID` | ThreadsのユーザーID |
| Threads | `THREADS_ACCESS_TOKEN` | Threadsの長期アクセストークン |
| Instagram | `IG_USER_ID` | InstagramビジネスアカウントID |
| Instagram | `IG_ACCESS_TOKEN` | Instagram Graph APIのアクセストークン |

### ステップ4：テスト投稿と定時トリガーの登録

1. 「予約投稿一覧」シートの2行目に、テストしたいチャネル（`X` / `Threads` / `Instagram`）・本文・ハッシュタグを入力します。
2. その行を選択した状態で、メニュー **「SNS自動投稿」→「3. 選択中の1行だけテスト投稿」** を実行し、実際にSNSへ投稿されることを確認します。
3. 問題なく投稿できたら、メニュー **「SNS自動投稿」→「4. 定時トリガーを登録（15分おき）」** をクリックします。
4. 以降は、シートに「予約日時（例：`2026-12-20 09:00`）」と「ステータス＝`予約待ち`」を入れておくだけで、15分おきにチェックして自動投稿されます。

---

## AIに自社仕様へ改造を頼む手順

このフォルダ内のファイル（`index.html` / `app.js` / `style.css` / `auto-post-gas.gs`）を ChatGPT / Claude / Cursor 等へ渡して、日本語で指示するだけで拡張できます。

- 「`index.html` の画面から直接スプレッドシートへ保存できるように、GASのWebアプリ（`doGet` / `doPost`）と繋いで」
- 「LinkedIn API の投稿関数を `auto-post-gas.gs` に追加して」
- 「投稿エラーが起きたらメールやSlackへ通知する処理を追加して」

---

## 運用上の注意（Bufferを残すべき境界）

- X・Threads・Instagramの公式APIは、**API仕様変更・無料枠の上限変更・アクセストークンの有効期限更新** が発生します。
- APIキーの取得やトークン更新・保守まで自分で管理したくない場合や、10チャネル以上をチーム承認付きで毎日回す場合は、無理に自作せず **Bufferを継続利用する方が安全で低コスト** です。
- 本コードの利用・APIキーの管理・投稿内容の確認は自己責任でお願いいたします。
