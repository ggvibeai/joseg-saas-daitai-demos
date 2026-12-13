# SNS投稿キュー＆定時自動投稿一式（SocialDog代替）

このフォルダには、SocialDogの代替として使える **「管理画面（UIサンプル）」** と、自分のGoogleスプレッドシート＋GAS（Google Apps Script）に置いて公式APIキーを設定するだけで **実際にX・Threads・Instagramへ定時自動投稿まで動くスクリプト一式** を同梱しています。

---

## 同梱ファイル一覧

| ファイル                              | 役割                                                                                                                                           |
| ------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------- |
| `index.html` / `app.js` / `style.css` | ブラウザでそのまま動く管理画面（UIサンプル）。X（140字）／Threads（500字）の文字数チェック、予約キュー管理、ネタ帳テンプレ、CSV/JSON出力に対応 |
| `auto-post-gas.gs`                    | Googleスプレッドシート＋GASで動かす定時自動投稿スクリプト（**X API v2 / Threads API / Instagram Graph API** 対応・外部ライブラリ不要）         |
| `README.md`                           | 公式APIキー取得ページへのリンク付き設定手順（本ファイル）                                                                                      |

> **Web体験版との違いについて**
> ブログ上で公開しているWeb体験版（`https://ggvibeai.com/blog/static/demo/socialdog-daitai/`）は、ソースコードを入手して使う際の **UI（管理画面）サンプル** です。公開Webページのため安全上APIキーは入力できません。自動投稿まで実際に動かす場合は、このフォルダの `auto-post-gas.gs` を自分のGoogle環境へ配置してご利用ください。

---

## パート1：管理画面（UIサンプル）の使い方

1. このフォルダ内の `index.html` をブラウザで開きます（ダブルクリックでそのまま動きます）。
2. 「投稿作成・予約キュー登録」で文字数上限をチェックしながら1週間分の投稿ストックを作成します。
3. 「データ管理」からCSVをダウンロードし、そのままパート2のスプレッドシートへ取り込んで定時自動投稿へ回せます。

---

## パート2：自分の環境で「定時自動投稿」まで動かす手順（Googleスプレッドシート＋GAS）

### ステップ1：各SNSの公式APIキーを取得する

- **X（旧Twitter）API v2**
  - 公式ポータル：[X Developer Portal](https://developer.x.com/en/portal/dashboard)
  - アプリ権限を **Read and write** にして以下4つを発行：`API Key` / `API Key Secret` / `Access Token` / `Access Token Secret`
  - ※単なる投稿実行は無料枠の範囲で動きます。フォロワー推移の高度分析やキーワード監視まで行うにはX API有料プラン（月$200〜）が必要になるため、分析重視の場合はSocialDogを残す方が安くなります。
- **Threads API（Meta公式）**
  - 公式ポータル：[Meta for Developers](https://developers.facebook.com/)
  - 公式ドキュメント：[Threads API ドキュメント（Meta）](https://developers.facebook.com/docs/threads)
  - 取得する値：長期アクセストークン（`threads_basic` / `threads_content_publish` 権限）と `Threads User ID`
- **Instagram Graph API（Meta公式・プロアカウント必須）**
  - 公式ドキュメント：[Instagram API ドキュメント（Meta）](https://developers.facebook.com/docs/instagram-platform)

### ステップ2：Googleスプレッドシートへ `auto-post-gas.gs` を貼り付ける

1. 新しい [Googleスプレッドシート](https://sheets.new/) を作成します。
2. メニューの **「拡張機能」→「Apps Script」** を開き、初期の `コード.gs` を消して `auto-post-gas.gs` を丸ごと貼り付けて保存します。
3. スプレッドシートを再読み込みし、上部メニュー **「SNS自動投稿」→「1. 予約投稿シートを初期作成」** を実行します。
4. Apps Script左メニューの **「プロジェクトの設定」→「スクリプトプロパティ」** へ取得したAPIキーを登録します。
5. 上部メニュー **「SNS自動投稿」→「定期実行トリガーを設定（5分おき）」** を実行すれば、予約日時になった投稿が自動で配信されます。
