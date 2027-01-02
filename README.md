# Gmail → LINE WORKS 転送スクリプト

サロンボード（`yoyaku_system@salonboard.com`）からの予約・キャンセル通知メールを、LINE WORKS のトークルームに自動転送する Google Apps Script です。

---

## 前提条件

- Google アカウント（Gmail + Google Apps Script）
- LINE WORKS の以下の設定が完了していること
  - Developer Console でアプリ作成済み（Client ID / Client Secret 取得済み）
  - Service Account 作成済み・秘密鍵（PEM）発行済み
  - Bot 作成済み・トークルームへの招待済み

---

## セットアップ

### 1. GAS プロジェクトにファイルを貼り付ける

[Google Apps Script](https://script.google.com) で新規プロジェクトを作成し、デフォルトの `コード.gs` の中身を `main.js` の内容で上書きします。

### 2. スクリプトプロパティを登録する

「プロジェクトの設定」→「スクリプトプロパティ」に以下を登録します。

| キー | 値 |
|------|----|
| `CLIENT_ID` | LINE WORKS アプリの Client ID |
| `CLIENT_SECRET` | LINE WORKS アプリの Client Secret |
| `SERVICE_ACCOUNT` | `xxx@xxx.service.worksmobile.com` 形式 |
| `PRIVATE_KEY` | 秘密鍵の PEM 全文（注意: 下記参照） |
| `BOT_ID` | Bot の数字 ID |
| `CHANNEL_ID` | 送信先トークルームの ID |

> **PRIVATE_KEY の貼り付けについて**
> GAS の UI で貼り付けると改行がスペースになる場合がありますが、スクリプト側で自動的に PEM 形式へ再構築するため、そのまま貼り付けて問題ありません。

### 3. トリガーを設定する

「トリガー」→「トリガーを追加」から以下のように設定します。

- 実行する関数: `forwardGmailToLineWorks`
- イベントのソース: 時間主導型
- 種類: 分ベースのタイマー（例: 5 分おき）

---

## テスト

実際のメールや API を使わず、フォーマットだけ確認したい場合：

```
testFormat() を実行 → ログにメッセージ内容が出力される
```

LINE WORKS への送信まで含めてテストしたい場合：

```
testSend() を実行 → テストデータを実際にトークルームへ送信する
```

---

## 転送対象メール

次の条件をすべて満たすメールが対象です。

- 送信元が `yoyaku_system@salonboard.com`
- `◇ご予約内容` を含む
- 前回の確認時刻の 1 時間前以降に受信（初回や、失敗が続いた後は最大で過去 7 日分）

| 件名 | 動作 |
|------|------|
| `キャンセル` を含む | キャンセル通知としてフォーマット・送信 |
| それ以外 | 予約通知としてフォーマット・送信 |

### 二重送信の防止

送信に成功するたびに、メッセージ ID をスクリプトプロパティ `PROCESSED_MESSAGE_IDS` に保存し（最新 400 件）、保存済みのメールは転送しません。このプロパティは自動で作成されます。削除すると、検索範囲内のメールが再送されます。

転送済みメールのスレッドには `LW転送済み` ラベルも付きますが、これは目印で、二重送信の判定には使いません。ラベルを外しても再送はされません。

### Gmail の利用上限

Gmail の読み書きには 1 日あたりの上限があります（個人アカウントは 20,000 回、[公式の一覧](https://developers.google.com/apps-script/guides/services/quotas)）。超えると `Service invoked too many times for one day: gmail` エラーになり、上限が戻るまで転送が止まります。

これを避けるため、最後に正常に確認し終えた時刻をスクリプトプロパティ `LAST_CHECKED_AT`（自動で作成）に保存し、それ以降のメールだけを調べます。失敗したときは時刻を更新しないので、止まっていた間のメールも復旧後に転送されます（過去 7 日分まで）。
