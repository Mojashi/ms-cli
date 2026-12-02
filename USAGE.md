# ms-cli 使い方

Microsoft Teams、Outlook、Microsoft Graph、Forms を操作する macOS 向け CLI。

## セットアップ

### 前提条件

- macOS
- Node.js 22+ または Bun（ソースから実行する場合）

### インストール
```bash
cd ~/repos/ms-cli
bun install
```

PATHに登録済み (`~/.local/bin/ms-cli` → `~/repos/ms-cli/bin/ms-cli.mjs`)。
どこからでも `ms-cli` で実行可能。

## 認証

### 初回ログイン
```bash
ms-cli auth login
```

1. macOS のログイン専用 WebView が開く
2. Microsoft 365 アカウントを選択してログインする
3. Authorization Code + PKCE で access token と refresh token を取得する
4. `~/.ms-cli/config.json` にアカウント別で保存する

Device Code Flow、Teams プロセス、Chrome Cookie は使用しません。設定ファイルは mode `0600` で保存されます。

特定テナントへ直接ログインする場合:

```bash
ms-cli auth login --tenant <tenant-id-or-domain>
```

### ステータス確認
```bash
ms-cli auth status
```
各トークンの有効期限を表示。

### トークンリフレッシュ
```bash
ms-cli auth refresh
```
保存済み refresh token を使って skypetoken を再取得します。Graph、Outlook、Forms の access token は各機能の実行時に必要に応じて自動更新されます。

## Teams チャット

### チャット一覧
```bash
ms-cli chat list                    # 直近20件
ms-cli chat list -n 50              # 50件表示
ms-cli chat list -u                 # 未読のみ
ms-cli chat list -t chat            # 1:1/グループチャットのみ
ms-cli chat list -t channel         # チャネルのみ
ms-cli chat list -t meeting         # 会議チャットのみ
```

出力にはタイプ別アイコン、未読マーカー `[NEW]`、最新メッセージプレビューが含まれる。
各チャットの `id:` 行がメッセージ読み取り等に使うID。

### メッセージ読み取り
```bash
ms-cli chat read <conversation-id>          # 直近20件
ms-cli chat read <conversation-id> -n 50    # 50件
ms-cli chat read <conversation-id> --json   # JSON出力
```

未読メッセージには `[NEW]` タグ、画像付きメッセージには `[image: <object-id>]` タグが表示される。

### 画像ダウンロード
```bash
ms-cli chat download "https://jp-prod.asyncgw.teams.microsoft.com/v1/objects/.../views/imgo" -o image.jpg
ms-cli chat download <object-id> --out-dir ./images
ms-cli chat download <conversation-id> <message-id> --out-dir ./images
ms-cli chat download <conversation-id> --list              # 会話内の画像一覧を確認
```

Teams チャット内の AMS 画像を `Authorization: skype_token <token>` 付きで取得してローカルに保存する。`<message-id>` には `chat read` や `--list` の短縮 ID も使える。`--view` で AMS ビュー（既定 `imgo`、例 `imgpsh_fullsize_anim`）を指定でき、`-a` 省略時は登録済みテナントを自動で探索する。

### メッセージ検索
```bash
ms-cli chat search "脆弱性診断"                  # 1:1・グループ・チャネル・会議チャットを横断（新しい順に10件）
ms-cli chat search "見積" -n 30 --since 2026-11-01
ms-cli chat search "from:松原 デプロイ"          # KQL が使える（from:, sent>= など）
ms-cli chat search "見積" --json
```

Teams の検索ボックスと同じ Substrate 検索 API を使う（Graph の `/search/query` は Teams クライアントのトークンに `Chat.Read` がないため使えない）。
各結果の `conv:` は `chat read` に、チャネル投稿の `thread:` は `chat thread <conv> <thread>` にそのまま渡せる。

### メッセージ送信
```bash
ms-cli chat send <conversation-id> "メッセージ本文"
ms-cli chat send <conversation-id> "本文" --attach a.mp4 b.pdf   # 添付（自分の OneDrive の Microsoft Teams Chat Files に置き、組織内で共有。ファイルカードで表示）
ms-cli chat send <channel-conv-id> "本文" -r <親メッセージID>        # チャネルのスレッドへ返信
```

本文は Markdown として送る（見出し・太字 / 斜体 / 取り消し線・リスト（入れ子・番号付き・タスク）・リンク・引用・コード・表・区切り線）。チャット流の書き方もそのまま通る: 1 つの改行はそのまま改行、「・」「•」の行は箇条書き、リストの字下げはスペース 2 つで 1 段、本文中の HTML タグは文字として表示。引数の中の文字どおりの `\n` は改行になる。

### 既読にする
```bash
ms-cli chat mark-read <conversation-id>
```

## Outlook メール

Outlook REST API v2.0 を使用。MSAL refresh token から自動的にOutlookトークンを取得・更新する。

### メール一覧
```bash
ms-cli mail list                    # 受信トレイ 直近15件
ms-cli mail list -n 30              # 30件表示
ms-cli mail list -u                 # 未読のみ
ms-cli mail list -f sentitems       # 送信済みフォルダ
```

`[NEW]` マーカーで未読を表示。添付ファイルありは `[+]`、重要度高は `[!]`。

### メール本文を読む
```bash
ms-cli mail read <message-id>              # テキスト表示
ms-cli mail read <message-id> --json       # JSON出力
```

`mail list` や `mail search` の出力に含まれる `id:` をそのまま使う。

未送信の下書きは `mail list` / `mail search` / `mail read` で `DRAFT` 印が付き、差出人の代わりに「→ 宛先」が出る。印のない自分発のメールは送信済み。

### メール検索
```bash
ms-cli mail search "キーワード"              # 10件
ms-cli mail search "from:田中" -n 20        # 20件
```

### 下書き作成
```bash
ms-cli mail draft --to user@example.com -s "件名" -b "本文"
ms-cli mail draft --to user@example.com --cc boss@example.com -s "件名" -b "本文"
ms-cli mail draft --to user@example.com -s "件名" -b "<p>HTML本文</p>" --html
ms-cli mail draft --to user@example.com -s "件名" -b "本文" --importance High
ms-cli mail draft --to user@example.com -s "件名" -b "本文" --attach a.pdf b.xlsx  # 添付（1件150MBまで）
```

本文（`mail draft` / `mail compose` / `mail reply`）は `chat send` と同じく Markdown として HTML にする。`--html` を付けたときは書いた HTML をそのまま使う。

下書きフォルダの確認: `ms-cli mail list -f drafts`

### 返信の下書き
```bash
ms-cli mail reply <message-id> -b "返信本文"          # 全員返信（デフォルト）
ms-cli mail reply <message-id> -b "返信本文" --no-all # 送信者のみに返信
ms-cli mail reply <message-id> -b "返信本文" --attach a.pdf  # 添付つき
```

件名 (`RE: ...`)・宛先・引用本文は自動セット。作成後 `mail send <id>` で送信。

### 下書きを送信
```bash
ms-cli mail send <message-id>
```

`mail draft` で返される `id:` や `mail list -f drafts` のIDを指定。

### メール作成→即送信
```bash
ms-cli mail compose --to user@example.com -s "件名" -b "本文"
ms-cli mail compose --to user@example.com --cc cc@example.com -s "件名" -b "本文"
```

下書きを経由せず直接送信する。

### 送信確認と認証

以下の送信系コマンドは、認証ダイアログに中身（宛先・件名・添付・本文の先頭 240 字）を出したうえで **macOS の認証（パスワード・Touch ID・Apple Watch）** を求める:
- `ms-cli mail send` (下書き送信)
- `ms-cli mail compose` (即送信)
- `ms-cli chat send` (Teams メッセージ送信)

Claude Code 経由で実行された場合も同じ認証ダイアログが出て、ユーザーが中身を見て承認しない限り送信されない。キャンセル・5 分放置はいずれも送信しない。

## 予定表 (カレンダー)

Outlook CalendarView API を使用。

### 今日の予定
```bash
ms-cli cal today
```

### 今後の予定一覧
```bash
ms-cli cal list                     # 7日分
ms-cli cal list -d 14               # 14日分
ms-cli cal list -d 3 -n 50          # 3日分、最大50件
```

日付ごとにグループ表示。ステータス色分け: `[Busy]`=赤, `[Tentative]`=黄, `[Free]`=グレー。

### 予定の詳細
```bash
ms-cli cal read <event-id>          # 出席者・場所・本文表示
ms-cli cal read <event-id> --json   # JSON出力
```

### 他ユーザーのスケジュール確認
```bash
ms-cli cal schedule user1@example.com user2@example.com
ms-cli cal schedule user1@example.com -d 2026-03-01              # 日付指定
ms-cli cal schedule user1@example.com --start-hour 10 --end-hour 18  # 時間帯指定
```

30分刻みのビジュアルバーで空き/仮/ビジー/OOFを表示。

### 空きスロット検索
```bash
ms-cli cal find-slot user1@example.com user2@example.com             # 60分、5営業日
ms-cli cal find-slot user1@example.com --duration 30 --days 3        # 30分、3営業日
ms-cli cal find-slot user1@example.com --start-hour 10 --end-hour 15 # 10-15時の範囲
ms-cli cal find-slot user1@example.com --start-date 2026-03-01       # 開始日指定
```

全参加者が空いている共通スロットを自動検索。土日はスキップ。

## Claude Code との連携

このCLIはClaude CodeがBashツール経由で呼び出すことを想定。

```
# 例: Claude Codeに「未読チャットを確認して」と頼むと内部的に:
ms-cli chat list -u

# 例: 「山田さんからのメール探して」
ms-cli mail search "山田"

# 例: 特定チャットの最新メッセージを読む
ms-cli chat read 19:abc123@thread.v2 -n 5

# 例: 「今日の予定教えて」
ms-cli cal today

# 例: 「来週の予定は？」
ms-cli cal list -d 7

# 例: 「田中さんにメール下書きして」
ms-cli mail draft --to tanaka@example.com -s "件名" -b "本文"
```

## 設定ファイル

`~/.ms-cli/config.json`:
```json
{
  "version": 2,
  "current": "user@example.com",
  "accounts": {
    "user@example.com": {
      "skypeToken": "eyJ...",
      "refreshToken": "1.AWs...",
      "outlookToken": "eyJ...",
      "graphToken": "eyJ...",
      "formsToken": "eyJ...",
      "tenantId": "<your-tenant-id>",
      "region": "<region>",
      "chatServiceHost": "<region>.ng.msg.teams.microsoft.com"
    }
  }
}
```

## トークン有効期限

| トークン | 有効期間 | 自動更新 |
|---------|---------|---------|
| Teams skypetoken | 数時間〜約1日 | 期限切れ時または `auth refresh` で更新 |
| Graph / Outlook / Forms access token | 約1時間 | 各コマンド実行時に自動更新 |
| OAuth refresh token | 長期間 | access token更新時にローテーション |

## ファイル構成

```
~/repos/ms-cli/
├── bin/ms-cli.mjs          # CLI エントリポイント (PATH用)
├── src/
│   ├── index.ts            # commander サブコマンド定義
│   ├── api.ts              # Teams Chat API クライアント
│   ├── outlook-api.ts      # Outlook REST API クライアント
│   ├── auth.ts             # トークン管理・リフレッシュ
│   ├── oauth-webview.ts    # WebView + Authorization Code/PKCE
│   ├── config.ts           # 設定永続化 (~/.ms-cli/config.json)
│   ├── sharepoint-api.ts   # Microsoft Graph / SharePoint
│   └── forms-api.ts        # Microsoft Forms API
├── RESEARCH.md             # API調査結果
└── USAGE.md                # このファイル
```
