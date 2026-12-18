# マウスなし操作・統合チートシート

> CMD / PowerShell / WSL / VS Code / Docker のコマンドを、同じ目的で比較しながら覚える実務用リファレンス。

:::message
**最短ルート**：基本暗記 → 4環境比較 → シーン別実践 → Docker基本。
ログの原本を変更したくない場合は、`more`・`Get-Content`・`less` で閲覧します。
:::

## 目次

- [教えるための講師用ガイド](#教えるための講師用ガイド)

- [コマンドの意味と役割](#コマンドの意味と役割)
- [朝便利：マウスなしルーティン](#朝便利マウスなしルーティン)

- [マウスなし一人練習：基本・応用・マニアック](#マウスなし一人練習基本応用マニアック)
- [削除・上書きの危険操作](#削除上書きの危険操作)

- [マウスなし操作・シーン別ツール別完全版](#マウスなし操作シーン別ツール別完全版)
- [一人特訓：初級・中級・応用](#一人特訓初級中級応用)

- [はじめに（添付CSVと統合）](#intro)
- [最初に覚えること](#quickstart)
- [基本暗記：最優先で覚えるコマンド](#memorize)
- [Docker基本：コンテナ操作と調査](#docker)
- [4環境比較：CMD・PowerShell・WSL・VS Code](#comparison)
- [シーン別実践：実務の操作パターン](#scenes)
- [コマンド一覧：目的別リファレンス](#commands)
- [注意事項](#notes)

---

## マウスなし操作・シーン別ツール別完全版

:::message
**練習の順番**：初級（確認だけ）→中級（検索・ログ）→応用（原因調査）。最初は読み取り系コマンドだけを実行します。
:::

### ツール別ショートカット・コマンド一覧

| ツール | シーン | キー・コマンド | できること | 注意 |
|---|---|---|---|---|
| Windows | スタートメニュー | `Win` | アプリを名前で検索してEnter |  |
| Windows | エクスプローラーを開く | `Win+E` | ファイル管理画面を開く |  |
| Windows | アプリ切替 | `Alt+Tab` | 起動中のウィンドウを切り替える |  |
| Windows | ウィンドウ最大化 | `Win+↑` | 画面を最大化 |  |
| Windows | ウィンドウ左右に配置 | `Win+← / Win+→` | 左右に整列 |  |
| Windows | デスクトップ表示 | `Win+D` | すべての窓を一時的に隠す |  |
| Windows | 設定 | `Win+I` | Windows設定を開く |  |
| Windows | 画面ロック | `Win+L` | 席を離れるときにロック |  |
| Windows | スクリーンショット | `Win+Shift+S` | 範囲を選んで撮影 | 範囲選択はマウス等が必要な場合あり |
| Windows | クリップボード履歴 | `Win+V` | コピー履歴を開く | 初回は有効化が必要 |
| Windows | ファイル名変更 | `F2` | 選択したファイルの名前を変更 |  |
| Windows | アドレスバーに移動 | `Alt+D` | エクスプローラーでパス入力 |  |
| Windows | 検索欄へ | `Ctrl+F` | エクスプローラーで検索 | 環境によりCtrl+Eも可 |
| Windows | 新規フォルダ | `Ctrl+Shift+N` | フォルダを作成 |  |
| Windows | 削除 | `Delete` | ごみ箱へ移動（設定次第） | Shift+Deleteは完全削除の可能性 |
| Windows | ファイルのプロパティ | `Alt+Enter` | サイズ・属性等を表示 |  |
| Chrome | アドレスバー | `Ctrl+L` | URLや検索語を入力 |  |
| Chrome | 新しいタブ | `Ctrl+T` | タブを開く |  |
| Chrome | タブを閉じる | `Ctrl+W` | 現在のタブを閉じる |  |
| Chrome | 閉じたタブを復元 | `Ctrl+Shift+T` | 直前に閉じたタブを再度開く |  |
| Chrome | タブ移動 | `Ctrl+Tab / Ctrl+Shift+Tab` | 次/前のタブ |  |
| Chrome | ページ内検索 | `Ctrl+F` | ページ内の語句を検索 |  |
| Chrome | 更新 | `Ctrl+R` | ページ再読み込み | フォームの状態に注意 |
| Chrome | 履歴 | `Ctrl+H` | 閲覧履歴 |  |
| Chrome | ダウンロード一覧 | `Ctrl+J` | ダウンロード状況 |  |
| Chrome | ブックマーク | `Ctrl+D` | 現在ページを保存 |  |
| Chrome | 拡大縮小 | `Ctrl++ / Ctrl+- / Ctrl+0` | 表示倍率を調整・戻す |  |
| Chrome | 開発者ツール | `F12` | HTML要素や通信を調査 |  |
| Excel | セル移動 | `矢印キー / Tab / Enter` | セル間を移動 |  |
| Excel | 編集 | `F2` | 選択セルの内容を編集 |  |
| Excel | 行の先頭 | `Home` | 現在行の先頭へ |  |
| Excel | 表の端へ | `Ctrl+矢印` | データ領域の端へ | 空白セルにより移動先が変わる |
| Excel | 最終使用セル | `Ctrl+End` | 使用範囲の末尾へ |  |
| Excel | 検索 | `Ctrl+F` | シート内を検索 |  |
| Excel | 置換 | `Ctrl+H` | 値を置換 | 一括置換前に対象を確認 |
| Excel | フィルター | `Ctrl+Shift+L` | オートフィルター切替 | 範囲を選んでから実行 |
| Excel | テーブル作成 | `Ctrl+T` | 表をテーブル化 |  |
| Excel | 行を選択 | `Shift+Space` | 現在行全体を選択 |  |
| Excel | 列を選択 | `Ctrl+Space` | 現在列全体を選択 |  |
| Excel | 新規シート | `Shift+F11` | ワークシートを追加 |  |
| Excel | シート切替 | `Ctrl+PageDown / Ctrl+PageUp` | 次/前のシート | Web版・ブラウザーとの競合に注意 |
| Excel | 上書き保存 | `Ctrl+S` | ファイルを保存 | 原本上書きに注意 |
| Excel | 数式表示切替 | `Ctrl+`` | 数式/結果の表示を切替 | キーボード配列でキー位置が異なる |
| CMD | 現在位置 | `cd` | カレントフォルダを確認 |  |
| CMD | 移動 | `cd /d "C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log"` | ログフォルダへ移動 |  |
| CMD | 一覧 | `dir /b *.log` | ログ名だけ表示 |  |
| CMD | 曖昧検索 | `dir /b *20261217*.log` | 日付を含む名前を検索 |  |
| CMD | 1件閲覧 | `more 20212171647.ums7.log` | 内容を書き換えず表示 |  |
| CMD | ログ内検索 | `findstr /n /i "ERROR" *.log` | エラー行を探す |  |
| CMD | コピー | `copy 元.log コピー.log` | バックアップを作る | 既存ファイルの上書き注意 |
| PowerShell | 現在位置 | `Get-Location` | 現在の場所を確認 |  |
| PowerShell | 一覧 | `Get-ChildItem -File *.log` | ログ一覧 |  |
| PowerShell | 1件だけ選ぶ | `Get-ChildItem -File *20261217*.log &#124; Select-Object -First 1` | 最初の候補を取得 | 選択順を確認 |
| PowerShell | 末尾20行 | `Get-Content .\202612171434error.log -Tail 20` | 最新付近を表示 |  |
| PowerShell | 追尾 | `Get-Content .\202612171434error.log -Tail 10 -Wait` | 追加行を監視 | Ctrl+Cで終了 |
| PowerShell | 今日の更新 | `Get-ChildItem -File *.log &#124; Where-Object LastWriteTime -ge (Get-Date).Date` | 今日更新されたログ |  |
| WSL | 起動 | `wsl` | 既定Linux環境へ | WSL導入済み前提 |
| WSL | Windows側へ移動 | `cd "/mnt/c/Users/y-ishiguro/Downloads/20261214_鮫島さん/log"` | Windowsのログへ移動 |  |
| WSL | 一覧 | `ls -la` | 隠しファイルも表示 |  |
| WSL | ファイル検索 | `find . -maxdepth 1 -name "*20261217*.log"` | 名前で曖昧検索 |  |
| WSL | 閲覧 | `less 20212171647.ums7.log` | qで終了 |  |
| WSL | エラー検索 | `grep -in "ERROR" -- *.log` | 該当行を表示 |  |
| WSL | 末尾監視 | `tail -n 20 -f 202612171434error.log` | 追尾 | Ctrl+Cで終了 |
| VS Code | ファイルを開く | `Ctrl+P` | 名前でクイックオープン | フォルダを開いておく |
| VS Code | 全体検索 | `Ctrl+Shift+F` | ワークスペースを検索 |  |
| VS Code | ファイル内検索 | `Ctrl+F` | 現在のファイルを検索 |  |
| VS Code | ターミナル | `Ctrl+`` | 統合ターミナル |  |
| VS Code | コマンドパレット | `Ctrl+Shift+P` | 機能を名前で実行 |  |
| VS Code | サイドバー | `Ctrl+B` | 表示切替 |  |
| VS Code | 行へ移動 | `Ctrl+G` | 行番号を入力 |  |
| VS Code | コメント切替 | `Ctrl+/` | 選択行をコメント化 | 言語による |
| VS Code | Markdownプレビュー | `Ctrl+Shift+V` | Markdownを表示 |  |
| VS Code | 保存 | `Ctrl+S` | 編集内容を保存 | 閲覧だけなら保存しない |
| Git | 状態確認 | `git status` | 変更・ステージ状態を確認 |  |
| Git | 差分 | `git diff` | 未ステージの変更を見る |  |
| Git | 履歴 | `git log --oneline -5` | 最近5件のコミット |  |
| Git | ブランチ | `git branch` | ローカルブランチ一覧 |  |
| Git | ステージ | `git add ファイル名` | 変更をコミット対象へ |  |
| Git | コミット | `git commit -m "説明"` | ローカル履歴に記録 |  |
| Git | 取得 | `git fetch` | リモート情報を取得 | ネット接続が必要 |
| Git | 反映 | `git pull` | 取得して統合 | 競合・変更に注意 |
| Git | 送信 | `git push` | リモートに反映 | 共有先に影響 |
| Docker | 稼働確認 | `docker version` | Client/Serverを確認 |  |
| Docker | 全コンテナ | `docker ps -a` | 停止中も表示 |  |
| Docker | イメージ一覧 | `docker images` | ローカルイメージ一覧 |  |
| Docker | ログ | `docker logs --tail 50 コンテナ名` | 直近50行 |  |
| Docker | ログ追尾 | `docker logs -f コンテナ名` | ログを監視 | Ctrl+Cで終了 |
| Docker | 状態調査 | `docker inspect コンテナ名` | 設定・状態を確認 |  |
| Docker | リソース | `docker stats --no-stream` | CPU/メモリ確認 |  |
| Docker | Compose一覧 | `docker compose ps` | サービス一覧 | Compose設定ファイルが必要 |
| Docker | Composeログ | `docker compose logs --tail 50` | サービスのログ |  |
| Docker | 起動 | `docker start コンテナ名` | 既存コンテナを起動 | 業務影響に注意 |
| Docker | 停止 | `docker stop コンテナ名` | 停止 | 業務影響に注意 |
| Docker | 削除 | `docker rm コンテナ名` | 停止済みコンテナを削除 | 要注意 |

## 一人特訓：初級・中級・応用

:::message alert
削除・上書き・Docker停止などは業務環境で無断実行しないでください。練習は確認コマンド中心です。
:::

### 練習01｜初級｜Windows
**課題**：Win+Eでエクスプローラーを開き、Alt+Dでログフォルダのパスを入力
**完了条件**：ログフォルダのファイルが表示される
**操作**：`Win+E → Alt+D → パス → Enter`
**リスク**：確認のみ

### 練習02｜初級｜CMD
**課題**：現在位置を表示し、*.logの名前一覧を出す
**完了条件**：cd と dir /b *.log が使える
**操作**：`cd → dir /b *.log`
**リスク**：確認のみ

### 練習03｜初級｜CMD
**課題**：20261217を含むファイルを曖昧検索
**完了条件**：候補が表示される
**操作**：`dir /b *20261217*.log`
**リスク**：確認のみ

### 練習04｜初級｜CMD
**課題**：20212171647.ums7.logを変更せず読む
**完了条件**：内容が表示される
**操作**：`more 20212171647.ums7.log`
**リスク**：確認のみ

### 練習05｜初級｜Chrome
**課題**：新規タブを開き、アドレスバーに移動して検索
**完了条件**：検索結果が表示される
**操作**：`Ctrl+T → Ctrl+L → 検索語 → Enter`
**リスク**：確認のみ

### 練習06｜初級｜Excel
**課題**：Ctrl+Fで「Docker」を検索し、次のシートに移動
**完了条件**：検索とシート切替ができる
**操作**：`Ctrl+F / Ctrl+PageDown`
**リスク**：確認のみ

### 練習07｜初級｜VS Code
**課題**：Markdownを開きプレビューする
**完了条件**：プレビューが表示される
**操作**：`Ctrl+P → .md → Enter → Ctrl+Shift+V`
**リスク**：確認のみ

### 練習08｜中級｜PowerShell
**課題**：17日のログ候補の最初の1件だけ選ぶ
**完了条件**：1件のFileInfoが出る
**操作**：`Get-ChildItem -File *20261217*.log | Select-Object -First 1`
**リスク**：確認のみ

### 練習09｜中級｜PowerShell
**課題**：errorログの最後20行を確認
**完了条件**：最後の20行が表示される
**操作**：`Get-Content .\202612171434error.log -Tail 20`
**リスク**：確認のみ

### 練習10｜中級｜WSL
**課題**：Windows側logフォルダへ移動して一覧を見る
**完了条件**：ls -laが表示される
**操作**：`cd /mnt/c/Users/y-ishiguro/Downloads/20261214_鮫島さん/log && ls -la`
**リスク**：確認のみ

### 練習11｜中級｜WSL
**課題**：ERRORという文字を含む行を探す
**完了条件**：行番号付きの一致結果
**操作**：`grep -in "ERROR" -- *.log`
**リスク**：確認のみ

### 練習12｜中級｜VS Code
**課題**：ワークスペース内でERRORを全文検索
**完了条件**：検索結果が一覧で出る
**操作**：`Ctrl+Shift+F → ERROR`
**リスク**：確認のみ

### 練習13｜中級｜Git
**課題**：変更状態と直近履歴を確認
**完了条件**：statusとlogが表示される
**操作**：`git status → git log --oneline -5`
**リスク**：確認のみ

### 練習14｜中級｜Docker
**課題**：全コンテナとイメージを表示
**完了条件**：ps -aとimagesの結果が出る
**操作**：`docker ps -a → docker images`
**リスク**：確認のみ

### 練習15｜中級｜Docker
**課題**：コンテナの直近50行ログを読む
**完了条件**：ログが表示される
**操作**：`docker logs --tail 50 コンテナ名`
**リスク**：確認のみ

### 練習16｜応用｜CMD
**課題**：ERRORを含む行を行番号付きで探す
**完了条件**：該当行と行番号が表示される
**操作**：`findstr /n /i "ERROR" *.log`
**リスク**：確認のみ

### 練習17｜応用｜PowerShell
**課題**：今日更新されたlogだけ抽出
**完了条件**：更新日が今日のファイルが出る
**操作**：`Get-ChildItem -File *.log | Where-Object LastWriteTime -ge (Get-Date).Date`
**リスク**：確認のみ

### 練習18｜応用｜Docker
**課題**：コンテナが起動しない原因を調べる
**完了条件**：状態とログから原因候補を確認
**操作**：`docker ps -a → docker logs --tail 100 コンテナ名 → docker inspect コンテナ名`
**リスク**：確認のみ

### 練習19｜応用｜Git
**課題**：作業前に差分とブランチを確認
**完了条件**：変更と現在ブランチが分かる
**操作**：`git status → git branch → git diff`
**リスク**：確認のみ

### 練習20｜応用｜安全操作
**課題**：原本を触らずコピーで編集練習
**完了条件**：原本が残りコピーのみ変更
**操作**：`copy 20212171647.ums7.log practice_copy.log → notepad practice_copy.log`
**リスク**：コピーを作成・編集

## 暗記チェック

- [ ] CMDで一覧・曖昧検索・閲覧ができる
- [ ] PowerShellで最初の1件と末尾20行を表示できる
- [ ] WSLでWindows側のlogフォルダへ移動できる
- [ ] VS Codeで検索とMarkdownプレビューができる
- [ ] Dockerで状態・ログ・設定を確認できる
- [ ] Gitで状態・差分・履歴を確認できる

---

## マウスなし一人練習：基本・応用・マニアック

:::message
**ルール**：マウスは使わず、キーボードだけで操作します。まず課題を読み、答えを見ずに実行し、完了条件を確認します。
:::


### 練習｜基本

#### 01. Windows：マウスなしでエクスプローラーを開く
- **模範操作**：`Win+E`
- **完了条件**：エクスプローラーが表示
- **注意**：起動だけ
- **自己評価**：○ / △ / ×

#### 02. Windows：キーボードでログフォルダに移動
- **模範操作**：`Alt+D → C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log → Enter`
- **完了条件**：ログ一覧が見える
- **注意**：パスを入力
- **自己評価**：○ / △ / ×

#### 03. Windows：アプリを切り替える
- **模範操作**：`Alt+Tab`
- **完了条件**：別のウィンドウに移動
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 04. Windows：ファイルを検索する
- **模範操作**：`Ctrl+F → 20261217`
- **完了条件**：一致候補が表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 05. Chrome：新しいタブを開く
- **模範操作**：`Ctrl+T`
- **完了条件**：新規タブ
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 06. Chrome：アドレスバーに移動
- **模範操作**：`Ctrl+L`
- **完了条件**：URL欄にカーソル
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 07. Chrome：ページ内検索
- **模範操作**：`Ctrl+F → ERROR`
- **完了条件**：一致位置に移動
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 08. Chrome：タブを戻す
- **模範操作**：`Ctrl+Shift+Tab`
- **完了条件**：前のタブ
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 09. Excel：セルを移動する
- **模範操作**：`Tab / Enter / 矢印`
- **完了条件**：別セルに移動
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 10. Excel：セルを編集する
- **模範操作**：`F2`
- **完了条件**：編集モード
- **注意**：保存注意
- **自己評価**：○ / △ / ×

#### 11. Excel：文字列を探す
- **模範操作**：`Ctrl+F → Docker`
- **完了条件**：一致セルが見つかる
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 12. Excel：シートを切り替える
- **模範操作**：`Ctrl+PageDown`
- **完了条件**：次シートへ
- **注意**：デスクトップ版を想定
- **自己評価**：○ / △ / ×

#### 13. CMD：現在位置を表示
- **模範操作**：`cd`
- **完了条件**：作業場所が表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 14. CMD：ログ名だけ表示
- **模範操作**：`dir /b *.log`
- **完了条件**：ファイル名一覧
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 15. CMD：日付で曖昧検索
- **模範操作**：`dir /b *20261217*.log`
- **完了条件**：17日の候補一覧
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 16. CMD：1件を閲覧だけ
- **模範操作**：`more 20212171647.ums7.log`
- **完了条件**：内容を表示
- **注意**：書き換えなし
- **自己評価**：○ / △ / ×

#### 17. PowerShell：ログ一覧
- **模範操作**：`Get-ChildItem -File *.log`
- **完了条件**：ファイル一覧
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 18. PowerShell：最後の10行
- **模範操作**：`Get-Content .\202612171434error.log -Tail 10`
- **完了条件**：10行が表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 19. WSL：現在位置
- **模範操作**：`pwd`
- **完了条件**：Linuxパスが表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 20. WSL：ファイル一覧
- **模範操作**：`ls -la`
- **完了条件**：一覧表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 21. VS Code：ファイルを探す
- **模範操作**：`Ctrl+P → 202612171434error.log`
- **完了条件**：ファイルが開く
- **注意**：編集可能
- **自己評価**：○ / △ / ×

#### 22. VS Code：Markdownプレビュー
- **模範操作**：`Ctrl+Shift+V`
- **完了条件**：プレビューが開く
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 23. Git：変更状態を見る
- **模範操作**：`git status`
- **完了条件**：作業ツリー状態
- **注意**：Git管理フォルダで実行
- **自己評価**：○ / △ / ×

#### 24. Docker：コンテナ一覧
- **模範操作**：`docker ps -a`
- **完了条件**：コンテナ一覧
- **注意**：Engine起動が必要
- **自己評価**：○ / △ / ×

### 練習｜応用

#### 01. CMD：errorを含むファイル名を探す
- **模範操作**：`dir /b *error*.log`
- **完了条件**：名前が表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 02. CMD：ERROR行と行番号を調べる
- **模範操作**：`findstr /n /i "ERROR" *.log`
- **完了条件**：該当行が出る
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 03. CMD：ファイルをコピーしてから閲覧
- **模範操作**：`copy 20212171647.ums7.log practice_copy.log → more practice_copy.log`
- **完了条件**：コピーを表示
- **注意**：練習用ファイル作成
- **自己評価**：○ / △ / ×

#### 04. PowerShell：曖昧検索で1件だけ選ぶ
- **模範操作**：`Get-ChildItem -File *20261217*.log | Select-Object -First 1`
- **完了条件**：1件のみ表示
- **注意**：候補の並び順に注意
- **自己評価**：○ / △ / ×

#### 05. PowerShell：今日更新されたログだけ表示
- **模範操作**：`Get-ChildItem -File *.log | Where-Object LastWriteTime -ge (Get-Date).Date`
- **完了条件**：今日の更新のみ
- **注意**：名前の日付ではない
- **自己評価**：○ / △ / ×

#### 06. PowerShell：複数エラー語を検索
- **模範操作**：`Select-String -Path *.log -Pattern "ERROR","403"`
- **完了条件**：該当行を表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 07. WSL：Windows側ログフォルダに移動
- **模範操作**：`cd "/mnt/c/Users/y-ishiguro/Downloads/20261214_鮫島さん/log"`
- **完了条件**：pwdでパスを確認
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 08. WSL：部分一致のファイルを探す
- **模範操作**：`find . -maxdepth 1 -type f -name "*1647*.log"`
- **完了条件**：該当ファイルを表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 09. WSL：エラー行を探す
- **模範操作**：`grep -in "ERROR" -- *.log`
- **完了条件**：行番号と内容
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 10. WSL：末尾を追尾
- **模範操作**：`tail -n 10 -f 202612171434error.log`
- **完了条件**：追記が表示
- **注意**：Ctrl+Cで終了
- **自己評価**：○ / △ / ×

#### 11. VS Code：ワークスペース全体を検索
- **模範操作**：`Ctrl+Shift+F → ERROR`
- **完了条件**：複数ファイルの一致箇所
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 12. VS Code：行番号で移動
- **模範操作**：`Ctrl+G → 20`
- **完了条件**：20行目に移動
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 13. Excel：フィルターでDockerだけ表示
- **模範操作**：`Ctrl+Shift+L → フィルターをキーボード操作`
- **完了条件**：Docker行だけ表示
- **注意**：表の範囲を選択
- **自己評価**：○ / △ / ×

#### 14. Excel：表の最後へ移動
- **模範操作**：`Ctrl+End`
- **完了条件**：使用範囲の末尾
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 15. Chrome：ダウンロード履歴を確認
- **模範操作**：`Ctrl+J`
- **完了条件**：履歴が表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 16. Chrome：開発者ツールを開く
- **模範操作**：`F12`
- **完了条件**：DevTools表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 17. Git：変更差分を見る
- **模範操作**：`git diff`
- **完了条件**：未ステージ差分を表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 18. Git：最近の履歴を見る
- **模範操作**：`git log --oneline -5`
- **完了条件**：5件のコミット
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 19. Docker：直近50行のログ
- **模範操作**：`docker logs --tail 50 コンテナ名`
- **完了条件**：ログ表示
- **注意**：名前は置き換える
- **自己評価**：○ / △ / ×

#### 20. Docker：リソース状況を見る
- **模範操作**：`docker stats --no-stream`
- **完了条件**：CPUとメモリ
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 21. Docker：Composeサービスを確認
- **模範操作**：`docker compose ps`
- **完了条件**：サービス一覧
- **注意**：compose.yamlが必要
- **自己評価**：○ / △ / ×

### 練習｜マニアック

#### 01. Windows：マウスなしでファイルのプロパティを見る
- **模範操作**：`Win+E → ファイル選択 → Alt+Enter`
- **完了条件**：プロパティ表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 02. Windows：仮想デスクトップを作る
- **模範操作**：`Win+Ctrl+D`
- **完了条件**：新しいデスクトップ
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 03. Windows：仮想デスクトップを切り替える
- **模範操作**：`Win+Ctrl+← / →`
- **完了条件**：デスクトップ切替
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 04. CMD：サブフォルダ含めてerrorログを探す
- **模範操作**：`dir /s /b *error*.log`
- **完了条件**：フルパス一覧
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 05. CMD：アクセス権限を確認
- **模範操作**：`icacls 20212171647.ums7.log`
- **完了条件**：ACLを表示
- **注意**：権限変更はしない
- **自己評価**：○ / △ / ×

#### 06. CMD：読み取り専用属性を確認
- **模範操作**：`attrib 20212171647.ums7.log`
- **完了条件**：R属性等を表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 07. PowerShell：最初の1件を内容表示
- **模範操作**：`Get-ChildItem -File *1647*.log | Select-Object -First 1 | ForEach-Object { Get-Content -LiteralPath $_.FullName }`
- **完了条件**：1件の内容を表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 08. PowerShell：更新日時の降順で3件
- **模範操作**：`Get-ChildItem -File *.log | Sort-Object LastWriteTime -Descending | Select-Object -First 3`
- **完了条件**：最新3件を表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 09. PowerShell：ERROR行を前後の文脈付きで探す
- **模範操作**：`Select-String -Path *.log -Pattern "ERROR" -Context 2,2`
- **完了条件**：前後2行も表示
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 10. PowerShell：特定日更新だけ検索
- **模範操作**：`Get-ChildItem -File *.log | Where-Object { $_.LastWriteTime.Date -eq [datetime]"2026-12-17" }`
- **完了条件**：指定日の更新ファイル
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 11. WSL：ファイル名の一部で最初の1件だけ選ぶ
- **模範操作**：`find . -maxdepth 1 -type f -name "*1647*.log" -print -quit`
- **完了条件**：1件のパス
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 12. WSL：ERRORの一致件数を数える
- **模範操作**：`grep -ic "ERROR" -- *.log`
- **完了条件**：ファイルごとの件数
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 13. WSL：ファイルの先頭と末尾を見る
- **模範操作**：`head -n 5 202612171434error.log; tail -n 5 202612171434error.log`
- **完了条件**：先頭5行・末尾5行
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 14. VS Code：コマンドパレットから機能を実行
- **模範操作**：`Ctrl+Shift+P → Format Document`
- **完了条件**：整形コマンドを探す
- **注意**：整形は内容変更の可能性
- **自己評価**：○ / △ / ×

#### 15. VS Code：ターミナルを分割
- **模範操作**：`Ctrl+Shift+P → Terminal: Split Terminal`
- **完了条件**：ターミナルが分割
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 16. Excel：数式表示を切り替える
- **模範操作**：`Ctrl+``
- **完了条件**：数式と結果が切替
- **注意**：キーボード配列注意
- **自己評価**：○ / △ / ×

#### 17. Excel：名前ボックスでセルに飛ぶ
- **模範操作**：`Ctrl+G → A100 → Enter`
- **完了条件**：A100に移動
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 18. Chrome：アドレスバーから新しいタブで検索
- **模範操作**：`Ctrl+L → 検索語 → Alt+Enter`
- **完了条件**：新しいタブで検索
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 19. Git：追跡中のファイルを一覧
- **模範操作**：`git ls-files`
- **完了条件**：追跡ファイル一覧
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 20. Git：現在のコミットIDを表示
- **模範操作**：`git rev-parse --short HEAD`
- **完了条件**：短縮ハッシュ
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 21. Docker：コンテナの終了コードを確認
- **模範操作**：`docker inspect --format "{{.State.ExitCode}}" コンテナ名`
- **完了条件**：終了コード
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 22. Docker：コンテナのポートを確認
- **模範操作**：`docker port コンテナ名`
- **完了条件**：ポート割当
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 23. Docker：ログを時刻付きで確認
- **模範操作**：`docker logs -t --tail 30 コンテナ名`
- **完了条件**：時刻付きログ
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 24. Docker：容量を確認
- **模範操作**：`docker system df`
- **完了条件**：ディスク使用量
- **注意**：読み取り・表示中心
- **自己評価**：○ / △ / ×

#### 25. Docker：Composeの設定を検査
- **模範操作**：`docker compose config`
- **完了条件**：構成を表示
- **注意**：設定ファイルが必要
- **自己評価**：○ / △ / ×

## 🔴 削除・上書きの危険操作

:::message alert
この章のコマンドは暗記・判別用です。業務環境で実行しないでください。必ず対象とバックアップを確認します。
:::

| ツール | 操作 | コマンド | 影響 | 安全な確認 |
|---|---|---|---|---|
| Windows | 完全削除 | `Shift+Delete` | ごみ箱を経由せず削除される場合がある | 練習では実行しない |
| CMD | ファイル削除 | `del ファイル名` | 対象ファイルを削除 | 先に dir /b で対象確認 |
| CMD | フォルダと内容の削除 | `rmdir /s フォルダ名` | 配下の内容を削除 | 業務フォルダで実行しない |
| CMD | 内容の上書き | `echo TEXT > ファイル名` | 既存内容を上書き | >>は追記、>は上書き |
| PowerShell | ファイル削除 | `Remove-Item ファイル名` | 対象を削除 | -WhatIfで事前確認可能 |
| PowerShell | 再帰削除 | `Remove-Item フォルダ名 -Recurse` | 配下を削除 | -WhatIfで対象確認 |
| WSL | ファイル削除 | `rm ファイル名` | ごみ箱を経由しない | まず ls -l で確認 |
| WSL | 再帰削除 | `rm -r フォルダ名` | 配下を削除 | 練習では実行しない |
| Git | 変更の破棄 | `git restore ファイル名` | 未コミットの変更が消える | git diffで事前確認 |
| Git | 強制リセット | `git reset --hard` | 作業ツリー変更が失われる | 練習では実行しない |
| Git | ブランチ強制削除 | `git branch -D ブランチ名` | 未統合ブランチも削除 | 実行しない |
| Docker | コンテナ削除 | `docker rm コンテナ名` | コンテナ削除 | docker ps -aで対象確認 |
| Docker | イメージ削除 | `docker image rm イメージ名` | イメージ削除 | docker imagesで確認 |
| Docker | 未使用データ削除 | `docker system prune` | 未使用リソースを削除 | docker system dfで確認 |
| Docker | Compose停止・削除 | `docker compose down` | サービスを停止しコンテナ等を削除 | 業務サービス影響 |
| Docker | ボリュームも削除 | `docker compose down -v` | 永続データ消失の恐れ | 練習では実行しない |
| VS Code | ファイル削除 | `エクスプローラーで選択 → Delete` | ファイルを削除 | 確認ダイアログを読む |
| Excel | 行・列削除 | `Ctrl+-` | 選択範囲を削除 | 元ファイルを複製して練習 |

---

## コマンドの意味と役割

:::message
**覚え方**：「コマンド名＝動作」「オプション＝動作の条件」「ファイル名＝対象」。例：`dir /b *.log` は、一覧を名前だけで表示し、`.log`だけを対象にします。
:::

| ツール | コマンド | 意味 | 役割 | 実例 | 覚えるポイント |
|---|---|---|---|---|---|
| CMD | `cd` | change directory | 現在の作業場所を確認・移動 | `cd /d "C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log"` | /dはドライブも切替 |
| CMD | `dir` | directory | ファイルやフォルダを一覧表示 | `dir /b *.log` | /bは名前だけ |
| CMD | `more` | ページごとに表示 | 長いログを編集せず読む | `more 20212171647.ums7.log` | Spaceで次ページ |
| CMD | `type` | 内容を表示 | 短いファイルを一括表示 | `type 202612171434error.log` | 長文はmore |
| CMD | `findstr` | find string | ファイル内の文字列検索 | `findstr /n /i "ERROR" *.log` | /nは行番号、/iは大文字小文字無視 |
| CMD | `copy` | コピー | 原本を残して複製 | `copy 元.log 練習用.log` | 同名の上書きに注意 |
| CMD | `ren` | rename | 名前変更 | `ren 練習用.log 練習2.log` | 元ファイルには使わない |
| CMD | `icacls` | アクセス制御リスト | NTFSアクセス権を確認 | `icacls 20212171647.ums7.log` | 権限の変更とは別 |
| CMD | `attrib` | attributes | 読み取り専用などの属性を表示 | `attrib 20212171647.ums7.log` | ACLとは別 |
| PowerShell | `Get-ChildItem` | 子項目を取得 | ファイル一覧・曖昧検索 | `Get-ChildItem -File *20261217*.log` | ls/dirは別名 |
| PowerShell | `Get-Content` | 内容を取得 | ログを表示・末尾を確認 | `Get-Content .\202612171434error.log -Tail 20` | -Waitで追尾 |
| PowerShell | `Select-String` | 文字列を選択 | ログのERRORや403を探す | `Select-String -Path *.log -Pattern "ERROR"` | ファイル内を検索 |
| PowerShell | `Where-Object` | 条件で絞り込む | 更新日時などで選別 | `Get-ChildItem *.log &#124; Where-Object LastWriteTime -ge (Get-Date).Date` | |は前の結果を次へ渡す |
| PowerShell | `Select-Object` | 結果から選ぶ | 最初の1件だけ表示 | `Get-ChildItem *1647*.log &#124; Select-Object -First 1` | -First 1は最初の1件 |
| PowerShell | `Sort-Object` | 並べ替え | 更新日時の新しい順 | `Get-ChildItem *.log &#124; Sort-Object LastWriteTime -Descending` | -Descendingは降順 |
| WSL | `pwd` | print working directory | 現在の場所を表示 | `pwd` |  |
| WSL | `ls` | list | ファイル一覧 | `ls -la` | -aは隠し項目も表示 |
| WSL | `cd` | change directory | フォルダ移動 | `cd /mnt/c/Users/y-ishiguro/Downloads` | /mnt/cはWindows Cドライブ |
| WSL | `find` | 検索 | ファイル名を条件で探す | `find . -name "*error*.log"` | -nameは名前条件 |
| WSL | `grep` | 文字列検索 | ログ内ERRORを探す | `grep -in "ERROR" -- *.log` | -i無視・-n行番号 |
| WSL | `less` | ページ表示 | 長いログを読む | `less 20212171647.ums7.log` | qで終了 |
| WSL | `tail` | 末尾 | 最後の行・追尾 | `tail -n 20 -f 202612171434error.log` | -fは追尾 |
| VS Code | `Ctrl+P` | Quick Open | ファイル名から開く | `Ctrl+P → 202612171434error.log` | ワークスペースを開く |
| VS Code | `Ctrl+Shift+F` | Search | 複数ファイルの内容検索 | `Ctrl+Shift+F → ERROR` |  |
| VS Code | `Ctrl+`` | Integrated Terminal | 統合ターミナルを開く | `Ctrl+`` |  |
| Excel | `Ctrl+F` | Find | セル内を検索 | `Ctrl+F → Docker` |  |
| Excel | `Ctrl+PageDown` | Next sheet | 次のシートへ | `Ctrl+PageDown` | Web版は動作差あり |
| Chrome | `Ctrl+L` | Location bar | アドレスバーに移動 | `Ctrl+L → 検索語 → Enter` |  |
| Chrome | `Ctrl+T` | New tab | 新しいタブ | `Ctrl+T` |  |
| Git | `git status` | 状態 | 変更・ステージ状況を確認 | `git status` |  |
| Git | `git diff` | 差分 | 変更箇所を確認 | `git diff` |  |
| Git | `git log` | 履歴 | コミット履歴 | `git log --oneline -5` |  |
| Docker | `docker ps` | process status | コンテナ一覧 | `docker ps -a` | -aは停止中も表示 |
| Docker | `docker images` | イメージ一覧 | ローカルイメージ確認 | `docker images` |  |
| Docker | `docker logs` | ログ | コンテナの出力を確認 | `docker logs --tail 50 コンテナ名` | 読み取り系 |
| Docker | `docker inspect` | 詳細調査 | 状態や設定をJSON表示 | `docker inspect コンテナ名` |  |
| Docker | `docker compose ps` | Compose一覧 | サービスの状態を確認 | `docker compose ps` | compose.yamlが必要 |

## 朝便利：マウスなしルーティン

:::message
朝は **フォルダ確認 → 今日のログ → エラー確認 → Chrome/Excel/VS Code → Git/Docker** の順に進めます。環境がないツールは飛ばしてください。
:::

| 順番 | ツール | 朝やること | 操作 | 完了条件 | 注意 |
|---|---|---|---|---|---|
| 1 | Windows | PCを起動した後にログフォルダを開く | `Win+E → Alt+D → C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log → Enter` | フォルダの内容が表示 | マウス不要 |
| 2 | CMD | CMDを開く | `Win → cmd → Enter` | コマンドプロンプト起動 | スタート検索 |
| 3 | CMD | ログフォルダに移動 | `cd /d "C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log"` | プロンプトがlogになる |  |
| 4 | CMD | 今日の日付を確認 | `date /t` | 今日の日付が表示 | 日付は変更しない |
| 5 | CMD | ログ一覧を確認 | `dir /o-d *.log` | 更新日時が新しい順 |  |
| 6 | PowerShell | PowerShellを開く | `Win → powershell → Enter` | PowerShell起動 |  |
| 7 | PowerShell | 今日更新されたログだけ表示 | `Get-ChildItem -File *.log &#124; Where-Object LastWriteTime -ge (Get-Date).Date` | 今日のログ一覧 | 先にlogフォルダへ移動 |
| 8 | PowerShell | 最新3ファイルを確認 | `Get-ChildItem -File *.log &#124; Sort-Object LastWriteTime -Descending &#124; Select-Object -First 3` | 最新3件 |  |
| 9 | PowerShell | 最新ログの末尾20行を読む | `Get-ChildItem -File *.log &#124; Sort-Object LastWriteTime -Descending &#124; Select-Object -First 1 &#124; ForEach-Object { Get-Content -LiteralPath $_.FullName -Tail 20 }` | 最新ファイルの末尾が表示 | ファイルを変更しない |
| 10 | PowerShell | ERROR・403をまとめて検索 | `Select-String -Path *.log -Pattern "ERROR","403"` | エラー行を表示 |  |
| 11 | Chrome | Chromeを起動 | `Win → chrome → Enter` | Chromeが開く |  |
| 12 | Chrome | 業務ページを開く | `Ctrl+L → URLを入力 → Enter` | ページ表示 | URLは各自の業務用 |
| 13 | Chrome | 複数タブを切替 | `Ctrl+Tab / Ctrl+Shift+Tab` | タブ移動 |  |
| 14 | Excel | チートシートを検索 | `Ctrl+F → キーワード → Enter` | 該当項目が見つかる |  |
| 15 | Excel | 別シートを確認 | `Ctrl+PageDown` | 次シートに移動 |  |
| 16 | VS Code | VS Codeを起動 | `Win → code → Enter` | VS Codeが開く | PATH登録状況に依存しないスタート検索 |
| 17 | VS Code | プロジェクトを開く | `Ctrl+K → Ctrl+O → フォルダを選択` | フォルダを開く | ダイアログはTab/矢印で操作 |
| 18 | VS Code | ターミナルを開く | `Ctrl+`` | ターミナル表示 |  |
| 19 | Git | 変更がないか確認 | `git status` | 作業ツリーの状態 | Git管理フォルダで |
| 20 | Docker | Dockerが使えるか確認 | `docker version` | Client/Server情報 | Docker Desktop/Engine起動が必要 |
| 21 | Docker | コンテナ状態を確認 | `docker ps -a` | 全コンテナの状態 |  |
| 22 | Docker | 対象コンテナのログを確認 | `docker logs --tail 50 コンテナ名` | 直近50行 | 実名に置き換える |
| 23 | WSL | WSLを開く | `Win → wsl → Enter` | Linuxシェル起動 | インストール済み前提 |
| 24 | WSL | Windows側のログへ移動 | `cd "/mnt/c/Users/y-ishiguro/Downloads/20261214_鮫島さん/log"` | pwdで確認 |  |
| 25 | WSL | ログのエラー行を探す | `grep -in "ERROR" -- *.log` | 該当行が表示 |  |

### 朝の5分練習

1. `Win+E` でログフォルダを開く。
2. CMDで `dir /o-d *.log` を実行する。
3. PowerShellで今日更新されたログを抽出する。
4. ERROR・403を検索する。
5. Dockerがある場合は `docker ps -a` で状態だけ確認する。

:::message alert
朝の確認は読み取り系を基本にします。削除・上書き・停止は赤タブで危険性を確認するだけにしてください。
:::

---

## 教えるための講師用ガイド

:::message
**対象**：CMDやPowerShellに慣れていない新人・先輩社員。講師が説明→実演→受講者がマウスなしで実行→答え合わせ、の順で進めます。
:::

### 教え方の基本

1. まず「何ができるか」を伝える。
2. コマンドの意味を1つずつ分解する。
3. 講師がキーボードだけで実演する。
4. 受講者に答えを見ずに操作してもらう。
5. 完了条件を確認し、○・△・×で評価する。

### 講師用レッスン

| 順番 | 時間 | レベル | テーマ | 説明 | 実演 | 確認 |
|---|---|---|---|---|---|---|
| 1 | 5分 | 導入 | マウスなし操作の目的 | マウスを使わずにログの場所を探し、内容を安全に確認できるようになります。 | `Win+E → Alt+D` | ログフォルダが表示できたか |
| 2 | 8分 | 基本 | フォルダとファイルの違い | フォルダは入れ物、ファイルは中身です。cdは場所移動、dirは一覧です。 | `cd → dir /b *.log` | ログ名を表示できたか |
| 3 | 8分 | 基本 | 曖昧検索と* | *は0文字以上の任意文字です。20261217を含む名前を探せます。 | `dir /b *20261217*.log` | 一致するファイル名を確認 |
| 4 | 7分 | 基本 | 閲覧だけと編集の違い | moreは表示だけ、notepadは編集できます。業務ログはまずmoreで読みます。 | `more 20212171647.ums7.log` | 内容を表示できたか |
| 5 | 8分 | 基本 | ファイル内検索 | dirはファイル名、findstrはファイルの中身を検索します。 | `findstr /n /i "ERROR" *.log` | 該当行と行番号を確認 |
| 6 | 10分 | 応用 | PowerShellで絞り込み | Get-ChildItemで一覧、|で次へ渡し、Select-Objectで1件に絞ります。 | `Get-ChildItem -File *20261217*.log &#124; Select-Object -First 1` | 1件だけ表示できたか |
| 7 | 8分 | 応用 | 今日のログと最新ログ | ファイル名の日付と更新日時は別です。LastWriteTimeで絞り込みます。 | `Get-ChildItem -File *.log &#124; Where-Object LastWriteTime -ge (Get-Date).Date` | 今日の更新ファイルを確認 |
| 8 | 8分 | 応用 | WSLとWindowsのパス | WindowsのCドライブはWSLでは通常/mnt/cからアクセスします。 | `cd /mnt/c/Users/y-ishiguro/Downloads/20261214_鮫島さん/log && ls -la` | 同じログが見えるか |
| 9 | 8分 | 応用 | VS Codeの検索とプレビュー | Ctrl+Pはファイル名、Ctrl+Shift+Fは内容検索です。 | `Ctrl+P → ファイル名 → Enter` | 目的のログを開けるか |
| 10 | 8分 | 応用 | Dockerの状態とログ | イメージはひな形、コンテナは実行中または停止中の実体です。 | `docker ps -a → docker logs --tail 50 コンテナ名` | 状態とログを説明できるか |
| 11 | 8分 | 応用 | Gitの安全な確認 | git statusは状態、git diffは変更差分です。 | `git status → git diff` | 変更有無を説明できるか |
| 12 | 10分 | マニアック | ログの原因調査 | エラー行だけでなく前後の文脈や終了コードも見ます。 | `Select-String -Path *.log -Pattern "ERROR" -Context 2,2` | 前後2行を確認 |
| 13 | 5分 | 安全 | 削除・上書きの危険性 | del、rm、Remove-Item、docker rmは削除。>は上書きです。 | `赤タブを開いて危険操作を説明` | 危険な操作を3つ挙げられるか |
| 14 | 10分 | 確認テスト | 答えを見ずに実演 | 17日のログを検索し、1件を閲覧し、ERRORを探してください。 | `dir /b *20261217*.log → more ファイル名 → findstr /n /i "ERROR" *.log` | 3操作を自力で実行 |

### 理解度チェック（10問）

| No | 質問 | 模範回答 | 解説 |
|---|---|---|---|
| 1 | ファイル名の曖昧検索に使う記号は？ | `*` | 0文字以上の任意文字 |
| 2 | CMDでファイル一覧を見るには？ | `dir` | /bで名前だけ |
| 3 | ファイル名だけ入力するとどうなる？ | `コマンドとして実行しようとする` | dirを付けて検索 |
| 4 | ログを編集せず読むには？ | `more ファイル名` | notepadは編集可能 |
| 5 | ファイル内のERROR検索は？ | `findstr /n /i "ERROR" *.log` | 行番号付き |
| 6 | PowerShellで1件だけ選ぶには？ | `Select-Object -First 1` | 候補から1件 |
| 7 | WSLのCドライブはどこ？ | `/mnt/c` | Windowsパスとは異なる |
| 8 | VS Codeで全体検索は？ | `Ctrl+Shift+F` | Ctrl+Pはファイル名 |
| 9 | Dockerのコンテナ一覧は？ | `docker ps -a` | 停止中も表示 |
| 10 | 削除操作の例を3つ挙げる | `del、rm、docker rm` | 赤タブ参照 |

:::message alert
削除・上書き・Docker停止は説明だけに留め、受講者の練習では実行しないでください。
:::

---

<a id="intro"></a>

## はじめに（添付CSVと統合）


:::message
**初心者向け：この章で学ぶこと**

CMDはWindowsのコマンドプロンプト、PowerShellはWindowsの管理・自動化用シェル、WSLはWindows上でLinuxコマンドを使う環境です。

**実際に試す例**：まず「基本暗記」でpwd・cd・dir/lsを覚え、実際のlogフォルダで「検索→閲覧→エラー調査」の順に試します。

**注意**：削除や上書きは後回しにし、最初は表示だけのコマンドを使いましょう。
:::

- 対象：Windows 11、Chrome、Excel、CMD、PowerShell、Linux、WSL2、Docker Desktop、VS Code
- 使い方：基本暗記 → 4環境比較 → シーン別実践 → Docker基本。Excel内は Ctrl+F で検索。
- WSLからWindowsのCドライブへは通常 `/mnt/c` を利用。
- `more` / `Get-Content` / `less` は閲覧のみ。メモ帳とVS Codeは編集可能。
:::message alert
添付CSVの日本語の一部は元データの時点で `?` に置換されています。判読できる内容のみ反映し、原文はExcelの「添付CSV原文」タブに保持しています。
:::

---


対象フォルダ：`C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log`

<a id="quickstart"></a>

## 最初に覚えること


:::message
**初心者向け：この章で学ぶこと**

コマンドは「動作＋対象」の組み合わせです。たとえば dir は一覧、more は閲覧、cd は移動です。

**実際に試す例**：CMDで dir /b *20261217*.log を入力すると、名前に20261217を含むログを探せます。

**注意**：ファイル名だけ入力しても検索にはなりません。CMDとPowerShellでは書き方が異なる場合があります。
:::

- CMDでは `dir *20261217*.log` で曖昧検索。ファイル名だけ入力しても検索されません。
- **閲覧のみ**なら `more 20212171647.ums7.log`。
- **メモ帳**なら `notepad 20212171647.ums7.log`。ただし編集可能なので保存せず閉じます。
- 曖昧検索して**最初の1ファイルだけメモ帳で開く**にはPowerShellで以下を実行します。

```powershell
Get-ChildItem -File *20261217*.log | Select-Object -First 1 | ForEach-Object { notepad $_.FullName }
```

<a id="memorize"></a>

## 基本暗記：最優先で覚えるコマンド


:::message
**初心者向け：この章で学ぶこと**

コマンドは「動作＋対象」の組み合わせです。たとえば dir は一覧、more は閲覧、cd は移動です。

**実際に試す例**：CMDで dir /b *20261217*.log を入力すると、名前に20261217を含むログを探せます。

**注意**：ファイル名だけ入力しても検索にはなりません。CMDとPowerShellでは書き方が異なる場合があります。
:::

| 優先度 | 操作 | 環境 | コマンド | ポイント |
|---|---|---|---|---|
| 最優先 | 現在位置 | CMD | `cd` | 現在の場所を確認 |
| 最優先 | 現在位置 | PowerShell | `pwd` | Get-Locationの別名 |
| 最優先 | 現在位置 | WSL | `pwd` | 現在のパス |
| 最優先 | フォルダ移動 | CMD / PowerShell / WSL | `cd フォルダ名` | CMDで別ドライブへはcd /d |
| 最優先 | 1階層上へ | 共通 | `cd ..` | 親フォルダへ |
| 最優先 | 一覧 | CMD | `dir` | ファイル・フォルダ一覧 |
| 最優先 | 一覧 | PowerShell | `ls` | Get-ChildItemの別名 |
| 最優先 | 一覧 | WSL | `ls -la` | 隠しファイル含む |
| 最優先 | 曖昧検索 | CMD | `dir /b *20261217*.log` | 名前の部分一致 |
| 最優先 | 曖昧検索 | PowerShell | `Get-ChildItem *20261217*.log` | 名前の部分一致 |
| 最優先 | 曖昧検索 | WSL | `find . -name "*20261217*.log"` | 再帰検索 |
| 最優先 | 閲覧だけ | CMD | `more 20212171647.ums7.log` | ファイルを書き換えない |
| 最優先 | 閲覧だけ | PowerShell | `Get-Content .12171647.ums7.log` | 内容表示 |
| 最優先 | 閲覧だけ | WSL | `less 20212171647.ums7.log` | qで終了 |
| 最優先 | メモ帳 | CMD / PowerShell | `notepad 20212171647.ums7.log` | 編集可能なので保存注意 |
| 最優先 | ファイル内検索 | CMD | `findstr /n /i "ERROR" *.log` | 行番号・大文字小文字無視 |
| 最優先 | ファイル内検索 | PowerShell | `Select-String -Path *.log -Pattern "ERROR"` | 該当行を表示 |
| 最優先 | ファイル内検索 | WSL | `grep -in "ERROR" -- *.log` | 該当行を表示 |
| 最優先 | ターミナルを開く | VS Code | `Ctrl+`` | 統合ターミナル |
| 最優先 | ファイルを開く | VS Code | `Ctrl+P` | クイックオープン |
| 最優先 | 全体検索 | VS Code | `Ctrl+Shift+F` | ワークスペース内検索 |
| 重要 | コピー | CMD | `copy 元.log コピー.log` | 元を保護 |
| 重要 | コピー | PowerShell | `Copy-Item 元.log コピー.log` | ファイルコピー |
| 重要 | コピー | WSL | `cp 元.log コピー.log` | ファイルコピー |
| 重要 | 名前変更 | CMD | `ren 元.log 新.log` | リネーム |
| 重要 | 名前変更 | PowerShell | `Rename-Item 元.log 新.log` | リネーム |
| 重要 | 名前変更 | WSL | `mv 元.log 新.log` | 移動も可能 |
| 重要 | 権限確認 | Windows | `icacls ファイル名` | NTFS ACLを確認 |
| 重要 | ファイル属性 | Windows | `attrib ファイル名` | R属性などを確認 |
| 重要 | 実行中の停止 | ターミナル | `Ctrl+C` | 実行を中断 |
| 重要 | 履歴 | PowerShell / WSL | `↑` | 前のコマンド |
| 重要 | 補完 | ターミナル | `Tab` | 候補を補完 |
| 重要 | Docker稼働確認 | Docker | `docker version` | Client/Serverのバージョン |
| 重要 | Dockerコンテナ一覧 | Docker | `docker ps -a` | 停止中も表示 |
| 重要 | Dockerログ確認 | Docker | `docker logs --tail 50 コンテナ名` | 直近50行 |
| 重要 | Dockerコンテナ起動 | Docker | `docker start コンテナ名` | 既存コンテナ起動 |
| 重要 | Dockerコンテナ停止 | Docker | `docker stop コンテナ名` | 稼働中を停止 |

<a id="docker"></a>

## Docker基本：コンテナ操作と調査


:::message
**初心者向け：この章で学ぶこと**

Dockerはアプリをコンテナという実行環境で動かす仕組みです。イメージはひな形、コンテナはそこから起動した実体です。

**実際に試す例**：docker ps -a で一覧→docker logs --tail 50 コンテナ名 でログ確認→必要ならdocker inspectで設定を調査します。

**注意**：docker rm・docker system prune・docker compose downなどは状態やデータに影響します。業務環境では実行前に確認。
:::

※ Docker EngineまたはDocker Desktopが利用できる環境を前提とします。

| 分類 | 操作 | コマンド | 説明 | 安全性 |
|---|---|---|---|---|
| 準備 | Dockerのバージョン | `docker --version` | インストール確認 | 安全 |
| 準備 | クライアントとサーバー | `docker version` | Docker Engine接続確認 | 安全 |
| 準備 | 環境詳細 | `docker info` | エンジンの状態確認 | 安全 |
| イメージ | イメージ一覧 | `docker images` | ローカルイメージ | 安全 |
| イメージ | イメージ取得 | `docker pull nginx:alpine` | Docker Hubから取得 | 通信・ディスク使用 |
| イメージ | イメージ削除 | `docker image rm nginx:alpine` | 不要イメージを削除 | 削除注意 |
| コンテナ | 稼働中一覧 | `docker ps` | 実行中のみ | 安全 |
| コンテナ | 全一覧 | `docker ps -a` | 停止中も表示 | 安全 |
| コンテナ | コンテナ作成・実行 | `docker run -d --name web-test -p 8080:80 nginx:alpine` | http://localhost:8080 に公開 | ポート重複に注意 |
| コンテナ | 起動 | `docker start web-test` | 停止済みコンテナを起動 | 状態変更 |
| コンテナ | 停止 | `docker stop web-test` | 正常停止を要求 | 状態変更 |
| コンテナ | 再起動 | `docker restart web-test` | コンテナ再起動 | 一時停止発生 |
| コンテナ | 削除 | `docker rm web-test` | 停止済みコンテナ削除 | データ消失に注意 |
| コンテナ | コンテナ内でシェル | `docker exec -it web-test sh` | Alpine系はshが一般的 | 稼働中のみ |
| コンテナ | コンテナ内ファイル確認 | `docker exec web-test ls /` | ルート一覧 | 稼働中のみ |
| ログ | 直近50行 | `docker logs --tail 50 web-test` | ログ確認 | 安全 |
| ログ | 追尾 | `docker logs -f --tail 20 web-test` | Ctrl+Cで追尾終了 | 安全 |
| ログ | 時刻付き | `docker logs -t --tail 30 web-test` | タイムスタンプ付き | 安全 |
| 調査 | 詳細情報 | `docker inspect web-test` | JSONで構成確認 | 安全 |
| 調査 | 使用量 | `docker stats --no-stream` | CPU・メモリ確認 | 安全 |
| 調査 | ディスク使用 | `docker system df` | 容量を確認 | 安全 |
| 調査 | ポート | `docker port web-test` | 公開ポート確認 | 安全 |
| ファイル | コンテナからコピー | `docker cp web-test:/etc/nginx/nginx.conf ./nginx.conf` | ホストへコピー | 既存ファイル注意 |
| ファイル | ホストからコピー | `docker cp ./sample.txt web-test:/tmp/sample.txt` | コンテナへコピー | 既存ファイル注意 |
| Compose | 構成確認 | `docker compose config` | compose.yamlの内容確認 | 安全 |
| Compose | サービス一覧 | `docker compose ps` | Compose管理対象 | 安全 |
| Compose | 起動 | `docker compose up -d` | バックグラウンド起動 | リソース使用 |
| Compose | ログ | `docker compose logs --tail 50` | サービスのログ | 安全 |
| Compose | 追尾 | `docker compose logs -f` | Ctrl+Cで追尾終了 | 安全 |
| Compose | 停止・削除 | `docker compose down` | コンテナ・ネットワーク削除 | ボリューム削除には通常-vが必要 |
| エラー | Dockerに接続できない | `docker info` | Docker Desktop/Engineが起動しているか確認 | 設定を確認 |
| エラー | ポート競合 | `docker ps --format "table {{.Names}}\t{{.Ports}}"` | 8080などの使用を確認 | 他アプリの使用もあり得る |
| エラー | コンテナがすぐ終了 | `docker logs --tail 100 コンテナ名` | 終了原因をログで調査 | 安全 |
| エラー | 名前が既に存在 | `docker ps -a --filter "name=web-test"` | 既存コンテナ確認 | 削除せず確認 |
| エラー | イメージが見つからない | `docker images` | タグや取得状況を確認 | 安全 |
| 後片付け | 未使用リソース確認 | `docker system df` | 削除前に確認 | 安全 |
| 後片付け | 未使用データ整理 | `docker system prune` | 停止コンテナ等を削除 | 要注意・実行前に確認 |

:::message alert
`docker rm`、`docker image rm`、`docker system prune` は削除操作です。業務環境では対象と影響範囲を確認してから実行してください。
:::

<a id="comparison"></a>

## 4環境比較：CMD・PowerShell・WSL・VS Code


:::message
**初心者向け：この章で学ぶこと**

CMD・PowerShell・WSLはコマンドを入力する場所です。VS Codeは編集ソフトで、統合ターミナルから前の3つを使うこともできます。

**実際に試す例**：同じ「一覧を見る」でもCMDはdir、PowerShellはGet-ChildItem、WSLはls、VS CodeはCtrl+Pでファイル検索できます。

**注意**：VS CodeのCtrl+Pはコマンドによる一覧表示とは違います。操作の結果が完全に同じとは限りません。
:::

WSLでWindowsのCドライブを使う場合：`/mnt/c/Users/y-ishiguro/Downloads/20261214_鮫島さん/log`

VS CodeのショートカットはWindows向け。`Ctrl+P` は開いているフォルダ内のファイルを探します。

| シーン | CMD | PowerShell | WSL | VS Code |
|---|---|---|---|---|
| フォルダ移動 | `cd /d "C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log"` | `Set-Location "C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log"` | `cd "/mnt/c/Users/y-ishiguro/Downloads/20261214_鮫島さん/log"` | Ctrl+` で統合ターミナルを開き、利用シェルに応じた cd を実行 |
| 現在位置 | `cd` | `Get-Location` | `pwd` | 統合ターミナルで pwd（PowerShell/WSL） |
| ファイル一覧 | `dir /b *.log` | `Get-ChildItem -Name *.log` | `ls -1 *.log` | Ctrl+P でファイル名を検索、または統合ターミナルで一覧表示 |
| 日付で曖昧検索 | `dir /b *20261217*.log` | `Get-ChildItem -Name *20261217*.log` | `ls -1 *20261217*.log` | Ctrl+P → 20261217（開いているフォルダ内） |
| 14時台の曖昧検索 | `dir /b 2026121714*.log` | `Get-ChildItem -Name 2026121714*.log` | `ls -1 2026121714*.log` | Ctrl+P → 2026121714 |
| ファイル名の一部で検索 | `dir /b *1647*.log` | `Get-ChildItem -Name *1647*.log` | `find . -maxdepth 1 -type f -name "*1647*.log"` | Ctrl+P → 1647 |
| 1件を閲覧（編集しない） | `more 20212171647.ums7.log` | `Get-Content .\20212171647.ums7.log &#124; more` | `less 20212171647.ums7.log` | Ctrl+P → 20212171647.ums7.log → Enter（開いた後は編集可能） |
| 1件をメモ帳で開く | `notepad 20212171647.ums7.log` | `notepad .\20212171647.ums7.log` | `notepad.exe 20212171647.ums7.log` | Ctrl+P → ファイル名 → Enter |
| 曖昧検索の最初の1件だけ閲覧 | `for %f in (*1647*.log) do @more "%f"` | `Get-ChildItem -File *1647*.log &#124; Select-Object -First 1 &#124; ForEach-Object { Get-Content -LiteralPath $_.FullName &#124; more }` | `find . -maxdepth 1 -type f -name "*1647*.log" -print -quit &#124; xargs -r less` | Ctrl+P → 1647 → 1件選択 |
| ログ末尾20行 | `powershell -NoProfile -Command "Get-Content .\202612171434error.log -Tail 20"` | `Get-Content .\202612171434error.log -Tail 20` | `tail -n 20 202612171434error.log` | Ctrl+End（エディター内の末尾へ） |
| ログを追尾 | `powershell -NoProfile -Command "Get-Content .\202612171434error.log -Tail 10 -Wait"` | `Get-Content .\202612171434error.log -Tail 10 -Wait` | `tail -n 10 -f 202612171434error.log` | 統合ターミナルで使用シェルの追尾コマンド |
| ERRORを内容検索 | `findstr /n /i "ERROR" *.log` | `Select-String -Path *.log -Pattern "ERROR"` | `grep -in "ERROR" -- *.log` | Ctrl+Shift+F → ERROR |
| 403を内容検索 | `findstr /n "403" *.log` | `Select-String -Path *.log -Pattern "403"` | `grep -n "403" -- *.log` | Ctrl+Shift+F → 403 |
| 検索結果を保存 | `findstr /n /i "ERROR" *.log > error_result.txt` | `Select-String -Path *.log -Pattern "ERROR" &#124; Out-File error_result.txt` | `grep -in "ERROR" -- *.log > error_result.txt` | 検索結果をコピーし新規ファイルへ貼り付けて保存 |
| ファイルをコピー | `copy 20212171647.ums7.log backup.log` | `Copy-Item .\20212171647.ums7.log .\backup.log` | `cp 20212171647.ums7.log backup.log` | エクスプローラーでファイル選択→Ctrl+C→Ctrl+V（同名衝突に注意） |
| コピーを編集 | `notepad backup.log` | `notepad .\backup.log` | `nano backup.log` | Ctrl+P → backup.log → Enter |
| ファイル名変更 | `ren backup.log backup2.log` | `Rename-Item backup.log backup2.log` | `mv backup.log backup2.log` | エクスプローラーでファイル選択→F2 |
| ファイル削除 | `del backup2.log` | `Remove-Item .\backup2.log` | `rm backup2.log` | エクスプローラーでファイル選択→Delete |
| アクセス権を確認 | `icacls 20212171647.ums7.log` | `icacls .\20212171647.ums7.log` | `ls -l 20212171647.ums7.log` | 統合ターミナルで icacls または ls -l |
| 読み取り専用属性確認 | `attrib 20212171647.ums7.log` | `attrib .\20212171647.ums7.log` | `cmd.exe /c attrib 20212171647.ums7.log` | 統合ターミナルで attrib |
| 今日更新されたログ | `powershell -NoProfile -Command "Get-ChildItem -File *.log &#124; Where-Object LastWriteTime -ge (Get-Date).Date"` | `Get-ChildItem -File *.log &#124; Where-Object LastWriteTime -ge (Get-Date).Date` | `find . -maxdepth 1 -type f -name "*.log" -daystart -mtime 0` | 統合ターミナルで使用シェルのコマンド |

### 相違点・注意

- VS Codeはエディターなので、検索・閲覧・編集の一部はショートカット操作です。
- VS Codeで開いたファイルは編集可能です。閲覧専用を徹底する場合はCMD/PowerShell/WSLの `more` / `less` を使います。
- WSLの `/mnt/c` 上の `ls -l` はWindowsのNTFSアクセス権の完全な確認方法ではありません。`icacls` を使ってください。
- CMDの `for` で複数ファイルに一致した場合、すべて処理されます。1件限定にはPowerShellが簡単です。

<a id="scenes"></a>

## シーン別実践：実務の操作パターン


:::message
**初心者向け：この章で学ぶこと**

「何をしたいか」を先に決め、検索・閲覧・調査・編集のどれかを選びます。

**実際に試す例**：例：20261217のログを探す→dir /b *20261217*.log→見つけた1件をmore ファイル名で読む。

**注意**：曖昧検索は複数件に一致します。1件だけ開きたいときは候補を確認してから選択します。
:::

| こんなとき | 環境 | コマンド | ポイント |
|---|---|---|---|
| 朝、ログフォルダを開く | CMD | `cd /d "C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log"` | 作業場所へ移動 |
| ファイル名を一覧で見る | CMD | `dir /b *.log` | ログ名だけ表示 |
| 12月17日のログを探す | CMD | `dir /b *20261217*.log` | 名前に日付が含まれるログ |
| 17日の14時台を探す | CMD | `dir /b 2026121714*.log` | 時刻の前方一致 |
| 名前が一部しか分からない | CMD | `dir /b *1647*.log` | 部分一致 |
| errorという名前のログを探す | CMD | `dir /b *error*.log` | ファイル名を検索 |
| 特定の1件を閲覧だけ | CMD | `more 20212171647.ums7.log` | 書き換えなし。Spaceで次ページ、Qで終了 |
| 特定の1件をメモ帳で開く | CMD | `notepad 20212171647.ums7.log` | メモ帳は編集可能。保存しない |
| 曖昧検索して最初の1件を閲覧 | PowerShell | `Get-ChildItem -File *20261217*.log &#124; Select-Object -First 1 &#124; ForEach-Object { Get-Content -LiteralPath $_.FullName &#124; more }` | 複数候補のうち最初の1件 |
| 曖昧検索して最初の1件をメモ帳で開く | PowerShell | `Get-ChildItem -File *20261217*.log &#124; Select-Object -First 1 &#124; ForEach-Object { notepad $_.FullName }` | 候補が複数なら最初の1件。保存に注意 |
| 検索結果が何も出ない | CMD | `dir /a /b *20261217*` | 綴り、日付、拡張子、現在の場所を確認 |
| ログの最後だけ見たい | PowerShell | `Get-Content .612171434error.log -Tail 20` | 末尾20行 |
| ログの追記を監視したい | PowerShell | `Get-Content .612171434error.log -Tail 10 -Wait` | Ctrl+Cで停止 |
| 403エラーを調べたい | CMD | `findstr /s /n /i "403" *.log` | 該当行番号付き |
| Permission deniedを調べたい | CMD | `findstr /s /n /i /c:"Permission denied" *.log` | フレーズ一致 |
| ERRORがあるファイルだけ探す | CMD | `findstr /m /i "ERROR" *.log` | ファイルの中身を検索 |
| 調査結果を別ファイルに残す | CMD | `findstr /n /i "ERROR" *.log > error_result.txt` | 出力ファイルは上書きされる |
| ログを安全に編集したい | CMD | `copy 20212171647.ums7.log backup.log && notepad backup.log` | コピーを編集。既存backup.logの上書きに注意 |
| ファイルが読めない原因を確認 | CMD | `icacls 20212171647.ums7.log` | アクセス権を確認 |
| 読み取り専用属性を確認 | CMD | `attrib 20212171647.ums7.log` | R属性とACLは別 |
| 今日更新されたログを探す | PowerShell | `Get-ChildItem -File *.log &#124; Where-Object LastWriteTime -ge (Get-Date).Date` | ファイル名でなく更新日時 |
| CMDからPowerShellに切り替える | CMD | `powershell` | 戻るときはexit |

:::message
CMDとPowerShellでは構文が異なります。メモ帳には閲覧専用起動オプションがありません。
:::

<a id="commands"></a>

## コマンド一覧：目的別リファレンス


:::message
**初心者向け：この章で学ぶこと**

「コマンド」は操作を指示する語、「引数」は対象ファイル名など、「オプション」は動作を変える指定です。

**実際に試す例**：dir /b *.log は、dir（一覧）＋/b（名前だけ）＋*.log（拡張子logのファイル）です。

**注意**：> は上書き、>> は追記。元の業務ログへの書き込みを避けましょう。
:::

### 移動

> はじめての方へ：cdで作業するフォルダを変えます。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| 現在の場所 | CMD | `cd` | 現在のディレクトリを表示 |
| ログフォルダへ移動 | CMD | `cd /d "C:\Users\y-ishiguro\Downloads\20261214_鮫島さん\log"` | ドライブをまたいでも移動 |

### 検索

> はじめての方へ：*を使うとファイル名の一部だけでも探せます。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| 全件一覧 | CMD | `dir /b` | ファイル名のみ |
| 全ログ | CMD | `dir /b *.log` | 拡張子で検索 |
| 17日の日付を含む | CMD | `dir /b *20261217*.log` | 名前に日付を含むもの |
| 17日14時台 | CMD | `dir /b 2026121714*.log` | 先頭一致 |
| errorを含む | CMD | `dir /b *error*.log` | 部分一致 |
| 1647を含む | CMD | `dir /b *1647*.log` | 部分一致 |
| サブフォルダ含む | CMD | `dir /s /b *error*.log` | 再帰検索 |
| 新しい順 | CMD | `dir /o-d *.log` | 更新日時順 |

### 閲覧

> はじめての方へ：moreなら内容を変更せずに確認できます。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| 指定の1ファイルをCMD内で閲覧 | CMD | `more 20212171647.ums7.log` | 内容を変更しない |
| 指定の1ファイルを一括表示 | CMD | `type 20212171647.ums7.log` | 長いログにはmore推奨 |
| 指定の1ファイルをメモ帳で開く | CMD | `notepad 20212171647.ums7.log` | メモ帳は編集可能。保存しない |
| 17日一致の全ログを順番に閲覧 | CMD | `for %f in (*20261217*.log) do @more "%f"` | 一致したすべてを表示 |
| 曖昧検索で1件だけメモ帳で開く | PowerShell | `Get-ChildItem -File *20261217*.log \| Select-Object -First 1 \| ForEach-Object { notepad $_.FullName }` | 複数一致なら名前順の最初の1件 |
| 曖昧検索で1件だけCMD内で閲覧 | PowerShell | `Get-ChildItem -File *20261217*.log \| Select-Object -First 1 \| ForEach-Object { Get-Content -LiteralPath $_.FullName \| more }` | PowerShellで実行 |
| 末尾10行 | PowerShell | `Get-Content .612171434error.log -Tail 10` | 最後だけ確認 |
| 追尾監視 | PowerShell | `Get-Content .612171434error.log -Tail 10 -Wait` | Ctrl+Cで終了 |

### 内容検索

> はじめての方へ：ファイル名検索と違い、ファイルの中の文字を探します。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| ERROR行 | CMD | `findstr /n /i "ERROR" *.log` | 行番号・大文字小文字無視 |
| 403エラー | CMD | `findstr /s /n /i "403" *.log` | 下位フォルダも対象 |
| Permission denied | CMD | `findstr /s /n /i /c:"Permission denied" *.log` | フレーズ検索 |
| 該当ファイル名だけ | CMD | `findstr /m /i "ERROR" *.log` | ファイル名を出力 |
| 複数キーワード | PowerShell | `Select-String -Path *.log -Pattern "ERROR","403","Permission denied"` | 行とファイルを表示 |
| 結果を保存 | CMD | `findstr /n /i "ERROR" *.log > error_result.txt` | 出力先を上書き |

### 編集

> はじめての方へ：コピーしたファイルで練習すると原本を守れます。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| コピーを作る | CMD | `copy 20212171647.ums7.log backup.log` | 原本保護 |
| コピーを編集 | CMD | `notepad backup.log` | 編集はコピーに |
| 追記 | CMD | `echo TEST >> backup.log` | 末尾に追記 |
| 上書き | CMD | `echo TEST > backup.log` | 既存内容を消すので注意 |
| 名前変更 | CMD | `ren backup.log backup2.log` | ファイル名変更 |
| 削除 | CMD | `del backup2.log` | 復元困難な場合あり |

### 権限

> はじめての方へ：誰が読めるか・書けるかを確認します。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| ファイルのACL確認 | CMD | `icacls 20212171647.ums7.log` | NTFSアクセス権 |
| フォルダACL確認 | CMD | `icacls .` | フォルダの権限 |
| 属性確認 | CMD | `attrib 20212171647.ums7.log` | Rは読み取り専用属性 |
| 読み取り専用属性を付与 | CMD | `attrib +R backup.log` | 権限設定ではない |
| 読み取り専用属性を解除 | CMD | `attrib -R backup.log` | 属性解除 |
| ユーザー名 | CMD | `whoami` | 実行ユーザー |
| 所属グループ | CMD | `whoami /groups` | グループ確認 |
| 権限一覧 | CMD | `whoami /priv` | 特権確認 |

### 日付

> はじめての方へ：名前に含む日付と更新日時は別物です。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| 今日更新されたログ | PowerShell | `Get-ChildItem -File *.log \| Where-Object LastWriteTime -ge (Get-Date).Date` | ファイル名ではなく更新日時 |
| 12/17更新ログ | PowerShell | `Get-ChildItem -File *.log \| Where-Object { $_.LastWriteTime.Date -eq [datetime]"2026-12-17" }` | 更新日で検索 |

### トラブル

> はじめての方へ：まず現在位置、ファイル名、拡張子を確認します。

| 操作 | 環境 | コマンド | 説明 |
|---|---|---|---|
| ファイルが見つからない | CMD | `dir /a /b *20261217*` | 隠し属性も確認 |
| 指定ファイルが存在するか | CMD | `dir /b 20212171647.ums7.log` | 名前の誤字を確認 |
| CMDからPowerShellを開く | CMD | `powershell` | 終了はexit |

<a id="notes"></a>

## 注意事項


:::message
**初心者向け：この章で学ぶこと**

表示だけのコマンドと、ファイルを書き換えるコマンドを区別します。

**実際に試す例**：more・type・Get-Content・lessは内容を表示します。notepadやVS Codeで開いた場合は編集できるため保存に注意します。

**注意**：attribの読み取り専用属性とicaclsのアクセス権限は別です。
:::

- `*` は任意の0文字以上に一致します。
- `for %f` はCMDで直接実行する場合の書き方です。バッチファイルでは `%%f` にします。
- `notepad /a` は閲覧専用ではありません。`notepad /p` は印刷です。
- `icacls` はアクセス制御リスト、`attrib` はファイル属性を扱います。
- ログを編集する場合はコピーを作成してから行ってください。
- ファイル名 `20212171647.ums7.log` は提示された表記のまま記載しています。