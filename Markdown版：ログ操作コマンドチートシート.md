# ログ操作コマンドチートシート

対象フォルダ：`C:\Users\ユーザー\Downloads\20261214_鮫島さん\log`

## 最初に覚えること

- CMDでは `dir *20261217*.log` で曖昧検索。ファイル名だけ入力しても検索されません。  
- **閲覧のみ**なら `more 20212171647.ums7.log`。  
- **メモ帳**なら `notepad 20212171647.ums7.log`。ただし編集可能なので保存せず閉じます。  
- 曖昧検索して**最初の1ファイルだけメモ帳で開く**にはPowerShellで以下を実行します。

```powershell
Get-ChildItem -File *20261217*.log | Select-Object -First 1 | ForEach-Object { notepad $_.FullName }
```

&nbsp;

## コマンド一覧

### 移動

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| 現在の場所 | CMD | `cd` | 現在のディレクトリを表示 |
| ログフォルダへ移動 | CMD | `cd /d "C:\Users\ユーザー\Downloads\20261214_鮫島さん\log"` | ドライブをまたいでも移動 |

検索

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| 全件一覧 | CMD | `dir /b` | ファイル名のみ |
| 全ログ | CMD | `dir /b *.log` | 拡張子で検索 |
| 17日の日付を含む | CMD | `dir /b *20261217*.log` | 名前に日付を含むもの |
| 17日14時台 | CMD | `dir /b 2026121714*.log` | 先頭一致 |
| errorを含む | CMD | `dir /b *error*.log` | 部分一致 |
| 1647を含む | CMD | `dir /b *1647*.log` | 部分一致 |
| サブフォルダ含む | CMD | `dir /s /b *error*.log` | 再帰検索 |
| 新しい順 | CMD | `dir /o-d *.log` | 更新日時順 |

### 閲覧

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| 指定の1ファイルをCMD内で閲覧 | CMD | `more 20212171647.ums7.log` | 内容を変更しない |
| 指定の1ファイルを一括表示 | CMD | `type 20212171647.ums7.log` | 長いログにはmore推奨 |
| 指定の1ファイルをメモ帳で開く | CMD | `notepad 20212171647.ums7.log` | メモ帳は編集可能。保存しない |
| 17日一致の全ログを順番に閲覧 | CMD | `for %f in (*20261217*.log) do @more "%f"` | 一致したすべてを表示 |
| 曖昧検索で1件だけメモ帳で開く | PowerShell | `Get-ChildItem -File *20261217*.log | Select-Object -First 1 | ForEach-Object { notepad $_.FullName }` | 複数一致なら名前順の最初の1件 |
| 曖昧検索で1件だけCMD内で閲覧 | PowerShell | `Get-ChildItem -File *20261217*.log | Select-Object -First 1 | ForEach-Object { Get-Content -LiteralPath $_.FullName | more }` | PowerShellで実行 |
| 末尾10行 | PowerShell | `Get-Content .612171434error.log -Tail 10` | 最後だけ確認 |
| 追尾監視 | PowerShell | `Get-Content .612171434error.log -Tail 10 -Wait` | Ctrl+Cで終了 |

### 内容検索

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| ERROR行 | CMD | `findstr /n /i "ERROR" *.log` | 行番号・大文字小文字無視 |
| 403エラー | CMD | `findstr /s /n /i "403" *.log` | 下位フォルダも対象 |
| Permission denied | CMD | `findstr /s /n /i /c:"Permission denied" *.log` | フレーズ検索 |
| 該当ファイル名だけ | CMD | `findstr /m /i "ERROR" *.log` | ファイル名を出力 |
| 複数キーワード | PowerShell | `Select-String -Path *.log -Pattern "ERROR","403","Permission denied"` | 行とファイルを表示 |
| 結果を保存 | CMD | `findstr /n /i "ERROR" *.log > error_result.txt` | 出力先を上書き |

### 編集

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| コピーを作る | CMD | `copy 20212171647.ums7.log backup.log` | 原本保護 |
| コピーを編集 | CMD | `notepad backup.log` | 編集はコピーに |
| 追記 | CMD | `echo TEST >> backup.log` | 末尾に追記 |
| 上書き | CMD | `echo TEST > backup.log` | 既存内容を消すので注意 |
| 名前変更 | CMD | `ren backup.log backup2.log` | ファイル名変更 |
| 削除 | CMD | `del backup2.log` | 復元困難な場合あり |

### 権限

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| ファイルのACL確認 | CMD | `icacls 20212171647.ums7.log` | NTFSアクセス権 |
| フォルダACL確認 | CMD | `icacls .` | フォルダの権限 |
| 属性確認 | CMD | `attrib 20212171647.ums7.log` | Rは読み取り専用属性 |
| 読み取り専用属性を付与 | CMD | `attrib +R backup.log` | 権限設定ではない |
| 読み取り専用属性を解除 | CMD | `attrib -R backup.log` | 属性解除 |
| ユーザー名 | CMD | `whoami` | 実行ユーザー |
| 所属グループ | CMD | `whoami /groups` | グループ確認 |
| 権限一覧 | CMD | `whoami /priv` | 特権確認 |

### 日付

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| 今日更新されたログ | PowerShell | `Get-ChildItem -File *.log | Where-Object LastWriteTime -ge (Get-Date).Date` | ファイル名ではなく更新日時 |
| 12/17更新ログ | PowerShell | `Get-ChildItem -File *.log | Where-Object { $_.LastWriteTime.Date -eq [datetime]"2026-12-17" }` | 更新日で検索 |

### トラブル

| 操作 | 環境 | コマンド | 説明 |
| :---- | :---- | :---- | :---- |
| ファイルが見つからない | CMD | `dir /a /b *20261217*` | 隠し属性も確認 |
| 指定ファイルが存在するか | CMD | `dir /b 20212171647.ums7.log` | 名前の誤字を確認 |
| CMDからPowerShellを開く | CMD | `powershell` | 終了はexit |

## 注意事項

- `*` は任意の0文字以上に一致します。  
- `for %f` はCMDで直接実行する場合の書き方です。バッチファイルでは `%%f` にします。  
- `notepad /a` は閲覧専用ではありません。`notepad /p` は印刷です。  
- `icacls` はアクセス制御リスト、`attrib` はファイル属性を扱います。  
- ログを編集する場合はコピーを作成してから行ってください。  
- ファイル名 `20212171647.ums7.log` は提示された表記のまま記載しています。