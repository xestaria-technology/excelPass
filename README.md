# excelPass

自分が正当な権利を持つ Excel ファイルのパスワード回復・解除を支援する PowerShell スクリプト集。

> **重要**: 自分が所有する、またはアクセス権限を持つファイルにのみ使用してください。他者のファイルに対する無断使用は違法となる可能性があります。

## 動作環境

- Windows
- PowerShell 5.1 以降
- `Crack-ExcelPassword.ps1` のみ Microsoft Excel デスクトップ版が必要

## スクリプト

### Unlock-VbaPassword.ps1

`.xlsm` / `.xlsb` / `.xlam` の **VBA プロジェクトパスワード**を解除します。

VBA のコードは暗号化されておらず、パスワードは閲覧ロックフラグに過ぎません。
`vbaProject.bin` 内の `DPB=` を `DPx=` に書き換えることで Excel がパスワードを無視します。
総当たりは不要で、ほぼ一瞬で完了します。

```powershell
.\Unlock-VbaPassword.ps1 -FilePath "C:\book.xlsm"
```

`book_unlocked.xlsm` が生成されます(元ファイルは自動バックアップ)。

開いた後の手順:

1. 出力ファイルを Excel で開く
2. `Alt+F11` で VBE を開く(エラーが出たら OK / はい で進める)
3. プロジェクト右クリック → プロパティ → 保護タブ → パスワードを空にして保存

### Crack-ExcelPassword.ps1

ブックの**開くパスワード**を辞書・総当たりで試行します(Excel COM 使用)。

```powershell
# 辞書攻撃
.\Crack-ExcelPassword.ps1 -FilePath "C:\book.xlsx" -Dictionary "C:\words.txt"

# 総当たり: 数字 4〜6 桁
.\Crack-ExcelPassword.ps1 -FilePath "C:\book.xlsx" -BruteForce -Charset Digits -MinLength 4 -MaxLength 6
```

文字種: `Digits` / `Lower` / `Upper` / `Alpha` / `AlphaNum` / `All`

> COM 方式は低速(数十〜数百 pwd/秒)です。長く複雑なパスワードの場合は
> `John the Ripper` (`office2john`) + `hashcat` (mode 9400/9500/9600) の利用を推奨します。

## ライセンス

MIT
