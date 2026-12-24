---
title: 全角のファイル名を半角にそろえる3ステップ（予定表示・改名・元に戻す）
date: 2026-12-25
description: 「請求書２０２６年１２月」や「Ｍｅｅｔｉｎｇ　ｎｏｔｅ」のような全角英数字・全角スペースのファイル名を、PowerShellで半角にそろえる手順です。予定の表示と、元に戻すログつきです。
emoji: 🔤
kind: 手順
time: 20分
level: ふつう
env: Windows 11 / PowerShell 5.1（追加ソフトなし）
verified: true
verified_note: 一時フォルダのダミーファイルで、予定の表示・改名・同名スキップ・使用中ファイルの失敗・再実行・ログからの復元を確認。PowerShell 7、OneDrive同期フォルダ、サブフォルダ内のファイルは未確認。
pr: false
draft: false
---
「2026」で検索しても、「２０２６」と全角で付いたファイルだけ出てこない。名前順に並べても、全角と半角が混ざって順番がそろわない。そんな経験はありませんか。

この記事では、フォルダ内のファイル名にある全角の英数字と全角スペースを、PowerShell で半角にそろえます。いきなり改名はせず、まず予定を表示します。改名後は、ログで元の名前に戻せます。スクリプトはコピーして使えます。

## 結論：予定を見てから改名し、ログで戻せるようにする

やることは3つです。

1. スクリプトを保存して、まず「予定」だけを表示する（改名はしない）
2. 予定に問題がなければ、`-Apply` を付けて実際に改名する
3. 困ったら、ログのCSVを使って元の名前に戻す

置き換えるのは、全角の数字（０〜９）、全角のアルファベット（Ａ〜Ｚ、ａ〜ｚ）、全角スペースの3種類だけです。漢字、ひらがな、カタカナ、「（」「）」などの記号はそのままにします。半角カナも変えません。

## 先に確認：全角と半角をそろえてよい場面

そろえたほうがよいのは、検索や並べ替えで困っているときです。反対に、次のような場合は、そろえる前に考えてください。

- 他の人と共有しているフォルダ。名前を変えると、相手のショートカットやExcelのリンクが切れることがあります。
- 他のソフトが名前で探しているファイル。自動バックアップや、名前を指定して開くマクロなどが当てはまります。
- 取引先に決められた名前の書類。提出先のルールがあるなら、そちらを優先します。

この記事の手順は、自分だけが使うフォルダ（ダウンロード、作業用の書類など）で使う前提です。最初はコピーしたテスト用フォルダで試すことをおすすめします。

## 手順1：スクリプトを保存する

次のスクリプトを、`hankaku-rename.ps1` という名前で保存します。文字コードは「UTF-8（BOMつき）」にしてください。BOMなしで保存すると、日本語の部分が壊れることがあります（これまでの記事でも同じ現象がありました）。

```powershell
param(
    [Parameter(Mandatory)][string]$Folder,
    [switch]$Apply
)
$ErrorActionPreference = 'Stop'

function ConvertTo-Hankaku([string]$s) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($c in $s.ToCharArray()) {
        $code = [int]$c
        if (($code -ge 0xFF10 -and $code -le 0xFF19) -or   # ０-９
            ($code -ge 0xFF21 -and $code -le 0xFF3A) -or   # Ａ-Ｚ
            ($code -ge 0xFF41 -and $code -le 0xFF5A)) {    # ａ-ｚ
            [void]$sb.Append([char]($code - 0xFEE0))
        }
        elseif ($code -eq 0x3000) { [void]$sb.Append(' ') }  # 全角スペース
        else { [void]$sb.Append($c) }
    }
    $sb.ToString()
}

$files = Get-ChildItem -LiteralPath $Folder -File
$log = @()
foreach ($f in $files) {
    $new = ConvertTo-Hankaku $f.Name
    if ($new -ceq $f.Name) { continue }
    $dest = Join-Path $f.DirectoryName $new
    if (Test-Path -LiteralPath $dest) {
        "スキップ（同名あり）: $($f.Name) -> $new"
        continue
    }
    if (-not $Apply) {
        "予定: $($f.Name) -> $new"
        continue
    }
    try {
        Rename-Item -LiteralPath $f.FullName -NewName $new -ErrorAction Stop
        "変更: $($f.Name) -> $new"
        $log += [pscustomobject]@{ 変更後 = $new; 変更前 = $f.Name }
    } catch {
        "失敗: $($f.Name)（$($_.Exception.Message)）"
    }
}
if ($Apply -and $log.Count -gt 0) {
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $logPath = Join-Path $Folder "rename-log-$stamp.csv"
    $log | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8
    "元に戻す用のログ: $logPath"
}
```

`-Apply` を付けない限り、名前は何も変わりません。同じ名前のファイルがすでにあるときは、上書きせずにスキップします。サブフォルダの中は見ません。指定したフォルダの直下のファイルだけが対象です。

## 手順2：まず予定を表示する

PowerShell で、スクリプトのあるフォルダに移動して実行します。`C:\work\書類` は、整えたいフォルダに置き換えてください。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\hankaku-rename.ps1 -Folder "C:\work\書類"
```

試作用のダミーファイルでは次のように表示されました。

```
予定: 使用中１.txt -> 使用中1.txt
予定: 請求書２０２６年１２月.txt -> 請求書2026年12月.txt
予定: （案）見積１.txt -> （案）見積1.txt
スキップ（同名あり）: ＡＢＣ１２３.txt -> ABC123.txt
予定: Ｍｅｅｔｉｎｇ　ｎｏｔｅ.txt -> Meeting note.txt
予定: ｒｅｐｏｒｔ_ＦＩＮＡＬ.txt -> report_FINAL.txt
```

ここで確認するのは2点です。

1. 変えたくない名前が入っていないか。たとえば「（案）」の括弧は全角のまま残ります。括弧まで半角にしたい場合は、別の処理が必要です。
2. 「スキップ（同名あり）」の行。Windows のファイル名は大文字と小文字を区別しないため、`ＡＢＣ１２３.txt` を半角にすると、すでにある `abc123.txt` と同じ名前になります。上書きは危険なので、スクリプトは飛ばします。この2つは、あとで中身を見て、片方を手でまとめてください。

予定に変えたくないものがあるときは、そのファイルを別のフォルダに移してから、もう一度予定を表示します。

## 手順3：実際に改名する

予定に問題がなければ、同じコマンドに `-Apply` を付けて実行します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\hankaku-rename.ps1 -Folder "C:\work\書類" -Apply
```

改名が終わると、対象のフォルダに `rename-log-日付-時刻.csv` ができます。「変更後」と「変更前」の2列があり、元の名前に戻すときに使います。ログは削除しないでください。

## 手順4：元に戻す

改名したあとで「やっぱり戻したい」と思ったときは、次のスクリプトを `hankaku-undo.ps1` という名前（UTF-8・BOMつき）で保存して、ログのCSVを指定して実行します。

```powershell
param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$LogFile
)
$ErrorActionPreference = 'Stop'
foreach ($r in (Import-Csv -LiteralPath $LogFile -Encoding UTF8)) {
    $cur = Join-Path $Folder $r.変更後
    $old = Join-Path $Folder $r.変更前
    if (-not (Test-Path -LiteralPath $cur)) { "スキップ（見つからない）: $($r.変更後)"; continue }
    if (Test-Path -LiteralPath $old) { "スキップ（元の名前が使用中）: $($r.変更前)"; continue }
    Rename-Item -LiteralPath $cur -NewName $r.変更前
    "戻した: $($r.変更後) -> $($r.変更前)"
}
```

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\hankaku-undo.ps1 -Folder "C:\work\書類" -LogFile "C:\work\書類\rename-log-20261224-185656.csv"
```

ログの名前の日付と時刻は、実際に作られたファイルに合わせてください。戻す前に、その名前のファイルがなくなっていたり、元の名前をすでに別のファイルが使っていたりしたときは、そのファイルだけ飛ばして画面に出します。

## うまくいかないとき

### 「失敗」と出て、ファイルが変わらない

ほかのソフトがそのファイルを開いていると、改名できません。

試作では、わざとファイルを開いたままにして実行しました。そのファイルだけ「失敗」と出て、残りは改名されました。開いているソフトを閉じてから、もう一度 `-Apply` を付けて実行してください。改名済みのファイルは対象から外れるので、二重に変わることはありません。

### 日本語の部分が文字化けして動かない

スクリプトを BOMなしの UTF-8 で保存したときに起きます。メモ帳の「名前を付けて保存」で、文字コードを「UTF-8（BOM付き）」にしてください。試作でも、BOMなしで書いたスクリプトは日本語が崩れました。

### 半角カナや括弧は変わらないのですか

変わりません。半角カナ（「ｱｲｳ」）は、変換の対象にしていません。全角の「（」「）」「！」などの記号も、そのまま残します。これらまで半角にすると、名前の読みやすさが変わるためです。

## 向いている人・向いていない人

向いているのは、次のような人です。

- 自分だけが使うフォルダで、検索や並べ替えの揺れをなくしたい人
- ダウンロードしたファイルや、他人から受け取ったファイルの名前をまとめて整えたい人

向いていないのは、次のような場合です。

- 共有フォルダや、他のソフトが名前で参照しているファイル。名前の変更が他の人や仕組みに影響するときは、先に確認してください
- 全角の社名や人名を、そのままの表記で残すべき書類
- サブフォルダの中まで一度に変えたい場合。このスクリプトは直下のファイルしか見ません

## 動かして確かめたこと

Windows 11、PowerShell 5.1 で、一時フォルダに作った架空のファイル名の9ファイルを使って確かめました。

- 予定の表示だけでは、名前が何も変わらなかった
- `-Apply` を付けると、全角の数字・アルファベット・スペースだけが半角になった。「（案）」の括弧と半角カナは変わらなかった
- すでに同じ名前のファイル（`abc123.txt`）があるときは、上書きせずにスキップした
- ファイルを開いたままにした1件は「失敗」と出たが、ほかのファイルの改名は進んだ。閉じたあとの再実行で改名できた
- ログのCSVを使うと、改名したファイルが元の全角の名前に戻った

確かめていないこともあります。

- PowerShell 7、Mac
- OneDrive などの同期フォルダでの動作
- サブフォルダ内のファイル、数千件の大量のファイル
- 200文字を超える長い名前や、ネットワークドライブ上のファイル

Rename-Item と Get-ChildItem に `-LiteralPath` の指定があることを、Microsoft の公式ドキュメント（PowerShell 5.1 版）で確かめました（2026年12月24日確認）。

## 明日やること

明日はダウンロードフォルダのファイルを3つだけ別のテスト用フォルダにコピーして、予定の表示（`-Apply` なし）を実行してみてください。実際の改名は、予定の中身を読んで納得できてからで構いません。

## 出典

- Rename-Item（Microsoft Learn） https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.management/rename-item?view=powershell-5.1 （2026年12月24日確認）
- Get-ChildItem（Microsoft Learn） https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.management/get-childitem?view=powershell-5.1 （2026年12月24日確認）
