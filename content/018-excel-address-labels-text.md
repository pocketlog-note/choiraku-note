---
title: Excelの名簿から宛名をまとめて作る4手順（差し込み印刷なし）
date: 2026-12-27
description: 年賀状の残りや書類の発送で使う宛名を、Excelの名簿からPowerShellで一括作成する手順です。郵便番号の形をそろえ、抜けのある行は画面に出します。
emoji: ✉️
kind: 手順
time: 20分
level: ふつう
env: Windows 11 / PowerShell 5.1 / Excel（追加ソフトなし）
verified: false
verified_note: 架空の名簿で、Excelから保存したCSV（Shift_JISとUTF-8）の読み込み、宛名の書き出し、要確認の表示を確認。Excelの画面での保存操作、Wordへの貼り付け、印刷は未確認。
pr: false
draft: false
---
書類を10件送るだけなのに、名簿から宛名を1件ずつコピーして、「様」を足して、郵便番号にハイフンを入れる。地味に時間がかかりますよね。

この記事では、Excelの名簿をCSVで保存し、PowerShellで宛名のテキストをまとめて作ります。郵便番号や住所が抜けている行は、書き出さずに行番号で知らせます。

## 結論：名簿をCSVにして、スクリプトで宛名の形に並べる

手順は4つです。

1. Excelの名簿の列名を決まった5つにそろえる
2. CSVで保存する
3. スクリプトを保存して実行する
4. 「要確認」の行を名簿で直し、できたテキストを使う

できあがるのは、次のような宛名が空行で区切られて並んだテキストファイルです（中身は架空です）。

```
〒100-0001
東京都架空区見本町1-2-3
テストビル2階
架空商事株式会社
山田 太郎 様
```

ラベル用紙の位置に合わせて印刷する機能はありません。封筒への書き写しや、送り状の入力欄への貼り付けに使うためのテキストです。ラベル用紙にきっちり印刷したい場合は、Wordの差し込み印刷のほうが向いています。

## 先に確認：名簿は個人情報です

名簿とできたテキストには、氏名と住所が入ります。次の3点を守ってください。

- 勤め先や取引先の名簿は、持ち出してよい場所とパソコンが決まっています。社内のルールを先に確認してください。
- できたテキストとCSVは、使い終わったら削除します。共有フォルダや同期フォルダに置きっぱなしにしないでください。
- うまく動かないときも、名簿の中身をAIサービスやオンラインの変換ツールに貼らないでください。相談するなら、架空の名前と住所に置き換えます。

この記事のスクリプトはCSVを読んでテキストを書くだけです。インターネットには何も送りません。

## 手順1：Excelの列名をそろえる

1行目に、次の5つの列名を入れます。順番は自由で、ほかの列があっても構いません。

- 郵便番号：7桁。ハイフンや「〒」、全角が混ざっていてもよい
- 住所1：都道府県から番地まで
- 住所2：建物名と部屋番号（なければ空欄）
- 会社名：会社や団体あてのときに入れる
- 氏名：個人名（会社あてだけなら空欄）

列名は1文字でも違うと読めません。「住所」だけの列は「住所1」に書き換えてください。

郵便番号の列は、入力する前に表示形式を「文字列」にしておくのがおすすめです。数値のまま入力すると、「060-0000」のように0で始まる番号の先頭が消えます。先頭の0については[CSVの先頭の0が消える記事](015-leading-zero-csv.html)でも扱っています。

## 手順2：CSVで保存する

Excelで「名前を付けて保存」を選び、ファイルの種類を「CSV UTF-8（コンマ区切り）」か「CSV（コンマ区切り）」にします。どちらでもスクリプトが文字コードを見分けて読みます。

人名に難しい漢字が含まれる名簿は、「CSV UTF-8」を選んでください。「CSV（コンマ区切り）」では、一部の漢字が「?」に置き換わります。

CSVには、作業中のシートだけが保存されます。名簿が別のシートにあるときは、そのシートを開いた状態で保存してください。元のブック（.xlsx）は別に残しておきます。

保存したら、ExcelでそのCSVを閉じます。開いたままだと、次の手順で読み込めません。

## 手順3：スクリプトを保存して実行する

次の内容を `make-labels.ps1` という名前で保存します。文字コードは「UTF-8（BOM付き）」を選んでください。

```powershell
param(
    [Parameter(Mandatory)][string]$CsvPath,
    [string]$OutPath
)
$ErrorActionPreference = 'Stop'
$CsvPath = (Get-Item -LiteralPath $CsvPath).FullName
if (-not $OutPath) { $OutPath = Join-Path (Split-Path $CsvPath) 'labels.txt' }
if (Test-Path -LiteralPath $OutPath) { "出力先がすでにあります。名前を変えるか移動してください: $OutPath"; exit 1 }

# 文字コードの判定（UTF-8として読めなければ Shift_JIS とみなす）
$bytes = [System.IO.File]::ReadAllBytes($CsvPath)
$enc = 'UTF8'
try { [void](New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }
catch { $enc = 'Default' }
$rows = @(Import-Csv -LiteralPath $CsvPath -Encoding $enc)
if ($rows.Count -eq 0) { "データの行がありません"; exit 1 }

$need = '郵便番号', '住所1', '住所2', '会社名', '氏名'
$have = $rows[0].PSObject.Properties.Name
$missing = @($need | Where-Object { $have -notcontains $_ })
if ($missing.Count) { "列が足りません: $($missing -join '、')"; exit 1 }

$labels = @()
$problems = @()
$seen = @{}
$line = 1
foreach ($r in $rows) {
    $line++
    $v = @{}
    foreach ($n in $need) { $v[$n] = "$($r.$n)".Trim() -replace '\r?\n', "`r`n" }
    if (($v.Values -join '') -eq '') { continue }   # 空の行は飛ばす

    $zip = $v['郵便番号'].Normalize([Text.NormalizationForm]::FormKC) -replace '[〒\s\-‐−―ー]', ''
    $ng = @()
    if ($zip -notmatch '^[0-9]{7}$') { $ng += '郵便番号が7桁の数字でない' }
    if (-not $v['住所1']) { $ng += '住所1が空' }
    if (-not $v['氏名'] -and -not $v['会社名']) { $ng += '氏名も会社名も空' }
    if ($ng.Count) { $problems += "${line}行目: $($ng -join '、')"; continue }

    $key = @($zip, $v['住所1'], $v['住所2'], $v['会社名'], $v['氏名']) -join '|'
    if ($seen.ContainsKey($key)) { $problems += "${line}行目: $($seen[$key])行目と同じ宛先（出力はしています）" }
    else { $seen[$key] = $line }

    $out = @("〒$($zip.Substring(0,3))-$($zip.Substring(3))", $v['住所1'])
    if ($v['住所2']) { $out += $v['住所2'] }
    if ($v['氏名']) {
        if ($v['会社名']) { $out += $v['会社名'] }
        $name = $v['氏名']
        if ($name -notmatch '(様|御中|先生|殿)$') { $name = "$name 様" }
    } else {
        $name = $v['会社名']
        if ($name -notmatch '(様|御中)$') { $name = "$name 御中" }
    }
    $out += $name
    $labels += ($out -join "`r`n")
}

if ($labels.Count) {
    $text = ($labels -join "`r`n`r`n") + "`r`n"
    [System.IO.File]::WriteAllText($OutPath, $text, (New-Object System.Text.UTF8Encoding($true)))
}
"読み込んだ文字コード: $(if ($enc -eq 'UTF8') { 'UTF-8' } else { 'Shift_JIS' })"
"宛名を書き出した件数: $($labels.Count)"
if ($labels.Count) { "出力先: $OutPath" }
if ($problems.Count) { "---- 要確認（行番号はExcelの行番号） ----"; $problems }
```

PowerShellで、スクリプトを置いたフォルダに移動して実行します。`C:\work\meibo.csv` は、保存したCSVの場所に置き換えてください。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\make-labels.ps1 -CsvPath "C:\work\meibo.csv"
```

`-ExecutionPolicy Bypass` は、この1回の実行に限って、スクリプトの実行制限を外す指定です。中身を読んで納得できるスクリプトにだけ使ってください。

宛名はCSVと同じフォルダの `labels.txt` に書き出されます。同じ名前のファイルがあるときは、上書きせずに止まります。作り直すときは、古いファイルを削除するか、`-OutPath` で別の名前を指定します。

敬称の付け方は次のとおりです。

- 氏名があれば、氏名に「 様」を付ける
- 氏名がなく会社名だけなら、会社名に「 御中」を付ける
- すでに「様」「御中」「先生」「殿」で終わっていれば、何も足さない

## 手順4：「要確認」の行を直す

実行すると、件数と一緒に気になる行が表示されます。試作の名簿では、こう出ました（出力先の行は省いています）。

```
読み込んだ文字コード: Shift_JIS
宛名を書き出した件数: 6
---- 要確認（行番号はExcelの行番号） ----
5行目: 郵便番号が7桁の数字でない
6行目: 住所1が空
7行目: 氏名も会社名も空
8行目: 2行目と同じ宛先（出力はしています）
```

5〜7行目のように不備がある行は、宛名を書き出していません。送り漏れになるので、Excelで直してから作り直してください。

同じ宛先の行は消さずに両方書き出します。同じ人に2通送る予定がなければ、名簿の片方の行を削除して作り直します。名簿の重複を調べる方法は、[Excel名簿の重複の記事](008-excel-list-duplicates.html)にまとめています。

直し終わったら、`labels.txt` をメモ帳で開き、件数と中身を名簿と見比べます。住所の数字の抜けや、敬称の付き方はスクリプトでは判断できません。ここは目で確認してください。

## うまくいかないとき

### 「別のプロセスで使用されているため」と出る

CSVがExcelで開いたままです。Excelで閉じてから、同じコマンドをもう一度実行してください。

### 「列が足りません」と出る

表示された列名がCSVの1行目にありません。列名の打ち間違い、前後の空白、表の上に入れたタイトル行がないかを確認してください。列名は必ず1行目に置きます。

### 郵便番号が7桁でないと出る

多いのは、先頭の0が消えているパターンです。Excelで郵便番号の列の表示形式を「文字列」にして、番号を入れ直し、CSVを保存し直してください。

スクリプトは足りない桁を勝手に0で埋めません。打ち間違いで6桁になった番号まで、別の番号に変わってしまうためです。

### 日本語の部分でエラーが出る

スクリプトがBOMなしのUTF-8で保存されています。試作でも、BOMなしにすると列名の日本語が崩れて、エラーになりました。メモ帳の「名前を付けて保存」で「UTF-8（BOM付き）」を選んでください。

## 向いている人・向いていない人

向いているのは、次のような人です。

- 数件から数十件の宛名を、ときどき作る人
- 送り状の入力画面や封筒の下書きに、宛名をコピーして使いたい人
- 送る前に、住所の抜けをまとめて見つけたい人

向いていないのは、次のような場合です。

- ラベル用紙の枠に合わせて印刷したい場合。Wordの差し込み印刷を使ってください
- 「部署名」「役職」「連名」を書き分けたい場合。このスクリプトには列がありません
- 会社で発送システムや住所録ソフトが決まっている場合。決まった道具を使ってください

## 動かして確かめたこと

Windows 11、PowerShell 5.1で、一時フォルダに置いた架空の名簿を使いました。CSVはインストール済みのExcelをスクリプトから操作して2つの形式で保存しています。

- Shift_JISとUTF-8のどちらのCSVからも、同じ内容の宛名ファイルができた
- 郵便番号はハイフンあり、なし、全角と「〒」付きのどれも、同じ「〒123-4567」の形になった
- 6桁の郵便番号、空の住所、空の宛名は書き出されず、行番号が表示された
- 同じ宛先の2行目は書き出したうえで知らせた
- セル内で改行した住所は宛名でも2行になった
- CSVをExcelで開いたまま実行すると、読み込みに失敗した
- 出力先のファイルがあるときは、上書きせずに止まった
- 列の順番を入れ替え、使わない列を足しても読めた
- 「𠮷」（つちよし）を含む氏名は、「CSV（コンマ区切り）」で保存すると「?」に置き換わり、「CSV UTF-8」では残った

確かめていないこともあります。

- Excelの画面での「名前を付けて保存」の操作
- Wordや送り状の画面への貼り付け、封筒やラベルへの印刷
- PowerShell 7、Mac、数千件の名簿
- 外字や、フォントによって表示できない異体字の見え方

## 明日やること

明日は名簿の1行目を見て、列名を5つにそろえられるかだけ確認してください。スクリプトはそのあとで架空の2、3件を使って試せば十分です。

## 出典

- Import-Csv（Microsoft Learn、PowerShell 5.1版） https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.utility/import-csv?view=powershell-5.1 （2026年12月26日確認）
- ブックをテキスト形式 (.txt または .csv) で保存する（Microsoft サポート） https://support.microsoft.com/ja-jp/excel/save-a-workbook-to-text-format-txt-or-csv （2026年12月26日確認）
- メーリング リストのラベルを印刷する（Microsoft サポート） https://support.microsoft.com/ja-jp/word/training/print-labels-for-your-mailing-list （2026年12月26日確認）
