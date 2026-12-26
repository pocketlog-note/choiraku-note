---
title: Excelの月別シートを1枚にまとめる4手順（CSVを縦に結合）
date: 2026-12-28
description: 月ごとに分かれた同じ形の表を、CSVに保存してPowerShellで1枚にまとめる手順です。どのファイルの行か分かる列を足し、列がそろわないときは書き出さずに知らせます。
emoji: 🧩
kind: 手順
time: 20分
level: ふつう
env: Windows 11 / PowerShell 5.1 / Excel（追加ソフトなし）
verified: false
verified_note: 架空の経費の表をCSVにして、結合、列の違いの検出、二重実行の停止を確認。CSVの保存はスクリプトからExcelを操作したもので、画面での保存操作は未確認。
pr: false
draft: false
---
年末の集計で、10月、11月、12月のシートを1枚ずつ開いてはコピーして、下に貼る。貼る位置を1行間違えたり、見出しまで貼ってしまったりしますよね。

この記事では、月ごとの表をCSVで保存し、PowerShellで縦につなげて1枚にします。どのファイルから来た行かが分かる列も付きます。

## 結論：1フォルダにCSVを集めて、スクリプトでつなぐ

手順は4つです。

1. 表の見出しをそろえる
2. シートを1枚ずつCSVで保存して、1つのフォルダに集める
3. スクリプトを保存して実行する
4. 行数と合計を元の表と比べる

たとえば次のような結果ができます（中身は架空で、一部の行だけ載せています）。

```
"元ファイル","コード","担当","内容","金額"
"2026-10.csv","0011","山田","消耗品, 文具","1200"
"2026-11.csv","0021","佐藤","交通費","580"
```

Excelには、フォルダ内のファイルをまとめて取り込む「Power Query（パワークエリ）」という機能もあります。公式の説明では「データ」→「データの取得」→「ファイルから」→「フォルダーから」の順に進みます。

毎月くり返すなら、こちらも候補です。この記事ではPower Queryは動かしていません。

## 先に確認：表に個人情報や社外秘がないか

経費や売上の表には、氏名や取引先名が入ることがあります。

- 勤め先の表は、持ち出してよい場所とパソコンが決まっています。社内のルールを先に確認してください。
- できたCSVは使い終わったら削除します。
- エラーの相談をAIサービスにするときは、表の中身を貼らないでください。見出しとエラー文だけにして、氏名や会社名は架空の名前に置き換えます。

この記事のスクリプトはCSVを読んで別のCSVを書くだけです。インターネットには何も送りません。

## 手順1：見出しをそろえる

どのシートも、1行目が見出しになるようにします。表の上にタイトルや空行があれば、CSVにする前に外してください。元のブックは残し、コピーで作業すると安心です。

見出しの名前は全部のシートで同じにします。「担当」と「担当者」は別の列とみなします。列の順番は違っていても構いません。

表の下の「合計」行も外してください。残っていると、明細の1行として一緒につながります。

金額の表示形式に桁区切りのカンマがあると、CSVにも「1,200」の形で残ることがあります。計算に使う列は保存前に表示形式を「標準」にしておくと扱いやすくなります。

## 手順2：CSVで保存して1つのフォルダに集める

Excelでシートを開き、「名前を付けて保存」で、ファイルの種類を「CSV UTF-8（コンマ区切り）」にします。CSVに保存されるのは、作業中のシート1枚だけです。月の数だけ、この保存をくり返します。

ファイル名は `2026-10.csv`、`2026-11.csv`、`2026-12.csv` のように、年と2桁の月にします。スクリプトは名前の順につなぐので、「10月」「2月」のような名前だと順番が崩れます。

保存したCSVは新しく作ったフォルダに集めます。関係ないCSVは入れないでください。保存が終わったら、ExcelでCSVを閉じます。

## 手順3：スクリプトを保存して実行する

次の内容を `join-csv.ps1` という名前で保存します。文字コードは「UTF-8（BOM付き）」を選んでください。BOMはファイルの先頭に付ける「UTF-8です」という目印です。スクリプトは、CSVを集めたフォルダとは別の場所に置きます。

```powershell
param(
    [Parameter(Mandatory)][string]$Folder,
    [string]$OutPath
)
$ErrorActionPreference = 'Stop'
$Folder = (Get-Item -LiteralPath $Folder).FullName
if (-not $OutPath) { $OutPath = Join-Path $Folder '結合結果\matome.csv' }
if (Test-Path -LiteralPath $OutPath) { "出力先がすでにあります。移動するか名前を変えてください: $OutPath"; exit 1 }

$files = @(Get-ChildItem -LiteralPath $Folder -File | Where-Object { $_.Extension -eq '.csv' } | Sort-Object Name)
if ($files.Count -eq 0) { "CSVがありません: $Folder"; exit 1 }

$all = New-Object System.Collections.Generic.List[object]
$report = @()
$errors = @()
$cols = $null
foreach ($f in $files) {
    # 文字コードの判定（UTF-8として読めなければ Shift_JIS とみなす）
    $enc = 'UTF8'
    try { [void](New-Object System.Text.UTF8Encoding($false, $true)).GetString([System.IO.File]::ReadAllBytes($f.FullName)) }
    catch { $enc = 'Default' }
    $rows = @(Import-Csv -LiteralPath $f.FullName -Encoding $enc)
    if ($rows.Count -eq 0) { $report += "$($f.Name): データの行がないので飛ばしました"; continue }

    $names = @($rows[0].PSObject.Properties.Name)
    if (-not $cols) {
        $cols = $names
        $first = $f.Name
        if ($cols -contains '元ファイル') { "$($f.Name) に「元ファイル」列があります。結合済みのファイルが混ざっていないか確認してください"; exit 1 }
    }
    $less = @($cols | Where-Object { $names -notcontains $_ })
    $more = @($names | Where-Object { $cols -notcontains $_ })
    if ($less.Count -or $more.Count) {
        $errors += "$($f.Name): 足りない列［$($less -join '、')］ 余分な列［$($more -join '、')］"
        continue
    }

    $n = 0
    foreach ($r in $rows) {
        if ((@($r.PSObject.Properties.Value) -join '').Trim() -eq '') { continue }   # 空の行は飛ばす
        $item = [ordered]@{ '元ファイル' = $f.Name }
        foreach ($c in $cols) { $item[$c] = $r.$c }
        $all.Add([pscustomobject]$item)
        $n++
    }
    $report += "$($f.Name): ${n}行"
}

if ($errors.Count) { "列がそろっていないため、何も書き出していません（基準: $first）"; $errors; exit 1 }
if ($all.Count -eq 0) { "書き出す行がありません"; exit 1 }

$dir = Split-Path $OutPath
if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir) }
$all | Export-Csv -LiteralPath $OutPath -Encoding UTF8 -NoTypeInformation
$report
"合計: $($all.Count)行"
"出力先: $OutPath"
```

PowerShellで、スクリプトを置いたフォルダに移動して実行します。`C:\work\keihi` は、CSVを集めたフォルダに置き換えてください。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\join-csv.ps1 -Folder "C:\work\keihi"
```

`-ExecutionPolicy Bypass` は、この1回だけスクリプトの実行制限を外す指定です。中身を読んで納得できるスクリプトにだけ使ってください。

結果は指定したフォルダの中の `結合結果\matome.csv` にできます。元のCSVは書き換えません。同じ名前の結果があるときは、上書きせずに止まります。作り直すときは、古い `matome.csv` を削除するか移動してください。

## 手順4：行数と合計を比べる

実行すると、ファイルごとの行数と合計が出ます。試した例では、次の表示でした（出力先の行は省いています）。

```
2026-10.csv: 3行
2026-11.csv: 3行
2026-12.csv: 3行
合計: 9行
```

この行数を元のシートの明細の件数と比べます。あわせて、金額の合計も1回見ておくと安心です。元の各シートの合計を足した値と、まとめた表の合計が同じかを確かめます。

できた `matome.csv` をダブルクリックで開くと、「0011」のようなコードが「11」になります。コードや郵便番号がある表は、[CSVの先頭の0が消える記事](015-leading-zero-csv.html)の手順で、文字列として取り込んでください。

## うまくいかないとき

### 「列がそろっていないため」と出る

見出しが違うファイルがあります。このとき、結果のファイルは作られません。表示はこのようになります。

```
列がそろっていないため、何も書き出していません（基準: 2026-10.csv）
2026-11.csv: 足りない列［担当］ 余分な列［担当者］
2026-12.csv: 足りない列［］ 余分な列［備考］
```

基準は名前順で最初のファイルです。書かれた列を元のシートで直し、CSVを保存し直してください。

### 「別のプロセスで使用されているため」と出る

ほかのアプリがCSVを使用中です。Excelなどで開いていたら閉じて、もう一度実行してください。

### 日本語の部分でエラーが出る

スクリプトがBOMなしのUTF-8で保存されています。試作でも、BOMなしにすると日本語が崩れてエラーになりました。「UTF-8（BOM付き）」で保存し直してください。

## 向いている人・向いていない人

向いているのは、次のような人です。

- 同じ形の月別・担当別の表を、ときどき1枚にまとめる人
- どの行がどのファイルから来たかを残したい人
- コピー＆貼り付けの抜けや重なりを減らしたい人

向いていないのは、次のような場合です。

- 書式や数式もまとめて残したい場合。CSVには値しか残りません
- シートごとに表の形が違う場合。先に形をそろえる作業が必要です
- 毎週のようにくり返し、元の表が増え続ける場合。Power Queryや、入力先を最初から1枚にする方法のほうが続けやすいです

## 動かして確かめたこと

Windows 11、PowerShell 5.1で、一時フォルダに置いた架空の経費の表を使いました。CSVはインストール済みのExcelをスクリプトから操作して保存しています。

- 3シート各3行のCSVがShift_JISでもUTF-8でも同じ9行にまとまった
- カンマを含む「消耗品, 文具」は1つの列のまま残った
- 表示形式が桁区切りのセルは「1,200」のまま出た
- 列の順番が違うファイルは、基準の順にそろった
- 列名が違う、列が多いファイルがあると、何も書き出さずに止まった
- すべて空の行と、見出しだけのファイルは飛ばした
- 「合計」の行は明細と同じように取り込まれた
- 2回目の実行は上書きせずに止まった
- 別の処理がCSVを占有している状態では、読み込みに失敗した
- できたCSVをExcelで直接開くと、「0011」が「11」になった

確かめていないこともあります。

- Excelの画面での「名前を付けて保存」の操作と、日付の見え方
- Power Query
- PowerShell 7、Mac、数万行の表、数十個のファイル

## 明日やること

まとめたいシートの1行目を見比べて、見出しが全部同じかを確認してください。違っていたら、直す列名をメモするところまでで十分です。

## 出典

- テキスト (.txt または .csv) ファイルのインポートまたはエクスポート（Microsoft サポート） https://support.microsoft.com/ja-JP/Excel/get-started/import-or-export-text-txt-or-csv-files （2026年12月27日確認）
- Import data from a folder with multiple files (Power Query)（Microsoft サポート、英語） https://support.microsoft.com/en-gb/Excel/import-data-from-a-folder-with-multiple-files-power-query （2026年12月27日確認）
- Import-Csv（Microsoft Learn、PowerShell 5.1版） https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.utility/import-csv?view=powershell-5.1 （2026年12月27日確認）
- Export-Csv（Microsoft Learn、PowerShell 5.1版） https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.utility/export-csv?view=powershell-5.1 （2026年12月27日確認）
