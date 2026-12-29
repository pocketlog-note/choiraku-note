---
title: Excelの表を横1ページで印刷する3つの設定と列幅の直し方
date: 2026-12-30
description: 印刷すると右端の列だけ次の紙にこぼれる表を、列幅、見出しの繰り返し、横1ページの設定で直します。コピーに一括で設定するスクリプトつきです。
emoji: 🖨️
kind: 手順
time: 15分
level: ふつう
env: Windows 11 / PowerShell 5.1 / Excel（追加ソフトなし）
verified: false
verified_note: 架空の備品一覧でスクリプトを実行し、PDFでページ数を確認。Excelの画面での操作と、紙への印刷は未確認。
pr: false
draft: false
---
印刷したら、右端の「備考」の列だけが2枚目に出てきた。列を少し縮めたら、今度は日付が `###` になった。そんな経験はないでしょうか。

この記事では、表を横1ページに収める設定を画面の手順で紹介し、同じ設定をコピーに一括で入れるスクリプトも載せます。

## 結論：列幅を直してから、横だけ1ページにする

順番は次の3つです。

1. 列幅を中身に合わせ、長い列は折り返す
2. 1行目の見出しを各ページに繰り返す
3. 印刷の幅を「1ページ」、高さを「自動」にする

高さまで1ページにすると、行が多い表は文字が小さくなります。縦は何枚になってもよい、と割り切るのがコツです。

## 先に確認：元の表を残す

列幅や印刷の設定はブックに保存されます。共有の表なら、ほかの人の印刷にも影響します。コピーを作ってから触ると安心です。

表に氏名や取引先が入っている場合は、印刷した紙の置き場所にも気をつけてください。エラーの相談をAIサービスにするときは、表の中身を貼らず、エラー文と列の見出し程度にとどめます。社内のルールがあれば、そちらが優先です。

## 手順1：列幅と行の高さをそろえる

メニュー名は主に Microsoft サポートの説明にもとづいています（2026年12月29日確認）。画面の操作そのものはこの記事では試していません。

まず、そろえたい列の見出し（A、Bなど）をドラッグして選びます。次に「ホーム」→「セル」→「書式」→「列の幅の自動調整」を選びます。

備考のように長い文が入る列は、自動調整だと横に広がりすぎます。その列だけ「列の幅」で数値を指定し、「ホーム」の「折り返して全体を表示する」を使います（このボタン名は出典のページで確認していません）。数値は30前後から試すと調整しやすいです。

最後に行を選び、同じ「書式」から「行の高さの自動調整」を選びます。結合したセルは、自動調整がうまく働かないことがあります。

## 手順2：見出しを各ページに出す

2枚目以降に見出しがないと、何の数字か分からなくなります。

「ページ レイアウト」→「印刷タイトル」を開き、「シート」タブの繰り返し行の欄に `$1:$1` と入れます。見出しが2行なら `$1:$2` です。

印刷したくないメモが表の外にあるときは、表だけを選んで「ページ レイアウト」→「印刷範囲」→「印刷範囲の設定」を選んでおきます。

## 手順3：横を1ページにする

「ページ レイアウト」の「拡大縮小」のグループで、「幅」を「1 ページ」、「高さ」を「自動」にします。用紙の向きは同じタブの「向き」で変えられます。

設定できたら、Ctrl+Pで印刷の画面を開き、プレビューで確認します。文字が小さすぎると感じたら、向きを横にするか、備考の列を狭めてください。

## まとめて設定するスクリプト

同じ形の表を何度も整えるなら、次の内容を `fit-print.ps1` という名前で保存します。文字コードは「UTF-8（BOM付き）」を選んでください。BOMはファイルの先頭に付ける「UTF-8です」という目印です。

元のファイルは読み取り専用で開き、`元の名前_印刷用.xlsx` という別のファイルを作ります。用紙はA4です。

```powershell
param(
    [Parameter(Mandatory)][string]$Path,
    [string]$Sheet,
    [double]$MaxWidth = 30,
    [switch]$Landscape
)
$ErrorActionPreference = 'Stop'
$src = Get-Item -LiteralPath $Path
$out = Join-Path $src.DirectoryName ($src.BaseName + '_印刷用.xlsx')
if ($src.Extension -ne '.xlsx') { "対象は .xlsx だけです: $($src.Name)"; exit 1 }
if (Test-Path -LiteralPath $out) { "出力先がすでにあります。移動するか名前を変えてください: $out"; exit 1 }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3   # マクロは動かさない
$book = $null
try {
    $book = $excel.Workbooks.Open($src.FullName, 0, $true)   # 読み取り専用で開く
    if ($Sheet) { $ws = $book.Worksheets.Item($Sheet) } else { $ws = $book.Worksheets.Item(1) }

    # 値が入っている最後の行と列を探す（色だけ付いた空のセルは数えない）
    $m = [Type]::Missing
    $lastRow = $ws.Cells.Find('*', $m, -4123, 2, 1, 2)
    if (-not $lastRow) { "値が入っているセルがありません: $($ws.Name)"; exit 1 }
    $lastCol = $ws.Cells.Find('*', $m, -4123, 2, 2, 2)
    $area = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastRow.Row, $lastCol.Column))
    $before = $ws.PageSetup.Pages.Count

    # 列幅：内容に合わせて広げ、上限を超えた列は折り返す
    foreach ($col in $area.Columns) {
        if ($col.EntireColumn.Hidden) { continue }
        [void]$col.AutoFit()
        if ($col.ColumnWidth -gt $MaxWidth) {
            $col.ColumnWidth = $MaxWidth
            $col.WrapText = $true
        }
    }
    foreach ($row in $area.Rows) {
        if (-not $row.EntireRow.Hidden) { [void]$row.AutoFit() }   # 隠した行は隠したまま
    }

    # 印刷の設定：A4、横は1ページ、縦は成り行き、1行目を各ページに
    $ps = $ws.PageSetup
    $ps.PrintArea = $area.Address()
    $ps.PrintTitleRows = '$1:$1'
    $ps.PaperSize = 9
    if ($Landscape) { $ps.Orientation = 2 } else { $ps.Orientation = 1 }
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = $false
    $ps.CenterFooter = '&P / &N'

    $book.SaveAs($out, 51)
    "シート: $($ws.Name)"
    "印刷範囲: $($area.Address($false, $false))"
    "ページ数: ${before} → $($ps.Pages.Count)"
    "出力先: $out"
}
finally {
    if ($book) { $book.Close($false) }
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
```

スクリプトを置いたフォルダでPowerShellを開き、次のように実行します。ファイルの場所は自分のものに置き換えてください。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\fit-print.ps1 -Path "C:\work\bihin.xlsx"
```

`-ExecutionPolicy Bypass` は、この1回だけスクリプトの実行制限を外す指定です。中身を読んで納得できるスクリプトにだけ使ってください。

シートを指定するときは `-Sheet "備品一覧"`、用紙を横向きにするときは `-Landscape`、列幅の上限を変えるときは `-MaxWidth 40` を後ろに足します。何も指定しないと、左端のシートを縦向きで整えます。

試した架空の備品一覧（見出しと60件、10列、表の下に注記1行）では、次の表示になりました。出力先の行は省いています。

```
シート: 備品一覧
印刷範囲: A1:J62
ページ数: 7 → 1
```

同じ表を `-Landscape` で実行すると3ページでした。この例は行が約60行なので、縦向きのほうが少ない枚数で済みました。行や列の数で変わるので、両方のプレビューを比べてください。

## うまくいかないとき

### 日付や金額が `###` になる

列の幅が足りないときの表示です。値が消えたわけではありません。列を広げるか、自動調整をかけてください。試作でも、幅を4にすると `###` になり、自動調整で日付が戻りました。

### 結合セルの文章が途中で切れる

自動調整をかけても、結合セルの行は高くなりませんでした。長い注記は1行目で切れてPDFに出ています。行の境目をドラッグして手で高くするか、注記の結合をやめて備考の列に移してください。

### 「AutoFit プロパティを取得できません」と出る

シートが保護されていると、このエラーで止まりました。自分で保護をかけた表なら、コピーを作って「校閲」タブから保護を解除します。他の人が管理する表は、管理者に相談してください。

### 「出力先がすでにあります」と出る

前に作った `_印刷用.xlsx` が残っています。上書きはしないので、移動するか名前を変えてから実行してください。

### 日本語の部分でエラーが出る

スクリプトがBOMなしのUTF-8で保存されていると、日本語が崩れます。試作ではBOMなしにするとエラーで止まりました。保存し直してください。

## 向いている人・向いていない人

向いているのは、次のような場合です。

- 1行目が見出しで、下に明細が並ぶ一覧表
- 列が少しはみ出して、紙が倍になっている表
- 毎月同じ形の表を配る人

向いていないのは、次のような場合です。

- 請求書や申請書のように、列幅そのものがデザインの帳票。列幅が変わってレイアウトが崩れます
- 列が20も30もある表。横1ページにすると読めない大きさになるので、印刷する列をしぼるほうが先です
- タイトル行が何行もある表。このスクリプトは1行目だけを繰り返します

## 動かして確かめたこと

Windows 11のPowerShell 5.1から、インストール済みのExcelを操作しました。データは一時フォルダに作った架空のもので、結果はPDFに書き出して見ています。

- 7ページだった表が縦向きで1ページ、横向きで3ページになった
- 備考の長い文は幅30で折り返された
- 値がなく色だけ付いた離れたセルは、印刷範囲に入らなかった
- 元のファイルは変わらず、2回目の実行は上書きせずに止まった
- 隠した行と列は、隠れたままだった
- 元の表をExcelで開いたままでも、コピーは作れた（保存していない変更は反映されない作り）
- 保護したシートでは出力せずに止まった

確かめていないこともあります。

- Excelの画面でのメニュー操作（保護の解除を含む）と、紙への印刷
- PowerShell 7、Mac、数千行の表、図やグラフのあるシート

プリンターが違うと、余白などの関係でページの区切りが変わることがあります。配る前に、自分の環境のプレビューを見てください。

## 明日やること

よく印刷する表を1つ開いて、Ctrl+Pで何ページになるかを見てください。右端がこぼれていたら、コピーを作って「幅」を「1 ページ」にするところから始めます。

## 出典

- ワークシートの拡大/縮小（Microsoft サポート） https://support.microsoft.com/ja-JP/excel/scale-a-worksheet （2026年12月29日確認）
- 列幅や行の高さを変更する（Microsoft サポート） https://support.microsoft.com/ja-jp/excel/change-the-column-width-and-row-height （2026年12月29日確認）
- 行や列を繰り返し印刷する（Microsoft サポート） https://support.microsoft.com/ja-jp/office/0d6dac43-7ee7-4f34-8b08-ffcc8b022409 （2026年12月29日確認）
- 印刷範囲の設定またはクリア（Microsoft サポート） https://support.microsoft.com/ja-jp/office/27048af8-a321-416d-ba1b-e99ae2182a7e （2026年12月29日確認）
