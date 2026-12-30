---
title: Excelのピボットで月別・担当別の集計を作る手順と6つの失敗例
date: 2026-12-31
description: 売上の明細から月別・担当別の合計表をピボットテーブルで作ります。合計が個数になる、月にまとまらないなどの失敗と、元データを先に点検するスクリプトつきです。
emoji: 📊
kind: 手順
time: 20分
level: ふつう
env: Windows 11 / PowerShell 5.1 / Excel 16.0（追加ソフトなし）
verified: false
verified_note: 架空の明細でExcelをPowerShellから操作し、集計結果と失敗の出方、点検スクリプトを確認。Excelの画面でのクリック操作は未確認。
pr: false
draft: false
---
月末に「担当ごとの月別の金額を出して」と言われて、フィルターをかけては電卓を叩く。そんな作業はピボットテーブル（明細を自動で集計してくれる表）に任せられます。

この記事では最小の手順と、数字がおかしくなる崩れ方、作る前に点検する方法をまとめます。

## 結論：元データを整えてから、行に日付、列に担当、値に金額

ピボットテーブルの操作そのものは項目を3か所に置くだけです。つまずく原因の多くは元データの側にあります。

元データは次の形にそろえます。

- 1行目に、空でなく重ならない見出しを1行だけ置く
- 途中に空の行や列、結合セル、合計の行を入れない
- 1つの列には同じ種類の値を入れる（日付の列は日付、金額の列は数値）

例として、次のような明細を使います。名前と金額は架空です。

| 日付 | 担当 | 金額 |
|---|---|---|
| 2026/10/1 | 佐藤 | 1000 |
| 2026/10/3 | 鈴木 | 2000 |
| 2026/10/5 | 高橋 | 3000 |

氏名や取引先が入った明細を、AIサービスに貼って相談するのは避けてください。質問するときは見出しと架空の数行で足ります。社内のルールがあれば、そちらが優先です。

## 手順1：表を「テーブル」にする

メニュー名は Microsoft サポートの説明にもとづいています（2026年12月30日確認）。画面のクリック操作はこの記事では試していません。

明細の中のセルを1つ選び、Ctrl+Tでテーブルにします（このショートカットは、今回読んだサポートのページでは確認していません）。テーブルは、行を足すと範囲が自動で広がる表の形式です。ピボットテーブルを更新すれば、足した行も集計に入ります。

## 手順2：ピボットテーブルを作って3項目を置く

1. 表の中のセルを選び、「挿入」→「ピボットテーブル」を選ぶ
2. 配置先は「新しいワークシート」にして「OK」
3. 右側の「ピボットテーブル フィールド」で、「日付」を行へ、「担当」を列へ、「金額」を値へドラッグする

日付が日ごとに並んだら、日付の値を右クリックして「グループ化」を選び、「基準」で「月」と「年」を選びます。年を外すと、翌年の10月が今年の10月と合算されるので、両方選ぶのがおすすめです。

値の欄が「合計 / 金額」になっていることを確かめてください。架空の30件で試したときは、総計が465,000で、元の金額の合計と一致しました。

## 手順3：明細を直したら「更新」する

ピボットテーブルは元データの写し（キャッシュ）を集計しています。明細を直しても、そのままでは数字が変わりません。

ピボットテーブルを選び、「ピボットテーブルの分析」タブの「更新」（またはAlt+F5）を押します。自動更新を設定できる場合もありますが、数字を報告する前には一度押しておくと安心です。

## 作る前に点検するスクリプト

行が多いと、崩れた1件を目で探すのは大変です。次の内容を `check-pivot-source.ps1` という名前で、「UTF-8（BOM付き）」で保存します。BOMはファイルの先頭に付ける「UTF-8です」という目印です。

ブックは読み取り専用で開き、何も書き換えません。空の行、合計らしい行、文字になった日付や金額、担当の表記ゆれを行番号などで表示します。

```powershell
param(
    [Parameter(Mandatory)][string]$Path,
    [string]$Sheet,
    [string]$DateHeader = '日付',
    [string]$NameHeader = '担当',
    [string]$AmountHeader = '金額'
)
$ErrorActionPreference = 'Stop'
$src = Get-Item -LiteralPath $Path

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3   # マクロは動かさない
$book = $null
try {
    $book = $excel.Workbooks.Open($src.FullName, 0, $true)   # 読み取り専用で開く
    if ($Sheet) { $ws = $book.Worksheets.Item($Sheet) } else { $ws = $book.Worksheets.Item(1) }

    $used = $ws.UsedRange
    $lastRow = $used.Row + $used.Rows.Count - 1
    $lastCol = $used.Column + $used.Columns.Count - 1
    if ($lastRow -lt 2) { "2行目以降にデータがありません: $($ws.Name)"; exit 1 }
    $data = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastRow, $lastCol)).Value2

    # 1行目の見出し
    $col = @{}
    foreach ($c in 1..$lastCol) {
        $h = ([string]$data[1, $c]).Trim()
        if (-not $h) { "見出し: ${c}列目が空です" }
        elseif ($col.ContainsKey($h)) { "見出し: 「$h」が2つ以上あります" }
        else { $col[$h] = $c }
    }
    foreach ($need in $DateHeader, $NameHeader, $AmountHeader) {
        if (-not $col.ContainsKey($need)) { "見出し「$need」がないので中止します"; exit 1 }
    }

    $found = 0
    $names = @{}
    foreach ($r in 2..$lastRow) {
        $cells = foreach ($c in 1..$lastCol) { [string]$data[$r, $c] }
        if (-not ($cells -join '').Trim()) { "${r}行目: 空の行です"; $found++; continue }
        if ($cells -match '^\s*(合計|小計|総計|計)\s*$') { "${r}行目: 合計の行のようです"; $found++; continue }

        # 本物の日付や数値は Double 型で返る。文字列なら Double にならない
        if ($data[$r, $col[$DateHeader]] -isnot [double]) {
            "${r}行目: $DateHeader が日付ではありません（「$($data[$r, $col[$DateHeader]])」）"; $found++
        }
        if ($data[$r, $col[$AmountHeader]] -isnot [double]) {
            "${r}行目: $AmountHeader が数値ではありません（「$($data[$r, $col[$AmountHeader]])」）"; $found++
        }

        $name = [string]$data[$r, $col[$NameHeader]]
        if (-not $name.Trim()) { "${r}行目: $NameHeader が空です"; $found++; continue }
        # 全角半角をそろえ、空白を除いた形を「同じ人」の目印にする
        $key = $name.Normalize([Text.NormalizationForm]::FormKC) -replace '\s', ''
        if (-not $names.ContainsKey($key)) { $names[$key] = New-Object System.Collections.ArrayList }
        if ($names[$key] -cnotcontains $name) { [void]$names[$key].Add($name) }
    }
    foreach ($list in $names.Values) {
        if ($list.Count -gt 1) {
            "${NameHeader}の表記ゆれ: " + (($list | ForEach-Object { "「$_」" }) -join ' ')
            $found++
        }
    }
    "確認した行: 2行目から${lastRow}行目 / 気になる点: ${found}件"
}
finally {
    if ($book) { $book.Close($false) }
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
```

スクリプトを置いたフォルダでPowerShellを開き、次のように実行します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\check-pivot-source.ps1 -Path "C:\work\uriage.xlsx" -Sheet "明細"
```

`-ExecutionPolicy Bypass` は、この1回だけスクリプトの実行制限を外す指定です。中身を読んで納得できるスクリプトにだけ使ってください。

見出しが違うときは `-DateHeader "受注日" -NameHeader "営業" -AmountHeader "税込"` のように指定します。表は1行目のA列から始まる前提です。

名前の末尾に空白がある行を混ぜた明細では、次の表示になりました。

```
担当の表記ゆれ: 「佐藤 」 「佐藤　」 「佐藤」
確認した行: 2行目から31行目 / 気になる点: 1件
```

## うまくいかないとき

架空の明細をわざと崩して、ピボットテーブルを作った結果です。

### 値が「合計」ではなく「個数」になる

金額の列に、文字として入った数字が1件だけある状態で作ると、値は「個数 / 金額」になりました。集計方法を合計に変えると、総計は461,000で、文字の4,000が抜けたままでした。元のセルを数値に直して更新すると465,000に戻りました。

値の欄の集計方法を変える前に、金額の列を直してください。

### 日付を月にまとめられない

日付の1件が文字だと、グループ化は「選択対象をグループ化することはできません。」で失敗しました。行には日付が日ごとに並んだままです。

セルを日付に直してから更新し、もう一度グループ化します。文字の日付の直し方は日付のシリアル値を扱った記事で紹介しています。

### 「(空白)」という列が出る

明細の途中に空の行を1つ入れると、担当の列に「(空白)」が増え、行には「<2026/10/1」という見出しも出ました。空の行を削除してください。

### 同じ人が何列にも分かれる

「佐藤」「佐藤の後ろに半角空白」「佐藤の後ろに全角空白」は、3人として別の列になりました。空白を消してそろえます。

### 総計が2倍になる

明細の下に書いた「合計」の行まで範囲に入れると、担当の列に「合計」が増え、総計は930,000と2倍になりました。合計の行は元データから外してください。

### 足した行が反映されない

普通の範囲を指定して作ったピボットテーブルは、範囲の下に行を足すと、更新しても465,000のままでした。テーブルにしていた場合は、更新後に565,000になりました。範囲で作った場合は、データソースを指定し直すか、テーブルにして作り直します。

### スクリプトが「見出しがないので中止します」と出る

`-Sheet` を省くと左端のシートを調べます。ピボットテーブルを置いた新しいシートが左端にあると、この表示になります。明細のシート名を指定してください。

### スクリプトが日本語の部分でエラーになる

BOMなしのUTF-8で保存すると、日本語が崩れてエラーで止まりました。保存し直してください。

## 向いている人・向いていない人

向いているのは、1行が1件の明細が増えていく場合と、月や担当などの切り口を何度も変えて見たい場合です。

向いていないのは、次のような場合です。

- すでに月ごとの列に分かれた集計表が元になっている。先に1行1件の形に直す必要があります
- 決まった様式のセルに数字を入れて提出する帳票。ピボットテーブルは項目が増えると行や列がずれるので、SUMIFS関数のほうが扱いやすいです
- 件数がごく少なく、一度きりの集計

## 動かして確かめたこと

Windows 11のPowerShell 5.1から、インストール済みのExcel（16.0）を操作しました。データは一時フォルダに作った架空の30件です。

- 月と年でグループ化した月別・担当別の表で、総計が465,000になった
- 上の「うまくいかないとき」の集計結果
- 点検スクリプトが空の行、合計の行、文字の日付と金額、担当の表記ゆれを1つずつ見つけた
- スクリプトの実行前後で、ブックの中身が変わらなかった

確かめていないこともあります。

- Excelの画面でのテーブル化、ドラッグ、グループ化、更新のクリック操作
- 画面から作った場合の表示の違い（自動で日付がまとまるかなど）
- PowerShell 7、Mac、Web版のExcel、大量の行

## 明日やること

いつも手で集計している明細を1つ開いて、1行目の見出しと、途中の空の行や合計の行がないかを確かめてください。

## 出典

- ピボットテーブルを作成してワークシート データを分析する（Microsoft サポート） https://support.microsoft.com/ja-jp/excel/get-started/create-a-pivottable-to-analyze-worksheet-data （2026年12月30日確認）
- ピボットテーブルのデータをグループ化またはグループ解除する（Microsoft サポート） https://support.microsoft.com/ja-jp/office/%E3%83%94%E3%83%9C%E3%83%83%E3%83%88%E3%83%86%E3%83%BC%E3%83%96%E3%83%AB%E3%81%AE%E3%83%87%E3%83%BC%E3%82%BF%E3%82%92%E3%82%B0%E3%83%AB%E3%83%BC%E3%83%97%E5%8C%96%E3%81%BE%E3%81%9F%E3%81%AF%E3%82%B0%E3%83%AB%E3%83%BC%E3%83%97%E8%A7%A3%E9%99%A4%E3%81%99%E3%82%8B-c9d1ddd0-6580-47d1-82bc-c84a5a340725 （2026年12月30日確認）
- ピボットテーブルのデータを更新する（Microsoft サポート） https://support.microsoft.com/ja-jp/office/%E3%83%94%E3%83%9C%E3%83%83%E3%83%88%E3%83%86%E3%83%BC%E3%83%96%E3%83%AB%E3%81%AE%E3%83%87%E3%83%BC%E3%82%BF%E3%82%92%E6%9B%B4%E6%96%B0%E3%81%99%E3%82%8B-6d24cece-a038-468a-8176-8b6568ca9be2 （2026年12月30日確認）
