---
title: フォルダの中のファイル名を、Excelに貼れる一覧にする。手打ち不要の3分作業
date: 2026-12-07
description: フォルダにあるファイルの名前・種類・サイズ・更新日を、PowerShellでExcel用の一覧にする手順です。CSVで保存することも、そのまま貼り付けることもできます。
emoji: 📝
kind: 手順
time: 10分
level: かんたん
env: Windows 11 / Windows PowerShell 5.1 / Excel 16.0
verified: false
verified_note: 一時フォルダのダミーファイルで、一覧の表示、サブフォルダを含める・含めない、隠しファイルの除外、カンマ入りの名前、CSVの保存とExcelでの表示、クリップボード経由の貼り付けを確認。実際のCtrl+Vでの貼り付け操作と、OneDrive・共有フォルダでの動きは未確認。
pr: false
draft: false
---
ファイルが何十個もあるフォルダを、Excelの表にしておきたい。そう思っても、名前を1つずつコピーして貼るのは大変です。

この記事では、フォルダの中のファイルを、名前・種類・サイズ・更新日つきの一覧にして、Excelに渡す手順を紹介します。ファイルは動かさず、読むだけです。

## 結論：PowerShellで一覧にして、CSVかクリップボードでExcelへ渡す

やることは3つです。

1. 一覧にしたいフォルダの場所をコピーする
2. スクリプトを貼り付けて実行する（画面に先頭10件が出る）
3. 保存された「ファイル一覧.csv」をExcelで開く、またはそのままExcelに貼り付ける

スクリプトはファイルの名前などを読み取るだけで、ファイルを移したり、書き換えたりはしません。作られるのは一覧のCSVだけです。

## 手順1：一覧にしたいフォルダの場所をコピーする

エクスプローラーで、一覧にしたいフォルダを開きます。上のアドレス欄をクリックすると、フォルダの場所が文字で表示されるので、そのままコピーします。

最初は、ファイルが数十個ほどのフォルダで試すのがおすすめです。数千個あるフォルダだと、一覧の確認に時間がかかります。

スタートメニューで「PowerShell」と入力して「Windows PowerShell」を開きます。管理者として実行する必要はありません。

## 手順2：スクリプトを貼り付けて実行する

1行目の `$src` を、手順1でコピーした場所に書き換えてから、全体を貼り付けて Enter を押します。

```powershell
$src  = "$env:USERPROFILE\Documents\請求書"   # 一覧にしたいフォルダ
$sub  = $true                                  # $true=中のフォルダも含める / $false=この階層だけ
$copy = $true                                  # $true=Excelに貼れる形でコピーもする

$src = (Get-Item -LiteralPath $src).FullName
$out = Join-Path $src 'ファイル一覧.csv'

$rows = Get-ChildItem -LiteralPath $src -File -Recurse:$sub -ErrorAction SilentlyContinue |
  Where-Object { $_.FullName -ne $out } |
  Sort-Object FullName |
  ForEach-Object {
    $rel = $_.FullName.Substring($src.Length).TrimStart('\')
    [pscustomobject]@{
      フォルダ   = Split-Path $rel -Parent
      ファイル名 = $_.Name
      拡張子     = $_.Extension.TrimStart('.')
      KB         = [math]::Ceiling($_.Length / 1KB)
      更新日     = $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
    }
  }

'{0} 件' -f @($rows).Count
$rows | Select-Object -First 10 | Format-Table -AutoSize
$rows | Export-Csv $out -Encoding UTF8 -NoTypeInformation
if ($copy) { $rows | ConvertTo-Csv -Delimiter "`t" -NoTypeInformation | Set-Clipboard }
'保存先: ' + $out
```

実行すると、次のような表示が出ます（ダミーのファイルで試したときのものです）。

```
7 件

フォルダ    ファイル名       拡張子  KB 更新日
--------    ----------       ------  -- ------
            README                    1 2026-12-06 09:39
            メモ.txt         txt      1 2026-03-01 10:00
            議事録,最終.docx docx     2 2026-12-06 09:39
            見積書 (1).xlsx  xlsx     2 2026-12-06 09:39
写真        IMG_0001.jpg     jpg    293 2026-12-06 09:39
請求書\2026 請求書_001.pdf   pdf      5 2026-12-06 09:39
請求書\2026 請求書_002.pdf   pdf      5 2026-12-06 09:39

保存先: C:\Users\...\ファイル一覧.csv
```

「フォルダ」の列は、調べたフォルダから見た相対の場所です。直下にあるファイルは空欄になります。「KB」は1KB未満でも1と数えます。画面に出るのは先頭の10件だけです。CSVとクリップボードには全件が入っています。

## 手順3：Excelに渡す（2通り）

**方法A：CSVを開く**

調べたフォルダの中に「ファイル一覧.csv」ができています。ダブルクリックすれば、Excelで開けます。文字化けを防ぐため、目印（BOM）つきのUTF-8で保存されます。

**方法B：そのまま貼り付ける**

`$copy = $true` のままなら、一覧はクリップボードにも入っています。Excelを開いて、貼り付けたいセルを選び、Ctrl+V を押してください。

どちらの場合も、更新日の列が「########」と表示されることがあります。列の幅が足りないだけなので、列の境目をダブルクリックして広げれば、日付が見えます。

## 一覧が役に立つ場面

一覧ができると、Excelの機能がそのまま使えます。

- 「拡張子」の列でフィルターをかけて、PDFだけ、画像だけを数える
- 「KB」の列を大きい順に並べて、容量を使っているファイルを探す
- 「更新日」の列で並べて、古いものを探す
- 取引先に「ファイルの一覧を送って」と頼まれたとき、そのまま表として渡す

フォルダの中身を人に伝えるとき、画面のスクリーンショットよりも、表のほうが相手も使いやすいはずです。

## うまくいかないとき

**1. 赤い文字で「パスが存在しないため検出できません」と出る**

1行目の `$src` の場所が違っています。エクスプローラーのアドレス欄から、もう一度コピーし直してください。場所の前後に空白が入っていないかも見てください。

**2. 「別のプロセスで使用されているため…アクセスできません」と出る**

前回作った「ファイル一覧.csv」をExcelで開いたままにしていると、上書きできずにこのエラーになります。Excelでそのファイルを閉じてから、もう一度実行してください。このとき画面の一覧は出ますが、CSVは書き換わりません。

**3. 数が合わない、出てほしいファイルが出ない**

隠しファイルは一覧に入りません。`Get-ChildItem` は、`-Force` をつけないと隠しファイルを返さないためです。また、`$sub` が `$false` だと、中のフォルダのファイルは数えません。

## 向いている人・向いていない人

向いているのは、次のような人です。

- フォルダの中身を表にして整理したい、数えたい
- ファイル名を1つずつ手でコピーするのが大変になってきた
- あとで古いファイルを片付けるときの、下調べがしたい

向いていないのは、次のような場面です。

- 数十万件あるフォルダ（時間がかかるはずです。この記事では試していません）
- 会社の共有フォルダで、ファイル名そのものが取引先の情報になっているとき（一覧をメールやチャットで送る前に、ファイル名に人名や社名が入っていないか確認してください）
- 会社のパソコンでPowerShellの利用が禁止されているとき

ファイルの名前には、案件名や人名が入っていることがあります。一覧を社外に渡すときは、中身を見直してからにしてください。

## 動かして確かめたこと

この記事のスクリプトは Windows 11 の Windows PowerShell 5.1 と、Excel（バージョン 16.0）で動かして確かめました（2026年12月6日）。

使ったのは、一時フォルダに作ったダミーのファイルです。サブフォルダ、隠しファイル、カンマや空白、かっこの入った名前、拡張子のないファイルを用意しました。次の動きを見ました。

- 隠しファイルを除いた7件が一覧になること
- `$sub` を `$false` にすると、直下の4件だけになること
- カンマの入ったファイル名（議事録,最終.docx）も、1つの列に収まること
- CSVの先頭に目印（EF BB BF）がつき、Excelで開いても日本語が化けないこと
- 2回目の実行で、前回のCSVが一覧に混ざらないこと
- CSVをほかのプロセスが開いているとき、書き込みが失敗してエラーが出ること
- 存在しないフォルダを指定すると、エラーが出ること
- クリップボードに入れた一覧が、Excelへ貼り付けると列ごとに分かれて入ること（Excelの貼り付け命令を自動操作で呼んで確認）

確かめていないこともあります。

- 実際にキーボードで Ctrl+V を押す貼り付け操作
- OneDrive の同期フォルダや、会社の共有フォルダでの動き
- 読み取り専用のフォルダ（CSVを書き込めずに失敗するはずです）
- PowerShell 7 での動作
- 何千件を超えるフォルダでの速さ

最初は、少ないファイルの入ったフォルダで試してください。

## 明日やること

明日は、いつも使っているフォルダを1つ選んで、手順2を1回だけ実行してみてください。

何件のファイルがあるのか、いちばん大きいのはどれかが、数分で分かります。

## 出典

- Microsoft Learn「Get-ChildItem」（PowerShell 5.1）https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.management/get-childitem?view=powershell-5.1 （2026年12月5日確認。-Force なしでは隠しファイルを返さない）
- Microsoft Learn「Export-Csv」（PowerShell 5.1）https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.utility/export-csv?view=powershell-5.1 （2026年12月6日確認。-NoTypeInformation で #TYPE 行を出さない。BOM の有無はこのページに記載がなく、実際に出力したファイルの先頭バイトで確かめた）
- Microsoft Learn「Set-Clipboard」（PowerShell 5.1）https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.management/set-clipboard?view=powershell-5.1 （2026年12月6日確認。Windows のクリップボードの内容を設定する）
