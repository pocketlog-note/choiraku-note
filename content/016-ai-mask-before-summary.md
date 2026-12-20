---
title: AIに要約を頼む前に、名前・連絡先を伏せ字にする2つのスクリプト
date: 2026-12-22
description: 会議メモや問い合わせ文をAIに要約させる前に、人名・メール・電話・URLなどを伏せ字に置き換え、返答のあとで元に戻すPowerShellの手順です。AIに入れてよい情報の線引きも載せています。
emoji: 🫥
kind: AI
time: 25分
level: ふつう
env: Windows 11 / PowerShell 5.1（標準ライブラリのみ・追加ソフトなし）
verified: false
verified_note: 一時フォルダの架空のメモで、伏せ字化・対応表・元に戻す処理・再実行の拒否・元ファイル不変・名前12件を確認。AIサービスの画面での要約結果は未確認。PowerShell 7、Mac、長い文書は未確認。
pr: false
draft: false
---
会議メモや取引先とのやり取りを、AIに要約してもらいたい。でも名前や電話番号が入っていて、そのまま貼っていいのか迷う。そんな場面は多いと思います。

この記事では、貼る前に人名・メール・電話番号・郵便番号・URLを伏せ字に置き換え、AIの返答を受け取ったあとで元に戻す手順を説明します。スクリプトは2つあり、コピーして使えます。貼ってはいけないものの線引きも書いています。

## 結論：伏せ字にしてから貼り、対応表は手元に残す

要約に必要なのは、たいてい「誰が何をいつまでにするか」という構造で、実名や電話番号そのものではありません。名前を「[名前1]」のような記号に置き換えても、要約の役目は果たせます。

手順は次の3つです。

1. 元のメモはそのままにして、伏せ字版と対応表（どの記号が何だったかの表）を作る
2. 伏せ字版だけをAIに貼る
3. AIの返答を対応表で元に戻す

対応表はAIに渡しません。これを渡すと、伏せ字にした意味がなくなります。

## 先に線引き：伏せ字にしても貼らないもの

先に、何を貼らないかを決めておきます。個人情報保護委員会は2023年6月2日に、生成AIサービスの利用に関する注意喚起を公表しています。

公表の内容は、次のようにまとめられています。個人情報取扱事業者は、個人データをプロンプトに入力する場合に、利用目的の範囲内かを確認するよう求められています。一般の利用者にも、入力した個人情報が機械学習に使われるおそれがあるため、入力前に慎重に判断するよう呼びかけています。

この記事の線引きは次のとおりです。

- 伏せ字にしてから貼ってよいのは、自分の仕事のメモなど、貼ること自体に問題がない文書です。
- 顧客の個人データ、社外秘とされた資料、契約書、人事・評価・病歴などの機微な情報は、伏せ字にしても貼りません。名前を消しても、内容から誰か分かることがあるためです。
- 社内のルールがあるときは、そちらが先です。AIの利用が禁止されている文書は、この手順を使っても貼れません。
- 自分の名前や家族の話など、貼ってよいか迷うものは貼らないほうに倒します。

伏せ字は「うっかり実名を貼る」ことを減らす道具です。貼ってよい文書かどうかの判断を、代わりにしてくれるものではありません。

## 手順1：スクリプトを保存する

次のスクリプトを、`mask.ps1` という名前で保存します。文字コードは「UTF-8（BOMつき）」にしてください。BOMなしで保存すると、日本語の部分が壊れることがあります（これまでの記事でも同じ現象がありました）。

```powershell
param(
    [Parameter(Mandatory)][string]$Path,
    [string]$NamesFile
)
$ErrorActionPreference = 'Stop'
$text = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
$map = [ordered]@{}      # 元の語 -> 伏せ字
$count = @{}             # 種類ごとの連番

function Get-Mask([string]$kind, [string]$orig) {
    if (-not $map.Contains($orig)) {
        if (-not $count.ContainsKey($kind)) { $count[$kind] = 0 }
        $count[$kind]++
        $map[$orig] = '[{0}{1}]' -f $kind, $count[$kind]
    }
    return $map[$orig]
}

# 1. 名前リスト（長い語から先に置き換える）
if ($NamesFile) {
    $names = Get-Content -LiteralPath $NamesFile -Encoding UTF8 |
        Where-Object { $_.Trim() -ne '' } | ForEach-Object { $_.Trim() } |
        Sort-Object Length -Descending
    foreach ($n in $names) {
        $m = Get-Mask '名前' $n
        $text = $text.Replace($n, $m)
    }
}

# 2. 形で見つかるもの
$patterns = @(
    @{ kind = 'メール'; re = '[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}' },
    @{ kind = 'URL';    re = 'https?://[^\s)）」]+' },
    @{ kind = '電話';   re = '0\d{1,4}-\d{1,4}-\d{4}' },
    @{ kind = '郵便';   re = '〒?\d{3}-\d{4}' }
)
foreach ($p in $patterns) {
    $kind = $p.kind
    $text = [regex]::Replace($text, $p.re, {
        param($mt) Get-Mask $kind $mt.Value
    }.GetNewClosure())
}

$dir  = Split-Path -Parent (Resolve-Path -LiteralPath $Path)
$base = [IO.Path]::GetFileNameWithoutExtension($Path)
$out  = Join-Path $dir "$base.masked.txt"
$mapf = Join-Path $dir "$base.mask-map.csv"
if ((Test-Path $out) -or (Test-Path $mapf)) { throw "出力先がすでにあります: $out / $mapf" }

$utf8bom = New-Object System.Text.UTF8Encoding($true)
[IO.File]::WriteAllText($out, $text, $utf8bom)
$rows = $map.GetEnumerator() | ForEach-Object { [pscustomobject]@{ 伏せ字 = $_.Value; 元の語 = $_.Key } }
$csv = ($rows | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
[IO.File]::WriteAllText($mapf, $csv + "`r`n", $utf8bom)
"置き換えた語: $($map.Count) 種類"
"伏せ字版: $out"
"対応表（AIに渡さない）: $mapf"
```

見つけるものは2種類あります。1つは、あなたが `names.txt` に書いた語です。人名や社名のように、形では見つけられないものは、リストで渡します。もう1つは、形で見つかるものです。メール、URL、ハイフンつきの電話番号、郵便番号を自動で置き換えます。

同じ語は何回出てきても同じ伏せ字になります。「[名前1]」が2回出てくれば、同じ人です。

## 手順2：名前リストを作って実行する

メモと同じフォルダに、`names.txt` を作ります。1行に1語、UTF-8で書きます。

```
山田太郎
佐藤花子
山田
```

PowerShell で、メモのあるフォルダに移動して実行します。`memo.txt` は伏せ字にしたいメモです。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\mask.ps1 -Path .\memo.txt -NamesFile .\names.txt
```

試作では架空のメモを次のように変換できました。

```
元：山田太郎さんから、見積は税込330,000円との説明あり。担当の佐藤花子さんが確認する。
元：連絡先、電話番号、携帯番号を書いた1行（架空。ここには載せません）

後：[名前2]さんから、見積は税込330,000円との説明あり。担当の[名前1]さんが確認する。
後：連絡先は [メール1]、電話 [電話1]、携帯 [電話2]。
```

`memo.masked.txt`（伏せ字版）と `memo.mask-map.csv`（対応表）ができます。元の `memo.txt` は変わりません。同じ名前のファイルがすでにあるときは、上書きせずにエラーで止まります。

AIに貼るのは `memo.masked.txt` だけです。貼る前に、必ず自分の目で中身を読んでください。伏せ字になっていない名前が残っていないか、確かめる最後の機会です。

## 手順3：返答を元に戻す

AIの返答をテキストファイルに保存します（ここでは `reply.txt`）。次のスクリプトを `unmask.ps1` という名前（UTF-8・BOMつき）で保存し、対応表を使って戻します。

```powershell
param(
    [Parameter(Mandatory)][string]$Path,     # AIの返答を保存したテキスト
    [Parameter(Mandatory)][string]$MapFile   # mask.ps1 が作った対応表
)
$ErrorActionPreference = 'Stop'
$text = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
$rows = Import-Csv -LiteralPath $MapFile -Encoding UTF8
foreach ($r in $rows) { $text = $text.Replace($r.伏せ字, $r.元の語) }
$dir  = Split-Path -Parent (Resolve-Path -LiteralPath $Path)
$base = [IO.Path]::GetFileNameWithoutExtension($Path)
$out  = Join-Path $dir "$base.restored.txt"
if (Test-Path $out) { throw "出力先がすでにあります: $out" }
[IO.File]::WriteAllText($out, $text, (New-Object System.Text.UTF8Encoding($true)))
"戻した版: $out"
$left = [regex]::Matches($text, '\[[^\]\r\n]{1,10}\d+\]') | ForEach-Object { $_.Value } | Sort-Object -Unique
if ($left) { "表にない伏せ字が残っています: " + ($left -join ' ') }
```

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\unmask.ps1 -Path .\reply.txt -MapFile .\memo.mask-map.csv
```

試作では、「[名前2]さんが[メール1]へ見積を送る」が、元の名前とメールアドレスに戻りました。対応表にない伏せ字（AIが勝手に作った「[名前9]」など）は、戻さずに画面で知らせます。返答に表にない記号が混ざっていたら、元の何を指すのか、手で確かめてください。

## うまくいかないとき

### 名前が一部しか置き換わらない

試作では「山田太郎」と「山田」の両方をリストに入れたため、別の伏せ字（[名前2]と[名前3]）になりました。要約の中では別人に見えてしまいます。同じ人の呼び方がいくつかあるなら、リストの時点で気をつけてください。

「山田工業」のような社名は、「山田」だけがリストにあると「[名前3]工業」になります。社名の「山田工業」もリストに入れると、長い語から先に置き換わり、「[名前1]の[名前2]さん」のように社名ごと伏せ字になります。

### 住所や会社名が残っている

このスクリプトが見つけるのは、メール、URL、ハイフンつきの電話番号、郵便番号、リストの語だけです。

試作でも「東京都千代田区」のような住所は、そのまま残りました。住所、会社名、金額、社員番号などは、リストに足すか、貼る前に手で消してください。ハイフンのない電話番号（09011112222）も見つけません。

### 日本語が文字化けする

スクリプトや `names.txt` を、BOMなしのUTF-8や Shift_JIS で保存したときに起きます。メモ帳で「名前を付けて保存」するときは、文字コードを「UTF-8（BOM付き）」にしてください。

## 向いている人・向いていない人

向いているのは、次のような人です。

- 自分の仕事のメモや問い合わせ文を、AIで要約することがよくある人
- 実名を貼る前に、機械的に一度かけておきたい人

向いていないのは、次のような場合です。

- 顧客の個人データや社外秘の資料を要約したい場合。伏せ字にしても、貼らないでください
- 伏せ字にすると意味が分からなくなる文書。人物名が話の中心の文章は、置き換えると読めなくなります
- 見落としゼロを求める場合。このスクリプトは、書き方が崩れた電話番号や、リストにない名前を見逃します。最後は人の目で確認します

## 動かして確かめたこと

Windows 11、PowerShell 5.1 で、一時フォルダの架空のメモ（人名3、メール1、電話2、郵便番号1、URL1）を使って確かめました。

- 名前、メール、電話2件、郵便番号、URLが伏せ字になり、同じメールは同じ伏せ字になった
- 対応表に、伏せ字と元の語が8組できた
- 元のメモは実行の前後で変わらなかった
- 同じ名前の出力があるときは、上書きせずに止まった
- 12人分の名前でも、「[名前1]」から「[名前12]」まで別々の伏せ字になった。戻す処理は12人分では試していない
- 「山田」と「山田工業」を両方リストに入れると、長い「山田工業」が先に置き換わった
- 返答を戻す処理で、「[名前2]」などが元の語になり、表にない「[名前9]」は残って知らせた

確かめていないこともあります。

- AIサービスに伏せ字版を貼ったときの、要約の質
- PowerShell 7、Mac、数万字の長い文書
- 表記が崩れた電話番号や、全角数字の電話番号

個人情報保護委員会の注意喚起は、公式ページのアドレスと公表の趣旨を、検索結果の要約で確かめました（2026年12月21日確認）。ページ本文は全文を読んでいません。ここでは要点だけを引いているので、実際に貼る前に全文を読んでください。

## 明日やること

明日は自分のメモを1つ選び、`names.txt` に登場する人の名前を3つ書いて、伏せ字版を作ってみてください。AIに貼る前に、伏せ字版を自分で最後まで読み、実名が残っていないかを見るところまでで十分です。

## 出典

- 個人情報保護委員会「生成AIサービスの利用に関する注意喚起等について」（2023年6月2日） https://www.ppc.go.jp/news/press/2023/230602kouhou/ （2026年12月21日確認）
