# AIの歴史 PowerPoint作成スクリプト (v2)
$outputPath = "c:\Users\小山内一志\Desktop\AIの作業場\AIの歴史.pptx"

$ppt = New-Object -ComObject PowerPoint.Application
$prs = $ppt.Presentations.Add([Microsoft.Office.Core.MsoTriState]::msoFalse)
$prs.PageSetup.SlideWidth  = 960
$prs.PageSetup.SlideHeight = 540

# ===== 色定義（PowerPoint BGRではなくRGB整数） =====
function rgb([int]$r,[int]$g,[int]$b){ return [int](($b -shl 16) + ($g -shl 8) + $r) }

$cNavy  = rgb 26  42  74
$cBlue  = rgb 37  99  235
$cTeal  = rgb 13  148 136
$cAmber = rgb 217 119 6
$cGold  = rgb 245 158 11
$cPurp  = rgb 124 58  237
$cRed   = rgb 239 68  68
$cWhite = rgb 255 255 255
$cLight = rgb 241 245 249
$cSlate = rgb 51  65  85
$cDark  = rgb 15  23  42
$cCard  = rgb 30  41  59

# ===== ヘルパー =====
function Set-ShapeFill($sh, [int]$color) {
    $sh.Fill.Solid()
    $sh.Fill.ForeColor.RGB = $color
}
function Hide-Line($sh) { $sh.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoFalse }
function Show-Line($sh, [int]$color, [double]$w=1.5) {
    $sh.Line.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $sh.Line.ForeColor.RGB = $color
    $sh.Line.Weight = $w
}

function Add-Box($sl, [int]$l,[int]$t,[int]$w,[int]$h,[int]$fill,[int]$border=0,[double]$bw=0,[int]$shape=1) {
    $sh = $sl.Shapes.AddShape($shape, $l, $t, $w, $h)
    Set-ShapeFill $sh $fill
    if ($bw -gt 0) { Show-Line $sh $border $bw } else { Hide-Line $sh }
    return $sh
}

function Add-Label($sl,$text,[int]$l,[int]$t,[int]$w,[int]$h,[double]$sz,[int]$color,[bool]$bold=$false,[int]$align=2) {
    $sh = $sl.Shapes.AddTextbox(1, $l, $t, $w, $h)
    $sh.TextFrame.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $tf = $sh.TextFrame.TextRange
    $tf.Text = $text
    $tf.Font.Size = [single]$sz
    $tf.Font.Color.RGB = [int]$color
    $tf.Font.Bold = [int][bool]$bold * -1  # MsoTrue=-1, MsoFalse=0
    $tf.ParagraphFormat.Alignment = [int]$align
    Hide-Line $sh
    return $sh
}

function Fill-Shape($sh,$text,[double]$sz,[int]$color,[bool]$bold=$false,[int]$align=2) {
    $sh.TextFrame.WordWrap = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $sh.TextFrame.VerticalAnchor = 3   # ppAnchorMiddle
    $tf = $sh.TextFrame.TextRange
    $tf.Text = $text
    $tf.Font.Size = [single]$sz
    $tf.Font.Color.RGB = [int]$color
    $tf.Font.Bold = [int][bool]$bold * -1
    $tf.ParagraphFormat.Alignment = [int]$align
}

function Add-Oval($sl,[int]$l,[int]$t,[int]$w,[int]$h,[int]$fill) {
    $sh = $sl.Shapes.AddShape(9,$l,$t,$w,$h)  # msoShapeOval=9
    Set-ShapeFill $sh $fill; Hide-Line $sh; return $sh
}

function Slide-Header($sl,$title,[int]$accentColor) {
    Add-Box $sl 0 0 960 68 $cNavy | Out-Null
    Add-Box $sl 0 66 960 4 $accentColor | Out-Null
    Add-Label $sl $title 20 8 900 52 26 $cWhite $true 1 | Out-Null
}

# ================================================
# スライド1：タイトル
# ================================================
$s1 = $prs.Slides.Add(1, 12)
Add-Box $s1 0 0 960 540 $cDark | Out-Null
Add-Box $s1 0 0 8 540 $cGold | Out-Null
Add-Box $s1 0 460 960 80 $cBlue | Out-Null
Add-Label $s1 "AIの歴史" 60 130 840 130 80 $cWhite $true 2 | Out-Null
Add-Label $s1 "人工知能 70年の軌跡と最前線" 60 268 840 52 30 $cGold $false 2 | Out-Null
Add-Label $s1 "1950年代 〜 2026年" 60 328 840 40 18 $cLight $false 2 | Out-Null
Add-Label $s1 "© AI History Overview" 700 472 240 28 13 $cWhite $false 2 | Out-Null

# ================================================
# スライド2：4つの波 タイムライン
# ================================================
$s2 = $prs.Slides.Add(2, 12)
Add-Box $s2 0 0 960 540 $cDark | Out-Null
Slide-Header $s2 "AIの歴史 — 4つの大きな波" $cGold

# タイムラインバー
Add-Box $s2 40 148 880 10 $cSlate | Out-Null

$waves = @(
    [PSCustomObject]@{ title="第1の波"; sub="記号主義AI"; era="1950〜70年代"; x=40;  c=$cBlue  }
    [PSCustomObject]@{ title="第2の波"; sub="エキスパート`nシステム"; era="1980年代"; x=255; c=$cTeal  }
    [PSCustomObject]@{ title="第3の波"; sub="機械学習`nデータ駆動"; era="1990〜2010年代"; x=470; c=$cAmber }
    [PSCustomObject]@{ title="第4の波"; sub="生成AI`n基盤モデル"; era="2017年〜現在"; x=685; c=$cPurp  }
)

foreach ($w in $waves) {
    # ドット
    Add-Oval $s2 ($w.x+92) 141 24 24 $w.c | Out-Null
    # カード
    $card = Add-Box $s2 $w.x 178 210 230 $cCard $w.c 2
    Fill-Shape $card "" 1 $cCard
    # カード上部バー
    Add-Box $s2 $w.x 178 210 7 $w.c | Out-Null
    # テキスト
    Add-Label $s2 $w.title ($w.x+8) 190 194 28 15 $w.c $true 2 | Out-Null
    Add-Label $s2 $w.sub ($w.x+8) 220 194 64 14 $cWhite $false 2 | Out-Null
    $era = Add-Box $s2 ($w.x+15) 294 180 34 $w.c
    Fill-Shape $era $w.era 11 $cWhite $true 2
}

# 矢印（波の間）
foreach ($xi in @(250,465,680)) {
    $arr = $s2.Shapes.AddLine($xi, 153, ($xi+22), 153)
    $arr.Line.ForeColor.RGB = $cGold; $arr.Line.Weight = 2
    $arr.Line.EndArrowheadStyle = 2
}

# 現在のフェーズ
$now = Add-Box $s2 40 430 880 88 $cCard $cGold 2
Fill-Shape $now "" 1 $cCard
Add-Label $s2 "現在（2024〜2026年）　効率化・企業実装・規制の時代" 55 436 860 30 15 $cGold $true 2 | Out-Null
Add-Label $s2 "AI投資 約2.5兆ドル（前年比+44%）　|　LLM利用価格 約80%低下　|　ERP統合・RAG活用・EU規制義務化" 55 468 860 40 13 $cLight $false 2 | Out-Null

# ================================================
# スライド3：第1・第2の波
# ================================================
$s3 = $prs.Slides.Add(3, 12)
Add-Box $s3 0 0 960 540 $cDark | Out-Null
Slide-Header $s3 "第1・第2の波：ルールで知能を作った時代" $cBlue

# 左カード（第1の波）
$c1 = Add-Box $s3 25 84 440 200 $cCard $cBlue 2
Fill-Shape $c1 "" 1 $cCard
Add-Box $s3 25 84 440 7 $cBlue | Out-Null
Add-Label $s3 "第1の波　1950〜1970年代" 35 94 420 26 13 $cBlue $true 1 | Out-Null
Add-Label $s3 "記号主義AI（シンボリックAI）" 35 122 420 24 14 $cWhite $true 1 | Out-Null
Add-Label $s3 "・1956年　ダートマス会議でAIが誕生`n・ルール・ロジックを人間が手書きで記述`n・チェスの定理証明、簡単な対話システムを開発`n・計算能力の限界 → 第1次「AIの冬」（1970年代）" 35 150 420 120 12 $cLight $false 1 | Out-Null

# 右カード（第2の波）
$c2 = Add-Box $s3 495 84 440 200 $cCard $cTeal 2
Fill-Shape $c2 "" 1 $cCard
Add-Box $s3 495 84 440 7 $cTeal | Out-Null
Add-Label $s3 "第2の波　1980年代" 505 94 420 26 13 $cTeal $true 1 | Out-Null
Add-Label $s3 "エキスパートシステム" 505 122 420 24 14 $cWhite $true 1 | Out-Null
Add-Label $s3 "・専門家の知識をルールで記述し企業に導入`n・医療診断・金融分野で実用化が進む`n・日本：第五世代コンピュータ（国家プロジェクト）`n・保守コスト増・汎用性の壁 → 第2次「AIの冬」" 505 150 420 120 12 $cLight $false 1 | Out-Null

# 限界セクション
Add-Box $s3 25 300 910 4 $cSlate | Out-Null
Add-Label $s3 "【共通の課題】ルールベースの限界" 25 312 910 28 15 $cGold $true 2 | Out-Null

$walls = @(
    [PSCustomObject]@{ t="組み合わせ爆発`nルールが増えすぎる"; x=30 }
    [PSCustomObject]@{ t="知識の陳腐化`n保守コストが膨大"; x=250 }
    [PSCustomObject]@{ t="曖昧さの処理`n経験・感覚を言語化困難"; x=470 }
    [PSCustomObject]@{ t="計算能力の不足`nハードの限界"; x=690 }
)
foreach ($wl in $walls) {
    $wb = Add-Box $s3 $wl.x 348 200 150 $cCard $cRed 1.5
    Fill-Shape $wb $wl.t 13 (rgb 252 165 165) $false 2
}

# ================================================
# スライド4：第3の波
# ================================================
$s4 = $prs.Slides.Add(4, 12)
Add-Box $s4 0 0 960 540 $cDark | Out-Null
Slide-Header $s4 "第3の波：機械学習・データから学ぶAIへ" $cAmber

# パラダイムシフト図
Add-Label $s4 "パラダイムシフト" 0 82 960 26 15 $cGold $true 2 | Out-Null

# 旧アプローチ
$old = Add-Box $s4 30 114 270 160 $cCard $cRed 2
Fill-Shape $old "" 1 $cCard
Add-Label $s4 "従来（ルールベース）" 35 118 260 24 12 $cRed $true 2 | Out-Null
Add-Label $s4 "人間がルールを記述`n　　　↓`nコンピュータが実行" 35 146 260 80 13 $cLight $false 2 | Out-Null
Add-Label $s4 "限界：新しい状況に対応不可" 35 234 260 30 11 (rgb 252 165 165) $false 2 | Out-Null

# 矢印
$arr2 = $s4.Shapes.AddLine(305, 194, 380, 194)
$arr2.Line.ForeColor.RGB = $cGold; $arr2.Line.Weight = 3
$arr2.Line.EndArrowheadStyle = 2
Add-Label $s4 "転換！" 290 168 110 22 $cGold $true 2 | Out-Null

# 新アプローチ
$new = Add-Box $s4 385 114 270 160 $cCard $cTeal 2
Fill-Shape $new "" 1 $cCard
Add-Label $s4 "機械学習" 390 118 260 24 12 $cTeal $true 2 | Out-Null
Add-Label $s4 "大量データを入力`n　　　↓`nAIが自動でパターン学習" 390 146 260 80 13 $cLight $false 2 | Out-Null
Add-Label $s4 "特徴：データが増えるほど賢くなる" 390 234 260 30 11 (rgb 167 243 208) $false 2 | Out-Null

# 2012年転換点
$tp = Add-Box $s4 680 84 260 210 $cCard $cGold 2
Fill-Shape $tp "" 1 $cCard
Add-Box $s4 680 84 260 7 $cGold | Out-Null
Add-Label $s4 "転換点 2012年" 690 94 240 24 13 $cGold $true 2 | Out-Null
Add-Label $s4 "深層学習（ディープラーニング）が画像認識コンテストで圧倒的性能`n`n技術の背景：`n・GPU（画像処理半導体）活用`n・インターネットの大量データ`n・アルゴリズムの革新" 690 120 240 162 12 $cLight $false 1 | Out-Null

# 出来事年表
Add-Box $s4 30 304 910 4 $cSlate | Out-Null
Add-Label $s4 "主な出来事" 30 316 910 24 13 $cAmber $true 2 | Out-Null

$evts = @(
    [PSCustomObject]@{ y="1997"; t="IBM ディープ・ブルー`nチェス世界王者に勝利"; x=40  }
    [PSCustomObject]@{ y="2006"; t="ヒントン教授`nディープ学習の基礎確立"; x=260 }
    [PSCustomObject]@{ y="2012"; t="AlexNet`n画像認識コンテスト圧勝"; x=480 }
    [PSCustomObject]@{ y="2016"; t="AlphaGo`n囲碁世界王者を破る"; x=700 }
)
foreach ($ev in $evts) {
    Add-Oval $s4 ($ev.x+65) 346 18 18 $cAmber | Out-Null
    Add-Label $s4 $ev.y $ev.x 370 200 22 13 $cAmber $true 2 | Out-Null
    Add-Label $s4 $ev.t $ev.x 396 200 70 12 $cLight $false 2 | Out-Null
}

# ================================================
# スライド5：第4の波
# ================================================
$s5 = $prs.Slides.Add(5, 12)
Add-Box $s5 0 0 960 540 $cDark | Out-Null
Slide-Header $s5 "第4の波：生成AI・基盤モデルの時代" $cPurp

Add-Label $s5 "転換点：2017年 Transformerアーキテクチャ（Google発表）" 0 78 960 26 14 $cGold $true 2 | Out-Null

# 基盤モデルの仕組み（左）
Add-Label $s5 "基盤モデルの仕組み" 20 112 420 24 13 $cPurp $true 1 | Out-Null

$pre = Add-Box $s5 20 140 420 60 $cCard $cSlate 1
Fill-Shape $pre "膨大なデータ（テキスト・画像・音声）で大規模事前学習" 13 $cLight $false 2

$arr3 = $s5.Shapes.AddLine(230, 203, 230, 228)
$arr3.Line.ForeColor.RGB = $cGold; $arr3.Line.Weight = 2
$arr3.Line.EndArrowheadStyle = 2

$fm = Add-Box $s5 70 230 320 50 (rgb 49 46 129) $cPurp 2
Fill-Shape $fm "基盤モデル（GPT-4 / Claude / Gemini など）" 13 $cWhite $true 2

$arr4 = $s5.Shapes.AddLine(230, 283, 230, 308)
$arr4.Line.ForeColor.RGB = $cGold; $arr4.Line.Weight = 2
$arr4.Line.EndArrowheadStyle = 2

$apps = @("文章生成","画像生成","コード生成","会話AI")
$ax = 20
foreach ($ap in $apps) {
    $ab = Add-Box $s5 $ax 310 98 50 $cCard $cPurp 1
    Fill-Shape $ab $ap 12 $cLight $false 2
    $ax += 108
}
Add-Label $s5 "↑ ファインチューニング・プロンプトで各用途へ" 20 368 420 24 11 $cSlate $false 2 | Out-Null

# マイルストーン（右）
Add-Label $s5 "主要マイルストーン" 480 112 460 24 13 $cGold $true 1 | Out-Null

$ms = @(
    [PSCustomObject]@{ y="2017"; t="Transformerアーキテクチャ（Google）"; sub="Attentionで言語・画像を統一的に処理"; c=$cPurp }
    [PSCustomObject]@{ y="2020"; t="GPT-3（OpenAI）公開"; sub="1750億パラメータの巨大言語モデル"; c=$cBlue }
    [PSCustomObject]@{ y="2022"; t="ChatGPT公開"; sub="5日で100万ユーザー・生成AIが一般普及"; c=$cTeal }
    [PSCustomObject]@{ y="2024-26"; t="効率化・実装フェーズへ"; sub="モデルコスト激減・業務統合が本格化"; c=$cGold }
)
$my = 142
foreach ($m in $ms) {
    Add-Oval $s5 480 ($my+4) 16 16 $m.c | Out-Null
    Add-Label $s5 $m.y 502 $my 90 20 $m.c $true 1 | Out-Null
    Add-Label $s5 $m.t 598 $my 330 22 $cWhite $true 1 | Out-Null
    Add-Label $s5 $m.sub 598 ($my+22) 330 22 12 $cLight $false 1 | Out-Null
    if ($my -lt 350) {
        $vline = $s5.Shapes.AddLine(488, ($my+20), 488, ($my+78))
        $vline.Line.ForeColor.RGB = $cSlate; $vline.Line.Weight = 1
    }
    $my += 90
}

# ================================================
# スライド6：現在のトレンド
# ================================================
$s6 = $prs.Slides.Add(6, 12)
Add-Box $s6 0 0 960 540 $cDark | Out-Null
Slide-Header $s6 "現在（2024〜2026年）：4つのメガトレンド" $cGold

$trs = @(
    [PSCustomObject]@{
        t="① 効率化・専門化"
        b="・LLM利用価格が約80%低下（2025→2026年）`n・最安〜最高性能で価格差1,000倍以上`n・軽量モデルと高性能モデルを使い分ける運用が標準化`n・医療・金融・法律など特化型AIが普及"
        x=25; y=84; c=$cBlue
    }
    [PSCustomObject]@{
        t="② 企業基幹業務への統合"
        b="・ERPやCRMへのAI組み込みが加速`n・AI投資：前年比44%増、世界で約2.5兆ドル`n・RAG（検索拡張生成）が社内AIの標準構成に`n・クラウドとオンプレ軽量モデルの二層構造が定着"
        x=495; y=84; c=$cTeal
    }
    [PSCustomObject]@{
        t="③ フィジカルAI（画面の外へ）"
        b="・ワールドモデルで物理世界をシミュレーション`n・ロボット・自動運転の精度が劇的に向上`n・人型ロボットが日本の工場・倉庫で実用化開始`n・AIが「画面の中」から「現実世界」へ拡張"
        x=25; y=300; c=$cAmber
    }
    [PSCustomObject]@{
        t="④ AI規制の本格化"
        b="・EU AI Act：努力義務 → 法的拘束力へ転換（2026年）`n・高リスクAIには厳格な透明性・説明責任要件`n・EU市場を持つ日本企業はリスク区分の棚卸しが必要`n・規制対応がビジネスの前提条件に"
        x=495; y=300; c=$cRed
    }
)
foreach ($tr in $trs) {
    $tb = Add-Box $s6 $tr.x $tr.y 440 196 $cCard $tr.c 2
    Fill-Shape $tb "" 1 $cCard
    Add-Box $s6 $tr.x $tr.y 440 7 $tr.c | Out-Null
    Add-Label $s6 $tr.t ($tr.x+10) ($tr.y+12) 420 28 14 $tr.c $true 1 | Out-Null
    Add-Label $s6 $tr.b ($tr.x+10) ($tr.y+46) 420 138 12 $cLight $false 1 | Out-Null
}

# ================================================
# スライド7：まとめ表
# ================================================
$s7 = $prs.Slides.Add(7, 12)
Add-Box $s7 0 0 960 540 $cDark | Out-Null
Slide-Header $s7 "まとめ：AIの70年を一枚で" $cGold

# テーブルヘッダー
$cols = @(155, 185, 330, 260)
$hdrs = @("時代","キーワード","主な出来事・技術","限界・転換点")
$hclr = @($cBlue,$cTeal,$cAmber,$cPurp)
$hx = 20
for ($i = 0; $i -lt 4; $i++) {
    $hb = Add-Box $s7 $hx 80 $cols[$i] 36 $hclr[$i]
    Fill-Shape $hb $hdrs[$i] 12 $cWhite $true 2
    $hx += $cols[$i] + 2
}

$rows = @(
    [PSCustomObject]@{ c0="1950〜70年代"; c1="記号主義`nルールベース"; c2="ダートマス会議(1956)、チェスAI、定理証明プログラム"; c3="計算力不足 → 第1次「AIの冬」"; bg=(rgb 20 30 55) }
    [PSCustomObject]@{ c0="1980年代"; c1="エキスパート`nシステム"; c2="医療・金融診断システム、日本・第五世代コンピュータ計画"; c3="保守コスト増・汎用性の壁 → 第2次「AIの冬」"; bg=$cCard }
    [PSCustomObject]@{ c0="1990〜2010年代"; c1="機械学習`nデータ駆動"; c2="ディープ・ブルー(1997)チェス王者撃破、AlexNet(2012)深層学習革命"; c3="2012年の深層学習革命で転換点"; bg=(rgb 20 30 55) }
    [PSCustomObject]@{ c0="2017年〜"; c1="Transformer`n基盤モデル"; c2="GPT-3(2020)、ChatGPT(2022)で5日100万ユーザー達成"; c3="生成AIが一般社会へ普及"; bg=$cCard }
    [PSCustomObject]@{ c0="2024〜2026年"; c1="効率化・実装`n規制対応"; c2="RAG、エッジAI、フィジカルAI、ERP統合が標準化"; c3="コスト1/1000化、法規制義務化"; bg=(rgb 15 35 20) }
)
$ry = 118
foreach ($row in $rows) {
    $rx = 20
    $vals = @($row.c0, $row.c1, $row.c2, $row.c3)
    for ($i = 0; $i -lt 4; $i++) {
        $rb = Add-Box $s7 $rx $ry $cols[$i] 78 $row.bg $cSlate 0.5
        Fill-Shape $rb $vals[$i] 11 $cLight $false 2
        $rx += $cols[$i] + 2
    }
    $ry += 80
}

# キャッチフレーズ
$kf = Add-Box $s7 20 518 920 16 $cNavy
Fill-Shape $kf "" 1 $cNavy
Add-Label $s7 "AIは「ルール」から「データ」へ、そして「実装と規制」の時代へ — 次のフェーズは日常業務への完全統合" 25 518 910 16 11 $cGold $true 2 | Out-Null

# ================================================
# 保存
# ================================================
$prs.SaveAs($outputPath)
$prs.Close()
$ppt.Quit()
Write-Output "完成: $outputPath"
