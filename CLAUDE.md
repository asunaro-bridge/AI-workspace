# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## プロジェクト概要

YouTubeコンテンツ向けリサーチとスライド資料作成を行う作業フォルダ。AIや技術トピックを調査・整理し、PowerPointプレゼンテーションとして出力するワークフローが中心。

## PowerPoint生成スクリプト

### 実行方法

```powershell
# スクリプトを実行してPPTXを生成
.\create_pptx.ps1
```

出力先は `c:\Users\小山内一志\Desktop\AIの作業場\` 内に `.pptx` として保存される。

### スクリプトの構成パターン

`create_pptx.ps1` は PowerPoint COMオブジェクト（`New-Object -ComObject PowerPoint.Application`）を直接操作する。スライド追加の流れ：

1. `$prs.Slides.Add(番号, 12)` でスライド追加（`12` = 空白レイアウト）
2. `Add-Box` でシェイプ（矩形）を配置
3. `Add-Label` でテキストボックスを配置
4. `Fill-Shape` でシェイプ内テキストを設定

色は `rgb()` ヘルパー関数でRGB整数に変換（PowerPointのBGR形式に内部変換済み）。

### 新スライド追加時の注意

- `$prs.Slides.Add(N, 12)` の `N` はスライド番号（1始まり、順番通りに追加）
- テキスト折り返しは `` `n `` で改行（PowerShell文字列内）
- シェイプサイズはスライド幅960×高さ540px基準

## リサーチ資料

- [AIの歴史.txt](AIの歴史.txt) — コンテンツ原稿（テキスト）
- [AIの歴史.pptx](AIの歴史.pptx) — 生成済みプレゼンテーション

## Claude Code リファレンス

[Claude_Code_コマンドリファレンス.md](Claude_Code_コマンドリファレンス.md) にスラッシュコマンド・スキル・キーボードショートカットの詳細が記載されている。リサーチには `/deep-research <質問>` が有効。
