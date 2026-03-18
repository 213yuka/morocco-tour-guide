# 🇲🇦 mstravel — モロッコ周遊ツアー 旅行ガイド

**6泊7日 モロッコ周遊ツアー** の調査・分析プロジェクト。  
ツアー情報を収集・整理し、旅行ガイド資料（Markdown / HTML地図 / PowerPoint）を生成しています。

## ツアー概要

| 項目 | 内容 |
|---|---|
| ツアー名 | 6泊7日 モロッコ周遊ツアー シャウエンほか8か所観光 マラケシュ2泊 |
| 発着地 | カサブランカ（空港 or 市内ホテル） |
| 料金 | ¥296,480〜 / 1名 |
| ルート | カサブランカ → シャウエン → フェズ → サハラ砂漠 → ワルザザード → マラケシュ → カサブランカ |
| 出典 | [Veltra](https://www.veltra.com/jp/africa/morocco/a/161874) |

## フォルダ構成

```
mstravel/
├── .github/
│   ├── copilot-instructions.md      # プロジェクト全体の指示書（自動読み込み）
│   ├── instructions/                # スコープ付き指示ファイル
│   │   ├── docs.instructions.md     #   docs/ 編集ルール（applyTo: docs/**）
│   │   ├── scripts.instructions.md  #   scripts/ 開発ルール（applyTo: scripts/**）
│   │   └── general.instructions.md  #   全ファイル共通規約（applyTo: **）
│   └── skills/
│       └── morocco-travel/
│           └── SKILL.md             # モロッコ旅行ナレッジベース（スキル）
├── .vscode/
│   └── settings.json                # skills + instructions の検索パス設定
├── docs/                            # 成果物
│   ├── morocco-tour-schedule.md     # 調査結果マークダウン（マスターデータ）
│   ├── morocco-route-map.html       # インタラクティブルートマップ
│   ├── morocco-tour-presentation.pptx  # PowerPointプレゼン（18スライド）
│   └── morocco-tour-presentation.pdf   # PDF版（エクスポート済み）
├── scripts/
│   └── generate_pptx.py            # PowerPoint生成スクリプト
└── README.md                       # このファイル
```

### 指示ファイル（Instructions）の仕組み

| ファイル | 対象 | 読み込みタイミング |
|---|---|---|
| `.github/copilot-instructions.md` | プロジェクト全体 | GitHub Copilot / VS Code Copilot が**自動読み込み** |
| `.github/instructions/general.instructions.md` | 全ファイル (`**`) | 該当ファイル編集時に VS Code Copilot が自動適用 |
| `.github/instructions/docs.instructions.md` | `docs/**` | docs 内ファイル編集時に自動適用 |
| `.github/instructions/scripts.instructions.md` | `scripts/**` | scripts 内ファイル編集時に自動適用 |
| `.github/skills/morocco-travel/SKILL.md` | スキル（知識ベース） | Copilot が旅行関連の質問時に参照 |

## 成果物

### 📄 マークダウン（マスターデータ）
[docs/morocco-tour-schedule.md](docs/morocco-tour-schedule.md)  
全情報のマスター。ツアー概要、モロッコ基本情報、7日間の詳細スケジュール、各観光地の解説、グルメガイド、料金、注意事項を網羅。

### 🗺️ ルートマップ
[docs/morocco-route-map.html](docs/morocco-route-map.html)  
Leaflet.js + OpenStreetMap による7日間のインタラクティブルート地図。日ごとにカラーコード、各地にポップアップ解説付き。

### 📊 PowerPoint プレゼンテーション（18スライド）
[docs/morocco-tour-presentation.pptx](docs/morocco-tour-presentation.pptx)  

| # | スライド | 内容 |
|---|---------|------|
| 1 | タイトル | ツアー名・料金 |
| 2 | 国の基本情報 | 10項目テーブル |
| 3 | 7つの魅力 | カード形式7項目 |
| 4 | ルート概要 | 7日間の移動を色分け |
| 5-11 | Day 1〜7 | 左: スケジュール / 右: 観光地カード×4セクション |
| 12 | グルメ（メイン） | 6品カード |
| 13 | グルメ（軽食・ドリンク） | 6品＋食費目安 |
| 14 | 料金・注意事項 | 含む/含まない/OP料金 |
| 15 | 持ち物チェックリスト | 4カテゴリ×6項目 |
| 16 | 注意事項 & マナー | 4カテゴリ×5項目 |
| 17 | 便利フレーズ集 | 3カテゴリ×4フレーズ |
| 18 | エンディング | 締めメッセージ |

## スキル（ナレッジベース）

[.github/skills/morocco-travel/SKILL.md](.github/skills/morocco-travel/SKILL.md)

Copilot / AI エージェントが参照できるモロッコ旅行知識ベース。以下のセクションを含む:

1. **ツアー基本情報** — 料金・発着地・人数
2. **国の基本情報** — 通貨・言語・宗教・ビザ等
3. **7日間のルートと観光地** — 各都市の見どころ・体験・名物・撮影Tips
4. **グルメガイド** — メイン料理・ドリンク・スイーツ・食費目安
5. **料金・オプション** — 含/不含・入場料・チップ目安
6. **持ち物チェックリスト** — 服装・衛生・ガジェット・便利グッズ
7. **注意事項 & マナー** — 防犯・宗教マナー・買い物・移動
8. **便利フレーズ集** — あいさつ・買い物・緊急

## PowerPoint の再生成

```powershell
python scripts/generate_pptx.py
```

出力先: `docs/morocco-tour-presentation.pptx`  
要件: `python-pptx` パッケージ
