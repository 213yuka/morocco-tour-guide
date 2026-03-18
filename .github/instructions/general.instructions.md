---
applyTo: "**"
---

# 全ファイル共通 — プロジェクト規約

## 言語規約

- ユーザーへの応答、コメント、ドキュメントはすべて **日本語**
- 変数名・関数名は英語（Python の規約に準拠）

## ファイル配置ルール

| 種類 | 配置先 |
|---|---|
| ドキュメント成果物（.md, .html, .pptx, .pdf） | `docs/` |
| 生成・自動化スクリプト（.py） | `scripts/` |
| Copilot 指示ファイル | `.github/instructions/` |
| Copilot スキル | `.github/skills/<skill-name>/SKILL.md` |
| VS Code 設定 | `.vscode/` |

## 知識ベースの参照優先順位

モロッコ旅行に関する質問や編集を行う場合:

1. **スキル** `.github/skills/morocco-travel/SKILL.md` — 構造化された旅行知識
2. **マスターデータ** `docs/morocco-tour-schedule.md` — 最新の調査結果
3. **PowerPoint データ** `scripts/generate_pptx.py` 内の `days_data` — プレゼン用の加工済みデータ

## 成果物の依存関係

```
morocco-tour-schedule.md（マスター）
  ├──→ morocco-route-map.html（地図は手動で同期）
  └──→ generate_pptx.py → morocco-tour-presentation.pptx
```

マスターデータを更新したら、必要に応じて地図・スクリプトも同期させること。
