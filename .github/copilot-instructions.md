# mstravel プロジェクト — Copilot 指示書

## プロジェクト概要

モロッコ6泊7日周遊ツアー（Veltra）の調査・分析プロジェクト。
ツアー情報を収集・整理し、旅行ガイド資料（Markdown / HTML地図 / PowerPoint）を生成している。

- **ツアー**: 6泊7日 モロッコ周遊ツアー シャウエンほか8か所観光 マラケシュ2泊（カサブランカ発着）
- **出典**: https://www.veltra.com/jp/africa/morocco/a/161874

## 言語

- ユーザーへの応答は **日本語** で行うこと
- コード内のコメントも日本語で記述

## フォルダ構成と役割

| パス | 役割 |
|---|---|
| `docs/morocco-tour-schedule.md` | 全情報の **マスターデータ**。内容を変更するときはここを編集 |
| `docs/morocco-route-map.html` | Leaflet.js + OpenStreetMap によるインタラクティブルートマップ |
| `docs/morocco-tour-presentation.pptx` | python-pptx で生成した18スライドのプレゼン（直接編集しない） |
| `scripts/generate_pptx.py` | PowerPoint 生成スクリプト。編集後 `python scripts/generate_pptx.py` で再生成 |
| `.github/skills/morocco-travel/SKILL.md` | モロッコ旅行の知識ベース（スキル）。旅行の質問にはこれを参照 |
| `.github/instructions/` | スコープ付き指示ファイル群（このファイルの補足） |

## 基本ルール

1. マスターデータの更新は必ず `docs/morocco-tour-schedule.md` に対して行う
2. PowerPoint を再生成するときは `scripts/generate_pptx.py` を編集 → `python scripts/generate_pptx.py` を実行
3. PPTX の出力先は `docs/` ディレクトリ固定
4. モロッコ旅行に関する知識が必要なときは `.github/skills/morocco-travel/SKILL.md` を参照する
5. 新しいファイルを作るときは適切なフォルダ（docs/ or scripts/）に配置する
