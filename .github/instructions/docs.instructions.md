---
applyTo: "docs/**"
---

# docs/ フォルダ — ドキュメント編集ルール

## このフォルダの役割

旅行ガイドの成果物（マークダウン、HTML地図、PowerPoint、PDF）を格納する。

## 編集対象と方法

| ファイル | 編集方法 |
|---|---|
| `morocco-tour-schedule.md` | **直接編集OK**。これがマスターデータ |
| `morocco-route-map.html` | **直接編集OK**。Leaflet.js の spots/routes 配列を更新 |
| `morocco-tour-presentation.pptx` | **直接編集しない**。`scripts/generate_pptx.py` 経由で再生成 |
| `morocco-tour-presentation.pdf` | **直接編集しない**。PPTX からエクスポート |

## マークダウン編集の規約

- セクション構造（## / ### の階層）を維持する
- 各観光地の解説は `> 📍` 引用ブロック形式を使う
- テーブルは GitHub Flavored Markdown 形式
- 絵文字を見出しのプレフィックスに使用（🇲🇦 🍽️ 📋 等）

## HTML地図の更新

- `spots` 配列に `{ name, lat, lng, day, desc }` 形式で地点を追加/変更
- `routes` オブジェクトに日別のポリライン座標を定義
- Leaflet.js 1.9.4 + OpenStreetMap タイルを使用
