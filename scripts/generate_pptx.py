# -*- coding: utf-8 -*-
"""モロッコ周遊ツアー パワーポイント生成スクリプト"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# === 定数 ===
W = Inches(13.333)  # 16:9
H = Inches(7.5)
MARGIN = Inches(0.6)

# カラーパレット
C_BG_DARK    = RGBColor(0x16, 0x21, 0x3E)
C_BG_CARD    = RGBColor(0x1A, 0x1A, 0x2E)
C_ACCENT     = RGBColor(0xE9, 0x45, 0x60)
C_ACCENT2    = RGBColor(0xF0, 0x93, 0x2B)
C_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT_GRAY = RGBColor(0xBB, 0xBB, 0xCC)
C_TEXT       = RGBColor(0xEE, 0xEE, 0xEE)
C_GREEN      = RGBColor(0x2E, 0xCC, 0x71)
C_BLUE       = RGBColor(0x34, 0x98, 0xDB)
C_YELLOW     = RGBColor(0xF1, 0xC4, 0x0F)
C_PURPLE     = RGBColor(0x9B, 0x59, 0xB6)
C_ORANGE     = RGBColor(0xE6, 0x7E, 0x22)
C_RED        = RGBColor(0xE7, 0x4C, 0x3C)

DAY_COLORS = [C_RED, C_ORANGE, C_YELLOW, C_GREEN, C_BLUE, C_PURPLE, C_ACCENT]


def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_shape(slide, shape_type, left, top, width, height, fill_color=None, line_color=None, line_width=Pt(0)):
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def add_text_box(slide, text, left, top, width, height,
                 font_size=18, color=C_TEXT, bold=False, alignment=PP_ALIGN.LEFT,
                 font_name="Yu Gothic UI"):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_paragraph(text_frame, text, font_size=16, color=C_TEXT, bold=False,
                  alignment=PP_ALIGN.LEFT, space_before=Pt(4), font_name="Yu Gothic UI"):
    p = text_frame.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    p.space_before = space_before
    return p


def add_icon_circle(slide, emoji, left, top, size, bg_color):
    """Add a colored circle with emoji text as icon"""
    circle = add_shape(slide, MSO_SHAPE.OVAL, left, top, size, size, fill_color=bg_color)
    circle.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    run = circle.text_frame.paragraphs[0].add_run()
    run.text = emoji
    run.font.size = Pt(int(size / Inches(1) * 24))
    circle.text_frame.word_wrap = False
    return circle


def add_deco_bar(slide, left, top, width, color=C_ACCENT):
    """Decorative accent bar"""
    add_shape(slide, MSO_SHAPE.RECTANGLE, left, top, width, Pt(4), fill_color=color)


def create_pptx():
    prs = Presentation()
    prs.slide_width = W
    prs.slide_height = H

    # ============================================================
    # SLIDE 1: タイトル
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_slide_bg(slide, C_BG_DARK)

    # 背景装飾
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(0.15), fill_color=C_ACCENT)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), H - Inches(0.15), W, Inches(0.15), fill_color=C_ACCENT)

    # 左装飾
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.5), Inches(0.08), Inches(4.5), fill_color=C_ACCENT)

    # emojiアイコン群
    icons = ["🕌", "🐪", "🏜️", "🫖", "🧿"]
    for i, icon in enumerate(icons):
        add_text_box(slide, icon, Inches(1.2 + i * 0.9), Inches(1.8), Inches(0.8), Inches(0.8),
                     font_size=36, alignment=PP_ALIGN.CENTER)

    # タイトルテキスト
    add_text_box(slide, "🇲🇦", Inches(1.2), Inches(2.8), Inches(1), Inches(1),
                 font_size=48, alignment=PP_ALIGN.LEFT)
    add_text_box(slide, "6泊7日 モロッコ周遊ツアー", Inches(2.2), Inches(2.7), Inches(9), Inches(1),
                 font_size=40, color=C_WHITE, bold=True)

    add_text_box(slide, "シャウエン・フェズ・サハラ砂漠・マラケシュ ほか8か所観光",
                 Inches(2.2), Inches(3.5), Inches(9), Inches(0.6),
                 font_size=22, color=C_LIGHT_GRAY)
    add_text_box(slide, "カサブランカ発着 ／ 日本語 or 英語ドライバー",
                 Inches(2.2), Inches(4.1), Inches(9), Inches(0.6),
                 font_size=18, color=C_LIGHT_GRAY)

    # 料金
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2.2), Inches(5.0), Inches(3.5), Inches(0.7),
              fill_color=C_ACCENT)
    add_text_box(slide, "¥296,480～ / 1名様", Inches(2.2), Inches(5.05), Inches(3.5), Inches(0.65),
                 font_size=24, color=C_WHITE, bold=True, alignment=PP_ALIGN.CENTER)

    # 右側にイラスト風パターン
    shapes_data = [
        (MSO_SHAPE.DIAMOND, Inches(9.5), Inches(2.0), Inches(1.5), Inches(1.5), C_ACCENT),
        (MSO_SHAPE.OVAL, Inches(10.5), Inches(3.8), Inches(1.2), Inches(1.2), C_ACCENT2),
        (MSO_SHAPE.HEXAGON, Inches(11.3), Inches(1.8), Inches(1.0), Inches(1.0), C_GREEN),
        (MSO_SHAPE.DIAMOND, Inches(11.0), Inches(5.0), Inches(0.8), Inches(0.8), C_BLUE),
    ]
    for s_type, l, t, w, h, c in shapes_data:
        sh = add_shape(slide, s_type, l, t, w, h, line_color=c, line_width=Pt(2))
        sh.fill.background()

    # ============================================================
    # SLIDE 2: モロッコってどんな国？
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_ACCENT)
    add_text_box(slide, "🇲🇦 モロッコってどんな国？", Inches(0.6), Inches(0.15), Inches(10), Inches(0.8),
                 font_size=32, color=C_WHITE, bold=True)

    # 基本情報テーブル風
    info = [
        ("📍 正式名称", "モロッコ王国（Kingdom of Morocco）"),
        ("🏛️ 首都", "ラバト"),
        ("👥 人口", "約3,700万人"),
        ("📐 面積", "約44.7万km²（日本の約1.2倍）"),
        ("🗣️ 言語", "アラビア語・ベルベル語（公用語）、フランス語"),
        ("💰 通貨", "モロッコ・ディルハム（DH）1DH ≈ 約15円"),
        ("🕌 宗教", "イスラム教（人口の99%）"),
        ("⏰ 時差", "日本 −9時間"),
        ("🎫 ビザ", "90日以内の観光なら不要"),
        ("🌤️ ベストシーズン", "3〜5月（春）、9〜11月（秋）"),
    ]
    y_start = Inches(1.4)
    for i, (label, value) in enumerate(info):
        y = y_start + Inches(i * 0.55)
        bg_c = RGBColor(0x1F, 0x2B, 0x4D) if i % 2 == 0 else C_BG_DARK
        add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0.6), y, Inches(12), Inches(0.5), fill_color=bg_c)
        add_text_box(slide, label, Inches(0.8), y + Pt(3), Inches(3), Inches(0.45),
                     font_size=16, color=C_ACCENT2, bold=True)
        add_text_box(slide, value, Inches(3.8), y + Pt(3), Inches(8.5), Inches(0.45),
                     font_size=16, color=C_TEXT)

    # ============================================================
    # SLIDE 3: モロッコの7つの魅力
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_ACCENT)
    add_text_box(slide, "✨ モロッコ 7つの魅力", Inches(0.6), Inches(0.15), Inches(10), Inches(0.8),
                 font_size=32, color=C_WHITE, bold=True)

    charms = [
        ("🎨", "五感を刺激する色彩の国", "シャウエンの青、マラケシュの赤、サハラのオレンジ…街ごとに異なる色彩の世界"),
        ("🏛️", "世界遺産の宝庫", "ユネスコ世界遺産9件。このツアーだけで複数の世界遺産を巡れる"),
        ("🌍", "3つの文化の交差点", "ベルベル・アラブ・ヨーロッパ文化が融合した唯一無二の国"),
        ("🐪", "サハラ砂漠で一生モノの体験", "ラクダに乗って砂丘を超え、満天の星空の下で眠る夢のような体験"),
        ("🏰", "迷子になるのが楽しい迷宮都市", "GPSも役に立たないメディナの路地迷宮。宝探し気分で散策を"),
        ("💎", "コスパの良い贅沢旅", "リヤド泊、ハマム体験、豪華タジン料理を驚くほどリーズナブルに"),
        ("🫖", "温かいモロッコ人のおもてなし", "ミントティーで歓迎するアッタイの文化。人との距離が近い温かさ"),
    ]

    cols = 2
    for i, (emoji, title, desc) in enumerate(charms):
        col = i % cols
        row = i // cols
        x = Inches(0.6) + col * Inches(6.3)
        y = Inches(1.35) + row * Inches(1.5)

        # Card background
        card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(5.9), Inches(1.35),
                         fill_color=RGBColor(0x1F, 0x2B, 0x4D))
        card.line.fill.background()

        # Emoji icon
        add_text_box(slide, emoji, x + Inches(0.15), y + Inches(0.15), Inches(0.8), Inches(0.8),
                     font_size=32, alignment=PP_ALIGN.CENTER)

        # Title
        add_text_box(slide, title, x + Inches(0.9), y + Inches(0.1), Inches(4.8), Inches(0.45),
                     font_size=18, color=C_ACCENT2, bold=True)
        # Description
        add_text_box(slide, desc, x + Inches(0.9), y + Inches(0.55), Inches(4.8), Inches(0.7),
                     font_size=13, color=C_LIGHT_GRAY)

    # ============================================================
    # SLIDE 4: ルート概要
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_ACCENT)
    add_text_box(slide, "🗺️ 7日間のルート概要", Inches(0.6), Inches(0.15), Inches(10), Inches(0.8),
                 font_size=32, color=C_WHITE, bold=True)

    route_items = [
        ("1日目", "カサブランカ → シャウエン", "約7時間", "🏙️→🔵", C_RED),
        ("2日目", "シャウエン → フェズ", "約4時間", "🔵→🏰", C_ORANGE),
        ("3日目", "フェズ → メルズーガ（サハラ砂漠）", "約7〜8時間", "🏰→🏜️", C_YELLOW),
        ("4日目", "メルズーガ → ワルザザード", "約7時間", "🏜️→🎬", C_GREEN),
        ("5日目", "ワルザザード → マラケシュ", "約6時間", "🎬→🕌", C_BLUE),
        ("6日目", "マラケシュ 終日フリー", "—", "🕌✨", C_PURPLE),
        ("7日目", "マラケシュ → カサブランカ", "約2.5時間", "🕌→🏙️", C_ACCENT),
    ]

    for i, (day, route, time, emoji, color) in enumerate(route_items):
        y = Inches(1.4) + i * Inches(0.82)

        # Day badge
        badge = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), y, Inches(1.5), Inches(0.65),
                          fill_color=color)
        badge.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        run = badge.text_frame.paragraphs[0].add_run()
        run.text = day
        run.font.size = Pt(16)
        run.font.color.rgb = C_WHITE
        run.font.bold = True
        run.font.name = "Yu Gothic UI"

        # Arrow connector
        if i < len(route_items) - 1:
            add_shape(slide, MSO_SHAPE.RECTANGLE,
                      Inches(1.28), y + Inches(0.65), Inches(0.04), Inches(0.17),
                      fill_color=color)

        # Route emoji
        add_text_box(slide, emoji, Inches(2.3), y + Inches(0.05), Inches(1.2), Inches(0.6),
                     font_size=22, alignment=PP_ALIGN.CENTER)

        # Route text
        add_text_box(slide, route, Inches(3.5), y + Inches(0.05), Inches(6), Inches(0.35),
                     font_size=18, color=C_WHITE, bold=True)
        add_text_box(slide, f"移動時間: {time}", Inches(3.5), y + Inches(0.35), Inches(4), Inches(0.3),
                     font_size=13, color=C_LIGHT_GRAY)

    # 合計移動時間
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.5), Inches(5.8), Inches(4.2), Inches(1.0),
              fill_color=C_ACCENT)
    add_text_box(slide, "🚗 総移動時間", Inches(8.7), Inches(5.85), Inches(3.8), Inches(0.4),
                 font_size=14, color=C_WHITE, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, "約33.5〜34.5時間", Inches(8.7), Inches(6.2), Inches(3.8), Inches(0.5),
                 font_size=22, color=C_WHITE, bold=True, alignment=PP_ALIGN.CENTER)

    # ============================================================
    # SLIDES 5-11: 各日のスケジュール
    # ============================================================
    days_data = [
        {
            "day": "1日目", "color": C_RED,
            "title": "カサブランカ → シャウエン",
            "subtitle": "青い街シャウエンへ｜移動 約7時間",
            "emoji": "🔵",
            "schedule": [
                "🛬 カサブランカ空港 or 市内ホテルお迎え",
                "🚗 シャウエンへ向け出発（約7時間）",
                "📸 シャウエン到着、フリータイム観光",
                "🏨 シャウエン泊（Casa Perleta 等）",
            ],
            "note": "⚠ 15時以降の空港到着は行程変更あり",
            "spot_name": "シャウエン（Chefchaouen）",
            "spot_emoji": "🔵",
            "spot_sections": [
                {
                    "icon": "📖",
                    "heading": "どんなところ？",
                    "color": "accent2",
                    "items": [
                        "リフ山脈の標高600mに佇む「青い街」",
                        "15世紀にユダヤ教徒・ムスリムがスペインから逃れて築いた歴史ある街",
                        "青色の由来は「ユダヤ教の聖なる色」説が有力",
                    ],
                },
                {
                    "icon": "⭐",
                    "heading": "見どころ BEST 4",
                    "color": "yellow",
                    "items": [
                        "🎨 旧市街（メディナ）: 街全体がフォトスポット。階段・壁・ドアすべてが青の絶景",
                        "⛲ ウタ・エル・ハマム広場: カフェが並ぶ街の中心。15世紀カスバ隣接",
                        "🏔️ スペイン・モスク跡: 丘の上から街全体＋山脈を一望する絶景展望台",
                        "🧶 職人工房: 手織りの毛布・カラフルな革小物・陶器のアトリエ巡り",
                    ],
                },
                {
                    "icon": "📸",
                    "heading": "撮影スポット & Tips",
                    "color": "blue",
                    "items": [
                        "午前中が順光でベスト。人通りも少なく写真映え◎",
                        "路地に置かれた植木鉢×青壁のコントラストが最高",
                        "猫がたくさん！ 猫×青い街は定番SNS映え",
                    ],
                },
                {
                    "icon": "🍴",
                    "heading": "ここで食べたい！",
                    "color": "green",
                    "items": [
                        "🧀 地元産ヤギチーズ（リフ山のフレッシュチーズ）",
                        "🫓 焼きたてモロッコパン＋蜂蜜＆オリーブオイル",
                    ],
                },
            ],
        },
        {
            "day": "2日目", "color": C_ORANGE,
            "title": "シャウエン → フェズ",
            "subtitle": "世界一の迷宮都市へ｜移動 約4時間",
            "emoji": "🏰",
            "schedule": [
                "🌅 朝食后、シャウエン観光（フリータイム）",
                "12:00 シャウエン出発",
                "🍽️ ウェザーンにて昼食（別途現地払い）",
                "16:00 フェズ到着、フリータイム観光",
                "🏨 フェズ泊（Riad Letchina 等）",
            ],
            "note": "OP: 公認ガイド（半日）日本語+144EUR / 英語+120EUR",
            "spot_name": "フェズ（Fez）",
            "spot_emoji": "🏰",
            "spot_sections": [
                {
                    "icon": "📖",
                    "heading": "どんなところ？",
                    "color": "accent2",
                    "items": [
                        "789年建設、モロッコ最古のイスラム王朝の古都",
                        "旧市街「フェズ・エル・バリ」は世界遺産 & 世界最大の車両進入禁止区域",
                        "約9,000本の路地が絡み合う「世界一の迷宮都市」",
                    ],
                },
                {
                    "icon": "⭐",
                    "heading": "見どころ BEST 5",
                    "color": "yellow",
                    "items": [
                        "👃 タンネリ（なめし革染色場）: 色とりどりの染色桶が圧巻。革製品も購入可",
                        "🕌 ブー・イナーニーヤ・マドラサ: 幾何学タイル＆彫刻の最高傑作",
                        "🏫 カラウィン大学: 859年創設、世界最古の大学（ギネス認定）",
                        "👑 王宮の黄金の門: 真鍮とゼリージュ装飾、フェズ随一の撮影スポット",
                        "🛒 スパイス・スーク: 色鮮やかなスパイスの山が迷路の中に",
                    ],
                },
                {
                    "icon": "💡",
                    "heading": "知っておきたいコツ",
                    "color": "blue",
                    "items": [
                        "迷子になりやすい → 公認ガイド強く推奨（客引き回避にも）",
                        "タンネリではミント葉をもらえる → 匂い対策に鼻にあてて見学",
                        "値段交渉は提示額の1/3から始めるのがセオリー",
                    ],
                },
                {
                    "icon": "🍴",
                    "heading": "ここで食べたい！",
                    "color": "green",
                    "items": [
                        "🥧 パスティラ: フェズ発祥！ハト肉＆アーモンドの甘じょっぱいパイ",
                        "🍯 フェズ名物の蜂蜜菓子をメディナの菓子屋さんで",
                    ],
                },
            ],
        },
        {
            "day": "3日目", "color": C_YELLOW,
            "title": "フェズ → メルズーガ（サハラ砂漠）",
            "subtitle": "サハラ砂漠の絶景へ｜移動 約7〜8時間",
            "emoji": "🏜️",
            "schedule": [
                "08:00 フェズ出発",
                "🏔️ イフレン立ち寄り（モロッコのスイス）",
                "🍎 ミデルトにてランチ（別途現地払い）",
                "🏞️ ズィズ峡谷通過、エルラシディア休憩",
                "16:00〜17:00 メルズーガ到着",
                "🐪 ラクダトレッキング＆サンセット鑑賞",
                "🏨 メルズーガ泊（砂丘ロッジ or テント）",
            ],
            "note": "OP: ラグジュアリーテント泊 +50EUR/人",
            "spot_name": "メルズーガ＆サハラ砂漠",
            "spot_emoji": "🐪",
            "spot_sections": [
                {
                    "icon": "📖",
                    "heading": "どんなところ？",
                    "color": "accent2",
                    "items": [
                        "モロッコ南東部、サハラ砂漠の入口の小さなオアシス村",
                        "レルグ・シェビ砂丘: 高さ最大150m、約22km×5kmの大砂丘群",
                        "オレンジ色の砂が太陽の角度で刻々と色を変える絶景",
                    ],
                },
                {
                    "icon": "✨",
                    "heading": "一生モノの体験 BEST 4",
                    "color": "yellow",
                    "items": [
                        "🐪 ラクダトレッキング: 約1時間、砂丘を越えてキャンプ地へ",
                        "🌅 砂漠のサンセット & サンライズ: 空が赤→紫→金色に変わる感動的瞬間",
                        "🌌 満天の星空: 光害ゼロ。天の川がくっきり。流れ星も高確率",
                        "🥁 ベルベル人の太鼓＆民謡ライブ: 焚き火を囲んで夜の砂漠を楽しむ",
                    ],
                },
                {
                    "icon": "🎒",
                    "heading": "持ち物 & 服装アドバイス",
                    "color": "blue",
                    "items": [
                        "日中40℃超→日没後は10℃台。寒暖差対策にフリースorダウン必須",
                        "砂対策: スマホ防塵ケース、ジッパー付きバッグ推奨",
                        "サンダルNG → 砂漠は熱い、厚底スニーカーが◎",
                    ],
                },
                {
                    "icon": "🍴",
                    "heading": "砂漠の食体験",
                    "color": "green",
                    "items": [
                        "🥘 砂に埋めて焼く「砂漠パン」が絶品（ベルベル流）",
                        "🫖 焚き火で淹れるミントティーは格別の味わい",
                    ],
                },
            ],
        },
        {
            "day": "4日目", "color": C_GREEN,
            "title": "メルズーガ → ワルザザード",
            "subtitle": "峡谷と映画の街へ｜移動 約7時間",
            "emoji": "🎬",
            "schedule": [
                "🌄 早朝サンライズ鑑賞 → 朝食",
                "09:00 出発",
                "🏔️ トドラ峡谷（高さ300mの断崖、約1時間）",
                "🐒 ダデス峡谷「サルの手」奇岩群",
                "🌹 エル・ケラア・ムグナ（バラの谷）立ち寄り",
                "🏛️ スコーラ（アムリディルのカスバ）",
                "🎬 ワルザザード到着、映画スタジオ見学",
                "🏨 ワルザザード泊",
            ],
            "note": "入場料別途: 映画スタジオ 80DH, カスバ 20〜50DH",
            "spot_name": "カスバ街道の絶景スポット群",
            "spot_emoji": "🏔️",
            "spot_sections": [
                {
                    "icon": "🏔️",
                    "heading": "トドラ峡谷",
                    "color": "accent2",
                    "items": [
                        "高さ約300mの断崖が幅わずか10mまで迫る圧巻の渓谷",
                        "世界中のロッククライマーの聖地。見上げる断崖は迫力満点",
                        "峡谷の底を流れる清流沿いを散策（約1時間）",
                    ],
                },
                {
                    "icon": "🌹",
                    "heading": "バラの谷 & ダデス峡谷",
                    "color": "yellow",
                    "items": [
                        "エル・ケラア・ムグナ: 5月のバラ祭りで有名。年間通してローズウォーター販売",
                        "ダデス峡谷の「サルの手」: 猿の指のような奇岩群がフォトジェニック",
                        "スコーラのアムリディル・カスバ: 旧20DH紙幣にも描かれた名城",
                    ],
                },
                {
                    "icon": "🎬",
                    "heading": "ワルザザード「モロッコのハリウッド」",
                    "color": "blue",
                    "items": [
                        "アトラス映画スタジオ: 『グラディエーター』『ゲーム・オブ・スローンズ』ロケ地",
                        "砂漠とカスバの風景がハリウッドを魅了し、年間30本以上の映画撮影",
                        "スタジオ内では実際のセットを歩いて見学できる（入場 80DH）",
                    ],
                },
                {
                    "icon": "📸",
                    "heading": "この日の撮影 Tips",
                    "color": "green",
                    "items": [
                        "トドラ峡谷は正午前後が谷底まで日光が入りベスト",
                        "ダデスの奇岩はドローン映え◎（要許可確認）",
                    ],
                },
            ],
        },
        {
            "day": "5日目", "color": C_BLUE,
            "title": "ワルザザード → マラケシュ",
            "subtitle": "世界遺産とアトラス越え｜移動 約6時間",
            "emoji": "🕌",
            "schedule": [
                "09:00 出発",
                "🏛️【世界遺産】アイト・ベン・ハッドゥ（約1時間）",
                "🍽️ ティシカ峠でランチ（別途現地払い）",
                "🫒 アルガンオイル工房立ち寄り",
                "17:00 マラケシュ到着、フリータイム",
                "🏨 マラケシュ泊",
            ],
            "note": "ティシカ峠: 標高2,260m、壮大な山岳ドライブ",
            "spot_name": "アイト・ベン・ハッドゥ【世界遺産】",
            "spot_emoji": "🏰",
            "spot_sections": [
                {
                    "icon": "📖",
                    "heading": "どんなところ？",
                    "color": "accent2",
                    "items": [
                        "日干し煉瓦と赤土の城塞集落（クサル）。1987年世界遺産登録",
                        "オウニラ川のほとりに11世紀から人が暮らし続ける「生きた遺産」",
                        "現在も5〜6家族が実際に城塞内で生活している",
                    ],
                },
                {
                    "icon": "🎬",
                    "heading": "ロケ地としての伝説",
                    "color": "yellow",
                    "items": [
                        "🎞️ 『アラビアのロレンス』(1962) — ここが世界に知られるきっかけに",
                        "⚔️ 『グラディエーター』(2000) — 冒頭の砂漠シーンを撮影",
                        "🐉 『ゲーム・オブ・スローンズ』 — ユンカイ（奴隷商人の湾）として登場",
                        "累計20本以上の映画・ドラマのロケ地に使用",
                    ],
                },
                {
                    "icon": "📸",
                    "heading": "歩き方 & ベストショット",
                    "color": "blue",
                    "items": [
                        "頂上まで徒歩15〜20分。スニーカー推奨（滑りやすい箇所あり）",
                        "丘の頂上からアトラス山脈＆オアシスのパノラマ → 必撮ポイント",
                        "午前中の順光が赤土の色味を最も美しく映す",
                    ],
                },
                {
                    "icon": "🫒",
                    "heading": "アルガンオイル工房",
                    "color": "green",
                    "items": [
                        "モロッコ固有のアルガンツリーから搾油。「奇跡のオイル」",
                        "食用＆美容用の2種類。お土産に最適（100ml 約150〜250DH）",
                    ],
                },
            ],
        },
        {
            "day": "6日目", "color": C_PURPLE,
            "title": "マラケシュ 終日フリー",
            "subtitle": "赤い街をまるごと満喫",
            "emoji": "✨",
            "schedule": [
                "🌅 朝食",
                "🕌 終日マラケシュ観光（フリータイム）",
                "🛍️ スーク（市場）巡り、モロッコ雑貨ショッピング",
                "🌿 マジョレル庭園",
                "🏛️ バヒア宮殿、クトゥビーヤ・モスク",
                "🧖 ハマム体験（オプション）",
                "🌙 ジャマ・エル・フナ広場の夜の屋台巡り",
                "🏨 マラケシュ泊（連泊）",
            ],
            "note": "OP: 公認ガイド（半日）日本語+144EUR / 英語+120EUR",
            "spot_name": "マラケシュ（Marrakech）",
            "spot_emoji": "🕌",
            "spot_sections": [
                {
                    "icon": "📖",
                    "heading": "どんなところ？",
                    "color": "accent2",
                    "items": [
                        "「南の真珠」「赤い街」 — モロッコ最大の観光都市",
                        "赤褐色の城壁に囲まれた旧市街メディナは世界遺産",
                        "ベルベル語で「神の国」を意味する、1000年以上の歴史を持つ古都",
                    ],
                },
                {
                    "icon": "⭐",
                    "heading": "外せないスポット BEST 5",
                    "color": "yellow",
                    "items": [
                        "🌙 ジャマ・エル・フナ広場: 大道芸×屋台×音楽 → ユネスコ無形文化遺産",
                        "🌿 マジョレル庭園: イヴ・サンローラン旧所有。鮮やかなブルーの庭園",
                        "🏛️ バヒア宮殿: ゼリージュ＆漆喰彫刻の最高峰。中庭の美しさに息を飲む",
                        "🕌 クトゥビーヤ・モスク（外観）: 高さ77m、街のランドマーク",
                        "🛍️ スーク（市場）: 革製品・ランプ・スパイス…値段交渉も楽しい",
                    ],
                },
                {
                    "icon": "🧖",
                    "heading": "体験して帰りたい！",
                    "color": "blue",
                    "items": [
                        "ハマム（モロッコ式蒸し風呂）: 垢すりスクラブで肌ツルツルに。60US$〜",
                        "リヤド（邸宅ホテル）の屋上テラスでサンセットを満喫",
                        "フナ広場の屋台でカタツムリスープ＆羊の頭に挑戦！",
                    ],
                },
                {
                    "icon": "🛍️",
                    "heading": "おすすめお土産",
                    "color": "green",
                    "items": [
                        "🧴 アルガンオイル（食用＆美容用）",
                        "🔮 モロッコランプ（真鍮×カラーガラス、折り畳み式もあり）",
                        "👟 バブーシュ（革スリッパ）、ミントティーグラス",
                    ],
                },
            ],
        },
        {
            "day": "7日目", "color": C_ACCENT,
            "title": "マラケシュ → カサブランカ",
            "subtitle": "帰路へ｜移動 約2.5時間",
            "emoji": "✈️",
            "schedule": [
                "🌅 朝食、出発までフリータイム",
                "🚗 カサブランカへ向け出発（約2.5時間）",
                "🛬 ムハンマド5世国際空港 or 市内ホテルお送り",
            ],
            "note": "⚠ フライト6時間前出発。AM11時発なら早朝4:30〜5:00出発",
            "spot_name": "",
            "spot_emoji": "",
            "spot_sections": [],
        },
    ]

    # Section heading color lookup
    section_color_map = {
        "accent2": C_ACCENT2, "yellow": C_YELLOW, "blue": C_BLUE,
        "green": C_GREEN, "red": C_RED, "purple": C_PURPLE,
    }

    for d in days_data:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_slide_bg(slide, C_BG_DARK)

        # Header band
        add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.3), fill_color=d["color"])

        # Day badge
        add_text_box(slide, d["day"], Inches(0.6), Inches(0.1), Inches(2), Inches(0.5),
                     font_size=18, color=C_WHITE, bold=True)
        # Title
        add_text_box(slide, d["title"], Inches(0.6), Inches(0.4), Inches(8), Inches(0.55),
                     font_size=30, color=C_WHITE, bold=True)
        # Subtitle
        add_text_box(slide, d["subtitle"], Inches(0.6), Inches(0.85), Inches(8), Inches(0.4),
                     font_size=16, color=RGBColor(0xFF, 0xFF, 0xFF))

        # Emoji in header
        add_text_box(slide, d["emoji"], Inches(11), Inches(0.1), Inches(1.5), Inches(1.1),
                     font_size=52, alignment=PP_ALIGN.CENTER)

        # Left column: Schedule
        add_text_box(slide, "📋 スケジュール", Inches(0.6), Inches(1.55), Inches(5.5), Inches(0.4),
                     font_size=18, color=C_ACCENT2, bold=True)
        add_deco_bar(slide, Inches(0.6), Inches(1.9), Inches(5.5), d["color"])

        schedule_box = add_text_box(slide, "", Inches(0.6), Inches(2.1), Inches(5.5), Inches(4.0),
                                    font_size=15, color=C_TEXT)
        tf = schedule_box.text_frame
        tf.paragraphs[0].text = ""
        for j, item in enumerate(d["schedule"]):
            if j == 0:
                tf.paragraphs[0].text = item
                tf.paragraphs[0].font.size = Pt(15)
                tf.paragraphs[0].font.color.rgb = C_TEXT
                tf.paragraphs[0].font.name = "Yu Gothic UI"
            else:
                add_paragraph(tf, item, font_size=15, color=C_TEXT, space_before=Pt(8))

        # Note
        if d["note"]:
            note_y = Inches(6.2)
            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), note_y, Inches(5.5), Inches(0.6),
                      fill_color=RGBColor(0x2D, 0x15, 0x1E))
            add_text_box(slide, d["note"], Inches(0.8), note_y + Pt(4), Inches(5.1), Inches(0.5),
                         font_size=13, color=C_ACCENT)

        # Right column: Structured spot info cards
        if d["spot_name"]:
            RX = Inches(6.5)
            RW = Inches(6.2)

            # Spot title
            add_text_box(slide, f"{d['spot_emoji']} {d['spot_name']}", RX + Inches(0.1), Inches(1.5),
                         RW, Inches(0.45), font_size=20, color=C_WHITE, bold=True)
            add_deco_bar(slide, RX + Inches(0.1), Inches(1.95), RW - Inches(0.2), d["color"])

            # Render each section as a mini-card
            sections = d["spot_sections"]
            n_sections = len(sections)
            card_gap = Inches(0.12)
            available_h = Inches(5.15)
            card_h = (available_h - card_gap * (n_sections - 1)) / n_sections if n_sections else 0
            cur_y = Inches(2.1)

            for sec in sections:
                sec_color = section_color_map.get(sec["color"], C_ACCENT2)

                # Card bg
                add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, RX, cur_y, RW, card_h,
                          fill_color=RGBColor(0x1A, 0x25, 0x44))

                # Color accent strip on left
                add_shape(slide, MSO_SHAPE.RECTANGLE, RX, cur_y, Inches(0.06), card_h,
                          fill_color=sec_color)

                # Section heading: icon + text
                heading_text = f"{sec['icon']}  {sec['heading']}"
                add_text_box(slide, heading_text, RX + Inches(0.2), cur_y + Inches(0.05),
                             RW - Inches(0.4), Inches(0.32),
                             font_size=14, color=sec_color, bold=True)

                # Items
                items_box = add_text_box(slide, "", RX + Inches(0.25), cur_y + Inches(0.35),
                                         RW - Inches(0.5), card_h - Inches(0.4),
                                         font_size=11, color=C_LIGHT_GRAY)
                itf = items_box.text_frame
                itf.word_wrap = True
                itf.paragraphs[0].text = ""
                for k, item_text in enumerate(sec["items"]):
                    bullet_text = item_text if any(item_text.startswith(e) for e in
                        ["🎨","⛲","🏔","🧶","👃","🕌","🏫","👑","🛒","🐪","🌅","🌌",
                         "🥁","🎞","⚔","🐉","🌙","🌿","🏛","🛍","🧴","🔮","👟",
                         "🥘","🫖","🧀","🫓","🥧","🍯","📸"]) else f"▸ {item_text}"
                    if k == 0:
                        itf.paragraphs[0].text = bullet_text
                        itf.paragraphs[0].font.size = Pt(11)
                        itf.paragraphs[0].font.color.rgb = C_LIGHT_GRAY
                        itf.paragraphs[0].font.name = "Yu Gothic UI"
                        itf.paragraphs[0].space_before = Pt(0)
                    else:
                        add_paragraph(itf, bullet_text, font_size=11,
                                      color=C_LIGHT_GRAY, space_before=Pt(2))

                cur_y += card_h + card_gap

    # ============================================================
    # SLIDE 12: モロッコグルメ（メイン料理）
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_ACCENT2)
    add_text_box(slide, "🍽️ 食べておきたい！モロッコおすすめグルメ", Inches(0.6), Inches(0.15),
                 Inches(10), Inches(0.8), font_size=32, color=C_WHITE, bold=True)

    foods = [
        ("🥘", "タジン鍋（Tajine）", "モロッコ代表の煮込み料理。とんがり帽子型の陶器蓋で蒸し煮に。チキン＆レモン、ラム＆プルーンが定番。40〜80DH。", C_RED),
        ("🍚", "クスクス（Couscous）", "世界最小のパスタ。蒸し上げた粒々に野菜やラム肉のスープをかけて。金曜日に食べるのが伝統。", C_ORANGE),
        ("🥧", "パスティラ（Pastilla）", "フェズ発祥。薄いパイ生地にハト肉・アーモンド・シナモン・砂糖を重ね焼き。甘じょっぱい驚きの味。", C_YELLOW),
        ("🍖", "メシュイ（Mechoui）", "丸ごと一頭の羊をじっくりロースト。外カリッ中ほろほろ。クミンと塩でいただくのがモロッコ流。", C_GREEN),
        ("🍢", "ケバブ（Brochettes）", "ラム・鶏・牛肉のスパイシー串焼き。フナ広場の屋台で10〜30DH。焼きたてアツアツを。", C_BLUE),
        ("🥣", "ハリラ（Harira）", "トマトベースのスパイシースープ。ひよこ豆・レンズ豆・パスタ入り。朝食や軽食に最適。3〜10DH。", C_PURPLE),
    ]

    for i, (emoji, name, desc, color) in enumerate(foods):
        col = i % 3
        row = i // 3
        x = Inches(0.4) + col * Inches(4.2)
        y = Inches(1.4) + row * Inches(3.0)

        card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(3.9), Inches(2.7),
                         fill_color=RGBColor(0x1F, 0x2B, 0x4D))
        card.line.fill.background()

        # Emoji + color bar
        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, Inches(3.9), Inches(0.06), fill_color=color)
        add_text_box(slide, emoji, x + Inches(0.2), y + Inches(0.2), Inches(0.8), Inches(0.8),
                     font_size=36, alignment=PP_ALIGN.CENTER)
        add_text_box(slide, name, x + Inches(1.0), y + Inches(0.25), Inches(2.7), Inches(0.45),
                     font_size=17, color=C_ACCENT2, bold=True)
        add_text_box(slide, desc, x + Inches(0.2), y + Inches(0.85), Inches(3.5), Inches(1.7),
                     font_size=13, color=C_LIGHT_GRAY)

    # ============================================================
    # SLIDE 13: グルメ（軽食・飲み物・スイーツ）
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_ACCENT2)
    add_text_box(slide, "🫖 モロッコグルメ｜軽食・ドリンク・スイーツ", Inches(0.6), Inches(0.15),
                 Inches(10), Inches(0.8), font_size=32, color=C_WHITE, bold=True)

    items_left = [
        ("🫖", "ミントティー", "国民的飲み物。中国緑茶＋フレッシュミント＋砂糖。高い位置から注ぐパフォーマンスも見もの。「モロッコのウイスキー」とも。"),
        ("🍊", "フレッシュOJ", "フナ広場で5〜10DHで絞りたて。モロッコのオレンジは糖度が高く濃厚。"),
        ("🥑", "アボカドジュース", "アボカド＋牛乳＋砂糖のスムージー。日本では珍しいが、モロッコでは超人気。"),
    ]
    items_right = [
        ("🥞", "ムセンメン/バグリール", "薄焼きパン＆「千の穴のクレープ」。ハチミツ＆バターで朝食に。屋台で2〜5DH。"),
        ("🍪", "モロカン・クッキー", "アーモンド粉、ローズウォーター、シナモンで作る伝統焼き菓子。ミントティーのお供に。"),
        ("🍩", "シェバキーヤ", "ゴマとハチミツの花型揚げ菓子。ラマダン中の定番だが通年購入可。カリカリ食感。"),
    ]

    # Left: Drinks
    add_text_box(slide, "☕ ドリンク", Inches(0.6), Inches(1.3), Inches(5.5), Inches(0.4),
                 font_size=20, color=C_GREEN, bold=True)
    for i, (emoji, name, desc) in enumerate(items_left):
        y = Inches(1.85) + i * Inches(1.65)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), y, Inches(5.8), Inches(1.45),
                  fill_color=RGBColor(0x1F, 0x2B, 0x4D))
        add_text_box(slide, emoji, Inches(0.8), y + Inches(0.15), Inches(0.7), Inches(0.7),
                     font_size=30, alignment=PP_ALIGN.CENTER)
        add_text_box(slide, name, Inches(1.5), y + Inches(0.1), Inches(4.5), Inches(0.35),
                     font_size=16, color=C_ACCENT2, bold=True)
        add_text_box(slide, desc, Inches(1.5), y + Inches(0.5), Inches(4.7), Inches(0.85),
                     font_size=12, color=C_LIGHT_GRAY)

    # Right: Sweets & Snacks
    add_text_box(slide, "🍰 軽食 & スイーツ", Inches(6.8), Inches(1.3), Inches(5.5), Inches(0.4),
                 font_size=20, color=C_YELLOW, bold=True)
    for i, (emoji, name, desc) in enumerate(items_right):
        y = Inches(1.85) + i * Inches(1.65)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), y, Inches(5.8), Inches(1.45),
                  fill_color=RGBColor(0x1F, 0x2B, 0x4D))
        add_text_box(slide, emoji, Inches(7.0), y + Inches(0.15), Inches(0.7), Inches(0.7),
                     font_size=30, alignment=PP_ALIGN.CENTER)
        add_text_box(slide, name, Inches(7.7), y + Inches(0.1), Inches(4.5), Inches(0.35),
                     font_size=16, color=C_ACCENT2, bold=True)
        add_text_box(slide, desc, Inches(7.7), y + Inches(0.5), Inches(4.7), Inches(0.85),
                     font_size=12, color=C_LIGHT_GRAY)

    # Budget box
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(6.6), Inches(12.1), Inches(0.7),
              fill_color=RGBColor(0x2D, 0x15, 0x1E))
    add_text_box(slide, "💡 7日間の食費目安: ローカル食堂中心 → 約7,500〜15,000円 ／ 中級レストラン中心 → 約22,500〜37,500円（1人あたり）",
                 Inches(0.8), Inches(6.65), Inches(11.7), Inches(0.6),
                 font_size=14, color=C_ACCENT2)

    # ============================================================
    # SLIDE 14: 料金・持ち物・注意事項
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_ACCENT)
    add_text_box(slide, "📋 料金・注意事項まとめ", Inches(0.6), Inches(0.15), Inches(10), Inches(0.8),
                 font_size=32, color=C_WHITE, bold=True)

    # 含まれるもの
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.4), Inches(1.3), Inches(4.0), Inches(3.5),
              fill_color=RGBColor(0x13, 0x2D, 0x1D))
    add_text_box(slide, "✅ 料金に含まれるもの", Inches(0.6), Inches(1.4), Inches(3.6), Inches(0.4),
                 font_size=16, color=C_GREEN, bold=True)
    incl = ["チャーター費（交通費）", "宿泊費（6泊）", "朝食", "ミネラルウォーター",
            "英語ドライバー", "ラクダトレッキング", "空港往復送迎"]
    incl_box = add_text_box(slide, "", Inches(0.6), Inches(1.9), Inches(3.6), Inches(2.8), font_size=13)
    tf = incl_box.text_frame
    tf.paragraphs[0].text = ""
    for j, item in enumerate(incl):
        if j == 0:
            tf.paragraphs[0].text = f"• {item}"
            tf.paragraphs[0].font.size = Pt(13)
            tf.paragraphs[0].font.color.rgb = C_TEXT
            tf.paragraphs[0].font.name = "Yu Gothic UI"
        else:
            add_paragraph(tf, f"• {item}", font_size=13, color=C_TEXT, space_before=Pt(4))

    # 含まれないもの
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.7), Inches(1.3), Inches(4.0), Inches(3.5),
              fill_color=RGBColor(0x2D, 0x15, 0x1E))
    add_text_box(slide, "❌ 含まれないもの", Inches(4.9), Inches(1.4), Inches(3.6), Inches(0.4),
                 font_size=16, color=C_ACCENT, bold=True)
    excl = ["昼食（全日程）", "夕食（シャウエン・フェズ・マラケシュ）",
            "飲み物代", "観光施設入場料", "オプション料金", "海外旅行保険", "チップ"]
    excl_box = add_text_box(slide, "", Inches(4.9), Inches(1.9), Inches(3.6), Inches(2.8), font_size=13)
    tf = excl_box.text_frame
    tf.paragraphs[0].text = ""
    for j, item in enumerate(excl):
        if j == 0:
            tf.paragraphs[0].text = f"• {item}"
            tf.paragraphs[0].font.size = Pt(13)
            tf.paragraphs[0].font.color.rgb = C_TEXT
            tf.paragraphs[0].font.name = "Yu Gothic UI"
        else:
            add_paragraph(tf, f"• {item}", font_size=13, color=C_TEXT, space_before=Pt(4))

    # 注意事項
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.0), Inches(1.3), Inches(3.9), Inches(3.5),
              fill_color=RGBColor(0x1F, 0x2B, 0x4D))
    add_text_box(slide, "⚠ 重要な注意", Inches(9.2), Inches(1.4), Inches(3.5), Inches(0.4),
                 font_size=16, color=C_YELLOW, bold=True)
    notes_items = [
        "15時以降の到着→行程変更",
        "最終日AM11時発→早朝4:30出発",
        "ラマダン(2/17〜3/19): 注意",
        "客引き対策→ガイド推奨",
        "申込: 7名以下",
    ]
    notes_box = add_text_box(slide, "", Inches(9.2), Inches(1.9), Inches(3.5), Inches(2.8), font_size=13)
    tf = notes_box.text_frame
    tf.paragraphs[0].text = ""
    for j, item in enumerate(notes_items):
        if j == 0:
            tf.paragraphs[0].text = f"⚡ {item}"
            tf.paragraphs[0].font.size = Pt(13)
            tf.paragraphs[0].font.color.rgb = C_TEXT
            tf.paragraphs[0].font.name = "Yu Gothic UI"
        else:
            add_paragraph(tf, f"⚡ {item}", font_size=13, color=C_TEXT, space_before=Pt(6))

    # オプション料金
    add_text_box(slide, "💰 主なオプション料金", Inches(0.6), Inches(5.1), Inches(12), Inches(0.4),
                 font_size=18, color=C_ACCENT2, bold=True)
    add_deco_bar(slide, Inches(0.6), Inches(5.5), Inches(12.1), C_ACCENT2)

    options = [
        ("🏕️ テント泊変更", "+50EUR/人"),
        ("🗣️ 日本語ガイド全行程", "+1,260EUR"),
        ("🗣️ 英語ガイド全行程", "+735EUR"),
        ("🗣️ 日本語ガイド半日", "+120EUR"),
        ("🗣️ 英語ガイド半日", "+100EUR"),
        ("🛏️ 1人部屋追加", "+240EUR"),
        ("🧖 ハマム体験", "60US$〜"),
        ("🏍️ 砂漠バギー", "60US$〜"),
    ]

    for i, (opt, price) in enumerate(options):
        col = i % 4
        row = i // 4
        x = Inches(0.4) + col * Inches(3.15)
        y = Inches(5.7) + row * Inches(0.75)
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(3.0), Inches(0.6),
                  fill_color=RGBColor(0x1F, 0x2B, 0x4D))
        add_text_box(slide, opt, x + Inches(0.1), y + Pt(2), Inches(1.9), Inches(0.55),
                     font_size=12, color=C_TEXT)
        add_text_box(slide, price, x + Inches(2.0), y + Pt(2), Inches(0.9), Inches(0.55),
                     font_size=12, color=C_ACCENT2, bold=True, alignment=PP_ALIGN.RIGHT)

    # ============================================================
    # SLIDE 15: 持ち物チェックリスト
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_BLUE)
    add_text_box(slide, "🧳 持ち物チェックリスト", Inches(0.6), Inches(0.15), Inches(10), Inches(0.8),
                 font_size=32, color=C_WHITE, bold=True)

    packing_categories = [
        {
            "icon": "👕",
            "title": "服装・ウェア",
            "color": C_BLUE,
            "items": [
                "□ 長袖シャツ・薄手カーディガン（日焼け & モスク対策）",
                "□ フリース or 薄手ダウン（砂漠の夜は10℃台に急降下）",
                "□ 歩きやすいスニーカー（メディナの石畳 & 砂漠用）",
                "□ サンダル（ホテル内 & ハマム用）",
                "□ ストール / スカーフ（砂嵐対策 & 寺院訪問のマナー）",
                "□ 帽子 & サングラス（砂漠の日差しは強烈）",
            ],
        },
        {
            "icon": "💊",
            "title": "健康・衛生",
            "color": C_GREEN,
            "items": [
                "□ 常備薬・酔い止め（山道のカーブが多い）",
                "□ 整腸剤・下痢止め（水や食の変化に備えて）",
                "□ 日焼け止め SPF50+（標高が高く紫外線が強い）",
                "□ 保湿クリーム & リップ（砂漠は極度に乾燥）",
                "□ ウェットティッシュ & 携帯トイレットペーパー",
                "□ 虫除け（オアシス周辺に蚊がいる場合あり）",
            ],
        },
        {
            "icon": "📱",
            "title": "ガジェット・貴重品",
            "color": C_ACCENT2,
            "items": [
                "□ パスポート（残存6ヶ月以上）& コピー",
                "□ 海外旅行保険の書類 / アプリ",
                "□ 現金 ユーロ & 少額ディルハム（チップ用）",
                "□ スマホ防塵ケース（砂漠の砂は大敵）",
                "□ モバイルバッテリー（砂漠テント泊は充電不可）",
                "□ C / SE タイプ変換プラグ（モロッコはC / E型）",
            ],
        },
        {
            "icon": "🎒",
            "title": "便利グッズ",
            "color": C_PURPLE,
            "items": [
                "□ ジッパー付きビニール袋（砂がカメラ・荷物に入る対策）",
                "□ 小さめリュック（メディナ散策用、前抱え推奨）",
                "□ アイマスク & 耳栓（街の朝のアザーン対策）",
                "□ 折りたたみエコバッグ（スーク買い物用）",
                "□ ポケットWi-Fi or eSIM（現地eSIMも空港で購入可）",
                "□ ミニ懐中電灯（砂漠テント泊・メディナの暗い路地に）",
            ],
        },
    ]

    col_w = Inches(6.1)
    for i, cat in enumerate(packing_categories):
        col = i % 2
        row = i // 2
        x = Inches(0.4) + col * Inches(6.4)
        y = Inches(1.3) + row * Inches(3.05)
        card_h = Inches(2.85)

        # Card
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, col_w, card_h,
                  fill_color=RGBColor(0x1A, 0x25, 0x44))
        # Left accent strip
        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, Inches(0.06), card_h, fill_color=cat["color"])

        # Heading
        add_text_box(slide, f"{cat['icon']}  {cat['title']}", x + Inches(0.2), y + Inches(0.08),
                     col_w - Inches(0.4), Inches(0.35),
                     font_size=17, color=cat["color"], bold=True)

        # Items
        item_box = add_text_box(slide, "", x + Inches(0.25), y + Inches(0.45),
                                col_w - Inches(0.5), card_h - Inches(0.55),
                                font_size=12, color=C_LIGHT_GRAY)
        itf = item_box.text_frame
        itf.word_wrap = True
        itf.paragraphs[0].text = ""
        for k, item_text in enumerate(cat["items"]):
            if k == 0:
                itf.paragraphs[0].text = item_text
                itf.paragraphs[0].font.size = Pt(12)
                itf.paragraphs[0].font.color.rgb = C_LIGHT_GRAY
                itf.paragraphs[0].font.name = "Yu Gothic UI"
                itf.paragraphs[0].space_before = Pt(0)
            else:
                add_paragraph(itf, item_text, font_size=12, color=C_LIGHT_GRAY, space_before=Pt(3))

    # ============================================================
    # SLIDE 16: 旅の注意事項 & マナー
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_RED)
    add_text_box(slide, "⚠️ 旅の注意事項 & 知っておきたいマナー", Inches(0.6), Inches(0.15),
                 Inches(11), Inches(0.8), font_size=32, color=C_WHITE, bold=True)

    caution_sections = [
        {
            "icon": "🛡️",
            "title": "安全 & 防犯",
            "color": C_RED,
            "items": [
                "▸ メディナでは小さめリュックを前抱えに。スリ・ひったくりに注意",
                "▸ フェズ・マラケシュの迷路は公認ガイド必須。偽ガイドに注意（公認は身分証携帯）",
                "▸ 夜間の一人歩きは避ける。特にメディナの裏路地は暗く複雑",
                "▸ タクシーは乗車前に料金交渉する or メーターを確認。ぼったくり対策",
                "▸ 「案内してあげる」と声をかけてくる人 → 後でチップを要求されるパターン",
            ],
        },
        {
            "icon": "🕌",
            "title": "宗教・文化マナー",
            "color": C_ACCENT2,
            "items": [
                "▸ モスクの内部はムスリム以外立入禁止（ハッサン2世モスクのみ例外）",
                "▸ 肩・膝を覆う服装が基本マナー。特に地方都市では露出控えめに",
                "▸ 写真を撮る前に必ず許可を。特に女性・子ども・軍事施設は厳禁",
                "▸ 左手は不浄の手。握手・物の受け渡しは右手で",
                "▸ ラマダン期間中（2/17〜3/19頃）は日中の飲食が制限される場合あり",
            ],
        },
        {
            "icon": "💰",
            "title": "お金 & 買い物のコツ",
            "color": C_GREEN,
            "items": [
                "▸ チップ文化: レストラン 10%、ホテル荷物 10DH、ガイド 50〜100DH/日",
                "▸ スークの値段交渉: 最初の提示額の1/3〜1/2から交渉スタート",
                "▸ 「見るだけ」と伝えても粘られる → 笑顔で断固「ラー・シュクラン（No thanks）」",
                "▸ クレカ利用はリヤド・高級店のみ。現金（小額DH）を多めに持つ",
                "▸ 両替は空港より市内の両替所がレートがいい（要比較）",
            ],
        },
        {
            "icon": "🚗",
            "title": "移動 & 体調管理",
            "color": C_BLUE,
            "items": [
                "▸ 7日間の総移動時間は約34時間。山道カーブが多いので酔い止め必須",
                "▸ 水道水は飲めない。必ずボトルウォーターを（ホテル提供あり）",
                "▸ 砂漠は昼夜の寒暖差30℃以上。重ね着で対応を",
                "▸ トイレ事情: 移動中は限られる。有料（1〜2DH）が多いので小銭を常備",
                "▸ SIMカード: 空港の Maroc Telecom / Orange で購入可（約150DH/10GB）",
            ],
        },
    ]

    for i, sec in enumerate(caution_sections):
        col = i % 2
        row = i // 2
        x = Inches(0.4) + col * Inches(6.4)
        y = Inches(1.3) + row * Inches(3.05)
        card_h = Inches(2.85)

        # Card
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, col_w, card_h,
                  fill_color=RGBColor(0x1A, 0x25, 0x44))
        # Left accent strip
        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, Inches(0.06), card_h, fill_color=sec["color"])

        # Heading
        add_text_box(slide, f"{sec['icon']}  {sec['title']}", x + Inches(0.2), y + Inches(0.08),
                     col_w - Inches(0.4), Inches(0.35),
                     font_size=17, color=sec["color"], bold=True)

        # Items
        item_box = add_text_box(slide, "", x + Inches(0.25), y + Inches(0.45),
                                col_w - Inches(0.5), card_h - Inches(0.55),
                                font_size=12, color=C_LIGHT_GRAY)
        itf = item_box.text_frame
        itf.word_wrap = True
        itf.paragraphs[0].text = ""
        for k, item_text in enumerate(sec["items"]):
            if k == 0:
                itf.paragraphs[0].text = item_text
                itf.paragraphs[0].font.size = Pt(12)
                itf.paragraphs[0].font.color.rgb = C_LIGHT_GRAY
                itf.paragraphs[0].font.name = "Yu Gothic UI"
                itf.paragraphs[0].space_before = Pt(0)
            else:
                add_paragraph(itf, item_text, font_size=12, color=C_LIGHT_GRAY, space_before=Pt(3))

    # ============================================================
    # SLIDE 17: 便利フレーズ集
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(1.1), fill_color=C_PURPLE)
    add_text_box(slide, "🗣️ 覚えておくと便利！ モロッコ旅フレーズ集", Inches(0.6), Inches(0.15),
                 Inches(11), Inches(0.8), font_size=32, color=C_WHITE, bold=True)

    phrases_data = [
        {
            "heading": "🤝 基本のあいさつ",
            "color": C_ACCENT2,
            "phrases": [
                ("アッサラーム・アレイクム", "こんにちは（平和がありますように）", "最重要！どこでも使える万能あいさつ"),
                ("シュクラン", "ありがとう", "感謝は万国共通。笑顔で伝えよう"),
                ("ラー・シュクラン", "いいえ、結構です", "客引き・しつこいセールスに。笑顔で断固と"),
                ("インシャーアッラー", "神の思し召しのままに", "「そうなるといいね」くらいのニュアンス"),
            ],
        },
        {
            "heading": "🛍️ 買い物で使える",
            "color": C_GREEN,
            "phrases": [
                ("ビシュハール？", "いくらですか？", "交渉のスタートはこれ"),
                ("ガーリ ベッゼフ！", "高すぎる！", "値切り交渉の必須フレーズ"),
                ("ワッヘド ミントティー, アーファク", "ミントティーください", "カフェで即使える"),
                ("ムザイアン！", "素晴らしい！/ きれい！", "褒め言葉。店でもレストランでも"),
            ],
        },
        {
            "heading": "🆘 困ったときに",
            "color": C_RED,
            "phrases": [
                ("ウェイン ○○？", "○○はどこですか？", "トイレ→ toilette, ホテル→ hotel"),
                ("サアドニー！", "助けて！", "緊急時に（使わずに済むのが一番）"),
                ("アナ ターイフ / ターイファ", "私は旅行者です（男/女）", "道を聞くときなどに"),
                ("ベスラーマ", "さようなら", "別れ際に。笑顔で手を振りながら"),
            ],
        },
    ]

    for i, group in enumerate(phrases_data):
        y_base = Inches(1.3) + i * Inches(2.0)

        # Section heading
        add_text_box(slide, group["heading"], Inches(0.6), y_base, Inches(12), Inches(0.35),
                     font_size=18, color=group["color"], bold=True)
        add_deco_bar(slide, Inches(0.6), y_base + Inches(0.35), Inches(12.1), group["color"])

        for j, (arabic, meaning, note) in enumerate(group["phrases"]):
            x = Inches(0.4) + j * Inches(3.15)
            card_y = y_base + Inches(0.5)

            add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, card_y, Inches(3.0), Inches(1.3),
                      fill_color=RGBColor(0x1A, 0x25, 0x44))

            # Arabic phrase (big, accent color)
            add_text_box(slide, arabic, x + Inches(0.12), card_y + Inches(0.06),
                         Inches(2.75), Inches(0.35),
                         font_size=15, color=group["color"], bold=True)
            # Meaning
            add_text_box(slide, f"＝ {meaning}", x + Inches(0.12), card_y + Inches(0.38),
                         Inches(2.75), Inches(0.3),
                         font_size=13, color=C_WHITE)
            # Note
            add_text_box(slide, note, x + Inches(0.12), card_y + Inches(0.68),
                         Inches(2.75), Inches(0.55),
                         font_size=10, color=C_LIGHT_GRAY)

    # ============================================================
    # SLIDE 18: END
    # ============================================================
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG_DARK)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), W, Inches(0.15), fill_color=C_ACCENT)
    add_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), H - Inches(0.15), W, Inches(0.15), fill_color=C_ACCENT)

    add_text_box(slide, "🇲🇦", Inches(0), Inches(1.8), W, Inches(1.2),
                 font_size=72, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, "モロッコで最高の思い出を！", Inches(0), Inches(3.0), W, Inches(1),
                 font_size=36, color=C_WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, "良い旅を！ 🐪✨ Bon Voyage!", Inches(0), Inches(4.0), W, Inches(0.6),
                 font_size=22, color=C_ACCENT2, alignment=PP_ALIGN.CENTER)

    # Footer icons
    end_icons = "🕌  🏜️  🔵  🏰  🐪  🫖  🌹  🎬  ✨"
    add_text_box(slide, end_icons, Inches(0), Inches(5.2), W, Inches(0.8),
                 font_size=32, alignment=PP_ALIGN.CENTER, color=C_LIGHT_GRAY)

    add_text_box(slide, "出典: Veltra (https://www.veltra.com/jp/africa/morocco/a/161874)",
                 Inches(0), Inches(6.5), W, Inches(0.4),
                 font_size=11, color=C_LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

    # === 保存 ===
    output_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "docs")
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, "morocco-tour-presentation.pptx")
    prs.save(output_path)
    print(f"✅ PowerPoint saved: {output_path}")
    return output_path


if __name__ == "__main__":
    create_pptx()
