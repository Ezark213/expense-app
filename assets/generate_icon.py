# -*- coding: utf-8 -*-
"""
アプリアイコン生成スクリプト
経費計上アプリ用のアイコンを生成
"""

from PIL import Image, ImageDraw, ImageFont
import os

def create_expense_icon(size=256):
    """経費アプリのアイコンを生成"""
    # 背景色（プライマリカラー - インディゴ）
    bg_color = (79, 70, 229)  # #4F46E5

    # アクセントカラー
    accent_color = (16, 185, 129)  # #10B981 (緑)
    white = (255, 255, 255)
    light_bg = (99, 102, 241)  # 明るいインディゴ

    # 画像作成
    img = Image.new('RGBA', (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # 角丸四角形の背景
    margin = int(size * 0.08)
    radius = int(size * 0.18)

    # 角丸四角形を描画
    draw.rounded_rectangle(
        [margin, margin, size - margin, size - margin],
        radius=radius,
        fill=bg_color
    )

    # 円形のアクセント（右上）
    circle_size = int(size * 0.25)
    circle_x = size - margin - circle_size - int(size * 0.08)
    circle_y = margin + int(size * 0.08)
    draw.ellipse(
        [circle_x, circle_y, circle_x + circle_size, circle_y + circle_size],
        fill=accent_color
    )

    # 円の中に「¥」マーク
    try:
        # Windowsのフォントを使用
        font_size = int(circle_size * 0.6)
        font = ImageFont.truetype("C:/Windows/Fonts/msgothic.ttc", font_size)
    except:
        font = ImageFont.load_default()

    yen_text = "¥"
    bbox = draw.textbbox((0, 0), yen_text, font=font)
    text_width = bbox[2] - bbox[0]
    text_height = bbox[3] - bbox[1]
    text_x = circle_x + (circle_size - text_width) // 2
    text_y = circle_y + (circle_size - text_height) // 2 - int(size * 0.02)
    draw.text((text_x, text_y), yen_text, fill=white, font=font)

    # レシート/ドキュメントのアイコン（左側）
    doc_left = margin + int(size * 0.12)
    doc_top = margin + int(size * 0.20)
    doc_width = int(size * 0.45)
    doc_height = int(size * 0.55)
    doc_right = doc_left + doc_width
    doc_bottom = doc_top + doc_height

    # ドキュメント本体
    draw.rounded_rectangle(
        [doc_left, doc_top, doc_right, doc_bottom],
        radius=int(size * 0.03),
        fill=white
    )

    # ドキュメント内の線（テキスト行を表現）
    line_color = (200, 200, 220)
    line_margin = int(size * 0.06)
    line_height = int(size * 0.025)
    line_spacing = int(size * 0.055)

    for i in range(5):
        line_y = doc_top + line_margin + int(size * 0.05) + i * line_spacing
        line_width = doc_width - line_margin * 2
        if i == 4:  # 最後の行は短く（合計欄風）
            line_width = int(line_width * 0.5)
        draw.rounded_rectangle(
            [doc_left + line_margin, line_y,
             doc_left + line_margin + line_width, line_y + line_height],
            radius=2,
            fill=line_color if i < 4 else accent_color
        )

    return img


def create_ico_file(output_path):
    """ICOファイルを生成（複数サイズ）"""
    sizes = [16, 32, 48, 64, 128, 256]
    images = []

    for size in sizes:
        img = create_expense_icon(size)
        images.append(img)

    # 最大サイズの画像をベースにICOを保存
    images[-1].save(
        output_path,
        format='ICO',
        sizes=[(s, s) for s in sizes]
    )
    print(f"ICOファイル生成完了: {output_path}")


def main():
    # 出力ディレクトリ
    output_dir = os.path.dirname(os.path.abspath(__file__))

    # PNGアイコン生成（256x256）
    png_path = os.path.join(output_dir, "icon.png")
    icon = create_expense_icon(256)
    icon.save(png_path, "PNG")
    print(f"PNGアイコン生成完了: {png_path}")

    # ICOファイル生成
    ico_path = os.path.join(output_dir, "icon.ico")
    create_ico_file(ico_path)

    # 小さいサイズのPNGも生成（タスクバー用）
    for size in [32, 64, 128]:
        small_png_path = os.path.join(output_dir, f"icon_{size}.png")
        small_icon = create_expense_icon(size)
        small_icon.save(small_png_path, "PNG")
        print(f"PNG ({size}x{size}) 生成完了: {small_png_path}")


if __name__ == "__main__":
    main()
    print("\nアイコン生成が完了しました！")
