from PIL import Image, ImageDraw, ImageFont


def load_font(size, bold=False):
    candidates = []
    if bold:
        candidates = ["segoeuib.ttf", "arialbd.ttf", "Tahoma Bold.ttf"]
    else:
        candidates = ["segoeui.ttf", "arial.ttf", "tahoma.ttf"]
    for name in candidates:
        try:
            return ImageFont.truetype(name, size)
        except Exception:
            pass
    return ImageFont.load_default()


def rounded(draw, box, radius, fill, outline=None, width=1):
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def main():
    w, h = 1440, 3000
    img = Image.new("RGB", (w, h), "#f6f8fa")
    draw = ImageDraw.Draw(img)

    font_title = load_font(52, bold=True)
    font_h = load_font(34, bold=True)
    font_p = load_font(24)
    font_small = load_font(21)
    font_btn = load_font(24, bold=True)

    x0, x1 = 60, w - 60
    y = 40

    rounded(draw, (x0, y, x1, y + 95), 18, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 28, y + 23), "แอปแทนคำออฟไลน์", fill="#1f2328", font=font_title)
    y += 120

    def draw_section(title, bg):
        nonlocal y
        sec_top = y
        sec_h = 620
        rounded(draw, (x0, sec_top, x1, sec_top + sec_h), 18, bg, "#d0d7de", 2)
        draw.text((x0 + 20, sec_top + 18), title, fill="#1f2328", font=font_h)
        y += sec_h + 18
        return sec_top, sec_h

    # Section 1
    s1_top, _ = draw_section("Section 1: ต้นฉบับ + แทนคำจาก vocab.json", "#e8f5e9")
    rounded(draw, (x0 + 20, s1_top + 78, x1 - 20, s1_top + 258), 12, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 34, s1_top + 98), "วางต้นฉบับ", fill="#6b7280", font=font_p)
    rounded(draw, (x0 + 20, s1_top + 278, x0 + 300, s1_top + 348), 12, "#0b57d0")
    draw.text((x0 + 90, s1_top + 297), "ประมวลผล", fill="white", font=font_btn)
    rounded(draw, (x0 + 320, s1_top + 278, x0 + 690, s1_top + 348), 12, "#2e7d32")
    draw.text((x0 + 365, s1_top + 297), "คัดลอกผลลัพธ์", fill="white", font=font_btn)
    rounded(draw, (x0 + 20, s1_top + 368, x1 - 20, s1_top + 548), 12, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 34, s1_top + 388), "ผลลัพธ์ที่คงบรรทัดต้นฉบับ", fill="#6b7280", font=font_p)

    # Section 2
    s2_top, _ = draw_section("Section 2: แทนคำจาก แทนคำ.json + คัดคำศัพท์", "#fff8e1")
    rounded(draw, (x0 + 20, s2_top + 78, x1 - 20, s2_top + 218), 12, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 34, s2_top + 98), "วางเนื้อหาภาษาไทย", fill="#6b7280", font=font_p)
    rounded(draw, (x0 + 20, s2_top + 238, x0 + 300, s2_top + 308), 12, "#0b57d0")
    draw.text((x0 + 90, s2_top + 257), "ประมวลผล", fill="white", font=font_btn)
    rounded(draw, (x0 + 320, s2_top + 238, x0 + 690, s2_top + 308), 12, "#2e7d32")
    draw.text((x0 + 365, s2_top + 257), "คัดลอกผลลัพธ์", fill="white", font=font_btn)
    rounded(draw, (x0 + 20, s2_top + 326, x1 - 20, s2_top + 436), 12, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 34, s2_top + 346), "ผลหลังแทนคำ", fill="#6b7280", font=font_p)
    rounded(draw, (x0 + 20, s2_top + 454, x1 - 20, s2_top + 578), 12, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 34, s2_top + 474), "รายงาน: ไม่มีการแทนคำ", fill="#374151", font=font_small)
    draw.text((x0 + 34, s2_top + 505), "คำศัพท์ที่แยกจาก Section 2", fill="#374151", font=font_small)

    # Section 3
    s3_top, _ = draw_section("Section 3: ตรวจ/แทนไทยเป็นจีน + ไฮไลท์", "#e3f2fd")
    rounded(draw, (x0 + 20, s3_top + 78, x1 - 20, s3_top + 388), 12, "#ffffff", "#d0d7de", 2)
    draw.line((x0 + 20, s3_top + 130, x1 - 20, s3_top + 130), fill="#d0d7de", width=2)
    draw.text((x0 + 34, s3_top + 92), "A", fill="#111827", font=font_small)
    draw.text((x0 + 240, s3_top + 92), "B", fill="#111827", font=font_small)
    draw.text((x0 + 460, s3_top + 92), "C (พินอิน)", fill="#111827", font=font_small)
    draw.text((x0 + 34, s3_top + 150), "葉真", fill="#111827", font=font_small)
    draw.text((x0 + 240, s3_top + 150), "เย่เจิน", fill="#111827", font=font_small)
    draw.text((x0 + 460, s3_top + 150), "yè zhēn", fill="#111827", font=font_small)
    rounded(draw, (x0 + 20, s3_top + 408, x0 + 390, s3_top + 478), 12, "#6a1b9a")
    draw.text((x0 + 48, s3_top + 427), "+ เพิ่มแถวกรอกเอง", fill="white", font=font_btn)
    rounded(draw, (x0 + 410, s3_top + 408, x0 + 840, s3_top + 478), 12, "#0b57d0")
    draw.text((x0 + 452, s3_top + 427), "ประมวลผล Section 3", fill="white", font=font_btn)
    rounded(draw, (x0 + 20, s3_top + 496, x1 - 20, s3_top + 572), 12, "#d9ead3", "#a6cfa8", 2)
    draw.text((x0 + 34, s3_top + 520), "สถานะ: ตรงต้นฉบับ", fill="#1f2328", font=font_small)

    # Section 4 (shorter)
    sec_h = 420
    s4_top = y
    rounded(draw, (x0, s4_top, x1, s4_top + sec_h), 18, "#fce4ec", "#d0d7de", 2)
    draw.text((x0 + 20, s4_top + 18), "Section 4: บันทึก vocab.json (เก็บเฉพาะ A/B)", fill="#1f2328", font=font_h)
    rounded(draw, (x0 + 20, s4_top + 78, x1 - 20, s4_top + 248), 12, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 34, s4_top + 98), "ตารางก่อนบันทึก (A/B/C)", fill="#374151", font=font_small)
    rounded(draw, (x0 + 20, s4_top + 268, x0 + 420, s4_top + 338), 12, "#c62828")
    draw.text((x0 + 72, s4_top + 287), "บันทึกลง vocab.json", fill="white", font=font_btn)
    rounded(draw, (x0 + 440, s4_top + 268, x1 - 20, s4_top + 338), 12, "#ffffff", "#d0d7de", 2)
    draw.text((x0 + 458, s4_top + 287), "เพิ่มใหม่: 12 | ซ้ำ: 1 | ขัดแย้ง: 0", fill="#1f2328", font=font_small)

    out_path = "ui_preview_apk_like.png"
    img.save(out_path, "PNG")
    print(out_path)


if __name__ == "__main__":
    main()
