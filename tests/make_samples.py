"""Generate local PDF fixtures used to test PDF2Word."""
from __future__ import annotations

import os
from pathlib import Path

import fitz

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "samples"
OUT.mkdir(parents=True, exist_ok=True)

FONT_CANDIDATES = [
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\simsun.ttc",
]


def pick_font() -> str | None:
    for candidate in FONT_CANDIDATES:
        if os.path.exists(candidate):
            return candidate
    return None


def make_text_pdf(path: Path) -> None:
    font = pick_font()
    pdf = fitz.open()

    # Page 1: Chinese report with heading, paragraphs, bullets
    page = pdf.new_page(width=595, height=842)
    if font:
        page.insert_font(fontname="cjk", fontfile=font)
    font_kwargs = {"fontname": "cjk"} if font else {}

    page.insert_text((60, 78), "2026 年度产品运营总结报告", fontsize=22, **font_kwargs)
    page.insert_text((60, 108), "PDF 转 Word 测试文档 · 中文排版与表格", fontsize=11, color=(0.35, 0.4, 0.48), **font_kwargs)

    lines = [
        "一、工作概述",
        "本年度围绕用户增长、产品体验与交付效率三条主线推进工作，",
        "核心指标均达到年初设定目标，重点项目的按期交付率提升至 96%。",
        "",
        "二、主要成果",
        "1. 新增注册用户 128 万，同比增长 37%；次月留存率提升 8.5 个百分点。",
        "2. 完成 14 个重点版本迭代，平均需求交付周期由 12 天缩短至 7 天。",
        "3. 建立客户反馈闭环机制，问题平均响应时间缩短至 2 小时内。",
        "",
        "三、下一步计划",
        "持续优化核心流程，加强跨部门协作，并进一步扩大自动化工具的覆盖率。",
    ]
    y = 152
    for line in lines:
        if line.startswith(("一、", "二、", "三、")):
            page.insert_text((60, y), line, fontsize=14, **font_kwargs)
            y += 28
        elif line:
            page.insert_text((60, y), line, fontsize=11, **font_kwargs)
            y += 22
        else:
            y += 12

    # Simple table
    top = 500
    left = 60
    widths = [120, 170, 120, 65]
    row_h = 31
    rows = [
        ["指标", "工作内容", "负责人", "完成率"],
        ["用户增长", "渠道投放与老带新活动", "张明", "108%"],
        ["体验优化", "核心链路改版与性能治理", "李华", "100%"],
        ["交付提效", "自动化测试与发布流水线", "王芳", "96%"],
    ]
    for r, row in enumerate(rows):
        x = left
        for c, text in enumerate(row):
            rect = fitz.Rect(x, top + r * row_h, x + widths[c], top + (r + 1) * row_h)
            page.draw_rect(rect, color=(0.6, 0.65, 0.72), width=0.8)
            page.insert_text((x + 7, top + r * row_h + 20), text, fontsize=10.5, **font_kwargs)
            x += widths[c]

    page.insert_text((60, 690), "备注：以上数据为测试样例，仅用于验证 PDF 转 Word 的版面还原效果。",
                     fontsize=9.5, color=(0.45, 0.5, 0.58), **font_kwargs)

    # Page 2: English + mixed content
    page2 = pdf.new_page(width=595, height=842)
    if font:
        page2.insert_font(fontname="cjk", fontfile=font)
    page2.insert_text((60, 78), "Quarterly Highlights", fontsize=22, **font_kwargs)
    page2.insert_text((60, 116), "Product & Operations Review", fontsize=14, **font_kwargs)
    body = [
        "Revenue grew steadily across all regions, with the strongest momentum in",
        "enterprise subscriptions. Customer satisfaction reached 92%, and the support",
        "team reduced first-response time to under two hours.",
        "",
        "Key initiatives for next quarter:",
        "• Improve onboarding completion for new enterprise accounts",
        "• Expand automated reporting to all business units",
        "• Ship accessibility improvements across web and mobile",
    ]
    y = 152
    for line in body:
        page2.insert_text((60, y), line, fontsize=11.5, **font_kwargs)
        y += 24 if line else 12

    # Draw a colored callout box
    page2.draw_rect(fitz.Rect(60, 420, 535, 500), color=(0.15, 0.4, 0.85), fill=(0.92, 0.95, 1.0), width=1)
    page2.insert_text((76, 448), "目标：下季度客户满意度达到 95%", fontsize=13, **font_kwargs)
    page2.insert_text((76, 474), "Target: customer satisfaction at 95% next quarter.", fontsize=10.5, **font_kwargs)

    # Page 3: image-only-ish page with text labels
    page3 = pdf.new_page(width=595, height=842)
    if font:
        page3.insert_font(fontname="cjk", fontfile=font)
    page3.insert_text((60, 78), "三、附件与说明", fontsize=18, **font_kwargs)
    page3.insert_text((60, 120), "本页用于验证多页文档、空行与列表结构的转换效果。", fontsize=11, **font_kwargs)
    for i in range(1, 8):
        page3.insert_text((70, 120 + i * 30), f"第 {i} 条：这是用于验证正文段落连续性的占位内容。", fontsize=11, **font_kwargs)

    pdf.save(path, deflate=True)
    pdf.close()


def make_scanned_pdf(path: Path) -> None:
    """Image-only PDF (no text layer), simulating a scanned document."""
    src = fitz.open()
    page = src.new_page(width=595, height=842)
    page.insert_text((80, 120), "This is an image-only scan fixture.", fontsize=22)
    page.insert_text((80, 160), "There is no text layer in this PDF.", fontsize=14)
    pix = page.get_pixmap(dpi=120)
    src.close()

    out = fitz.open()
    page = out.new_page(width=595, height=842)
    page.insert_image(page.rect, stream=pix.tobytes("png"))
    out.save(path, deflate=True)
    out.close()


def make_sparse_scan_pdf(path: Path) -> None:
    """Image-only page with just a page number: OCR must keep the image."""
    src = fitz.open()
    page = src.new_page(width=595, height=842)
    page.insert_text((290, 800), "1", fontsize=11)
    pix = page.get_pixmap(dpi=110, colorspace=fitz.csRGB, alpha=False)
    src.close()

    out = fitz.open()
    page = out.new_page(width=595, height=842)
    page.insert_image(page.rect, stream=pix.tobytes("png"))
    out.save(path, deflate=True)
    out.close()


def _draw_chinese_contract(pdf: fitz.Document, page_no: int, font: str | None) -> None:
    """Draw a realistic Chinese text page that will later be rasterised."""
    page = pdf.new_page(width=595, height=842)
    if font:
        page.insert_font(fontname="cjk", fontfile=font)
    kw = {"fontname": "cjk"} if font else {}

    if page_no == 1:
        page.insert_text((62, 82), "扫描版合作协议", fontsize=22, **kw)
        page.insert_text((62, 112), "合同编号：XH-2026-018", fontsize=10, color=(0.35, 0.35, 0.35), **kw)
        lines = [
            (152, 14, "甲方：星海科技有限公司"),
            (182, 11, "乙方：明远设计工作室"),
            (224, 14, "第一条 合作内容"),
            (252, 11, "乙方负责品牌视觉设计与年度宣传物料制作，按双方确认的排期交付。"),
            (274, 11, "甲方应提供必要的品牌资料，并在收到初稿后五个工作日内反馈意见。"),
            (318, 14, "第二条 费用与支付"),
            (346, 11, "合同总金额为人民币 86,000 元（捌万陆仟元整），分两期支付。"),
            (368, 11, "首期款于合同签订后支付百分之四十，尾款于全部交付验收后支付。"),
            (412, 14, "第三条 交付与验收"),
            (440, 11, "全部设计文件以 PDF 和源文件格式提交，验收期为七个工作日。"),
            (462, 11, "如存在修改意见，乙方应在三个工作日内完成调整并重新提交。"),
        ]
    else:
        page.insert_text((62, 82), "补充条款与签署页", fontsize=22, **kw)
        lines = [
            (142, 14, "第四条 知识产权"),
            (170, 11, "项目验收并结清尾款后，甲方取得最终交付成果的使用权。"),
            (216, 14, "第五条 保密约定"),
            (244, 11, "双方对合作过程中获知的商业信息负有保密义务，保密期限为三年。"),
            (290, 14, "第六条 其他"),
            (318, 11, "本协议一式两份，双方签字盖章后生效。未尽事宜由双方协商解决。"),
            (392, 12, "甲方（盖章）：星海科技有限公司"),
            (430, 12, "乙方（盖章）：明远设计工作室"),
            (490, 12, "签署日期：2026 年 3 月 18 日"),
        ]
    for y, size, text in lines:
        page.insert_text((62, y), text, fontsize=size, **kw)


def _rasterize_pages(draw_func, count: int, font: str | None) -> list[tuple[float, float, bytes]]:
    tmp = fitz.open()
    for index in range(1, count + 1):
        draw_func(tmp, index, font)
    result = []
    for page in tmp:
        width, height = page.rect.width, page.rect.height
        pix = page.get_pixmap(dpi=150, colorspace=fitz.csRGB, alpha=False)
        result.append((width, height, pix.tobytes("png")))
    tmp.close()
    return result


def make_scanned_cn_pdf(path: Path) -> None:
    """Two-page Chinese image-only PDF: OCR must turn it into editable text."""
    font = pick_font()
    images = _rasterize_pages(_draw_chinese_contract, 2, font)
    out = fitz.open()
    for width, height, png in images:
        page = out.new_page(width=width, height=height)
        page.insert_image(page.rect, stream=png)
    out.save(path, deflate=True)
    out.close()


def make_seal_pdf(path: Path) -> None:
    """Image-only page with a red round seal stamped over the date/body."""
    import math

    font = pick_font()
    src = fitz.open()
    page = src.new_page(width=578, height=824)
    if font:
        page.insert_font(fontname="cjk", fontfile=font)
    kw = {"fontname": "cjk"} if font else {}

    red = (0.78, 0.12, 0.14)
    page.insert_text((132, 92), "安全管理制度", fontsize=23, color=red, **kw)
    page.insert_text((84, 160), "为加强单位安全生产管理，规范日常行为，特制定本制度。", fontsize=12, **kw)
    page.insert_text((84, 200), "一、全体员工应当遵守本制度，落实岗位安全责任。", fontsize=12, **kw)
    page.insert_text((84, 240), "二、各部门定期开展安全检查，及时消除风险隐患。", fontsize=12, **kw)
    body = "五、如未遵守规定而引起火灾或造成其他伤害，由车辆所有人承担全部责任。"
    page.insert_text((84, 610), body, fontsize=12, **kw)
    page.insert_text((390, 705), "2025年6月27日", fontsize=13, **kw)

    cx, cy, radius = 474, 686, 64
    page.draw_circle((cx, cy), radius, color=red, width=2.4)
    page.draw_circle((cx, cy), radius - 9, color=red, width=0.9)
    star = []
    for i in range(10):
        angle = -math.pi / 2 + i * math.pi / 5
        r = radius * 0.28 if i % 2 == 0 else radius * 0.12
        star.append((cx + r * math.cos(angle), cy + r * math.sin(angle)))
    page.draw_polyline(star + [star[0]], color=red, width=1.2)
    page.insert_text((cx - 24, cy - 5), "印章测试", fontsize=10.5, color=red, **kw)
    page.insert_text((cx - 14, cy + 31), "998877", fontsize=7.5, color=red, **kw)

    pix = page.get_pixmap(dpi=160, colorspace=fitz.csRGB, alpha=False)
    png = pix.tobytes("png")
    src.close()

    out = fitz.open()
    page = out.new_page(width=578, height=824)
    page.insert_image(page.rect, stream=png)
    out.save(path, deflate=True)
    out.close()


def make_mixed_pdf(path: Path) -> None:
    """Page 1 is digital text; page 2 is a Chinese scan image."""
    font = pick_font()
    pdf = fitz.open()

    page = pdf.new_page(width=595, height=842)
    if font:
        page.insert_font(fontname="cjk", fontfile=font)
    kw = {"fontname": "cjk"} if font else {}
    page.insert_text((62, 82), "混合文档：电子页 + 扫描页", fontsize=20, **kw)
    page.insert_text((62, 116), "本页包含可直接提取的电子文字，用来验证混合处理流程。", fontsize=11, **kw)
    page.insert_text((62, 144), "电子页的一段说明：系统应当保留原始段落与表格，同时把扫描页识别为可编辑文字。", fontsize=11, **kw)
    table_top = 190
    widths = [130, 190, 120]
    rows = [["项目", "内容", "负责人"], ["第一页", "电子文字提取", "张明"], ["第二页", "扫描文字 OCR", "李华"]]
    for r, row in enumerate(rows):
        x = 62
        for c, text in enumerate(row):
            rect = fitz.Rect(x, table_top + r * 30, x + widths[c], table_top + (r + 1) * 30)
            page.draw_rect(rect, color=(0.6, 0.65, 0.72), width=0.8)
            page.insert_text((x + 6, table_top + r * 30 + 20), text, fontsize=10.5, **kw)
            x += widths[c]

    scan_page = _rasterize_pages(_draw_chinese_contract, 1, font)[0]
    width, height, png = scan_page
    page2 = pdf.new_page(width=width, height=height)
    page2.insert_image(page2.rect, stream=png)
    pdf.save(path, deflate=True)
    pdf.close()


def make_encrypted_pdf(path: Path) -> None:
    font = pick_font()
    pdf = fitz.open()
    page = pdf.new_page(width=595, height=842)
    if font:
        page.insert_font(fontname="cjk", fontfile=font)
    kw = {"fontname": "cjk"} if font else {}
    page.insert_text((60, 100), "加密 PDF 测试文档", fontsize=20, **kw)
    page.insert_text((60, 140), "Password: test1234", fontsize=12, **kw)
    pdf.save(path, encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw="owner-pw", user_pw="test1234")
    pdf.close()


def make_corrupt_pdf(path: Path) -> None:
    path.write_bytes(b"%PDF-1.7\nthis is intentionally corrupted and truncated")


if __name__ == "__main__":
    make_text_pdf(OUT / "sample_report.pdf")
    make_scanned_pdf(OUT / "sample_scanned.pdf")
    make_scanned_cn_pdf(OUT / "sample_scanned_cn.pdf")
    make_mixed_pdf(OUT / "sample_mixed.pdf")
    make_seal_pdf(OUT / "sample_seal.pdf")
    make_sparse_scan_pdf(OUT / "sample_scan_sparse.pdf")
    make_encrypted_pdf(OUT / "sample_encrypted.pdf")
    make_corrupt_pdf(OUT / "sample_corrupt.pdf")
    print(f"Samples written to {OUT}")
    for item in sorted(OUT.glob("*.pdf")):
        print(f"  {item.name}: {item.stat().st_size} bytes")
