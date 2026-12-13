"""Build sample-vatli.docx: a Vietnamese Physics worksheet used to compare the
Word editor's layout in the Tauri build (WebKit) with the Electron build.

    python3 make-sample-docx.py [out.docx]

Needs python-docx. It covers what a real exam sheet leans on: Times New Roman
with Vietnamese diacritics, OMML equations (fractions, roots, sub- and
superscripts, a display equation), a bordered data table, a header and a footer
with page numbers, a manual page break, and enough text to paginate on its own.
The content is written for this test; it is not taken from any real exam.
"""

import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt

M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def r(text, italic=True):
    """One math run; Word italicises variables, not numbers or operators."""
    style = "" if italic else '<m:rPr><m:sty m:val="p"/></m:rPr>'
    font = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
    return f"<m:r>{style}{font}<m:t xml:space=\"preserve\">{text}</m:t></m:r>"


def frac(num, den):
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def sub(base, index):
    return f"<m:sSub><m:e>{base}</m:e><m:sub>{index}</m:sub></m:sSub>"


def sup(base, power):
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{power}</m:sup></m:sSup>"


def sqrt(body):
    return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{body}</m:e></m:rad>'


def omath(body):
    return parse_xml(f"<m:oMath {M} {W}>{body}</m:oMath>")


def omath_para(body):
    return parse_xml(
        f'<m:oMathPara {M} {W}><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>'
        f"<m:oMath>{body}</m:oMath></m:oMathPara>"
    )


def add_text(par, text, bold=False, italic=False):
    run = par.add_run(text)
    run.bold = bold
    run.italic = italic
    return run


def add_math(par, body):
    par._p.append(omath(body))


def page_number_field(par):
    run = par.add_run()
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    run._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def question(doc, number, parts, options=None):
    """`parts`: text strings and ("math", omml) pairs, in order."""
    par = doc.add_paragraph()
    add_text(par, f"Câu {number}. ", bold=True)
    for part in parts:
        if isinstance(part, tuple):
            add_math(par, part[1])
        else:
            add_text(par, part)
    if options:
        table = doc.add_table(rows=1, cols=4)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        for cell, (letter, content) in zip(table.rows[0].cells, options):
            cell_par = cell.paragraphs[0]
            add_text(cell_par, f"{letter}. ", bold=True)
            for piece in content:
                if isinstance(piece, tuple):
                    add_math(cell_par, piece[1])
                else:
                    add_text(cell_par, piece)


def build(path):
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2)
    section.header_distance = Cm(1)
    section.footer_distance = Cm(1)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(13)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.15

    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_text(header, "Phiếu học tập Vật lí 10 · Chương 2: Động học", italic=True)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_text(footer, "Trang ")
    page_number_field(footer)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = add_text(title, "PHIẾU ÔN TẬP: CHUYỂN ĐỘNG THẲNG BIẾN ĐỔI ĐỀU", bold=True)
    run.font.size = Pt(15)
    sub_title = doc.add_paragraph()
    sub_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_text(sub_title, "Thời gian làm bài: 45 phút (không kể thời gian phát đề)", italic=True)
    info = doc.add_paragraph()
    add_text(info, "Họ và tên: ..................................................  Lớp: ..........")

    heading = doc.add_paragraph()
    add_text(heading, "I. TÓM TẮT LÍ THUYẾT", bold=True)

    par = doc.add_paragraph()
    add_text(par, "Gia tốc của chuyển động thẳng biến đổi đều: ")
    add_math(par, r("a") + r("=", False) + frac(r("v") + r("−", False) + sub(r("v"), r("0", False)), r("t")))
    add_text(par, ", đơn vị là m/s². Vận tốc tức thời ")
    add_math(par, r("v") + r("=", False) + sub(r("v"), r("0", False)) + r("+", False) + r("at"))
    add_text(par, ".")

    par = doc.add_paragraph()
    add_text(par, "Phương trình chuyển động (toạ độ theo thời gian):")
    doc.add_paragraph()._p.append(
        omath_para(
            r("x")
            + r("=", False)
            + sub(r("x"), r("0", False))
            + r("+", False)
            + sub(r("v"), r("0", False))
            + r("t")
            + r("+", False)
            + frac(r("1", False), r("2", False))
            + r("a")
            + sup(r("t"), r("2", False))
        )
    )

    par = doc.add_paragraph()
    add_text(par, "Hệ thức độc lập với thời gian: ")
    add_math(
        par,
        sup(r("v"), r("2", False))
        + r("−", False)
        + sup(sub(r("v"), r("0", False)), r("2", False))
        + r("=", False)
        + r("2as"),
    )
    add_text(par, ". Vật rơi tự do từ độ cao ")
    add_math(par, r("h"))
    add_text(par, " chạm đất với tốc độ ")
    add_math(par, r("v") + r("=", False) + sqrt(r("2gh")))
    add_text(par, ", trong đó gia tốc rơi tự do ")
    add_math(par, r("g") + r("≈", False) + r("9,8", False) + r("m/", False) + sup(r("s", False), r("2", False)))
    add_text(par, ".")

    heading = doc.add_paragraph()
    add_text(heading, "II. BẢNG SỐ LIỆU THỰC NGHIỆM", bold=True)
    par = doc.add_paragraph()
    add_text(
        par,
        "Một nhóm học sinh thả viên bi lăn trên máng nghiêng và ghi lại quãng đường đi được "
        "sau mỗi khoảng thời gian như bảng dưới đây.",
    )
    rows = [
        ("Lần đo", "t (s)", "s (cm)", "Ghi chú"),
        ("1", "0,50", "12,4", "Bi xuất phát từ nghỉ"),
        ("2", "1,00", "49,8", ""),
        ("3", "1,50", "112,1", "Ánh sáng yếu, đọc khó"),
        ("4", "2,00", "199,5", ""),
        ("5", "2,50", "311,7", "Đo lại hai lần"),
    ]
    table = doc.add_table(rows=len(rows), cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row_index, (row, values) in enumerate(zip(table.rows, rows)):
        for i, (cell, value) in enumerate(zip(row.cells, values)):
            cell_par = cell.paragraphs[0]
            if i < 3:
                cell_par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_text(cell_par, value, bold=row_index == 0)

    par = doc.add_paragraph()
    add_text(par, "Từ bảng trên, hãy tính gia tốc trung bình của viên bi theo công thức ")
    add_math(par, r("a") + r("=", False) + frac(r("2s"), sup(r("t"), r("2", False))))
    add_text(par, " cho từng lần đo, rồi lấy giá trị trung bình và nhận xét về sai số.")

    heading = doc.add_paragraph()
    add_text(heading, "III. TRẮC NGHIỆM", bold=True)
    question(
        doc,
        1,
        [
            "Một ô tô đang chạy với tốc độ ",
            ("math", sub(r("v"), r("0", False)) + r("=", False) + r("10 m/s", False)),
            " thì tăng tốc đều, sau 5 s đạt tốc độ 20 m/s. Gia tốc của ô tô là",
        ],
        [
            ("A", ["1 m/s²"]),
            ("B", ["2 m/s²"]),
            ("C", ["3 m/s²"]),
            ("D", ["4 m/s²"]),
        ],
    )
    question(
        doc,
        2,
        [
            "Thả rơi tự do một hòn đá từ độ cao 20 m, lấy ",
            ("math", r("g") + r("=", False) + r("10 m/", False) + sup(r("s", False), r("2", False))),
            ". Thời gian rơi là",
        ],
        [
            ("A", [("math", r("1 s", False))]),
            ("B", [("math", r("2 s", False))]),
            ("C", [("math", sqrt(r("2", False)) + r(" s", False))]),
            ("D", [("math", r("4 s", False))]),
        ],
    )
    question(
        doc,
        3,
        [
            "Đồ thị vận tốc theo thời gian của chuyển động thẳng nhanh dần đều là một đường thẳng "
            "xiên góc. Độ dốc của đường thẳng đó cho biết đại lượng nào?",
        ],
        [
            ("A", ["Quãng đường"]),
            ("B", ["Toạ độ"]),
            ("C", ["Gia tốc"]),
            ("D", ["Thời gian"]),
        ],
    )

    # page 2 starts here, whatever the layout above
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    heading = doc.add_paragraph()
    add_text(heading, "IV. TỰ LUẬN", bold=True)
    for number, text in [
        (
            4,
            "Một đoàn tàu đang chạy với tốc độ 54 km/h thì hãm phanh, chuyển động chậm dần đều và "
            "dừng lại sau 30 s. Tính gia tốc của tàu và quãng đường tàu đi được từ lúc hãm phanh "
            "đến lúc dừng hẳn.",
        ),
        (
            5,
            "Hai xe xuất phát cùng lúc từ hai địa điểm A và B cách nhau 1,2 km, chuyển động ngược "
            "chiều nhau. Xe đi từ A có tốc độ không đổi 10 m/s, xe đi từ B bắt đầu từ trạng thái nghỉ "
            "và nhanh dần đều với gia tốc 0,4 m/s². Viết phương trình chuyển động của mỗi xe, tìm "
            "thời điểm và vị trí hai xe gặp nhau.",
        ),
        (
            6,
            "Một quả bóng được ném thẳng đứng lên trên từ mặt đất với tốc độ ban đầu 15 m/s. Bỏ qua "
            "sức cản của không khí. Tính độ cao cực đại mà quả bóng đạt được và tốc độ của nó khi "
            "trở lại mặt đất. Giải thích vì sao hai tốc độ này bằng nhau.",
        ),
    ]:
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_text(par, f"Câu {number}. ", bold=True)
        add_text(par, text)
        for _ in range(3):
            doc.add_paragraph(
                "........................................................................................................"
            )

    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_text(par, "Gợi ý: ", bold=True, italic=True)
    add_text(par, "với câu 6, dùng hệ thức ")
    add_math(par, sup(r("v"), r("2", False)) + r("−", False) + sup(sub(r("v"), r("0", False)), r("2", False)) + r("=", False) + r("−2gh"))
    add_text(par, " ở điểm cao nhất, nơi ")
    add_math(par, r("v") + r("=", False) + r("0", False))
    add_text(par, ", suy ra ")
    add_math(par, sub(r("h"), r("max", False)) + r("=", False) + frac(sup(sub(r("v"), r("0", False)), r("2", False)), r("2g")))
    add_text(par, ".")

    end = doc.add_paragraph()
    end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_text(end, "— HẾT —", bold=True)

    doc.save(path)


if __name__ == "__main__":
    build(sys.argv[1] if len(sys.argv) > 1 else "sample-vatli.docx")
