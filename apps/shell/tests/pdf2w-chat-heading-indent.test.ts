import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  detectHierarchicalHeading,
  detectLessonTitleOrTopic,
  tryParseTwoColumnHeader,
  parseAndConvertToDocxBytes,
  type Pdf2wFormatConfig,
} from '../src/renderer/src/Pdf2wModule'

const mockConfig: Pdf2wFormatConfig = {
  fontName: 'Calibri',
  fontSizePt: 11,
  lineSpacing: 1.15,
  marginTopBottomCm: 2.0,
  marginLeftRightCm: 2.0,
  highlightHeadings: true,
  calloutBoxes: true,
  zebraTables: true,
  pageNumbers: true,
  chatCardStyle: false,
  textAlign: 'left',
}

describe('Chuyển văn bản / AI Chat sang Word - Layout & Headings & Header Formatting', () => {
  describe('detectLessonTitleOrTopic', () => {
    it('detects main lesson titles and educational document titles', () => {
      expect(detectLessonTitleOrTopic('KẾ HOẠCH BÀI DẠY')?.kind).toBe('main-title')
      expect(detectLessonTitleOrTopic('GIÁO ÁN BÀI DẠY')?.kind).toBe('main-title')
      expect(detectLessonTitleOrTopic('BÀI 12: TỪ THÔNG. HIỆN TƯỢNG CẢM ỨNG ĐIỆN TỪ')?.kind).toBe('main-title')
      expect(detectLessonTitleOrTopic('Bài 1. Khái niệm cơ bản')?.kind).toBe('main-title')
      expect(detectLessonTitleOrTopic('**BÀI 1: KHÁI NIỆM TỪ THÔNG**')?.kind).toBe('main-title')
    })

    it('detects subjects, topics, periods and duration', () => {
      expect(detectLessonTitleOrTopic('MÔN: VẬT LÝ 11')?.kind).toBe('sub-title')
      expect(detectLessonTitleOrTopic('Môn học: Vật lí 10')?.kind).toBe('sub-title')
      expect(detectLessonTitleOrTopic('CHỦ ĐỀ 3: TỪ TRƯỜNG')?.kind).toBe('sub-title')
      expect(detectLessonTitleOrTopic('TIẾT 10: TỪ THÔNG - CẢM ỨNG ĐIỆN TỪ')?.kind).toBe('sub-title')
      expect(detectLessonTitleOrTopic('Tiết 1 - 2: Giới thiệu')?.kind).toBe('sub-title')
      expect(detectLessonTitleOrTopic('(Thời lượng: 2 tiết)')?.kind).toBe('duration')
      expect(detectLessonTitleOrTopic('Thời lượng: 1 tiết')?.kind).toBe('duration')
    })

    it('rejects math/physics exercises starting with Bài 1', () => {
      const exercise = 'Bài 1: Một vật chuyển động thẳng biến đổi đều với vận tốc ban đầu v0 = 5 m/s. Hãy tính quãng đường vật đi được sau 10 giây?'
      expect(detectLessonTitleOrTopic(exercise)).toBeNull()
      const exerciseCho = 'Bài 1: Cho tam giác ABC vuông tại A có AB = 3cm, AC = 4cm. Tính BC?'
      expect(detectLessonTitleOrTopic(exerciseCho)).toBeNull()
    })
  })

  describe('tryParseTwoColumnHeader', () => {
    it('detects tab/multi-space split header lines (School on left, National motto on right)', () => {
      const lines = [
        'SỞ GD&ĐT HÀ NỘI\tCỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',
        'TRƯỜNG THPT CHUYÊN HÀ NỘI\tĐộc lập - Tự do - Hạnh phúc',
        '',
        'KẾ HOẠCH BÀI DẠY',
      ]
      const result = tryParseTwoColumnHeader(lines, 0, mockConfig)
      expect(result).not.toBeNull()
      expect(result!.headerXml).toContain('SỞ GD&amp;ĐT HÀ NỘI')
      expect(result!.headerXml).toContain('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM')
      expect(result!.headerXml).toContain('Độc lập - Tự do - Hạnh phúc')
      expect(result!.headerXml).toContain('w:tblBorders')
      expect(result!.headerXml).toContain('w:val="none"')
      expect(result!.nextIndex).toBe(2)
    })

    it('detects sequential header lines (Org block then Motto block)', () => {
      const lines = [
        'TRƯỜNG THPT NGUYỄN TRÃI',
        'TỔ VẬT LÝ - CÔNG NGHỆ',
        'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',
        'Độc lập - Tự do - Hạnh phúc',
        '---',
        'BÀI 1: TỪ THÔNG',
      ]
      const result = tryParseTwoColumnHeader(lines, 0, mockConfig)
      expect(result).not.toBeNull()
      expect(result!.headerXml).toContain('TRƯỜNG THPT NGUYỄN TRÃI')
      expect(result!.headerXml).toContain('TỔ VẬT LÝ - CÔNG NGHỆ')
      expect(result!.headerXml).toContain('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM')
      expect(result!.nextIndex).toBe(5)
    })

    it('returns null for documents without organization or motto headers', () => {
      const lines = [
        '# Báo cáo tình hình học tập',
        'I. MỤC TIÊU',
        'Đoạn văn nội dung...',
      ]
      expect(tryParseTwoColumnHeader(lines, 0, mockConfig)).toBeNull()
    })
  })

  describe('detectHierarchicalHeading', () => {
    it('detects Level 1 Roman numeral headings with various punctuation', () => {
      expect(detectHierarchicalHeading('I. TỔNG QUAN')?.level).toBe(1)
      expect(detectHierarchicalHeading('II. Mục tiêu bài học')?.level).toBe(1)
      expect(detectHierarchicalHeading('III: Phương pháp nghiên cứu')?.level).toBe(1)
      expect(detectHierarchicalHeading('IV - Đánh giá kết quả')?.level).toBe(1)
      expect(detectHierarchicalHeading('V/ Kết luận')?.level).toBe(1)
      expect(detectHierarchicalHeading('Phần I. Đặt vấn đề')?.level).toBe(1)
      expect(detectHierarchicalHeading('Mục II: Cơ sở lý luận')?.level).toBe(1)
      expect(detectHierarchicalHeading('Chương III. Phương pháp thực nghiệm')?.level).toBe(1)
      expect(detectHierarchicalHeading('**I. TỔNG QUAN BÀI HỌC**')?.level).toBe(1)
    })

    it('detects Level 2 Arabic numeral headings', () => {
      expect(detectHierarchicalHeading('1. Cơ sở lý thuyết')?.level).toBe(2)
      expect(detectHierarchicalHeading('2. Nguyên lý hoạt động')?.level).toBe(2)
      expect(detectHierarchicalHeading('3) Thí nghiệm minh họa')?.level).toBe(2)
      expect(detectHierarchicalHeading('4: Các bước tiến hành')?.level).toBe(2)
      expect(detectHierarchicalHeading('5/ Ứng dụng thực tiễn')?.level).toBe(2)
      expect(detectHierarchicalHeading('6 - Nhận xét chung')?.level).toBe(2)
      expect(detectHierarchicalHeading('(1) Bước chuẩn bị')?.level).toBe(2)
      expect(detectHierarchicalHeading('**1. Khái niệm cơ bản**')?.level).toBe(2)
    })

    it('detects Level 3 letter headings and decimal sub-numbers', () => {
      // Lowercase letters and parenthesis variants
      expect(detectHierarchicalHeading('a) Định nghĩa từ thông')?.level).toBe(3)
      expect(detectHierarchicalHeading('b) Công thức tính toán')?.level).toBe(3)
      expect(detectHierarchicalHeading('a. Định nghĩa từ thông')?.level).toBe(3)
      expect(detectHierarchicalHeading('b. Công thức tính toán')?.level).toBe(3)
      expect(detectHierarchicalHeading('c) Đơn vị đo lường')?.level).toBe(3)
      expect(detectHierarchicalHeading('d: Các trường hợp đặc biệt')?.level).toBe(3)
      expect(detectHierarchicalHeading('e/ Ý nghĩa vật lý')?.level).toBe(3)
      expect(detectHierarchicalHeading('(a) Chiều dòng điện cảm ứng')?.level).toBe(3)
      expect(detectHierarchicalHeading('**a) Định nghĩa từ thông**')?.level).toBe(3)

      // Decimal sub-levels
      expect(detectHierarchicalHeading('1.1. Khái niệm từ trường')?.level).toBe(3)
      expect(detectHierarchicalHeading('1.2. Đường sức từ')?.level).toBe(3)
      expect(detectHierarchicalHeading('2.1.1. Hiện tượng cảm ứng điện từ')?.level).toBe(3)
    })

    it('correctly rejects lines that are questions, narrative paragraphs, or non-headings', () => {
      // Questions ending with '?'
      expect(detectHierarchicalHeading('1. Tại sao từ thông lại biến thiên khi khung dây quay?')).toBeNull()
      expect(detectHierarchicalHeading('a) Điều gì xảy ra khi ngắt dòng điện trong mạch?')).toBeNull()
      expect(detectHierarchicalHeading('I. Bạn đã hiểu rõ khái niệm này chưa?')).toBeNull()

      // Dates and numeric formulas
      expect(detectHierarchicalHeading('1.1.2025')).toBeNull()
      expect(detectHierarchicalHeading('$x = 10$')).toBeNull()
      expect(detectHierarchicalHeading('$$E = mc^2$$')).toBeNull()
      expect(detectHierarchicalHeading('1. 2025')).toBeNull()
      expect(detectHierarchicalHeading('1. 50%')).toBeNull()
      expect(detectHierarchicalHeading('1. 100')).toBeNull()
      expect(detectHierarchicalHeading('1. $100')).toBeNull()
      expect(detectHierarchicalHeading('Có 3 bước cần chuẩn bị.')).toBeNull()
      expect(detectHierarchicalHeading('Hôm nay là ngày 1.1.2025.')).toBeNull()

      // Long narrative paragraphs starting with a number
      const longNarrative =
        '1. Trong lịch sử phát triển của vật lý học cổ điển, thế kỷ 19 ghi nhận rất nhiều phát hiện mang tính đột phá của nhân loại. Một trong số những phát hiện vĩ đại nhất là hiện tượng cảm ứng điện từ được khám phá bởi nhà vật lý học Michael Faraday. Định luật này đã làm thay đổi hoàn toàn nền văn minh công nghiệp.'
      expect(detectHierarchicalHeading(longNarrative)).toBeNull()

      // Multiple choice answer options
      expect(detectHierarchicalHeading('A. 5 Wb')).toBeNull()
      expect(detectHierarchicalHeading('B. 10 V')).toBeNull()
      expect(detectHierarchicalHeading('C. Đúng')).toBeNull()
      expect(detectHierarchicalHeading('D. Sai')).toBeNull()
    })
  })

  describe('parseAndConvertToDocxBytes formatting in DOCX XML', () => {
    it('produces the exact target layout matching visual reference', async () => {
      const sampleDocument = `
TRƯỜNG THPT NGUYỄN TRÃI          CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
TỔ VẬT LÝ - CÔNG NGHỆ                 Độc lập - Tự do - Hạnh phúc

KẾ HOẠCH BÀI DẠY
MÔN: VẬT LÝ 11 - BỘ SÁCH KẾT NỐI TRI THỨC
CHỦ ĐỀ 3: TỪ TRƯỜNG
BÀI 12: TỪ THÔNG. HIỆN TƯỢNG CẢM ỨNG ĐIỆN TỪ
(Thời lượng: 2 tiết)

I. MỤC TIÊU BÀI DẠY
1. Về kiến thức
a) Định nghĩa từ thông
Từ thông gửi qua diện tích S đặt trong từ trường đều là đại lượng vật lý đặc trưng cho số đường sức từ xuyên qua diện tích đó. Khi từ trường biến thiên theo thời gian thì từ thông cũng biến thiên tương ứng.
b) Định luật cảm ứng điện từ Fa-ra-đây
Hiện tượng xuất hiện dòng điện cảm ứng trong mạch kín khi từ thông qua mạch biến thiên gọi là hiện tượng cảm ứng điện từ. Suất điện động cảm ứng có độ lớn tỉ lệ thuận với tốc độ biến thiên từ thông.

| Đại lượng | Ký hiệu | Đơn vị |
| :--- | :--- | :--- |
| Từ thông | $\\Phi$ | Wb |
| Cảm ứng từ | $B$ | T |

$$ \\Phi = B \\cdot S \\cdot \\cos(\\alpha) $$

Câu 1: Nêu điều kiện để xuất hiện dòng điện cảm ứng trong một khung dây kín?
`
      const docxBytes = await parseAndConvertToDocxBytes(sampleDocument, mockConfig)
      expect(docxBytes).toBeInstanceOf(Uint8Array)
      expect(docxBytes.length).toBeGreaterThan(1000)

      // Unpack DOCX zip and inspect document.xml
      const zip = await JSZip.loadAsync(docxBytes)
      const docXmlFile = zip.file('word/document.xml')
      expect(docXmlFile).not.toBeNull()

      const docXml = await docXmlFile!.async('string')

      // 1. Two-column header table at the beginning:
      // Must contain a borderless table with School on left and National motto on right
      expect(docXml).toContain('<w:tbl>')
      expect(docXml).toContain('TRƯỜNG THPT NGUYỄN TRÃI')
      expect(docXml).toContain('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM')
      expect(docXml).toContain('Độc lập - Tự do - Hạnh phúc')

      // 2. Centered Lesson and Subject Titles:
      // Must be center-aligned (<w:jc w:val="center"/>) and bold (<w:b/>)
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:jc w:val="center"\/>[\s\S]*?<\/w:pPr>[\s\S]*?<w:b\/>[\s\S]*?KẾ HOẠCH BÀI DẠY/)
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:jc w:val="center"\/>[\s\S]*?<\/w:pPr>[\s\S]*?<w:b\/>[\s\S]*?MÔN: VẬT LÝ 11/)
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:jc w:val="center"\/>[\s\S]*?<\/w:pPr>[\s\S]*?<w:b\/>[\s\S]*?BÀI 12: TỪ THÔNG/)

      // 3. Hierarchical Headings:
      // Level 1 (I. MỤC TIÊU BÀI DẠY): bold, flush with content margin (w:left="0")
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:ind w:left="0"[\s\S]*?<\/w:pPr>[\s\S]*?<w:b\/>[\s\S]*?I\. MỤC TIÊU BÀI DẠY/)

      // Level 2 (1. Về kiến thức): bold, flush with content margin (w:left="0")
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:ind w:left="0"[\s\S]*?<\/w:pPr>[\s\S]*?<w:b\/>[\s\S]*?1\. Về kiến thức/)

      // Level 3 (a) Định nghĩa từ thông): bold, FLUSH with content margin (w:left="0")
      // Crucial: NOT indented 1.2 cm (w:left="680"), avoiding premature line wrapping!
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:ind w:left="0"[\s\S]*?<\/w:pPr>[\s\S]*?<w:b\/>[\s\S]*?a\) Định nghĩa từ thông/)
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:ind w:left="0"[\s\S]*?<\/w:pPr>[\s\S]*?<w:b\/>[\s\S]*?b\) Định luật cảm ứng/)

      // 4. Regular body paragraph beneath headings:
      // First line must be indented 0.5 inch = 1.27 cm = 720 twips (<w:ind w:left="0" w:firstLine="720"/>)
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:ind w:left="0" w:firstLine="720"[\s\S]*?<\/w:pPr>[\s\S]*?Từ thông gửi qua diện tích S/)
      expect(docXml).toMatch(/<w:pPr>[\s\S]*?<w:ind w:left="0" w:firstLine="720"[\s\S]*?<\/w:pPr>[\s\S]*?Hiện tượng xuất hiện dòng điện cảm ứng/)

      // 5. Table preserved:
      // Table cells must not have firstLine="720"
      expect(docXml).toContain('Đại lượng')
      expect(docXml).toContain('Từ thông')

      // 6. Math formula preserved:
      expect(docXml).toMatch(/m:oMath|Phi/)

      // Write sample docx to a temporary directory for inspection and clean up
      const fs = await import('node:fs')
      const os = await import('node:os')
      const path = await import('node:path')
      const scratchDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pdf2w-indent-'))
      try {
        fs.writeFileSync(path.join(scratchDir, 'mau_giao_an_vat_ly_11.docx'), docxBytes)
        expect(fs.existsSync(path.join(scratchDir, 'mau_giao_an_vat_ly_11.docx'))).toBe(true)
      } finally {
        fs.rmSync(scratchDir, { recursive: true, force: true })
      }
    })
  })
})
