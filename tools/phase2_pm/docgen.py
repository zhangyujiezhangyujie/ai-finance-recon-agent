"""阶段二项目经理文档的通用排版函数。

版式沿用 T20 v2.0：A4 纵向，Arial / 微软雅黑，黑色文字，表格无底色，表头加粗，
页脚为“AI财务票据整理与异常对账智能体 · 文档名 · 第 X 页”。
"""
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.shared import Pt
from docx.shared import RGBColor
from docx.shared import Twips

PROJECT = "AI财务票据整理与异常对账智能体"
LATIN = "Arial"
EAST = "Microsoft YaHei"


def _font(run, size, bold=False):
    run.font.name = LATIN
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    fonts.set(qn("w:ascii"), LATIN)
    fonts.set(qn("w:hAnsi"), LATIN)
    fonts.set(qn("w:cs"), LATIN)
    fonts.set(qn("w:eastAsia"), EAST)


def _spacing(par, before=0, after=80, line=300):
    fmt = par.paragraph_format
    fmt.space_before = Twips(before)
    fmt.space_after = Twips(after)
    ppr = par._element.get_or_add_pPr()
    sp = ppr.find(qn("w:spacing"))
    sp.set(qn("w:line"), str(line))
    sp.set(qn("w:lineRule"), "auto")


class Doc:
    def __init__(self, short_name, landscape=False):
        self.short_name = short_name
        self.d = Document()
        self.table_no = {}
        self.fig_no = {}
        self._setup_styles()
        self._setup_section(self.d.sections[0], landscape)

    def _setup_styles(self):
        normal = self.d.styles["Normal"]
        normal.font.name = LATIN
        normal.font.size = Pt(10)
        normal.font.color.rgb = RGBColor(0, 0, 0)
        rpr = normal.element.get_or_add_rPr()
        rpr.get_or_add_rFonts().set(qn("w:eastAsia"), EAST)
        for name, size in [("Heading 1", 14), ("Heading 2", 12), ("Heading 3", 10.5)]:
            st = self.d.styles[name]
            st.font.name = LATIN
            st.font.size = Pt(size)
            st.font.bold = True
            st.font.italic = False
            st.font.color.rgb = RGBColor(0, 0, 0)
            st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), EAST)
            st.paragraph_format.space_before = Twips(240 if name == "Heading 1" else 160)
            st.paragraph_format.space_after = Twips(120 if name == "Heading 1" else 80)
            st.paragraph_format.keep_with_next = True
            for border in st.element.xpath(".//w:pBdr"):
                border.getparent().remove(border)

    def _setup_section(self, sec, landscape):
        if landscape:
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width = Twips(16838)
            sec.page_height = Twips(11906)
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width = Twips(11906)
            sec.page_height = Twips(16838)
        sec.top_margin = Twips(1300)
        sec.bottom_margin = Twips(1300)
        sec.left_margin = Twips(1440)
        sec.right_margin = Twips(1440)
        footer = sec.footer
        footer.is_linked_to_previous = False
        par = footer.paragraphs[0]
        par.text = ""
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = par.add_run(f"{PROJECT} · {self.short_name} · 第 ")
        _font(run, 9)
        self._page_field(par)
        run = par.add_run(" 页")
        _font(run, 9)

    def _page_field(self, par):
        run = par.add_run()
        _font(run, 9)
        begin = OxmlElement("w:fldChar")
        begin.set(qn("w:fldCharType"), "begin")
        run._element.append(begin)
        run = par.add_run()
        _font(run, 9)
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = " PAGE "
        run._element.append(instr)
        run = par.add_run()
        _font(run, 9)
        sep = OxmlElement("w:fldChar")
        sep.set(qn("w:fldCharType"), "separate")
        run._element.append(sep)
        run = par.add_run("1")
        _font(run, 9)
        run = par.add_run()
        _font(run, 9)
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        run._element.append(end)

    def width_twips(self):
        sec = self.d.sections[-1]
        return int((sec.page_width - sec.left_margin - sec.right_margin) / 635)

    def new_section(self, landscape):
        from docx.enum.section import WD_SECTION
        sec = self.d.add_section(WD_SECTION.NEW_PAGE)
        self._setup_section(sec, landscape)

    def title(self, text, meta_lines):
        par = self.d.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(par, after=200)
        _font(par.add_run(text), 20, True)
        for i, line in enumerate(meta_lines):
            par = self.d.add_paragraph()
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _spacing(par, after=240 if i == len(meta_lines) - 1 else 80)
            _font(par.add_run(line), 10)

    def h1(self, text):
        par = self.d.add_paragraph(style="Heading 1")
        _font(par.add_run(text), 14, True)

    def h2(self, text):
        par = self.d.add_paragraph(style="Heading 2")
        _font(par.add_run(text), 12, True)

    def h3(self, text):
        par = self.d.add_paragraph(style="Heading 3")
        _font(par.add_run(text), 10.5, True)

    def p(self, text, indent=True, bold_prefix=None, align=None):
        par = self.d.add_paragraph()
        _spacing(par)
        if indent:
            par.paragraph_format.first_line_indent = Twips(400)
        if align == "center":
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if bold_prefix:
            _font(par.add_run(bold_prefix), 10, True)
        _font(par.add_run(text), 10)
        return par

    def items(self, lines):
        for i, line in enumerate(lines, 1):
            self.p(f"{i}. {line}")

    def caption(self, prefix, text):
        par = self.d.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(par, before=120, after=80)
        par.paragraph_format.keep_with_next = True
        _font(par.add_run(f"{prefix}　{text}"), 10, True)

    def table(self, caption, heads, rows, widths=None, font=9, align=None, bold_first_col=False, bold_rows=()):
        if caption:
            self.caption(caption[0], caption[1])
        ncol = len(heads)
        total = self.width_twips()
        if widths is None:
            widths = [1] * ncol
        scale = total / sum(widths)
        tw = [int(w * scale) for w in widths]
        tw[-1] = total - sum(tw[:-1])
        t = self.d.add_table(rows=0, cols=ncol)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        tblpr = t._tbl.tblPr
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblpr.append(layout)
        borders = OxmlElement("w:tblBorders")
        for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:color"), "000000")
            borders.append(el)
        tblpr.append(borders)
        all_rows = [heads] + list(rows)
        for ri, vals in enumerate(all_rows):
            row = t.add_row()
            trpr = row._tr.get_or_add_trPr()
            trpr.append(OxmlElement("w:cantSplit"))
            if ri == 0:
                trpr.append(OxmlElement("w:tblHeader"))
            for ci, (cell, val) in enumerate(zip(row.cells, vals)):
                cell.width = Twips(tw[ci])
                tcpr = cell._tc.get_or_add_tcPr()
                mar = OxmlElement("w:tcMar")
                for side, w in [("top", 40), ("left", 80), ("bottom", 40), ("right", 80)]:
                    m = OxmlElement(f"w:{side}")
                    m.set(qn("w:w"), str(w))
                    m.set(qn("w:type"), "dxa")
                    mar.append(m)
                tcpr.append(mar)
                va = OxmlElement("w:vAlign")
                va.set(qn("w:val"), "center")
                tcpr.append(va)
                lines = str(val).split("\n")
                par = cell.paragraphs[0]
                for li, line in enumerate(lines):
                    if li > 0:
                        par = cell.add_paragraph()
                    _spacing(par, after=0, line=270)
                    if ri == 0:
                        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif align and align[ci] == "c":
                        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif align and align[ci] == "r":
                        par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    is_bold = ri == 0 or (bold_first_col and ci == 0) or (ri in bold_rows)
                    _font(par.add_run(line), font, is_bold)
        grid = t._tbl.tblGrid
        for gc, w in zip(grid.findall(qn("w:gridCol")), tw):
            gc.set(qn("w:w"), str(w))
        spacer = self.d.add_paragraph()
        _spacing(spacer, after=0, line=200)
        return t

    def image(self, path, width_cm, caption=None):
        par = self.d.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(par, before=80, after=40)
        par.paragraph_format.keep_with_next = True
        par.add_run().add_picture(str(path), width=Cm(width_cm))
        if caption:
            cap = self.d.add_paragraph()
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _spacing(cap, after=160)
            _font(cap.add_run(f"{caption[0]}　{caption[1]}"), 10, True)

    def page_break(self):
        self.d.add_page_break()

    def save(self, path):
        settings = self.d.settings.element
        zoom = settings.find(qn("w:zoom"))
        if zoom is not None:
            zoom.set(qn("w:percent"), "100")
        self.d.core_properties.author = "张雨杰"
        self.d.save(str(path))


def money(v):
    return f"{v:,.2f}"


def num(v, digits=2):
    return f"{v:,.{digits}f}"
