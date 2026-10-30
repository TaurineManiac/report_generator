"""Генератор пояснительной записки по СТП БГУИР 01-2024.

Использование:
    py -3 generate.py --input intermediate/content.json --output output/report.docx
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import List, Literal, Optional, Union

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import (WD_ALIGN_PARAGRAPH, WD_LINE_SPACING,
                            WD_TAB_ALIGNMENT, WD_TAB_LEADER)
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt
from pydantic import BaseModel, ConfigDict, Field, ValidationError

# --- Модели content.json (соответствуют templates/content-schema.json) ---

TableCell = Union[str, int, float, None]


class Meta(BaseModel):
    model_config = ConfigDict(extra="forbid")

    title: str
    author: str
    group: str
    speciality: str
    year: int = Field(ge=2000, le=2100)
    doc_type: Literal["ДП", "ДР", "КП", "курсовая", "лабораторная", "реферат"]
    department: Optional[str] = None
    supervisor: Optional[str] = None
    work_number: Optional[str] = None
    variant: Optional[str] = None
    discipline: Optional[str] = None
    faculty: Optional[str] = "инженерно-экономический"
    designation: Optional[str] = None
    task_page: Optional[str] = None
    task_blank_pages: int = Field(0, ge=0)  # пустые листы под бланк задания


class Formula(BaseModel):
    model_config = ConfigDict(extra="forbid")

    latex: str
    number: str
    decoding: str


class TableBlock(BaseModel):
    model_config = ConfigDict(extra="forbid")

    number: str
    title: str
    columns: List[str]
    rows: List[List[TableCell]]
    note: Optional[str] = None


class Figure(BaseModel):
    model_config = ConfigDict(extra="forbid")

    path: str
    number: str
    caption: str


class QA(BaseModel):
    model_config = ConfigDict(extra="forbid")

    q: str
    a: str


class Subsection(BaseModel):
    model_config = ConfigDict(extra="forbid")

    number: Optional[str] = None
    title: str
    paragraphs: List[str] = []
    code: Optional[str] = None
    qa: List[QA] = []
    formulas: List[Formula] = []
    tables: List[TableBlock] = []
    figures: List[Figure] = []


class Section(BaseModel):
    model_config = ConfigDict(extra="forbid")

    number: Optional[str] = None
    title: str
    paragraphs: List[str] = []
    code: Optional[str] = None
    qa: List[QA] = []
    formulas: List[Formula] = []
    tables: List[TableBlock] = []
    figures: List[Figure] = []
    subsections: List[Subsection] = []


class Source(BaseModel):
    model_config = ConfigDict(extra="forbid")

    id: int = Field(ge=1)
    text: str


class Appendix(BaseModel):
    model_config = ConfigDict(extra="forbid")

    letter: str
    type: Literal["обязательное", "справочное", "рекомендуемое"]
    title: str
    content: str


class Content(BaseModel):
    model_config = ConfigDict(extra="forbid")

    meta: Meta
    abstract: str = ""
    glossary: List[str] = []
    sections: List[Section]
    conclusion: str = ""
    sources: List[Source] = []
    appendices: List[Appendix] = []


# --- Константы оформления по СТП БГУИР 01-2024 (п. 2.1.1, приложение Л) ---

FONT_NAME = "Times New Roman"
FONT_SIZE = Pt(14)
FIRST_INDENT = Cm(1.25)        # абзацный отступ
BLANK_LINE = Pt(18)            # пробельная строка вокруг заголовков
CODE_FONT = "Courier New"      # листинги кода (по образцу лабораторных)
CODE_SIZE = Pt(12)
TABLE_SIZE = Pt(12)            # текст таблиц
# символы, которых нет на клавиатуре и которые Word сам не подставляет
NON_KEYBOARD = "→←↑↓⇒—…·•≈✓✔"

_font_cache = {}


def _text_width(text, *, bold=False):
    """Приблизительная ширина текста Times New Roman 14 pt – для висячего
    отступа (продолжение заголовка/подписи под первой буквой текста)."""
    from PIL import ImageFont
    if bold not in _font_cache:
        path = r"C:\Windows\Fonts\timesbd.ttf" if bold else r"C:\Windows\Fonts\times.ttf"
        _font_cache[bold] = ImageFont.truetype(path, 100)
    return Pt(_font_cache[bold].getlength(text) * 14 / 100)


def _style_run(run, *, bold=False, italic=False, size=FONT_SIZE):
    run.font.name = FONT_NAME
    run.font.size = size
    run.font.bold = bold
    run.font.italic = italic
    r_fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        r_fonts.set(qn(attr), FONT_NAME)
    return run


def _format_paragraph(p, *, indent=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                      space_before=Pt(0), space_after=Pt(0)):
    pf = p.paragraph_format
    pf.alignment = align
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE  # интервал 1,0
    pf.first_line_indent = FIRST_INDENT if indent else Cm(0)
    pf.space_before = space_before
    pf.space_after = space_after


def add_paragraph(doc, text, *, indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                  bold=False, italic=False, space_before=Pt(0), space_after=Pt(0)):
    p = doc.add_paragraph()
    _format_paragraph(p, indent=indent, align=align,
                      space_before=space_before, space_after=space_after)
    _style_run(p.add_run(text), bold=bold, italic=italic)
    return p


_bookmark_id = iter(range(1, 10**6))


def _attach_bookmark(paragraph, name):
    bm_id = str(next(_bookmark_id))
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bm_id)
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bm_id)
    paragraph._p.insert(0, start)
    paragraph._p.append(end)


def _next_bm(bookmarks):
    bm = next(bookmarks, None)
    return bm


def add_structural_heading(doc, text, *, page_break=False, bookmark=None):
    """Ненумерованный заголовок (РЕФЕРАТ, СОДЕРЖАНИЕ): по центру, прописными,
    полужирный, без абзацного отступа."""
    p = add_paragraph(doc, text.upper(), indent=False,
                      align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                      space_after=BLANK_LINE)
    if page_break:
        p.paragraph_format.page_break_before = True
    if bookmark:
        _attach_bookmark(p, bookmark)
    return p


def _hang_under_text(p, prefix, *, indent):
    """Продолжение строк заголовка под первой буквой текста (п. 2.2.5):
    первая строка с абзацного отступа, остальные – после номера."""
    w = _text_width(prefix + " ", bold=True)
    p.paragraph_format.left_indent = (FIRST_INDENT if indent else Cm(0)) + w
    p.paragraph_format.first_line_indent = -w


def add_section_heading(doc, number, title, *, bookmark=None):
    """Заголовок раздела: с абзацного отступа, прописными, полужирный,
    без точки в конце, с новой страницы (п. 2.2.2, 2.2.5, 2.2.6)."""
    p = add_paragraph(doc, f"{number} {title}".rstrip(".").upper(), indent=True,
                      align=WD_ALIGN_PARAGRAPH.LEFT, bold=True,
                      space_after=BLANK_LINE)
    _hang_under_text(p, number, indent=True)
    p.paragraph_format.page_break_before = True
    if bookmark:
        _attach_bookmark(p, bookmark)
    return p


def add_subsection_heading(doc, number, title, *, bookmark=None):
    """Заголовок подраздела: с абзацного отступа, с первой прописной,
    полужирный (п. 2.2.5)."""
    p = add_paragraph(doc, f"{number} {title}".rstrip("."), indent=True,
                      align=WD_ALIGN_PARAGRAPH.LEFT, bold=True,
                      space_before=BLANK_LINE, space_after=BLANK_LINE)
    _hang_under_text(p, number, indent=True)
    if bookmark:
        _attach_bookmark(p, bookmark)
    return p


# --- Построение документа ---

TEXT_WIDTH = Mm(210 - 30 - 15)  # ширина текста между полями


def _style_cell(cell, text, *, bold=False, center=False):
    p = cell.paragraphs[0]
    _format_paragraph(p, indent=False,
                      align=WD_ALIGN_PARAGRAPH.CENTER if (bold or center) else WD_ALIGN_PARAGRAPH.LEFT)
    _style_run(p.add_run("" if text is None else str(text)), bold=bold,
               size=TABLE_SIZE)


def _set_repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def _column_widths(table):
    """Ширины колонок: минимум – самое длинное слово колонки, остаток
    ширины делится пропорционально средней длине текста."""
    n_cols = len(table.columns)
    mins, avgs = [], []
    for i in range(n_cols):
        texts = [str(table.columns[i])] + [
            "" if r[i] is None else str(r[i]) for r in table.rows if i < len(r)]
        longest_word = max((len(w) for t in texts for w in t.split()), default=1)
        longest_head = max((len(w) for w in str(table.columns[i]).split()), default=1)
        mins.append(Mm(max(longest_word, longest_head * 1.15) * 2.8 + 3))  # головка полужирная
        avgs.append(sum(len(t) for t in texts) / len(texts) + 1)
    if sum(mins) >= TEXT_WIDTH:
        return [int(TEXT_WIDTH * m / sum(mins)) for m in mins]
    rest = TEXT_WIDTH - sum(mins)
    return [int(m + rest * a / sum(avgs)) for m, a in zip(mins, avgs)]


def add_table(doc, table):
    """Таблица по п. 2.6: подпись «Таблица N – Заголовок» над таблицей слева,
    пробельная строка до подписи и после таблицы, границы, повтор головки."""
    caption = add_paragraph(
        doc, f"Таблица {table.number} – {table.title}",
        indent=False, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=BLANK_LINE)
    caption.paragraph_format.keep_with_next = True
    # продолжение подписи на новой строке – под первой буквой заголовка
    cw = _text_width(f"Таблица {table.number} – ")
    caption.paragraph_format.left_indent = cw
    caption.paragraph_format.first_line_indent = -cw

    n_cols = len(table.columns)
    tbl = doc.add_table(rows=1, cols=n_cols)
    tbl.style = doc.styles["Table Grid"]
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl.autofit = False
    widths = _column_widths(table)
    for i, col in enumerate(tbl.columns):
        col.width = widths[i]
        for cell in col.cells:
            cell.width = widths[i]

    for i, name in enumerate(table.columns):
        _style_cell(tbl.rows[0].cells[i], name, center=True)
    _set_repeat_header(tbl.rows[0])

    for row in table.rows:
        tr = tbl.add_row()
        # строка не разрывается между страницами – иначе нельзя корректно
        # поставить «Продолжение таблицы» (см. scripts/word_postprocess.vbs)
        tr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        cells = tr.cells
        if n_cols > 1 and row[0] and not any(row[1:n_cols]):
            # строка-подзаголовок (например «UC-1 …») во всю ширину
            merged = cells[0].merge(cells[n_cols - 1])
            _style_cell(merged, row[0])
            merged.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
            merged.paragraphs[0].paragraph_format.keep_with_next = True
            continue
        for i, value in enumerate(row[:n_cols]):
            _style_cell(cells[i], value)

    add_paragraph(doc, "", indent=False)

    if table.note:
        add_paragraph(doc, f"Примечание – {table.note}", indent=True)


def _add_picture_outline(shape):
    """Чёрная рамка 0,75 pt вокруг рисунка: при печати видна граница."""
    sp_pr = shape._inline.graphic.graphicData.pic.spPr
    sp_pr.append(parse_xml(
        '<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="9525">'
        '<a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'))
    # контур рисуется по границе картинки и наполовину выходит за extent;
    # при effectExtent=0 (так Word сохраняет по умолчанию) выступ обрезается
    # и верхняя линия рамки пропадает – задаём запас с запасом ширины пера
    ee = shape._inline.find(qn("wp:effectExtent"))
    if ee is None:
        ee = parse_xml(
            '<wp:effectExtent xmlns:wp="http://schemas.openxmlformats.org/'
            'drawingml/2006/wordprocessingDrawing" l="0" t="0" r="0" b="0"/>')
        shape._inline.extent.addnext(ee)
    for side in ("l", "t", "r", "b"):
        ee.set(side, "9525")


def add_figure(doc, figure, base_dir):
    """Рисунок по п. 2.5: по центру, пробельная строка до и после,
    подпись «Рисунок N – Название» под рисунком."""
    img_path = (base_dir / figure.path).resolve()
    if not img_path.is_file():
        add_paragraph(doc, f"[рисунок не найден: {figure.path}]",
                      indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, italic=True)
        return
    add_paragraph(doc, "", indent=False)
    p = doc.add_paragraph()
    _format_paragraph(p, indent=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    # рисунок и подпись не разрываются на границе страницы: иначе
    # подпись остаётся «каплей» в начале следующего листа
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    shape = run.add_picture(str(img_path))
    if shape.width > TEXT_WIDTH:
        shape.height = int(shape.height * TEXT_WIDTH / shape.width)
        shape.width = TEXT_WIDTH
    # рамку рисует Word по границе картинки: замкнутый контур гарантирован
    # даже когда врезанная в PNG рамка попадает на крайние пиксели и
    # подрезается при рендере (как было с нижней гранью рис. 5.2)
    _add_picture_outline(shape)
    add_paragraph(doc, "", indent=False).paragraph_format.keep_with_next = True
    add_paragraph(doc, f"Рисунок {figure.number} – {figure.caption}".rstrip("."),
                  indent=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_paragraph(doc, "", indent=False)


def _latex_to_omml(latex):
    import latex2mathml.converter
    import mathml2omml

    omml = mathml2omml.convert(latex2mathml.converter.convert(latex))
    # mathml2omml для \bar{} закрывает <m:groupChrPr> тегом </m:groupChr>
    # (tag mismatch в parse_xml) – исправляем
    omml = omml.replace("</m:groupChr><m:e>", "</m:groupChrPr><m:e>")
    # размер формулы = размеру основного текста (14 pt -> 28 полупунктов)
    rpr = ('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
           'w:cs="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>')
    omml = omml.replace("<m:r>", "<m:r>" + rpr)
    return omml.replace(
        "<m:oMath>",
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
        'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">',
        1)


def add_formula(doc, formula):
    """Формула по п. 2.4: по центру отдельной строкой, номер в скобках
    у правого края, расшифровка «где …» с новой строки без отступа."""
    p = doc.add_paragraph()
    _format_paragraph(p, indent=False, align=WD_ALIGN_PARAGRAPH.LEFT,
                      space_before=BLANK_LINE, space_after=BLANK_LINE)
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(8.25), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
    _style_run(p.add_run()).add_tab()
    try:
        p._p.append(parse_xml(_latex_to_omml(formula.latex)))
    except Exception:
        _style_run(p.add_run(formula.latex), italic=True)
        print(f"  предупреждение: LaTeX не сконвертирован в OMML, вставлен текстом: {formula.latex}")
    _style_run(p.add_run()).add_tab()
    _style_run(p.add_run(f"({formula.number})"))
    for line in formula.decoding.splitlines():
        _add_decoding_line(doc, line)


_VAR_SUB = re.compile(r"([A-Za-zА-Яа-я]+)_(\(?[A-Za-z0-9]+\)?)")
_VAR_TOKEN = re.compile(r"(?<![A-Za-z0-9_])[A-Za-z](?![A-Za-z0-9_])")


def _emit_runs(p, text, italic_all=False):
    """Переменные вида x_i выводятся курсивом с нижним индексом;
    при italic_all одиночные буквы тоже курсивные (левая часть до «–»)."""
    pos = 0
    for m in _VAR_SUB.finditer(text):
        if m.start() > pos:
            _emit_runs(p, text[pos:m.start()], italic_all)
        _style_run(p.add_run(m.group(1)), italic=True)
        _style_run(p.add_run(m.group(2))).font.subscript = True
        pos = m.end()
    tail = text[pos:]
    pos2 = 0
    for m in _VAR_TOKEN.finditer(tail):
        _style_run(p.add_run(tail[pos2:m.start()]))
        _style_run(p.add_run(m.group(0)), italic=True)
        pos2 = m.end()
    _style_run(p.add_run(tail[pos2:]))


def _add_decoding_line(doc, line):
    """Строка расшифровки формулы: «где t_avg – …» – переменные курсивом,
    индексы нижними."""
    text = line.strip()
    p = doc.add_paragraph()
    _format_paragraph(p, indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
    dash = text.find(" – ")
    left, right = (text[:dash], text[dash:]) if dash != -1 else (text, "")
    if left.startswith("где "):
        _style_run(p.add_run("где "))
        left = left[4:]
    for i, part in enumerate(re.split(r",\s*", left)):
        if i:
            _style_run(p.add_run(", "))
        m = _VAR_SUB.search(part)
        if m:
            _emit_runs(p, part[:m.start()], italic_all=True)
            _style_run(p.add_run(m.group(1)), italic=True)
            _style_run(p.add_run(m.group(2))).font.subscript = True
            _emit_runs(p, part[m.end():], italic_all=True)
        else:
            _emit_runs(p, part, italic_all=True)
    _emit_runs(p, right)


def setup_page(doc):
    for sec in doc.sections:
        _apply_page_setup(sec)


def configure_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = FONT_SIZE
    r_fonts = normal.element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        r_fonts.set(qn(attr), FONT_NAME)


def _substitute_tokens(doc, meta):
    """Подстановка {{token}} в параграфах шаблонов значениями из meta."""
    mapping = {
        "{{title}}": meta.title,
        "{{author}}": meta.author,
        "{{group}}": meta.group,
        "{{speciality}}": meta.speciality,
        "{{year}}": str(meta.year),
        "{{doc_type}}": meta.doc_type,
        "{{department}}": meta.department or "",
        "{{supervisor}}": meta.supervisor or "",
        "{{work_number}}": meta.work_number or "",
        "{{variant}}": meta.variant or "",
        "{{discipline}}": meta.discipline or "",
        "{{faculty}}": meta.faculty or "",
        "{{designation}}": meta.designation or "",
        "{{Doc_type}}": meta.doc_type.capitalize(),
        "{{DOC_TYPE}}": meta.doc_type.upper(),
        "{{TITLE}}": meta.title.upper(),
    }

    def _walk_paragraphs(parent):
        for p in parent.paragraphs:
            yield p
        for t in parent.tables:
            for row in t.rows:
                for cell in row.cells:
                    yield from _walk_paragraphs(cell)

    # токены-строки целиком опциональны: при пустом значении параграф удаляется
    optional = ("{{variant}}", "{{discipline}}", "{{faculty}}")
    for p in list(_walk_paragraphs(doc)):
        if any(t in p.text and not mapping[t] for t in optional):
            p._p.getparent().remove(p._p)
            continue
        for r in p.runs:
            for token, value in mapping.items():
                if token in r.text:
                    r.text = r.text.replace(token, value)


_CITY_LINE = re.compile(r"^\s*Минск\s+\d{4}\s*$")


def _pin_city_line(doc):
    """«Минск YYYY» – последняя строка титульного листа. Привязывается
    к нижнему краю текстовой области кадром (w:framePr): позиция не
    зависит от числа строк темы и подписей выше."""
    for p in doc.paragraphs:
        if _CITY_LINE.match(p.text):
            p_pr = p._p.get_or_add_pPr()
            frame = parse_xml(
                '<w:framePr xmlns:w="http://schemas.openxmlformats.org/'
                'wordprocessingml/2006/main" '
                f'w:w="{int(Mm(165).twips)}" w:h="0" w:hRule="auto" '
                'w:wrap="none" w:hSpace="0" w:vSpace="0" '
                'w:hAnchor="margin" w:vAnchor="margin" '
                'w:xAlign="center" w:yAlign="bottom"/>')
            # порядок pPr: framePr – после pageBreakBefore, до spacing/ind/jc
            anchor = None
            for child in p_pr:
                if child.tag.split("}")[1] in (
                        "pStyle", "keepNext", "keepLines", "pageBreakBefore"):
                    anchor = child
                else:
                    break
            if anchor is not None:
                anchor.addnext(frame)
            else:
                p_pr.insert(0, frame)
            return


def _apply_page_setup(section):
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin, section.right_margin = Mm(30), Mm(15)
    section.top_margin = section.bottom_margin = Mm(20)


def _add_page_number_footer(section):
    """Номер страницы в правом нижнем углу (п. 2.2.8)."""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _add_field(p, " PAGE ", "1")


def _insert_section_break_before(paragraph, sect_pr=None):
    """Завершает предыдущую секцию перед указанным параграфом —
    вставляет пустой параграф с копией sect_pr (по умолчанию финального)."""
    from copy import deepcopy
    body = paragraph._p.getparent()
    if sect_pr is None:
        sect_pr = body.find(qn("w:sectPr"))
    new_p = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    p_pr.append(deepcopy(sect_pr))
    new_p.append(p_pr)
    paragraph._p.addprevious(new_p)


def _add_field(paragraph, instr, placeholder=""):
    """Составное поле Word: begin / instrText / separate / текст / end."""
    def _fld(type_):
        r = _style_run(paragraph.add_run())
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), type_)
        r._r.append(fc)
    _fld("begin")
    r = _style_run(paragraph.add_run())
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    r._r.append(it)
    _fld("separate")
    _style_run(paragraph.add_run(placeholder))
    _fld("end")


def _pageref_field(paragraph, bookmark):
    """Поле PAGEREF — номер страницы закладки (обновляется по F9 в Word)."""
    _add_field(paragraph, f" PAGEREF {bookmark} \\h ", "0")


GLOSSARY_TITLE = "ПЕРЕЧЕНЬ УСЛОВНЫХ ОБОЗНАЧЕНИЙ, СИМВОЛОВ И ТЕРМИНОВ"


def _collect_toc(content):
    entries = []
    if content.glossary:
        entries.append((0, GLOSSARY_TITLE))
    for sec in content.sections:
        entries.append((0, f"{sec.number} {sec.title}".strip().rstrip(".")
                        if sec.number else sec.title.rstrip(".").upper()))
        for sub in sec.subsections:
            if not sub.title:  # продолжение предыдущего подраздела
                continue
            entries.append((1, f"{sub.number} {sub.title}".strip().rstrip(".")
                            if sub.number else sub.title.rstrip(".")))
    if content.conclusion:
        entries.append((0, "ЗАКЛЮЧЕНИЕ"))
    if content.sources:
        entries.append((0, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"))
    for app in content.appendices:
        entries.append((0, f"ПРИЛОЖЕНИЕ {app.letter}"))
    return [(lvl, txt, f"_toc_bm_{i}") for i, (lvl, txt) in enumerate(entries, 1)]


def add_toc(doc, toc_entries):
    """Содержание по п. 2.2.7: СОДЕРЖАНИЕ по центру, отточие до номера
    страницы справа, соподчинение смещением вправо."""
    p = add_structural_heading(doc, "СОДЕРЖАНИЕ", page_break=True)
    _attach_bookmark(p, "_main_start")
    for level, text, bm in toc_entries:
        p = doc.add_paragraph()
        _format_paragraph(p, indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
        p.paragraph_format.left_indent = Cm(1.0) * level
        p.paragraph_format.tab_stops.add_tab_stop(
            TEXT_WIDTH, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        _style_run(p.add_run(text)).add_tab()
        _pageref_field(p, bm)


def add_appendix(doc, app, base_dir, *, bookmark=None):
    """Приложение по п. 2.7.3: с новой страницы, «ПРИЛОЖЕНИЕ А» по центру,
    тип в скобках, заголовок по центру."""
    p = add_paragraph(doc, f"ПРИЛОЖЕНИЕ {app.letter}", indent=False,
                      align=WD_ALIGN_PARAGRAPH.CENTER, bold=True)
    p.paragraph_format.page_break_before = True
    if bookmark:
        _attach_bookmark(p, bookmark)
    add_paragraph(doc, f"({app.type})", indent=False,
                  align=WD_ALIGN_PARAGRAPH.CENTER)
    add_paragraph(doc, app.title, indent=False, bold=True,
                  align=WD_ALIGN_PARAGRAPH.CENTER, space_after=BLANK_LINE)
    content = app.content
    candidate = (base_dir / content).resolve()
    if candidate.is_file() and candidate.suffix.lower() in (".txt", ".md"):
        content = candidate.read_text(encoding="utf-8")
    for line in content.splitlines():
        add_paragraph(doc, line)


def add_code_block(doc, text, base_dir):
    """Листинг кода: Courier New 9 pt, по левому краю, без абзацного
    отступа, одинарный интервал (по образцу лабораторных работ)."""
    candidate = (base_dir / text).resolve()
    if candidate.is_file():
        text = candidate.read_text(encoding="utf-8")
    for line in text.splitlines() or [""]:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        pf.first_line_indent = Cm(0)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        r = p.add_run(line if line else " ")
        r.font.name = CODE_FONT
        r.font.size = CODE_SIZE
        r_fonts = r._element.get_or_add_rPr().get_or_add_rFonts()
        for attr in ("w:ascii", "w:hAnsi", "w:cs"):
            r_fonts.set(qn(attr), CODE_FONT)
    add_paragraph(doc, "", indent=False)


def add_qa(doc, qa):
    """Контрольные вопросы: «N Вопрос?» полужирным, ответ обычным текстом."""
    for i, item in enumerate(qa, 1):
        add_paragraph(doc, f"{i} {item.q}", indent=True)
        add_paragraph(doc, item.a)


def _add_blocks(doc, container, base_dir):
    for formula in container.formulas:
        add_formula(doc, formula)
    for table in container.tables:
        add_table(doc, table)
    for figure in container.figures:
        add_figure(doc, figure, base_dir)
    if container.code:
        add_code_block(doc, container.code, base_dir)
    if container.qa:
        add_qa(doc, container.qa)


def add_lab_heading(doc, title):
    """Ненумерованный заголовок раздела лабораторной: прописными,
    полужирный, по центру, без разрыва страницы."""
    return add_paragraph(doc, title.upper(), indent=False,
                         align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                         space_before=BLANK_LINE, space_after=BLANK_LINE)


def add_lab_subheading(doc, title):
    """Подзаголовок в лабораторной: полужирный слева, без нумерации."""
    return add_paragraph(doc, title, indent=False,
                         align=WD_ALIGN_PARAGRAPH.LEFT, bold=True,
                         space_before=BLANK_LINE, space_after=BLANK_LINE)


def add_section_lab(doc, section, base_dir):
    add_lab_heading(doc, section.title)
    for para in section.paragraphs:
        add_paragraph(doc, para)
    _add_blocks(doc, section, base_dir)
    for sub in section.subsections:
        if sub.title:  # пустой title – продолжение предыдущего пункта без заголовка
            add_lab_subheading(doc, sub.title)
        for para in sub.paragraphs:
            add_paragraph(doc, para)
        _add_blocks(doc, sub, base_dir)


def add_section(doc, section, base_dir, bookmarks):
    if section.number:
        add_section_heading(doc, section.number, section.title,
                            bookmark=_next_bm(bookmarks))
    else:  # ВВЕДЕНИЕ и т. п.: по центру прописными (п. 1.2.11)
        add_structural_heading(doc, section.title, page_break=True,
                               bookmark=_next_bm(bookmarks))
    for para in section.paragraphs:
        add_paragraph(doc, para)
    _add_blocks(doc, section, base_dir)
    for sub in section.subsections:
        if sub.title:  # пустой title – продолжение подраздела без заголовка
            add_subsection_heading(doc, sub.number or "", sub.title,
                                   bookmark=_next_bm(bookmarks))
        for para in sub.paragraphs:
            add_paragraph(doc, para)
        _add_blocks(doc, sub, base_dir)


def add_conclusion(doc, text, *, bookmark=None):
    """Заключение: с новой страницы, заголовок по центру прописными (п. 1.2.15)."""
    add_structural_heading(doc, "ЗАКЛЮЧЕНИЕ", page_break=True, bookmark=bookmark)
    add_paragraph(doc, text)


def add_sources(doc, sources, *, bookmark=None):
    """Список источников: с новой страницы, по центру, [n] по ГОСТ 7.1-2003
    в порядке упоминания в тексте (п. 2.8.1, 2.8.3)."""
    add_structural_heading(doc, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
                           page_break=True, bookmark=bookmark)
    for src in sorted(sources, key=lambda s: s.id):
        add_paragraph(doc, f"[{src.id}] {src.text}")


def _enable_update_fields(doc):
    """Word обновит PAGEREF-поля содержания при открытии документа."""
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    doc.settings.element.append(upd)


def _new_body_doc():
    doc = Document()
    setup_page(doc)
    configure_styles(doc)
    return doc


def _render_abstract(content):
    """Реферат — идёт вторым листом, после титульника (п. 1.2.5)."""
    doc = _new_body_doc()
    add_structural_heading(doc, "РЕФЕРАТ", page_break=True)
    for line in content.abstract.splitlines():
        add_paragraph(doc, line)
    return doc


def _render_lab(content, base_dir):
    """Лабораторная работа: титул, затем сразу ненумерованные разделы
    (цель, теория, задание, листинг, результаты, контрольные вопросы, вывод).
    Реферат, содержание, список источников и приложения не выводятся."""
    doc = _new_body_doc()
    for section in content.sections:
        add_section_lab(doc, section, base_dir)
    # титульный лист заканчивается «Минск год», текст начинается с новой страницы
    first = next(p for p in doc.paragraphs if p.text.strip())
    first.paragraph_format.page_break_before = True
    first.paragraph_format.space_before = Pt(0)
    if content.conclusion:
        add_lab_heading(doc, "ВЫВОД")
        add_paragraph(doc, content.conclusion)
    return doc


def _render_body(content, base_dir):
    """Основная часть записки: содержание → разделы → заключение →
    источники → приложения."""
    doc = _new_body_doc()
    toc = _collect_toc(content)
    bookmarks = iter(bm for _, _, bm in toc)
    add_toc(doc, toc)
    if content.glossary:
        add_structural_heading(doc, GLOSSARY_TITLE, page_break=True,
                               bookmark=_next_bm(bookmarks))
        for line in content.glossary:
            add_paragraph(doc, line)
    for section in content.sections:
        add_section(doc, section, base_dir, bookmarks)
    if content.conclusion:
        add_conclusion(doc, content.conclusion, bookmark=_next_bm(bookmarks))
    if content.sources:
        add_sources(doc, content.sources, bookmark=_next_bm(bookmarks))
    for app in content.appendices:
        add_appendix(doc, app, base_dir, bookmark=_next_bm(bookmarks))
    return doc


def build(content, out_path, base_dir):
    from docxcompose.composer import Composer

    is_lab = content.meta.doc_type == "лабораторная"

    if is_lab:
        body = _render_lab(content, base_dir)
        tmp2 = out_path.parent / (out_path.stem + ".body.tmp.docx")
        body.save(tmp2)

        project_dir = Path(__file__).resolve().parent
        composer = Composer(Document(project_dir / "templates/title_page.docx"))
        composer.append(Document(tmp2))
        final = composer.doc
        _substitute_tokens(final, content.meta)
        _pin_city_line(final)
        for sec in final.sections:
            _apply_page_setup(sec)
        final.save(out_path)
        tmp2.unlink(missing_ok=True)
        return

    from copy import deepcopy

    project_dir = Path(__file__).resolve().parent
    is_kp = content.meta.doc_type in ("КП", "курсовая")
    title_tpl = project_dir / "templates/title_page.docx"
    if is_kp and (project_dir / "templates/title_page_kp.docx").is_file():
        title_tpl = project_dir / "templates/title_page_kp.docx"
        # курсовая работа (а не проект) – отдельный шаблон титула
        if (project_dir / "templates/title_page_kr.docx").is_file() and \
                " КР " in (content.meta.designation or ""):
            title_tpl = project_dir / "templates/title_page_kr.docx"

    # задание на проектирование — элемент ДП/курсовой; для лабораторной не нужно.
    # meta.task_page — готовый бланк кафедры: идёт отдельной секцией со своими полями
    task_doc, task_sect = None, None
    if content.meta.task_page:
        task_doc = Document(str((base_dir / content.meta.task_page).resolve()))
        task_sect = deepcopy(task_doc.element.body.find(qn("w:sectPr")))
        # ссылки на колонтитулы бланка (r:id) в итоговом документе недействительны
        for tag in ("w:headerReference", "w:footerReference", "w:titlePg"):
            for el in task_sect.findall(qn(tag)):
                task_sect.remove(el)
    elif (project_dir / "templates/task_page.docx").is_file() and \
            content.meta.doc_type in ("ДП", "ДР", "КП", "курсовая"):
        task_doc = Document(project_dir / "templates/task_page.docx")

    abstract = _render_abstract(content)
    if content.meta.task_blank_pages:
        # бланк задания вкладывается вручную: оставляем под него пустые листы
        task_doc = None
        for _ in range(content.meta.task_blank_pages):
            add_paragraph(abstract, "", indent=False).paragraph_format.page_break_before = True
    if task_sect is not None:  # реферат закрывает секцию со стандартными полями
        end = abstract.add_paragraph()
        end._p.get_or_add_pPr().append(
            deepcopy(abstract.element.body.find(qn("w:sectPr"))))
    body = _render_body(content, base_dir)
    tmp1 = out_path.parent / (out_path.stem + ".abs.tmp.docx")
    tmp2 = out_path.parent / (out_path.stem + ".body.tmp.docx")
    abstract.save(tmp1)
    body.save(tmp2)

    composer = Composer(Document(title_tpl))
    composer.append(Document(tmp1))
    if task_doc is not None:
        composer.append(task_doc)
    composer.append(Document(tmp2))
    final = composer.doc
    _substitute_tokens(final, content.meta)
    _pin_city_line(final)

    # п. 2.2.8: титул/реферат/задание входят в нумерацию, но без номера;
    # разрыв секции вставляем перед СОДЕРЖАНИЕМ, номера — во второй секции
    main_heading = None
    for p in final.paragraphs:
        if p._p.findall(f'.//{qn("w:bookmarkStart")}[@{qn("w:name")}="_main_start"]'):
            main_heading = p
            break
    if main_heading is not None:
        _insert_section_break_before(main_heading, task_sect)
        main_heading.paragraph_format.page_break_before = False
    for i, sec in enumerate(final.sections):
        if task_sect is not None and i == len(final.sections) - 2:
            continue  # секция бланка задания сохраняет свои поля
        _apply_page_setup(sec)
    if len(final.sections) > 1:
        _add_page_number_footer(final.sections[-1])
    _enable_update_fields(final)
    final.save(out_path)
    tmp1.unlink(missing_ok=True)
    tmp2.unlink(missing_ok=True)


def _check_figure_boundaries(content):
    """Раздел/подраздел не должен начинаться и заканчиваться рисунком:
    подпись «Рисунок N – …» текстом не считается, после рисунка нужен
    абзац текста. Проверяется по логическим подразделам (нумерованный
    + его безымянные продолжения). Возвращает список нарушений."""
    def _starts_with_fig(u):
        return bool(u.figures) and not (u.paragraphs or u.formulas or u.tables)

    def _ends_with_fig(u):
        return bool(u.figures) and not (u.code or u.qa)

    issues = []
    for sec in content.sections:
        sname = sec.number or f"«{sec.title[:40]}»"
        if _starts_with_fig(sec):
            issues.append(f"раздел {sname}: начинается рисунком")
        label = f"раздел {sname} (вводная часть)"
        prev = sec
        for u in sec.subsections:
            if u.number or u.title:
                if _ends_with_fig(prev):
                    issues.append(f"{label}: заканчивается рисунком")
                label = f"подраздел {(u.number + ' ') if u.number else ''}{u.title}".strip()
                if _starts_with_fig(u):
                    issues.append(f"{label}: начинается рисунком")
            prev = u
        if _ends_with_fig(prev):
            issues.append(f"{label}: заканчивается рисунком")
    return issues


def word_postprocess(out_path):
    """«Продолжение таблицы N» и обновление полей средствами Word
    (scripts/word_postprocess.vbs). Без Word шаг пропускается."""
    import subprocess
    import tempfile
    if sys.platform != "win32":
        print("  Word недоступен: «Продолжение таблицы» не расставлено")
        return
    vbs = Path(__file__).resolve().parent / "scripts" / "word_postprocess.vbs"
    with tempfile.TemporaryDirectory() as tmp:
        tmp_vbs = Path(tmp) / "pp.vbs"  # cscript читает исходник в UTF-16
        tmp_vbs.write_text(vbs.read_text(encoding="utf-8"), encoding="utf-16")
        res = subprocess.run(["cscript", "//nologo", str(tmp_vbs), str(out_path.resolve())],
                             capture_output=True, text=True, encoding="cp866", errors="replace")
    if res.returncode != 0 or "pages:" not in res.stdout:
        print("  предупреждение: постобработка в Word не выполнена:",
              (res.stdout + res.stderr).strip())
    else:
        print("  Word:", res.stdout.strip())


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="content.json → .docx по СТП БГУИР 01-2024")
    ap.add_argument("--input", required=True, help="путь к content.json")
    ap.add_argument("--output", required=True, help="путь к .docx")
    ap.add_argument("--no-word", action="store_true",
                    help="не запускать постобработку в Word (продолжения таблиц, поля)")
    args = ap.parse_args()

    try:
        raw = json.loads(Path(args.input).read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as e:
        print(f"Ошибка чтения {args.input}: {e}", file=sys.stderr)
        return 2

    try:
        content = Content.model_validate(raw)
    except ValidationError as e:
        print("content.json не прошёл валидацию:", file=sys.stderr)
        print(e, file=sys.stderr)
        return 2

    found = sorted({ch for ch in json.dumps(raw, ensure_ascii=False) if ch in NON_KEYBOARD})
    if found:
        print("предупреждение: в тексте есть символы не с клавиатуры: " + " ".join(found))

    for issue in _check_figure_boundaries(content):
        print("предупреждение:", issue)

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    build(content, out_path, Path(args.input).resolve().parent)
    if content.meta.doc_type != "лабораторная" and not args.no_word:
        word_postprocess(out_path)
    print(f"OK: {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
