"""Сборка эталонных страниц-образцов (шаблонов) для конвертера.

Страницы с надписью «ОБРАЗЕЦ» в договорах купли-продажи — это всегда одни и те же формы
(Приложение № 2 «Объединенный Акт приемки-передачи» и Приложение № 3 «Акт об устранении недостатков»).
Вместо того чтобы каждый раз переводить их из PDF, конвертер вставляет готовую аккуратную вёрстку
из папки templates/ и подставляет в неё то, что меняется от договора к договору
(номер и дата договора, продавец, подписанты).

Запуск (из корня репозитория):
    python3 tools/build_templates.py путь/к/договору.pdf

Нужен любой договор, где эти формы есть: из него берётся картинка подложки «ОБРАЗЕЦ»
и «отпечаток» текста страниц, по которому конвертер потом узнаёт формы.
Готовые .docx в templates/ можно открыть и поправить в Word — конвертер возьмёт их как есть,
главное не трогать поля вида {{номер_договора}}.
"""

import json
import os
import sys

import pymupdf
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from structured import _anchor_picture, _extract_watermark  # noqa: E402
from templates_engine import page_fingerprint, extract_fields, FIELD_RULES  # noqa: E402
from ooxml_order import normalize_document  # noqa: E402

FONT = "Tinkoff Sans"
SIZE = 9
L, C, R, J = (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT,
              WD_ALIGN_PARAGRAPH.JUSTIFY)


# ----------------------------------------------------------------- помощники вёрстки
def new_doc(landscape: bool, margins):
    doc = Document()
    body = doc.element.body
    for el in list(body):
        if el.tag != qn("w:sectPr"):
            body.remove(el)
    sec = doc.sections[0]
    w, h = (841.89, 595.3) if landscape else (595.3, 841.89)
    sec.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = Pt(w), Pt(h)
    sec.left_margin, sec.top_margin, sec.right_margin, sec.bottom_margin = (Pt(m) for m in margins)
    sec.header_distance, sec.footer_distance = Pt(20), Pt(14)
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.element.rPr.get_or_add_rFonts().set(qn("w:eastAsia"), FONT)
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        st.element.rPr.rFonts.set(qn(a), FONT)
    st.font.size = Pt(SIZE)
    st.font.color.rgb = RGBColor(0, 0, 0)
    pf = st.paragraph_format
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    return doc


def add_runs(p, parts, size=SIZE, bold=False):
    """parts: строка или список строк/кортежей (текст, {"b": True, "size": 8}). Поля {{…}} — отдельными кусками."""
    if isinstance(parts, str):
        parts = [parts]
    for part in parts:
        text, opt = (part, {}) if isinstance(part, str) else part
        r = p.add_run(text)
        r.font.name = FONT
        r.font.size = Pt(opt.get("size", size))
        r.font.bold = opt.get("b", bold) or None
    return p


def para(container, parts="", align=L, before=0, after=0, size=SIZE, bold=False, left=0, first=0, tabs=(),
         keep_next=False):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    if left:
        pf.left_indent = Pt(left)
    if first:
        pf.first_line_indent = Pt(first)
    for pos, kind in tabs:
        pf.tab_stops.add_tab_stop(Pt(pos), kind)
    if keep_next:
        pf.keep_with_next = True
    add_runs(p, parts, size, bold)
    return p


def table(container, widths, borders=True, indent=0):
    t = container.add_table(rows=0, cols=len(widths))
    tbl = t._tbl
    tblPr = tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(sum(widths) * 20)}" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblInd {nsdecls("w")} w:w="{int(indent * 20)}" w:type="dxa"/>'))
    tblPr.append(parse_xml(
        f'<w:tblCellMar {nsdecls("w")}><w:top w:w="20" w:type="dxa"/><w:left w:w="70" w:type="dxa"/>'
        f'<w:bottom w:w="20" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar>'))
    b = "single" if borders else "nil"
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>' + "".join(
            f'<w:{s} w:val="{b}" w:sz="4" w:space="0" w:color="000000"/>'
            for s in ("top", "left", "bottom", "right", "insideH", "insideV")) + "</w:tblBorders>"))
    grid = tbl.tblGrid
    for gc in list(grid):
        grid.remove(gc)
    for w in widths:
        grid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{int(w * 20)}"/>'))
    t._widths = widths
    return t


def row(t, cells, cant_split=True):
    """cells: список (содержимое, span). Содержимое — список абзацев: (parts, {align, ...})."""
    r = t.add_row()
    if cant_split:
        r._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    ci = 0
    for content, span in cells:
        cell = r.cells[ci]
        if span > 1:
            cell = cell.merge(r.cells[ci + span - 1])
        w = sum(t._widths[ci:ci + span])
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(w * 20)}" w:type="dxa"/>'))
        for p in list(cell.paragraphs):
            p._p.getparent().remove(p._p)
        for parts, opt in content:
            para(cell, parts, **opt)
        if not content:
            para(cell, "")
        ci += span
    return r


def P(parts, **opt):
    return (parts, opt)


def watermark(doc, wm):
    hdr = doc.sections[0].header
    hdr.is_linked_to_previous = False
    p = hdr.paragraphs[0]
    _anchor_picture(p.add_run(), wm.png, wm.x0, wm.y0, wm.x1 - wm.x0, wm.y1 - wm.y0, 9001)


def end_mark(doc):
    """Крошечный последний абзац: к нему конвертер прикрепит разрыв раздела, не добавляя пустую страницу."""
    p = doc.add_paragraph()
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:spacing {nsdecls("w")} w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'))
    p._p.get_or_add_pPr().append(parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'))


def lines_(*texts, **opt):
    return [P(t, **opt) for t in texts]


# ----------------------------------------------------------------- общие куски форм
def parties_rows(t, two_cols, j_left=L):
    """Шапка-таблица «к Договору … / Продавец, Покупатель, Лизингодатель, Лизингополучатель»."""
    row(t, [([P("к Договору купли-продажи [№ ___ от _________]", align=C), P("(далее – Договор)", align=C)], 1),
            ([P("к Договору лизинга [№ ___ от _________]", align=C), P("(далее – Договор лизинга)", align=C)], 1)])
    row(t, [([P(["[", ("Полное наименование Продавца", {"b": True}), "], именуемое в дальнейшем «Продавец», и"],
                align=j_left)], 1),
            ([P([("Общество с ограниченной ответственностью «Т-Лизинг»", {"b": True}),
                 ", именуемое в дальнейшем «Лизингодатель», и"], align=L)], 1)])
    row(t, [([P([("Общество с ограниченной ответственностью «Т-Лизинг»", {"b": True}),
                 ", именуемое в дальнейшем «Покупатель»,"], align=L)], 1),
            ([P(["[", ("Полное наименование Лизингополучателя", {"b": True}),
                 "], именуемое в дальнейшем «Лизингополучатель»,"], align=j_left)], 1)])
    row(t, [([P("составили настоящий Акт о нижеследующем:", align=C)], 2)])


def agreed_block(doc, widths, indent=0):
    """«ФОРМА СОГЛАСОВАНА» с подписантами — значения подставляются из PDF."""
    para(doc, "ФОРМА СОГЛАСОВАНА", align=C, bold=True, before=12, after=6, keep_next=True)
    t = table(doc, widths, borders=False, indent=indent)
    row(t, [([P("Покупатель:", align=C, bold=True), P("{{покупатель}}", align=C, bold=True),
              P(["ФИО Подписанта / ", "{{подписант_покупателя}}"], align=C), P("м.п.", align=C)], 1),
             ([P("Продавец:", align=C, bold=True), P("{{продавец}}", align=C, bold=True),
               P(["ФИО Подписанта / ", "{{подписант_продавца}}"], align=C), P("м.п.", align=C)], 1)])


# ----------------------------------------------------------------- Приложение № 2
def build_akt2(wm):
    doc = new_doc(True, (28, 50, 26, 26))
    watermark(doc, wm)
    para(doc, [("Приложение № 2 к Договору купли-продажи № ", {"b": True}), ("{{номер_договора}}", {"b": True}),
               (" от ", {"b": True}), ("{{дата_договора}}", {"b": True})])
    para(doc, "Форма (печатается с двух сторон независимо от количества листов)", size=11, before=16, left=2)
    para(doc, "Объединенный Акт приемки-передачи (далее – акт)", size=17, left=2)
    para(doc, ["г. Москва\t[«___»___________г.]"], before=6, after=8, left=2, tabs=[(731, WD_TAB_ALIGNMENT.RIGHT)])

    W = [389.5, 398]
    t = table(doc, W, indent=0)
    parties_rows(t, True)
    row(t, [([P("1. Во исполнение Договора Продавец передал, а Покупатель принял в собственность указанный ниже "
                "Товар, включая все принадлежности и документы, являющиеся неотъемлемой частью Договора.",
                align=J)], 1),
            ([P("1. Во исполнение Договора лизинга Лизингодатель передал, а Лизингополучатель принял во временное "
                "владение и пользование указанный ниже Предмет лизинга, включая все принадлежности и документы, "
                "являющиеся неотъемлемой частью Договора лизинга.", align=J)], 1)])
    dash = "_" * 52
    row(t, [([P("2. Покупатель произвел осмотр Товара включая все его принадлежности и документы.", align=J),
              P("□  2.1. Товар полностью соответствует условиям Договора. Покупатель не имеет претензий и замечаний "
                "к Товару, к его качеству, количеству, комплектности и документам на Товар.", align=J),
              P("□  2.2. Покупатель имеет претензии к Товару ввиду обнаружения при его осмотре "
                "недостатков/дефектов, указанных в п. 3.6. Договора, которые выражаются в следующем:", align=J),
              *lines_(dash, dash, dash, dash, before=2),
              P("(проставить отметку в соответствующем поле п.2.1 или п.2.2)", before=2),
              P("Продавец обязан устранить выявленные недостатки в сроки, установленные в п.3.6. Договора в "
                "зависимости от вида недостатков/дефектов. По факту устранения выявленных недостатков/дефектов "
                "стороны составят Акт устранения недостатков.", align=J, before=10)], 1),
             ([P("2. Лизингополучатель произвел осмотр Предмета лизинга включая все его принадлежности и "
                 "документы.", align=J),
               P("□  2.1. Предмет лизинга полностью соответствует условиям Договора лизинга. Лизингополучатель не "
                 "имеет претензий и замечаний к Предмету лизинга, к его качеству, количеству, комплексности и "
                 "документам на Предмет Лизинга.", align=J),
               P("□  2.2. Лизингополучатель имеет претензии к Предмету лизинга ввиду обнаружения при его осмотре "
                 "недостатков/дефектов, указанных в п. 3.6. Договора купли-продажи,  которые выражаются в "
                 "следующем:", align=J),
               *lines_(dash, dash, dash, dash, before=2),
               P("(проставить отметку в соответствующем поле п.2.1 или п.2.2)", before=2),
               P("Продавец обязан устранить выявленные недостатки в сроки, установленные в п.3.6. Договора "
                 "купли-продажи в зависимости от вида недостатков/дефектов. По факту устранения выявленных "
                 "недостатков/дефектов стороны составят Акт устранения недостатков.", align=J)], 1)])
    row(t, [([P("3.\tВместе с Товаром Покупателю переданы:", tabs=[(22, WD_TAB_ALIGNMENT.LEFT)], after=2),
              *lines_("Выписка из ЭПТС со статусом “действующий”;", "Счет-фактура иТОРГ-12/УПД;",
                      "Акт приемки-передачи;", "Сервисная/гарантийная книжка;",
                      "Руководство (инструкция) по эксплуатации (при наличии);", "2 (Два) комплекта ключей.",
                      after=1)], 1),
             ([P("3.  Вместе с Предметом лизинга Лизингополучателю переданы:", after=2),
               *lines_("Акт приемки-передачи;", "Сервисная/гарантийная книжка;",
                       "Руководство (инструкция) по эксплуатации (при наличии);", "1 (Один) комплект ключей.",
                       after=1)], 1)], cant_split=False)

    para(doc, "4. С момента подписания настоящего Акта право собственности на Товар (Предмет лизинга) переходит к "
              "Покупателю (Лизингодателю), а право владения и пользования, а также риск случайной гибели и "
              "повреждения Предмета лизинга – к Лизингополучателю.", align=J, before=4, left=2)
    para(doc, "5. Товар (Предмет лизинга):", left=2, keep_next=True)
    t = table(doc, [262, 493], indent=0)
    small = ("(по ЭПТС/по ЭПСМ)", {"size": 8})
    for label in ("№ ЭПТС/ЭПСМ", "Дата оформления ЭПТС/ЭПСМ", "Идентификационный номер", "Марка",
                  "Коммерческое наименование", "Цвет кузова (кабины, прицепа)", "Год изготовления"):
        row(t, [([P([label + " ", small, ":"])], 1), ([P("[__]")], 1)])
    row(t, [([P("Комплектация и дополнительное оборудование (при наличии):")], 1), ([P("[__]"), P("[__]")], 1)])
    para(doc, "6. Настоящий Акт составлен в 4 (Четырех) экземплярах: один – для Продавца, один для Покупателя "
              "(Лизингодателя) и два – для Лизингополучателя, и является неотъемлемой частью Договора и Договора "
              "лизинга.", align=J, before=2, left=2)
    para(doc, "7. Реквизиты и подписи:", left=2, keep_next=True)

    t = table(doc, [202, 192, 124, 269.5])
    row(t, [([P("Продавец", align=C, bold=True, before=3, after=3)], 1),
            ([P("Покупатель", align=C, bold=True, before=3, after=3)], 1),
            ([P("Лизингодатель", align=C, bold=True, before=3, after=3)], 1),
            ([P("Лизингополучатель", align=C, bold=True, before=3, after=3)], 1)])
    row(t, [([P("[Наименование Продавца]", before=2, after=2)], 1),
            ([P("ООО «Т-Лизинг»", align=C, before=2, after=2)], 1),
            ([P("ООО «Т-Лизинг»", align=C, before=2, after=2)], 1),
            ([P("[Наименование Лизингополучателя]", align=C, before=2, after=2)], 1)])
    row(t, [([P("ОГРН [___]", before=2, after=4)], 1), ([P("ОГРН 1237700276637", before=2, after=4)], 2),
            ([P("ОГРН [___]", before=2, after=4)], 1)])

    def signer(n):
        return [P("[Полномочия подписанта]", before=2), P("_" * n, before=6), P("[ФИО подписанта]", before=4, after=6)]
    row(t, [(signer(16), 1), (signer(17), 1), (signer(12), 1), (signer(19), 1)])
    row(t, [([P("м.п.", before=2, after=8)], 1), ([P("м.п.", before=2, after=8)], 2),
            ([P("м.п.", before=2, after=8)], 1)])

    agreed_block(doc, [340, 340], indent=0)
    end_mark(doc)
    return doc


# ----------------------------------------------------------------- Приложение № 3
def build_akt3(wm):
    doc = new_doc(False, (57, 50, 62, 40))
    watermark(doc, wm)
    para(doc, [("Приложение № 3 к Договору купли-продажи №", {"b": True}), ("{{номер_договора}}", {"b": True}),
               (" от ", {"b": True}), ("{{дата_договора}}", {"b": True})])
    para(doc, "Форма", size=11, before=18)
    para(doc, "АКТ", size=11, bold=True, align=C, before=12)
    para(doc, [("ОБ УСТРАНЕНИИ НЕДОСТАТКОВ ТОВАРА ", {"b": True}), "(далее – Акт)"], size=11, align=C)
    para(doc, "г. Москва\t«____» ____________________ г.", before=13, after=12, left=5,
          tabs=[(476, WD_TAB_ALIGNMENT.RIGHT)])

    t = table(doc, [225, 246], indent=5)
    parties_rows(t, True)

    hang = dict(left=5 + 13, first=-13 - 5 + 5, align=J, tabs=[(18, WD_TAB_ALIGNMENT.LEFT)])
    para(doc, "1.\tВ результате осмотра Товара по Договору были выявлены и указаны в Объединенном Акте "
              "приемки-передачи от _______ к Договору и к Договору лизинга следующие недостатки и повреждения:",
         before=16, after=14, **hang)
    t = table(doc, [148, 151, 172], indent=5)
    row(t, [([P("Наименование", align=C, bold=True, before=2, after=2)], 1),
            ([P("Модель, Марка", align=C, bold=True, before=2, after=2)], 1),
            ([P("VIN номер/заводской номер машины", align=C, bold=True, before=2, after=2)], 1)])
    row(t, [([P("", before=2, after=4)], 1), ([P("", before=2, after=4)], 1), ([P("", before=2, after=4)], 1)])
    para(doc, "", after=8)
    t = table(doc, [18, 453], indent=5)
    row(t, [([P("№", bold=True, before=2, after=2)], 1),
            ([P("Описание недостатка / повреждения:", align=C, bold=True, before=2, after=2)], 1)])
    for i in range(1, 5):
        row(t, [([P(str(i), before=2, after=2)], 1), ([P("", before=2, after=2)], 1)])

    para(doc, "2.\tНастоящим Стороны подтверждают, что все перечисленные выше недостатки и повреждения Товара "
              "устранены. Покупатель и Лизингополучатель не имеют претензий и замечаний к Товару, в том числе по "
              "качеству, количеству и комплектности и срокам устранения недостатков.", before=16, **hang)
    para(doc, "3.\tНастоящий Акт составлен в 4 (Четырех) экземплярах: один – для Продавца, один для Покупателя "
              "(Лизингодателя) и два – для Лизингополучателя, и является неотъемлемой частью Договора и Договора "
              "лизинга.", before=2, **hang)

    para(doc, "", after=14)
    t = table(doc, [128, 124, 124, 150], borders=False, indent=-24)
    row(t, [([P("Продавец", align=C, bold=True, after=4)], 1), ([P("Покупатель", align=C, bold=True, after=4)], 1),
            ([P("Лизингодатель", align=C, bold=True, after=4)], 1),
            ([P("Лизингополучатель", align=C, bold=True, after=4)], 1)])

    def signer(name, n):
        return [P(name, align=C), P("[Полномочия подписанта]", align=C, before=3), P("[ФИО подписанта]", align=C, before=3),
                P("_" * n, align=C, before=3)]
    row(t, [(signer("[Наименование Продавца]", 18), 1), (signer("ООО «Т-Лизинг»", 18), 1),
            (signer("ООО «Т-Лизинг»", 12), 1), (signer("[Наименование Лизингополучателя]", 18), 1)])
    row(t, [([P("м.п.", align=C, before=16)], 1), ([P("м.п.", align=C, before=16)], 2),
            ([P("м.п.", align=C, before=16)], 1)])

    agreed_block(doc, [240, 245], indent=0)
    end_mark(doc)
    return doc


TEMPLATES = [
    # id, файл, страницы-источники в образце (с 0), сборщик
    ("akt-priemki-peredachi", "Приложение 2 — Объединенный Акт приемки-передачи", build_akt2, 2),
    ("akt-ustraneniya-nedostatkov", "Приложение 3 — Акт об устранении недостатков", build_akt3, 1),
]


def find_pages(src: pymupdf.Document):
    """Где в образце-договоре стоят формы: по заголовкам на страницах с подложкой."""
    found = {}
    for pno in range(len(src)):
        text = src[pno].get_text()
        if "Объединенный Акт приемки-передачи" in text:
            found.setdefault("akt-priemki-peredachi", pno)
        if "ОБ УСТРАНЕНИИ НЕДОСТАТКОВ ТОВАРА" in text:
            found.setdefault("akt-ustraneniya-nedostatkov", pno)
    return found


def main(pdf_path):
    src = pymupdf.open(pdf_path)
    out_dir = os.path.join(ROOT, "templates")
    os.makedirs(out_dir, exist_ok=True)
    where = find_pages(src)
    index = []
    for tid, title, builder, npages in TEMPLATES:
        pno = where[tid]
        pages = [src[pno + k] for k in range(npages)]
        wm = _extract_watermark(pages[0])
        doc = builder(wm)
        normalize_document(doc)     # порядок настроек по стандарту — иначе Word может не открыть файл
        fname = tid + ".docx"
        doc.save(os.path.join(out_dir, fname))
        values = extract_fields(pages)
        if not values:
            raise SystemExit(f"{tid}: не нашёл поля в образце")
        index.append({
            "id": tid, "title": title, "file": fname, "pages": npages,
            "fingerprint": page_fingerprint(pages, values),
            "fields": sorted(FIELD_RULES),
        })
        print(f"{title}: страницы {pno + 1}–{pno + npages}, поля: {values}")
    with open(os.path.join(out_dir, "templates.json"), "w", encoding="utf-8") as f:
        json.dump(index, f, ensure_ascii=False, indent=2)
    print("Готово:", out_dir)


if __name__ == "__main__":
    main(sys.argv[1])
