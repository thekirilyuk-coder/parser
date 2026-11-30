"""Режим «Точная копия»: PDF → DOCX, где каждая страница выглядит как в оригинале.

Как это устроено:
  * каждая строка текста ставится в отдельную рамку (frame) ровно по координатам из PDF,
    с тем же шрифтом, размером, цветом, жирностью;
  * всё, что не текст (линии, рамки, заливки, логотипы, картинки), рисуется картинкой-подложкой
    за текстом;
  * одна страница PDF = одна страница Word (свой размер страницы, нулевые поля).

Текст остаётся редактируемым, но не «перетекает» между рамками, как в обычном документе.
Хорошо подходит для договоров, бланков, отчётов, выписок, счетов.
"""
from __future__ import annotations

import io
import re

import pymupdf
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

TWIP = 20          # 1 pt = 20 twips (единица измерения в Word)
EMU = 12700        # 1 pt = 12700 EMU (единица для картинок в Word)
BG_DPI = 200       # чёткость подложки с линиями и картинками


# ---------------------------------------------------------------- шрифты
class FontInfo:
    def __init__(self, family: str, data: bytes | None = None):
        self.family = family      # название шрифта для Word
        self.data = data          # готовый файл шрифта для встраивания (или None)


import os as _os

_FALLBACK_DIR = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "fonts")


def _fallback_for(name: str) -> str | None:
    n = name.lower()
    w = "Bold" if any(k in n for k in ("bold", "black", "heavy", "semibold", "demi")) else \
        "Medium" if "medium" in n else "Regular"
    path = _os.path.join(_FALLBACK_DIR, f"Inter-{w}.otf")
    return path if _os.path.exists(path) else None


def _fill_missing_glyphs(font, fallback_path: str) -> int:
    """Дописывает в урезанный шрифт из PDF буквы, которых в нём нет (ё, Ъ, …), из запасного шрифта.
    Размер подгоняется по высоте заглавных букв, чтобы новые буквы не выделялись."""
    from fontTools.pens.cu2quPen import Cu2QuPen
    from fontTools.pens.transformPen import TransformPen
    from fontTools.pens.ttGlyphPen import TTGlyphPen
    from fontTools.pens.boundsPen import BoundsPen
    from fontTools.ttLib import TTFont

    fb = TTFont(fallback_path)
    fb_cmap, fb_gs = fb.getBestCmap(), fb.getGlyphSet()
    cmap = font.getBestCmap() or {}
    gs = font.getGlyphSet()

    def cap_height(cm, glyphset):
        for ch in "HНIОEЕ":
            g = cm.get(ord(ch))
            if g:
                bp = BoundsPen(glyphset)
                glyphset[g].draw(bp)
                if bp.bounds:
                    return bp.bounds[3]
        return None

    h_src, h_fb = cap_height(cmap, gs), cap_height(fb_cmap, fb_gs)
    scale = (h_src / h_fb) if h_src and h_fb else font["head"].unitsPerEm / fb["head"].unitsPerEm

    glyf, hmtx = font["glyf"], font["hmtx"]

    def empty(gname):
        try:
            g = glyf[gname]          # обращение через [] распаковывает букву
        except KeyError:
            return True
        return g.numberOfContours == 0

    # нет в таблице символов, либо есть, но буква пустая (в PDF встроены только использованные буквы)
    missing = [cp for cp in fb_cmap
               if not chr(cp).isspace() and (cp not in cmap or empty(cmap[cp]))]
    if not missing:
        return 0
    order = font.getGlyphOrder()
    added = 0
    for cp in missing:
        gname = cmap.get(cp) or f"uni{cp:04X}"
        pen = TTGlyphPen(None)
        try:
            fb_gs[fb_cmap[cp]].draw(TransformPen(Cu2QuPen(pen, 1.0, reverse_direction=True), (scale, 0, 0, scale, 0, 0)))
            glyph = pen.glyph()
        except Exception:
            continue
        glyf[gname] = glyph
        if gname not in order:
            order.append(gname)
        glyph.recalcBounds(glyf)
        adv = round(fb_gs[fb_cmap[cp]].width * scale)
        hmtx.metrics[gname] = (adv, getattr(glyph, "xMin", 0))
        added += 1
        for t in font["cmap"].tables:
            if t.isUnicode() and (cp <= 0xFFFF or t.format in (12, 13)):
                t.cmap[cp] = gname
    font.setGlyphOrder(order)
    glyf.glyphOrder = order
    if "post" in font:
        font["post"].formatType = 3.0
    font["maxp"].numGlyphs = len(order)
    font["hhea"].numberOfHMetrics = len(order)
    return added


def _fix_font_for_word(buf: bytes, family: str) -> bytes | None:
    """Дописывает в шрифт из PDF служебные таблицы, без которых Word его не примет."""
    from fontTools.fontBuilder import FontBuilder
    from fontTools.ttLib import TTFont

    font = TTFont(io.BytesIO(buf))
    if "glyf" not in font or "cmap" not in font or not font.getBestCmap():
        return None
    fb = FontBuilder(font=font, isTTF=True)
    hhea = font["hhea"]
    upm = font["head"].unitsPerEm
    if "name" not in font:
        fb.setupNameTable({"familyName": family, "styleName": "Regular",
                           "uniqueFontIdentifier": family + " (from PDF)",
                           "fullName": family, "psName": re.sub(r"[^A-Za-z0-9-]", "", family) or "PDFFont"})
    if "OS/2" not in font:
        cmap = font.getBestCmap()
        fb.setupOS2(sTypoAscender=hhea.ascent, sTypoDescender=hhea.descent, sTypoLineGap=hhea.lineGap,
                    usWinAscent=max(hhea.ascent, 0), usWinDescent=abs(min(hhea.descent, 0)),
                    fsType=0, achVendID="PDF ", usFirstCharIndex=min(cmap), usLastCharIndex=min(max(cmap), 0xFFFF),
                    xAvgCharWidth=int(upm * 0.5), ulUnicodeRange1=0b111 | (1 << 9))  # латиница + кириллица
    else:
        font["OS/2"].fsType = 0
    if "post" not in font:
        fb.setupPost()
    fallback = _fallback_for(family)
    if fallback:
        try:
            _fill_missing_glyphs(font, fallback)
        except Exception:
            pass   # если не вышло — встраиваем как есть
    out = io.BytesIO()
    font.save(out)
    return out.getvalue()


def _fonts(doc: pymupdf.Document, embed: bool) -> dict[str, FontInfo]:
    """Для каждого шрифта PDF: под каким именем ставить его в Word и (если можно) сам файл шрифта."""
    fonts: dict[str, FontInfo] = {}
    for pno in range(len(doc)):
        for xref, ext, _type, basefont, *_ in doc.get_page_fonts(pno):
            short = basefont.split("+", 1)[-1]
            if short in fonts:
                continue
            info = None
            if embed and ext == "ttf":
                try:
                    data = _fix_font_for_word(doc.extract_font(xref)[-1], short)
                    if data:
                        info = FontInfo(short, data)
                except Exception:
                    info = None
            fonts[short] = info or FontInfo(_guess_family(short))
    return fonts


def _embed_fonts_into_docx(path: str, fonts: dict[str, FontInfo]) -> None:
    """Кладёт шрифты внутрь .docx (как делает сам Word при «Внедрить шрифты в файл»)."""
    import uuid
    import zipfile

    used = [f for f in fonts.values() if f.data]
    if not used:
        return
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}

    ct = files["[Content_Types].xml"].decode()
    if 'Extension="odttf"' not in ct:
        ct = ct.replace("<Default ", '<Default Extension="odttf" '
                        'ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/><Default ', 1)
    files["[Content_Types].xml"] = ct.encode()

    rels, entries = [], []
    for i, f in enumerate(used, 1):
        guid = str(uuid.uuid4()).upper()
        hexkey = guid.replace("-", "")
        key = bytes(int(hexkey[j:j + 2], 16) for j in range(30, -2, -2))
        data = bytearray(f.data)
        for j in range(32):
            data[j] ^= key[j % 16]
        files[f"word/fonts/font{i}.odttf"] = bytes(data)
        rels.append(f'<Relationship Id="rIdF{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                    f'relationships/font" Target="fonts/font{i}.odttf"/>')
        name = f.family.replace("&", "&amp;").replace('"', "&quot;")
        entries.append(f'<w:font w:name="{name}"><w:charset w:val="CC"/><w:family w:val="swiss"/>'
                       f'<w:pitch w:val="variable"/><w:embedRegular r:id="rIdF{i}" w:fontKey="{{{guid}}}"/></w:font>')

    files["word/_rels/fontTable.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels) + "</Relationships>").encode()

    ft = files["word/fontTable.xml"].decode()
    if "xmlns:r=" not in ft:
        ft = ft.replace("<w:fonts ", '<w:fonts xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
    ft = ft.replace("</w:fonts>", "".join(entries) + "</w:fonts>")
    files["word/fontTable.xml"] = ft.encode()

    st = files["word/settings.xml"].decode()
    if "embedTrueTypeFonts" not in st:
        # по стандарту метка идёт после этих элементов настроек
        before = ["writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
                  "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
                  "printFractionalCharacterWidth", "printFormsData"]
        pos = None
        for tag in before:
            for m in re.finditer(r"<w:%s\b[^>]*?(/>|>.*?</w:%s>)" % (tag, tag), st, flags=re.S):
                pos = max(pos or 0, m.end())
        if pos is None:
            pos = re.search(r"<w:settings[^>]*>", st).end()
        st = st[:pos] + "<w:embedTrueTypeFonts/>" + st[pos:]
    files["word/settings.xml"] = st.encode()

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)


_STYLE_SUFFIX = re.compile(
    r"[-,]?(Regular|Roman|Book|Bold|Italic|Oblique|Medium|Semibold|SemiBold|Demi|Light|"
    r"Thin|Black|Heavy|ExtraBold|UltraBold|Condensed|MT|PS)+$"
)


def _guess_family(name: str) -> str:
    base = _STYLE_SUFFIX.sub("", name) or name
    base = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base)  # TinkoffSans -> Tinkoff Sans
    return {"Helvetica": "Arial", "Times": "Times New Roman", "Courier": "Courier New"}.get(base, base)


def _weight(fontname: str, flags: int) -> tuple[bool, bool]:
    n = fontname.lower()
    bold = bool(flags & 16) or any(w in n for w in ("bold", "black", "heavy", "semibold", "demi", "medium"))
    italic = bool(flags & 2) or "italic" in n or "oblique" in n
    return bold, italic


# ---------------------------------------------------------------- подложка
def _background_png(src: pymupdf.Document, pno: int) -> bytes | None:
    """Страница без текста: только линии, заливки и картинки."""
    tmp = pymupdf.open()
    tmp.insert_pdf(src, from_page=pno, to_page=pno)
    page = tmp[0]
    if not page.get_drawings() and not page.get_images():
        return None
    for b in page.get_text("dict")["blocks"]:
        for line in b.get("lines", []):
            for s in line["spans"]:
                if s["text"].strip():
                    page.add_redact_annot(s["bbox"])
    page.apply_redactions(
        images=pymupdf.PDF_REDACT_IMAGE_NONE,
        graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
        text=pymupdf.PDF_REDACT_TEXT_REMOVE,
    )
    return page.get_pixmap(dpi=BG_DPI, alpha=False).tobytes("png")


def _anchor_picture(run, width_pt: float, height_pt: float):
    """Превращает обычную картинку в «за текстом», прижатую к левому верхнему углу страницы."""
    inline = run._r.find(".//" + qn("wp:inline"))
    graphic = inline.find(qn("a:graphic"))
    docpr = inline.find(qn("wp:docPr"))
    cx, cy = int(width_pt * EMU), int(height_pt * EMU)
    xml = (
        '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" '
        'locked="1" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
        "<wp:wrapNone/></wp:anchor>"
    )
    from docx.oxml import parse_xml

    anchor = parse_xml(xml)
    anchor.append(docpr)
    cnv = OxmlElement("wp:cNvGraphicFramePr")
    anchor.append(cnv)
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


# ---------------------------------------------------------------- текст
def _chunks(line: dict) -> list[list[dict]]:
    """Делит строку на куски, если между частями большой промежуток (колонки, «метка — значение»)."""
    spans = [s for s in line["spans"] if s["text"] != ""]
    out: list[list[dict]] = []
    for s in spans:
        if out:
            prev = out[-1][-1]
            gap = s["bbox"][0] - prev["bbox"][2]
            if gap <= max(prev["size"], s["size"]) * 0.9:
                out[-1].append(s)
                continue
        out.append([s])
    # убираем куски только из пробелов
    return [c for c in out if "".join(s["text"] for s in c).strip()]


def _set_frame(p, x_pt: float, y_pt: float):
    ppr = p._p.get_or_add_pPr()
    fr = OxmlElement("w:framePr")
    fr.set(qn("w:wrap"), "around")
    fr.set(qn("w:hAnchor"), "page")
    fr.set(qn("w:vAnchor"), "page")
    fr.set(qn("w:x"), str(round(x_pt * TWIP)))
    fr.set(qn("w:y"), str(round(y_pt * TWIP)))
    ppr.insert(0, fr)


def _tight(p, line_pt: float | None = None):
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.left_indent = pf.right_indent = pf.first_line_indent = Pt(0)
    if line_pt:
        pf.line_spacing = Pt(line_pt)
        from docx.enum.text import WD_LINE_SPACING

        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.widow_control = False


def _add_text(doc, chunk: list[dict], fonts: dict[str, FontInfo]):
    size = max(s["size"] for s in chunk)
    x0 = chunk[0]["bbox"][0]
    # верх рамки так, чтобы базовая линия текста совпала с PDF
    baseline = chunk[0]["origin"][1]
    line_h = size * 1.2
    y0 = baseline - size * 0.95   # верх строки ≈ базовая линия − высота букв

    p = doc.add_paragraph()
    _set_frame(p, x0, y0)
    _tight(p, line_h)

    for s in chunk:
        run = p.add_run(s["text"])
        f = run.font
        short = s["font"].split("+", 1)[-1]
        info = fonts.get(short) or FontInfo(_guess_family(short))
        fam = info.family
        f.name = fam
        rpr = run._r.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rfonts.set(qn(attr), fam)
        f.size = Pt(round(s["size"] * 2) / 2)
        if info.data:      # встроенный шрифт уже нужной толщины и начертания
            f.bold = f.italic = False
        else:
            f.bold, f.italic = _weight(short, s["flags"])
        c = s["color"]
        if c:
            from docx.shared import RGBColor

            f.color.rgb = RGBColor((c >> 16) & 255, (c >> 8) & 255, c & 255)
        rpr.append(OxmlElement("w:noProof"))  # без подчёркивания «ошибок» проверкой орфографии


def _setup_section(section, rect: pymupdf.Rect):
    section.page_width = Pt(rect.width)
    section.page_height = Pt(rect.height)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Pt(0))
    section.header_distance = section.footer_distance = Pt(0)
    section.orientation = 1 if rect.width > rect.height else 0


def _page_anchor_paragraph(doc):
    """Пустой крошечный абзац в начале страницы — к нему крепится подложка."""
    p = doc.add_paragraph()
    _tight(p, 1)
    r = p.add_run()
    r.font.size = Pt(1)
    return p


# ---------------------------------------------------------------- главное
def convert_exact(pdf_path: str, docx_path: str, password: str | None = None,
                  start: int = 0, end: int | None = None, embed_fonts: bool = True) -> None:
    src = pymupdf.open(pdf_path)
    if src.needs_pass:
        if not password or not src.authenticate(password):
            raise ValueError("Require password: PDF защищён паролем")

    fonts = _fonts(src, embed_fonts)
    doc = Document()
    body = doc.element.body
    for el in list(body):
        if el.tag != qn("w:sectPr"):
            body.remove(el)

    pages = range(start, min(end or len(src), len(src)))
    for i, pno in enumerate(pages):
        page = src[pno]
        rect = page.rect
        if i == 0:
            section = doc.sections[0]
        else:
            section = doc.add_section(WD_SECTION.NEW_PAGE)
        _setup_section(section, rect)

        anchor_p = _page_anchor_paragraph(doc)
        bg = _background_png(src, pno)
        if bg:
            run = anchor_p.add_run()
            run.add_picture(io.BytesIO(bg), width=Pt(rect.width), height=Pt(rect.height))
            _anchor_picture(run, rect.width, rect.height)

        for b in page.get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)["blocks"]:
            for line in b.get("lines", []):
                for chunk in _chunks(line):
                    _add_text(doc, chunk, fonts)

    from ooxml_order import normalize_document
    normalize_document(doc)   # порядок элементов по стандарту — иначе Word может не открыть файл
    doc.save(docx_path)
    if embed_fonts:
        _embed_fonts_into_docx(docx_path, fonts)
