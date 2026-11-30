"""Расставляет служебные элементы .docx в порядке, который требует стандарт (Word к этому строг).

Word отказывается открывать файл («нечитаемое содержимое»), если, например, в свойствах абзаца
граница стоит после интервалов. LibreOffice к этому снисходителен, Word — нет.
"""
from docx.oxml.ns import qn

_ORDER = {
    "pPr": ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
            "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
            "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
            "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
            "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
            "sectPr", "pPrChange"],
    "rPr": ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
            "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
            "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
            "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"],
    "tblPr": ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
              "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
              "tblCaption", "tblDescription"],
    "tcPr": ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
             "textDirection", "tcFitText", "vAlign", "hideMark"],
    "trPr": ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight",
             "tblHeader", "tblCellSpacing", "jc", "hidden"],
    "tcBorders": ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl"],
    "pBdr": ["top", "left", "bottom", "right", "between", "bar"],
    "tcMar": ["top", "start", "left", "bottom", "end", "right"],
    "tblCellMar": ["top", "start", "left", "bottom", "end", "right"],
    "sectPr": ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar",
               "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote",
               "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"],
}
_W = qn("w:pPr").split("}")[0] + "}"
_RANK = {_W + parent: {_W + name: i for i, name in enumerate(names)} for parent, names in _ORDER.items()}


def normalize(root) -> None:
    """Переупорядочивает детей известных элементов по схеме; дубликаты оставляет последний."""
    for el in root.iter(*_RANK.keys()):
        rank = _RANK[el.tag]
        kids = list(el)
        # повторяющиеся одиночные элементы (например, два vAlign) — оставляем последний
        seen = {}
        for k in kids:
            if k.tag in rank and k.tag not in (_W + "headerReference", _W + "footerReference"):
                seen[k.tag] = k
        keep = [k for k in kids if k.tag not in seen or seen[k.tag] is k
                or k.tag in (_W + "headerReference", _W + "footerReference")]
        keep.sort(key=lambda k: rank.get(k.tag, 999))
        for k in kids:
            el.remove(k)
        for k in keep:
            el.append(k)


def normalize_document(doc) -> None:
    normalize(doc.element)
    # в стандартном шаблоне python-docx у масштаба нет обязательного атрибута percent
    zoom = doc.settings.element.find(qn("w:zoom"))
    if zoom is not None and zoom.get(qn("w:percent")) is None:
        zoom.set(qn("w:percent"), "100")
    for sec in doc.sections:
        for part in (sec.header, sec.footer):
            try:
                if not part.is_linked_to_previous:
                    normalize(part._element)
            except Exception:
                pass
