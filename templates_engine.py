"""Готовые страницы-образцы (шаблоны).

Некоторые страницы договоров — всегда одни и те же формы с надписью «ОБРАЗЕЦ»
(например, «Объединенный Акт приемки-передачи»). Их не переводим из PDF каждый раз,
а вставляем заранее аккуратно свёрстанный шаблон из папки templates/ и подставляем в него
то, что меняется от договора к договору: номер и дату договора, продавца, подписантов.

Шаблон вставляется, только если текст страниц PDF (без подставляемых значений)
в точности совпадает с тем, по которому шаблон делался. Если форму в CRM поменяли —
страницы переводятся как обычно, чтобы в документ не попал устаревший текст.
"""

import copy
import hashlib
import io
import json
import os
import re

TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")

# поля, которые меняются от договора к договору
FIELD_RULES = ("номер_договора", "дата_договора", "покупатель", "подписант_покупателя", "продавец",
               "подписант_продавца")

HEAD_RE = re.compile(r"(Приложение\s*№\s*\d+\s*к\s*Договору\s+купли-продажи\s*№\s*)(\S+)(\s+от\s+)(\d{2}\.\d{2}\.\d{4})")
PAGE_NO_RE = re.compile(r"^\s*\d+\s*/\s*\d+\s*$")
SIGNER_PREFIX = "ФИО Подписанта /"


def _lines(page):
    """Строки страницы: список (bbox, [span, …]) горизонтального текста.

    Куски текста собираются в строки по высоте (базовой линии), а не так, как их сгруппировал PDF:
    если номер договора или ФИО вписаны в форму отдельным куском, строка всё равно остаётся целой.
    Куски одной высоты, далеко разнесённые по горизонтали (колонки), — разные строки."""
    spans = []
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            if abs(l["dir"][0]) < 0.99:
                continue
            spans += [s for s in l["spans"] if s["text"].strip()]
    spans.sort(key=lambda s: (round(s["origin"][1] / 2), s["bbox"][0]))
    rows = []
    for s in spans:
        if rows and abs(rows[-1][-1]["origin"][1] - s["origin"][1]) <= 2.0:
            rows[-1].append(s)
        else:
            rows.append([s])
    out = []
    for row in rows:
        row.sort(key=lambda s: s["bbox"][0])
        cur = [row[0]]
        for s in row[1:]:
            if s["bbox"][0] - cur[-1]["bbox"][2] > 25 or s["text"].strip().startswith(SIGNER_PREFIX):
                out.append(cur)
                cur = [s]
            else:
                cur.append(s)
        out.append(cur)
    res = []
    for sp in out:
        bb = (min(s["bbox"][0] for s in sp), min(s["bbox"][1] for s in sp),
              max(s["bbox"][2] for s in sp), max(s["bbox"][3] for s in sp))
        res.append((bb, sp))
    res.sort(key=lambda x: (round(x[0][1] / 2), x[0][0]))
    return res


def _line_text(spans):
    return "".join(s["text"] for s in spans)


def _key(pi, s):
    return (pi, round(s["bbox"][0]), round(s["bbox"][1]))


def _fields_with_spans(pages):
    """Значения полей и «адреса» кусков текста, где они стоят. None — если форма не та."""
    vals, skip = {}, set()
    # номер и дата договора — в строке «Приложение № … к Договору купли-продажи № … от …»
    for bbox, spans in _lines(pages[0])[:3]:
        m = HEAD_RE.search(_line_text(spans))
        if m:
            vals["номер_договора"] = (m.group(2), spans[0]["color"])
            vals["дата_договора"] = (m.group(4), spans[0]["color"])
            break
    else:
        return None, None
    # блок «ФОРМА СОГЛАСОВАНА» на последней странице формы
    last_i = len(pages) - 1
    lines = _lines(pages[last_i])
    head = next((bb for bb, sp in lines if _line_text(sp).strip() == "ФОРМА СОГЛАСОВАНА"), None)
    if head is None:
        return None, None
    below = [(bb, sp) for bb, sp in lines if head[3] - 1 <= bb[1] <= head[3] + 90]
    cols = {}
    for bb, sp in below:
        t = _line_text(sp).strip()
        if t in ("Покупатель:", "Продавец:"):
            cols[t] = ((bb[0] + bb[2]) / 2, bb)
    if set(cols) != {"Покупатель:", "Продавец:"}:
        return None, None
    for role, org_key, signer_key in (("Покупатель:", "покупатель", "подписант_покупателя"),
                                      ("Продавец:", "продавец", "подписант_продавца")):
        cx, hb = cols[role]
        own = sorted([(bb, sp) for bb, sp in below if bb[1] > hb[1] + 1 and abs((bb[0] + bb[2]) / 2 - cx) < 90],
                     key=lambda x: x[0][1])
        # строка «ФИО Подписанта / …»
        sig = next(((bb, sp) for bb, sp in own if _line_text(sp).strip().startswith(SIGNER_PREFIX)), None)
        if sig is None:
            return None, None
        rest = [s for s in sig[1] if not s["text"].strip().startswith(SIGNER_PREFIX.rstrip("/").strip())]
        first = sig[1][0]
        tail = first["text"].split("/", 1)[1].strip() if "/" in first["text"] else ""
        sval = " ".join(x for x in [tail] + [s["text"].strip() for s in rest] if x)
        scol = (rest[0] if rest else first)["color"]
        vals[signer_key] = (sval, scol)
        for s in rest:
            skip.add(_key(last_i, s))
        # название организации — строки между заголовком роли и «ФИО Подписанта»
        org = [(bb, sp) for bb, sp in own if bb[1] < sig[0][1] - 1]
        vals[org_key] = (" ".join(_line_text(sp).strip() for _, sp in org), org[0][1][0]["color"] if org else 0)
        for _, sp in org:
            for s in sp:
                skip.add(_key(last_i, s))
    return vals, skip


def extract_fields(pages):
    vals, _ = _fields_with_spans(pages)
    return {k: v[0] for k, v in vals.items()} if vals else None


def page_fingerprint(pages, values=None) -> str | None:
    """Отпечаток текста формы без подставляемых значений и номеров страниц."""
    vals, skip = _fields_with_spans(pages)
    if vals is None:
        return None
    parts = []
    for pi, page in enumerate(pages):
        for bbox, spans in _lines(page):
            kept = [s for s in spans if _key(pi, s) not in skip]
            t = _line_text(kept)
            if pi == 0:
                t = HEAD_RE.sub(lambda m: m.group(1) + "{}" + m.group(3) + "{}", t)
            if SIGNER_PREFIX in t:
                t = t.split("/", 1)[0] + "/"
            if not t.strip() or PAGE_NO_RE.match(t):
                continue
            parts.append(t)
    norm = re.sub(r"\s+", " ", " ".join(parts)).strip()
    return hashlib.sha1(norm.encode("utf-8")).hexdigest()


# ----------------------------------------------------------------- поиск форм в договоре
def load_templates(folder: str = TEMPLATES_DIR):
    path = os.path.join(folder, "templates.json")
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        items = json.load(f)
    for it in items:
        it["path"] = os.path.join(folder, it["file"])
    return [it for it in items if os.path.exists(it["path"])]


def find_template_groups(src, pnos, has_watermark):
    """{первая страница: (шаблон, значения полей с цветом, число страниц)} для форм, которые узнали."""
    templates = load_templates()
    found = {}
    if not templates:
        return found
    pos = {p: i for i, p in enumerate(pnos)}
    i = 0
    while i < len(pnos):
        hit = None
        for t in templates:
            n = t["pages"]
            group = pnos[i:i + n]
            if len(group) < n or group != list(range(group[0], group[0] + n)):
                continue
            if not all(has_watermark.get(p) for p in group):
                continue
            pages = [src[p] for p in group]
            try:
                vals, _ = _fields_with_spans(pages)
                fp = page_fingerprint(pages) if vals else None
            except Exception:
                fp = None
            if fp and fp == t["fingerprint"]:
                hit = (t, vals, n)
                break
        if hit:
            found[pnos[i]] = hit
            i += hit[2]
        else:
            i += 1
    return found


# ----------------------------------------------------------------- вставка в документ Word
def _fill(el, values):
    """Подставить значения в поля {{…}}; цвет значения — как в PDF (белый остаётся белым)."""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn

    for t in el.iter(qn("w:t")):
        text = t.text or ""
        if "{{" not in text:
            continue
        color = None
        for name, (val, col) in values.items():
            mark = "{{" + name + "}}"
            if mark in text:
                text = text.replace(mark, val)
                color = col
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if color:
            r = t.getparent()
            rpr = r.find(qn("w:rPr"))
            if rpr is None:
                rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
                r.insert(0, rpr)
            for old in rpr.findall(qn("w:color")):
                rpr.remove(old)
            rpr.append(parse_xml(f'<w:color {nsdecls("w")} w:val="{color:06X}"/>'))


def open_template(tpl):
    from docx import Document
    return Document(tpl["path"])


def insert_body(doc, tdoc, values):
    """Содержимое шаблона — в конец документа (перед настройками последнего раздела)."""
    from docx.oxml.ns import qn

    body = doc.element.body
    sentinel = body.find(qn("w:sectPr"))
    for el in tdoc.element.body:
        if el.tag == qn("w:sectPr"):
            continue
        new = copy.deepcopy(el)
        _fill(new, values)
        sentinel.addprevious(new)


def apply_section(sec, tdoc):
    """Размер страницы, ориентация и поля — как в шаблоне."""
    t = tdoc.sections[0]
    sec.orientation = t.orientation
    sec.page_width, sec.page_height = t.page_width, t.page_height
    sec.left_margin, sec.right_margin = t.left_margin, t.right_margin
    sec.top_margin, sec.bottom_margin = t.top_margin, t.bottom_margin
    sec.header_distance, sec.footer_distance = t.header_distance, t.footer_distance


def copy_header(sec, tdoc, uid: int):
    """Шапка шаблона (в ней подложка «ОБРАЗЕЦ») — в шапку раздела, с картинками."""
    from docx.oxml.ns import qn

    src_hdr = tdoc.sections[0].header
    sec.header.is_linked_to_previous = False
    dst = sec.header._element
    for el in list(dst):
        dst.remove(el)
    R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
    for el in src_hdr._element:
        new = copy.deepcopy(el)
        for blip in new.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            rid = blip.get(R_EMBED)
            if rid:
                blob = src_hdr.part.related_parts[rid].blob
                new_rid, _ = sec.header.part.get_or_add_image(io.BytesIO(blob))
                blip.set(R_EMBED, new_rid)
        for dp in new.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
            dp.set("id", str(uid))
            uid += 1
        dst.append(new)
    if dst.find(qn("w:p")) is None:
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        dst.append(parse_xml(f'<w:p {nsdecls("w")}/>'))
    return uid
