"""Режим «Документ Word»: PDF → обычный редактируемый документ Word, похожий на оригинал.

В отличие от «Точной копии», здесь документ собирается заново из настоящих элементов Word:
  * текст — обычные абзацы, которые сами переносятся при правке;
  * таблицы — настоящие таблицы Word (сетка восстанавливается по линиям из PDF);
  * повторяющиеся на каждой странице элементы (номер страницы, подписи внизу) — колонтитулы,
    номер страницы — автоматическое поле Word;
  * поля страницы, отступы, интервалы, шрифты (встраиваются из PDF), цвета — как в оригинале.

Хорошо работает на договорах, отчётах и бланках из учётных систем.
"""
from __future__ import annotations

import io
import re
import statistics
from collections import Counter, defaultdict

import pymupdf
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

from exact import FontInfo, _embed_fonts_into_docx, _fonts, _guess_family, _weight

LIST_MARK = re.compile(r"^(\d{1,3}[.)](\d{1,3}[.)]?)*|[a-zа-я][.)]|[•·▪◦●–—-])$", re.I)
CLAUSE_NUM = re.compile(r"^\d{1,3}(\.\d{1,3})*\.?\s+\S")
PAGE_NUM = re.compile(r"^(?:стр\.?\s*|страница\s*|page\s*)?(\d+)(\s*(?:из|of|/)\s*)(\d+)$", re.I)


# =============================================================== извлечение
class Chunk:
    """Кусок текста на одной строке (без больших промежутков внутри)."""

    def __init__(self, spans: list[dict], line_bbox):
        spans = [dict(s) for s in spans]
        spans[0]["text"] = spans[0]["text"].lstrip()
        spans[-1]["text"] = spans[-1]["text"].rstrip()
        self.spans = [s for s in spans if s["text"]]
        self.x0 = min(s["bbox"][0] for s in spans)
        self.x1 = max(s["bbox"][2] for s in spans)
        self.y0 = min(s["bbox"][1] for s in spans)
        self.y1 = max(s["bbox"][3] for s in spans)
        self.base = spans[0]["origin"][1]
        self.size = max(s["size"] for s in self.spans)
        self.text = "".join(s["text"] for s in self.spans)

    @property
    def cy(self):
        return (self.y0 + self.y1) / 2

    def __repr__(self):
        return f"<{self.text[:30]!r} {self.x0:.0f},{self.y0:.0f}>"


class Rule:
    """Горизонтальная линия (объединённые отрезки на одной высоте)."""

    def __init__(self, y, segs, width, color):
        self.y = y
        self.segs = segs          # список (x0, x1)
        self.raw = list(segs)     # исходные отрезки (по ним видны границы ячеек)
        self.width = width
        self.color = color

    @property
    def x0(self):
        return min(a for a, _ in self.segs)

    @property
    def x1(self):
        return max(b for _, b in self.segs)

    def covers(self, x, tol=1.0):
        return any(a - tol <= x <= b + tol for a, b in self.segs)

    def covered_len(self, a, b):
        return sum(max(0, min(b, s1) - max(a, s0)) for s0, s1 in self.segs)


class Img:
    def __init__(self, bbox, png):
        self.x0, self.y0, self.x1, self.y1 = bbox
        self.png = png


def _extract_chunks(page) -> list[Chunk]:
    from exact import _chunks

    out = []
    for b in page.get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)["blocks"]:
        for line in b.get("lines", []):
            if line.get("dir", (1, 0))[0] < 0.99:      # повёрнутый текст пропускаем
                continue
            for ch in _chunks(line):
                c = Chunk(ch, line["bbox"])
                if c.spans:
                    out.append(c)
    return out


def _extract_rules(page) -> list[Rule]:
    segs = []
    for d in page.get_drawings():
        for it in d["items"]:
            if it[0] == "l":
                a, b = it[1], it[2]
                if abs(a.y - b.y) < 0.8 and abs(a.x - b.x) > 3:
                    col = d.get("color")
                    if col and sum(col) / 3 < 0.85:
                        segs.append((min(a.x, b.x), max(a.x, b.x), (a.y + b.y) / 2, d.get("width") or 0.5, col))
            elif it[0] == "re":
                r = it[1]
                fill = d.get("fill")
                if r.height <= 1.6 and r.width > 3 and fill and sum(fill) / 3 < 0.85:
                    segs.append((r.x0, r.x1, (r.y0 + r.y1) / 2, max(r.height, 0.5), fill))
    segs.sort(key=lambda s: (s[2], s[0]))
    rules: list[Rule] = []
    for x0, x1, y, w, col in segs:
        if rules and abs(rules[-1].y - y) <= 1.0:
            r = rules[-1]
            r.segs.append((x0, x1))
            r.raw.append((x0, x1))
            r.width = max(r.width, w)
        else:
            rules.append(Rule(y, [(x0, x1)], w, col))
    for r in rules:   # склеиваем касающиеся отрезки
        r.segs.sort()
        merged = [list(r.segs[0])]
        for a, b in r.segs[1:]:
            if a <= merged[-1][1] + 2.5:
                merged[-1][1] = max(merged[-1][1], b)
            else:
                merged.append([a, b])
        r.segs = [tuple(m) for m in merged]
    return rules


class VLine:
    """Вертикальная линия (граница колонки таблицы)."""

    def __init__(self, x, y0, y1, width, color):
        self.x, self.y0, self.y1, self.width, self.color = x, y0, y1, width, color


def _extract_vlines(page) -> list[VLine]:
    out = []
    for d in page.get_drawings():
        for it in d["items"]:
            if it[0] == "l":
                a, b = it[1], it[2]
                if abs(a.x - b.x) < 0.8 and abs(a.y - b.y) > 3:
                    col = d.get("color")
                    if col and sum(col) / 3 < 0.85:
                        out.append(VLine((a.x + b.x) / 2, min(a.y, b.y), max(a.y, b.y), d.get("width") or 0.5, col))
            elif it[0] == "re":
                r = it[1]
                fill = d.get("fill")
                if r.width <= 1.6 and r.height > 3 and fill and sum(fill) / 3 < 0.85:
                    out.append(VLine((r.x0 + r.x1) / 2, r.y0, r.y1, max(r.width, 0.5), fill))
    # склеиваем отрезки одной линии (на одном x, касаются по вертикали)
    out.sort(key=lambda v: (round(v.x), v.y0))
    merged: list[VLine] = []
    for v in out:
        m = merged[-1] if merged else None
        if m and abs(m.x - v.x) <= 1.0 and v.y0 <= m.y1 + 2.5:
            m.y1 = max(m.y1, v.y1)
            m.width = max(m.width, v.width)
        else:
            merged.append(v)
    return merged


def _extract_images(page) -> list[Img]:
    out = []
    for info in page.get_image_info():
        x0, y0, x1, y1 = info["bbox"]
        if x1 - x0 < 4 or y1 - y0 < 4:
            continue
        clip = pymupdf.Rect(x0, y0, x1, y1) & page.rect
        if clip.is_empty:
            continue
        pix = page.get_pixmap(clip=clip, dpi=220, alpha=False)
        out.append(Img((clip.x0, clip.y0, clip.x1, clip.y1), pix.tobytes("png")))
    return out


# =============================================================== водяные знаки («ОБРАЗЕЦ» и т.п.)
class Watermark:
    """Надпись-подложка: светлая крупная надпись поверх/под текстом страницы.

    В PDF она бывает нарисована контурами букв (векторная фигура) или набрана повёрнутым текстом.
    В Word переносится картинкой за текстом в колонтитуле — как обычная подложка Word:
    текст поверх остаётся редактируемым, а пометка стоит на месте на каждой странице раздела.
    """

    def __init__(self, bbox, png):
        self.x0, self.y0, self.x1, self.y1 = bbox
        self.png = png


def _is_light(rgb) -> bool:
    if not rgb:
        return False
    lum = sum(rgb[:3]) / 3
    return 0.45 <= lum <= 0.97


def _watermark_drawings(page):
    W, H = page.rect.width, page.rect.height
    out = []
    for d in page.get_drawings():
        if d["type"] not in ("f", "fs") or not _is_light(d.get("fill")):
            continue
        r = d["rect"]
        if r.width * r.height < 0.03 * W * H or len(d["items"]) < 40:
            continue
        if all(it[0] == "re" for it in d["items"]):      # заливка ячеек — не подложка
            continue
        out.append(d)
    return out


def _watermark_lines(page, body_size_guess=8.0):
    """Повёрнутый под углом (не 90°) светлый крупный текст."""
    out = []
    for b in page.get_text("dict")["blocks"]:
        for line in b.get("lines", []):
            dx, dy = line.get("dir", (1, 0))
            if abs(dx) > 0.97 or abs(dx) < 0.1:      # горизонтальный или вертикальный — не подложка
                continue
            spans = [s for s in line["spans"] if s["text"].strip()]
            if not spans:
                continue
            col = spans[0]["color"]
            rgb = (((col >> 16) & 255) / 255, ((col >> 8) & 255) / 255, (col & 255) / 255)
            if _is_light(rgb) and max(s["size"] for s in spans) >= body_size_guess * 2:
                out.append(line)
    return out


def _extract_watermark(page) -> Watermark | None:
    import math

    drs = _watermark_drawings(page)
    lines = _watermark_lines(page)
    if not drs and not lines:
        return None
    W, H = page.rect.width, page.rect.height
    tmp = pymupdf.open()
    pg = tmp.new_page(width=W, height=H)
    box = pymupdf.Rect()
    for d in drs:
        sh = pg.new_shape()
        for it in d["items"]:
            if it[0] == "l":
                sh.draw_line(it[1], it[2])
            elif it[0] == "c":
                sh.draw_bezier(it[1], it[2], it[3], it[4])
            elif it[0] == "re":
                sh.draw_rect(it[1])
            elif it[0] == "qu":
                sh.draw_quad(it[1])
        sh.finish(fill=d["fill"], color=None, even_odd=bool(d.get("even_odd")),
                  closePath=bool(d.get("closePath")), fill_opacity=d.get("fill_opacity") or 1)
        sh.commit()
        box |= d["rect"]
    for line in lines:
        dx, dy = line["dir"]
        ang = math.degrees(math.atan2(-dy, dx))
        for s in line["spans"]:
            if not s["text"].strip():
                continue
            col = s["color"]
            rgb = (((col >> 16) & 255) / 255, ((col >> 8) & 255) / 255, (col & 255) / 255)
            from exact import _FALLBACK_DIR
            import os
            ff = os.path.join(_FALLBACK_DIR, "Inter-Medium.otf")
            o = pymupdf.Point(s["origin"])
            pg.insert_text(o, s["text"], fontsize=s["size"], fontname="wm",
                           fontfile=ff if os.path.exists(ff) else None, color=rgb,
                           morph=(o, pymupdf.Matrix(ang)) if ang else None)
        box |= pymupdf.Rect(line["bbox"])
    box = (box + (-2, -2, 2, 2)) & pg.rect
    if box.is_empty:
        return None
    pix = pg.get_pixmap(clip=box, dpi=150, alpha=True)
    return Watermark((box.x0, box.y0, box.x1, box.y1), pix.tobytes("png"))


# =============================================================== колонтитулы
def _norm(t):
    return re.sub(r"\d+", "#", t.strip())


def _find_repeated(pages):
    """Элементы, которые стоят на одном и том же месте на большинстве страниц."""
    n = len(pages)
    if n < 2:
        return set(), set()
    need = max(2, int(n * 0.6 + 0.5))
    ck, rk = Counter(), Counter()
    for p in pages:
        for k in {(_norm(c.text), round(c.y0), round(c.x0 / 3)) for c in p["chunks"]}:
            ck[k] += 1
        for k in {(round(r.y), round(r.x0), round(r.x1)) for r in p["rules"]}:
            rk[k] += 1
    rep_c = {k for k, v in ck.items() if v >= need}
    rep_r = {k for k, v in rk.items() if v >= need}
    return rep_c, rep_r


# =============================================================== элементы страницы
class Para:
    kind = "para"

    def __init__(self, lines: list[list[Chunk]], page):
        self.lines = lines          # каждая строка — список кусков слева направо
        self.page = page
        self.bottom_rule: Rule | None = None
        self.continues = False       # продолжение абзаца с прошлой страницы

    @property
    def y0(self):
        return min(c.y0 for c in self.lines[0])

    @property
    def y1(self):
        return max(c.y1 for c in self.lines[-1])

    @property
    def chunks(self):
        return [c for l in self.lines for c in l]


class Table:
    kind = "table"

    def __init__(self, page):
        self.page = page
        self.edges: list[float] = []     # границы колонок по x
        self.rows: list[dict] = []       # {top, bottom, cells: {col: [chunks]}, span: {col: n}, vmerge:{col}, bottom_border:{col: rule}, top_border:{col: rule}}
        self.ruled = True
        self.header_rows = 0
        self.page_break_before = False

    @property
    def y0(self):
        return self.rows[0]["top"]

    @property
    def y1(self):
        return self.rows[-1]["bottom"]


class Picture:
    kind = "image"

    def __init__(self, img: Img, page):
        self.img, self.page = img, page
        self.y0, self.y1 = img.y0, img.y1


# =============================================================== таблицы с линиями
def _rule_groups(rules: list[Rule], chunks: list[Chunk], body_size: float, vlines: list[VLine] | None = None):
    wide = [r for r in rules if r.x1 - r.x0 >= 60]
    groups: list[list[Rule]] = []
    for r in wide:
        if groups:
            g = groups[-1]
            gx0, gx1 = min(x.x0 for x in g), max(x.x1 for x in g)
            ov = min(gx1, r.x1) - max(gx0, r.x0)
            # две линии, соединённые вертикальными линиями по краям, — одна таблица, как бы далеко они ни были
            linked = sum(1 for v in (vlines or []) if v.y0 <= g[-1].y + 1.5 and v.y1 >= r.y - 1.5
                         and max(gx0, r.x0) - 4 <= v.x <= min(gx1, r.x1) + 4) >= 2
            if ov >= 0.5 * min(gx1 - gx0, r.x1 - r.x0) and linked:
                g.append(r)
                continue
            if ov >= 0.5 * min(gx1 - gx0, r.x1 - r.x0) and r.y - g[-1].y <= 140:
                # между линиями не должно быть «чужого» текста (заголовков, текста левее/правее таблицы)
                between = [c for c in chunks if g[-1].y < c.cy < r.y]
                ux0, ux1 = min(gx0, r.x0), max(gx1, r.x1)
                outsider = any(c.x0 < ux0 - 12 or c.x1 > ux1 + 12 or c.size >= body_size * 1.2 for c in between)
                if not outsider:
                    g.append(r)
                    continue
        groups.append([r])
    return [g for g in groups if len(g) >= 2]


def _cluster(vals, tol):
    vals = sorted(vals)
    out: list[list[float]] = []
    for v in vals:
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(c) / len(c) for c in out]


def _river_edges(chunks: list[Chunk], min_gap=5.0):
    """Границы колонок по вертикальным «просветам» между текстом."""
    iv = sorted((c.x0, c.x1) for c in chunks)
    edges = []
    cur = iv[0][1]
    for a, b in iv[1:]:
        if a - cur >= min_gap:
            edges.append(a - min(4.0, (a - cur) / 2))
        cur = max(cur, b)
    return edges


def _rows_of(chunks):
    """Группирует куски в строки по вертикали."""
    rows: list[list[Chunk]] = []
    for c in sorted(chunks, key=lambda c: (c.base, c.x0)):
        if rows and abs(rows[-1][0].base - c.base) <= max(1.5, c.size * 0.25):
            rows[-1].append(c)
        else:
            rows.append([c])
    for r in rows:
        r.sort(key=lambda c: c.x0)
    return rows


def _build_ruled_table(group: list[Rule], chunks: list[Chunk], used: set, page, body_size: float = 9.0,
                       vlines: list[VLine] | None = None) -> Table | None:
    gx0, gx1 = min(r.x0 for r in group), max(r.x1 for r in group)
    full = max(r.covered_len(gx0, gx1) for r in group)
    seps = [r for r in group if r.covered_len(gx0, gx1) >= 0.25 * full]

    # строка над первой линией (шапка) — текст вплотную над ней
    cand = sorted([c for c in chunks if id(c) not in used and c.y1 <= seps[0].y + 1.5
                   and c.x0 >= gx0 - 12 and c.x1 <= gx1 + 12], key=lambda c: -c.y1)
    top = seps[0].y
    band = []
    for row in _rows_of(cand)[::-1]:
        y1 = max(c.y1 for c in row)
        y0 = min(c.y0 for c in row)
        if top - y1 > max(5.0, row[0].size * 0.7):
            break
        if any(c.size >= body_size * 1.2 or c.x0 < gx0 - 12 for c in row):   # заголовок над таблицей
            break
        band += row
        top = y0
        if seps[0].y - top > 60:
            break
    boundaries = [top - 3 if band else None] + [r.y for r in seps]
    if boundaries[0] is None:
        boundaries = boundaries[1:]

    area = [c for c in chunks if id(c) not in used and boundaries[0] - 1 <= c.cy <= boundaries[-1]
            and c.x0 >= gx0 - 12 and c.x1 <= gx1 + 12]

    # внутри промежутка между линиями может быть несколько строк таблицы без линии между ними
    # (например, «Полномочия» и «2. Лизингополучатель») — делим по горизонтальным просветам
    extra = []
    for a, b in zip(boundaries, boundaries[1:]):
        inside = sorted((c for c in area if a - 0.5 <= c.cy < b + 0.5), key=lambda c: c.y0)
        if not inside:
            continue
        bottom = inside[0].y1
        for c in inside[1:]:
            if c.y0 - bottom > 3.0:
                extra.append((bottom + c.y0) / 2)
            bottom = max(bottom, c.y1)
    soft = set(round(y, 2) for y in extra)
    boundaries = sorted(boundaries + extra)
    if not area:
        return None
    x_left = min(gx0, min(c.x0 for c in area) - 2)

    inner = []
    for r in group:
        for a, b in r.raw:
            for x in (a, b):
                if x_left + 6 < x < gx1 - 6:
                    inner.append(x)
    # вертикальные линии таблицы — самый надёжный признак границ колонок
    vls = [v for v in (vlines or []) if gx0 - 4 <= v.x <= gx1 + 4
           and min(v.y1, seps[-1].y) - max(v.y0, boundaries[0]) > 3]
    for v in vls:
        if x_left + 6 < v.x < gx1 - 6:
            inner.append(v.x)
    edges = _cluster(inner, 3.0) if inner else _river_edges(area)
    t = Table(page)
    t.edges = [x_left] + [e for e in edges if x_left + 6 < e < gx1 - 6] + [gx1]
    ncol = len(t.edges) - 1

    def col_of(x):
        for i in range(ncol):
            if x < t.edges[i + 1] - 1:
                return i
        return ncol - 1

    for ri in range(len(boundaries) - 1):
        top_b, bot_b = boundaries[ri], boundaries[ri + 1]
        row = {"top": top_b, "bottom": bot_b, "cells": defaultdict(list), "span": {}, "vmerge": set(),
               "bottom_border": {}, "top_border": {}, "vborder": {}}
        ymid = (top_b + bot_b) / 2
        for ei, ex in enumerate(t.edges):
            v = next((v for v in vls if abs(v.x - ex) <= 4 and v.y0 - 1 <= ymid <= v.y1 + 1), None)
            if v is not None:
                row["vborder"][ei] = v
        for c in area:
            if top_b - 0.5 <= c.cy < bot_b + 0.5 and id(c) not in used:
                ci = col_of(c.x0 + 1)
                row["cells"][ci].append(c)
                cj = col_of(c.x1 - 1)
                if cj > ci:
                    row["span"][ci] = max(row["span"].get(ci, 1), cj - ci + 1)
                used.add(id(c))
        bottom_rule = next((r for r in group if abs(r.y - bot_b) < 0.6), None)
        top_rule = next((r for r in group if abs(r.y - top_b) < 0.6), None) if ri == 0 else None
        for ci in range(ncol):
            mid = (t.edges[ci] + t.edges[ci + 1]) / 2
            if bottom_rule and bottom_rule.covers(mid):
                row["bottom_border"][ci] = bottom_rule
            if top_rule and top_rule.covers(mid):
                row["top_border"][ci] = top_rule
        t.rows.append(row)

    # вертикальное объединение: если между строками в этой колонке нет линии
    for ri in range(1, len(t.rows)):
        prev = t.rows[ri - 1]
        for ci in range(ncol):
            if ci not in prev["bottom_border"] and any(prev["bottom_border"].values()):
                # колонка без линии, а в других колонках линия есть → ячейка продолжается
                t.rows[ri]["vmerge"].add(ci)
    # нельзя объединять по вертикали внутри горизонтально объединённых ячеек — упрощаем
    for ri, row in enumerate(t.rows):
        for ci, n in list(row["span"].items()):
            for k in range(ci + 1, ci + n):
                if row["cells"].get(k):
                    row["span"][ci] = k - ci
                    break
    t.rows = [r for r in t.rows if r["bottom"] - r["top"] > 0.5]
    return t


# =============================================================== таблицы без линий (подписи и т.п.)
def _x_groups(chunks: list[Chunk], min_gap=6.0):
    """Группы текста, разделённые по горизонтали пустыми промежутками (колонки блока)."""
    out: list[list[float]] = []
    for a, b in sorted((c.x0, c.x1) for c in chunks):
        if out and a - out[-1][1] < min_gap:
            out[-1][1] = max(out[-1][1], b)
        else:
            out.append([a, b])
    return out


def _centered_columns(lines: list[list[Chunk]], content_right: float | None):
    """Блок вида «Покупатель: / ООО … / ФИО … / м.п.» — в каждой колонке строки по центру.
    Возвращает границы колонок (ячейка симметрична вокруг центра строк) или None."""
    allc = [c for l in lines for c in l]
    groups = _x_groups(allc)
    if len(groups) < 2 or len(lines) < 2:
        return None
    for l in lines:          # в каждой строке не больше одного куска на колонку
        for g0, g1 in groups:
            if sum(1 for c in l if g0 - 0.5 <= c.x0 <= g1) > 1:
                return None
    cells = []
    any_centered = False
    for gi, (g0, g1) in enumerate(groups):
        cs = [c for c in allc if g0 - 0.5 <= c.x0 <= g1]
        centers = [(c.x0 + c.x1) / 2 for c in cs]
        mid = statistics.median(centers)
        if len(cs) >= 2 and all(abs(x - mid) < 3 for x in centers) and len({round(c.x0) for c in cs}) > 1:
            any_centered = True
            room_l = g0 - (groups[gi - 1][1] if gi else g0 - 8)
            room_r = (groups[gi + 1][0] if gi + 1 < len(groups) else g1 + 8) - g1
            pad = max(0.0, min(8.0, room_l / 2 - 0.5, room_r / 2 - 0.5))
            half = max(abs(c.x0 - mid) for c in cs + [c for c in cs]) + pad
            half = max(half, max(abs(c.x1 - mid) for c in cs) + pad)
            cells.append((mid - half, mid + half))
        else:
            cells.append((g0 - 1.5, g1 + 1))
    if not any_centered:
        return None
    edges = [cells[0][0]]
    for i, (a, b) in enumerate(cells):
        if i:
            if a - edges[-1] > 3:
                edges.append(a)
        edges.append(b)
    if content_right and content_right > edges[-1] + 3:
        edges.append(content_right)
    return edges


def _build_free_table(rows: list[list[Chunk]], short_rules: list[Rule], page, content_right: float | None = None) -> Table:
    lines0 = [list(r) for r in rows]
    # строки, идущие вплотную друг к другу, — это многострочные ячейки одной строки таблицы
    merged = [list(rows[0])]
    for r in rows[1:]:
        gap = min(c.y0 for c in r) - max(c.y1 for c in merged[-1])
        has_rule = any(max(c.y1 for c in merged[-1]) - 1 <= x.y <= min(c.y0 for c in r) + 1 for x in short_rules)
        if gap < max(c.size for c in r) * 0.45 and not has_rule:
            merged[-1] += r
        else:
            merged.append(list(r))
    rows = merged
    allc = [c for r in rows for c in r]
    t = Table(page)
    t.ruled = False
    segs = [(a, b) for r in short_rules for a, b in r.segs]

    # надпись по центру под/над линией (подпись, название стороны) — выравниваем по центру линии
    for c in allc:
        c._seg = None
        for a, b in segs:
            if a - 2 <= c.x0 and c.x1 <= b + 2 and c.x0 - a > 6 and abs((c.x0 + c.x1) / 2 - (a + b) / 2) < 4:
                c._seg = (a, b)
                break
    free = [c for c in allc if c._seg is None]

    x_left = min([c.x0 for c in allc] + [a for a, _ in segs]) - 1
    x_right = max(max(c.x1 for c in allc), max((b for _, b in segs), default=0)) + 1
    if content_right:
        x_right = max(x_right, content_right)   # запас справа, чтобы текст не переносился
    # колонки — по левым краям текста (широкие надписи потом растягиваются на несколько колонок)
    starts = _cluster([c.x0 for c in free], 8.0) if free else []
    edges = [min(c.x0 for c in free if abs(c.x0 - x) <= 8) - 1.5 for x in starts]
    edges = [e for e in edges if e > x_left + 6]
    for a, b in segs:      # начало и конец линии для подписи тоже задают колонки
        if x_left + 6 < a < x_right - 6 and all(abs(a - e) > 3 for e in edges):
            edges.append(a)
        crosses = any(c.x0 < b - 1 and c.x1 > b + 1 for c in free)
        if x_left + 6 < b < x_right - 6 and not crosses and all(abs(b - e) > 3 for e in edges):
            edges.append(b + 0.5)
    edges = sorted(edges)
    t.edges = [x_left] + edges + [x_right]
    centered = None if segs else _centered_columns(lines0, content_right)
    if centered:
        t.edges = centered
    ncol = len(t.edges) - 1

    def col_of(x):
        for i in range(ncol):
            if x < t.edges[i + 1] - 1:
                return i
        return ncol - 1

    tops = []
    for i, r in enumerate(rows):
        top = min(c.y0 for c in r) - 1
        prev_bottom = max(c.y1 for c in rows[i - 1]) if i else top - 5
        rl = [x for x in short_rules if prev_bottom - 1 <= x.y <= top + 2]
        tops.append((min(x.y for x in rl) if rl else top, rl))
    for i, r in enumerate(rows):
        top, rl = tops[i]
        bottom = tops[i + 1][0] if i + 1 < len(rows) else max(c.y1 for c in r) + 1
        row = {"top": top, "bottom": bottom, "cells": defaultdict(list), "span": {}, "vmerge": set(),
               "bottom_border": {}, "top_border": {}}
        for c in r:
            if getattr(c, "_seg", None):
                a, b = c._seg
                ci, cj = col_of(a + 1), col_of(b - 1)
            else:
                ci, cj = col_of(c.x0 + 1), col_of(c.x1 - 1)
            row["cells"][ci].append(c)
            if cj > ci and not any(col_of(o.x0 + 1) in range(ci + 1, cj + 1) for o in r
                                   if o is not c and not getattr(o, "_seg", None)):
                row["span"][ci] = max(row["span"].get(ci, 1), cj - ci + 1)
        for ru in rl:
            for ci in range(ncol):
                a, b = t.edges[ci], t.edges[ci + 1]
                if ru.covered_len(a, b) >= 0.5 * (b - a):
                    row["top_border"][ci] = ru
        t.rows.append(row)
    return t


# =============================================================== разбор страницы на элементы
def _is_mark(c: Chunk):
    return bool(LIST_MARK.match(c.text.strip()))


def _layout_page(page_data, body_size, content_right, used_rules_out):
    chunks, rules, images = page_data["chunks"], page_data["rules"], page_data["images"]
    page = page_data["pno"]
    used: set = set()
    elements = []

    for g in _rule_groups(rules, chunks, body_size, page_data.get("vlines")):
        t = _build_ruled_table(g, chunks, used, page, body_size, page_data.get("vlines"))
        if t and t.rows:
            elements.append(t)
            for r in g:
                used_rules_out.add(id(r))

    rest = [c for c in chunks if id(c) not in used]
    page_left = min((c.x0 for c in chunks), default=0.0)
    free_rules = [r for r in rules if id(r) not in used_rules_out]
    rows = _rows_of(rest)

    # подчёркивание под заголовком/абзацем
    def rule_below(row):
        y1 = max(c.y1 for c in row)
        x0, x1 = min(c.x0 for c in row), max(c.x1 for c in row)
        for r in free_rules:
            if y1 - 1 <= r.y <= y1 + 8 and r.x0 <= x0 + 5 and r.x1 >= x1 - 5:
                return r
        return None

    i = 0
    while i < len(rows):
        row = rows[i]
        multi = len(row) >= 2 and not (len(row) == 2 and _is_mark(row[0]))
        if multi:
            # блок подряд идущих многоколоночных строк (подписи, «город — дата»)
            block = [row]
            j = i + 1
            while j < len(rows):
                nr = rows[j]
                gap = min(c.y0 for c in nr) - max(c.y1 for c in block[-1])
                nmulti = len(nr) >= 2 and not (len(nr) == 2 and _is_mark(nr[0]))
                # одиночная строка по центру страницы («ФОРМА СОГЛАСОВАНА») — заголовок, а не часть блока
                centered = len(nr) == 1 and abs((nr[0].x0 + nr[0].x1) / 2 - (page_left + content_right) / 2) < 10
                aligned = nmulti or (len(nr) == 1 and nr[0].x0 > min(c.x0 for c in block[0]) + 20 and not centered)
                if aligned and gap < 70:
                    block.append(nr)
                    j += 1
                else:
                    break
            y_top = min(c.y0 for c in block[0]) - 2
            y_bot = max(c.y1 for c in block[-1]) + 2
            srules = [r for r in free_rules if y_top - 16 <= r.y <= y_bot and max(b - a for a, b in r.segs) < content_right * 0.7 and id(r) not in used_rules_out]
            if len(block) == 1 and not srules:
                elements.append(Para([row], page))      # одна строка → абзац с табуляцией
            else:
                elements.append(_build_free_table(block, srules, page, content_right))
                for r in srules:
                    used_rules_out.add(id(r))
            i = j
            continue
        elements.append(Para([row], page))
        rb = rule_below(row)
        if rb:
            elements[-1].bottom_rule = rb
            used_rules_out.add(id(rb))
        i += 1

    for im in images:
        elements.append(Picture(im, page))
    elements.sort(key=lambda e: e.y0)
    return elements


def _merge_paragraph_lines(elements, body_size, left, right):
    """Склеивает строки в абзацы: строка продолжает абзац, если это перенос, а не новая мысль."""
    out = []
    for e in elements:
        if e.kind != "para" or not out or out[-1].kind != "para" or out[-1].bottom_rule:
            out.append(e)
            continue
        p = out[-1]
        last = p.lines[-1]
        line = e.lines[0]
        if len(line) > 1 and not (len(line) == 2 and _is_mark(line[0])):
            out.append(e)
            continue
        first = line[0]
        prev_last = last[-1]
        size_ok = abs(first.size - prev_last.size) < 0.6
        gap = first.y0 - prev_last.y1
        gap_ok = gap < max(3.5, first.size * 0.45)
        text_x = (last[1].x0 if len(last) == 2 and _is_mark(last[0]) else last[0].x0) if len(p.lines) == 1 else p.lines[-1][0].x0
        x_ok = abs(first.x0 - text_x) < 3 or (len(p.lines) == 1 and abs(first.x0 - left) < 3 and last[0].x0 > first.x0)
        # «висячий» отступ: первая строка начинается с номера пункта («6.10. Иные…»),
        # а продолжение сдвинуто правее — это один абзац, а не два
        if (not x_ok and len(p.lines) == 1 and len(last) == 1 and 3 < first.x0 - last[0].x0 < 60
                and CLAUSE_NUM.match(last[0].text)):
            x_ok = True
        word = first.text.split(" ")[0]
        wrapped = prev_last.x1 + first.size * (0.3 + 0.5 * len(word)) >= right - 2
        if size_ok and gap_ok and x_ok and wrapped and not _is_mark(first) and not NEW_PAGE_HEAD.match(first.text):
            p.lines.append(line)
        else:
            out.append(e)
    return out


# =============================================================== запись в Word
def _set_run(run, s: dict, fonts, base: dict):
    short = s["font"].split("+", 1)[-1]
    info = fonts.get(short) or FontInfo(_guess_family(short))
    fam = info.family
    f = run.font
    if fam != base["family"]:
        f.name = fam
        rfonts = run._r.get_or_add_rPr().get_or_add_rFonts()
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rfonts.set(qn(a), fam)
    size = round(s["size"] * 2) / 2
    if abs(size - base["size"]) > 0.01:
        f.size = Pt(size)
    if info.data:
        pass
    else:
        b, i = _weight(short, s["flags"])
        if b:
            f.bold = True
        if i:
            f.italic = True
    c = s["color"]
    if c != base["color"]:
        f.color.rgb = RGBColor((c >> 16) & 255, (c >> 8) & 255, c & 255)


def _border_xml(tag, rule: Rule):
    sz = max(2, min(24, round(rule.width * 8)))
    col = rule.color or (0, 0, 0)
    hexc = "%02X%02X%02X" % tuple(int(v * 255) for v in col[:3])
    return f'<w:{tag} w:val="single" w:sz="{sz}" w:space="0" w:color="{hexc}"/>'


def _first_word_width(c: Chunk) -> float:
    word = c.text.split(" ")[0]
    return (c.x1 - c.x0) * len(word) / max(1, len(c.text))


def _fill_paragraph(p, lines: list[list[Chunk]], fonts, base, x_origin: float, wrap_right: float | None = None):
    """Пишет строки в абзац: строки соединяются пробелом, куски в одной строке — табуляцией.
    Если задан wrap_right (правый край ячейки) — намеренные переносы строк сохраняются."""
    tabs = []
    for li, line in enumerate(lines):
        for ci, c in enumerate(line):
            if ci > 0:
                p.add_run("\t")
                tabs.append(c)
            elif li > 0:
                prev_c = lines[li - 1][-1]
                prev = prev_c.text
                space_w = c.size * 0.28
                if wrap_right is not None and prev_c.x1 + space_w + _first_word_width(c) < wrap_right - 1:
                    p.add_run().add_break()          # слово влезало, но стоит на новой строке → перенос намеренный
                elif not prev.endswith(("-", "‐")) or prev.endswith(" -"):
                    p.add_run(" ")
            for s in c.spans:
                run = p.add_run(s["text"])
                _set_run(run, s, fonts, base)
    return tabs


def _add_page_field(p, instr, s, fonts, base):
    """Автоматическое поле Word (номер страницы / число страниц)."""
    import copy

    parts = [("fld", "begin"), ("instr", f" {instr} "), ("fld", "separate"), ("text", "1"), ("fld", "end")]
    for kind, val in parts:
        run = p.add_run()
        _set_run(run, s, fonts, base)
        if kind == "fld":
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), val)
        elif kind == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = val
        else:
            el = OxmlElement("w:t")
            el.text = val
        run._r.append(el)


def _write_para(container, e: Para, fonts, base, geo, space_before, line_pitch):
    left, right = geo["left"], geo["right"]
    lines = e.lines
    p = container.add_paragraph()
    pf = p.paragraph_format
    first = lines[0]
    mark = len(first) >= 2 and _is_mark(first[0])
    text_x = first[1].x0 if mark else first[0].x0
    if len(lines) > 1:
        text_x = min(l[0].x0 for l in lines[1:])
    x0 = first[0].x0
    xs1 = [l[-1].x1 for l in lines]
    width_used = max(xs1)

    # выравнивание
    align = WD_ALIGN_PARAGRAPH.LEFT
    cw = right - left
    center = (x0 + max(xs1)) / 2
    # общая правая граница основного текста страницы: абзацы, которые до неё доходят,
    # выравниваются по ширине ровно по ней — правый край текста получается ровным у всех абзацев
    wr = getattr(e, "wrap_right", None)
    reaches = wr is not None and (len(first) == 1 or mark) and x0 < left + cw * 0.3 and max(xs1[:-1] if len(lines) >= 2 else xs1) >= wr - 8
    if reaches:
        width_used = min(wr, right)
    if len(lines) >= 2 and reaches and x0 < left + cw * 0.3:
        align = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif len(lines) >= 2 and all(x >= width_used - 3 for x in xs1[:-1]) and width_used > left + cw * 0.6:
        align = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif len(first) == 1 and len(lines) == 1 and abs(center - (left + right) / 2) < 4 and x0 > left + 25:
        align = WD_ALIGN_PARAGRAPH.CENTER
    elif len(first) == 1 and len(lines) == 1 and first[0].x1 >= right - 3 and x0 > left + cw * 0.35:
        align = WD_ALIGN_PARAGRAPH.RIGHT
    p.alignment = align

    if align in (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY):
        pf.left_indent = Pt(max(0, round(text_x - left, 1)))
        fi = x0 - text_x
        if abs(fi) > 1:
            pf.first_line_indent = Pt(round(fi, 1))
    if (align == WD_ALIGN_PARAGRAPH.JUSTIFY or (reaches and align == WD_ALIGN_PARAGRAPH.LEFT)) and width_used < right - 1:
        pf.right_indent = Pt(round(right - width_used, 1))
    elif (wr is not None and align == WD_ALIGN_PARAGRAPH.LEFT and x0 < left + cw * 0.3
          and max(xs1) <= wr + 1 and wr < right - 1):
        # короткий абзац основного текста тоже не должен заходить за общую правую границу
        pf.right_indent = Pt(round(right - wr, 1))

    pf.space_before = Pt(max(0, round(space_before, 1)))
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(round(line_pitch, 1))
    pf.widow_control = False

    tabs = _fill_paragraph(p, lines, fonts, base, left)
    if mark:
        pass
    for c in tabs:
        pos = c.x0 - left
        al = WD_TAB_ALIGNMENT.LEFT
        if c.x1 >= right - 3 and c.x0 > left + cw * 0.5 and not mark:
            pos, al = right - left, WD_TAB_ALIGNMENT.RIGHT
        if not any(abs(t.position.pt - pos) < 0.5 for t in pf.tab_stops):
            pf.tab_stops.add_tab_stop(Pt(round(pos, 1)), al)

    if e.bottom_rule is not None:
        ppr = p._p.get_or_add_pPr()
        bdr = parse_xml(f'<w:pBdr {nsdecls("w")}>{_border_xml("bottom", e.bottom_rule)}</w:pBdr>')
        ppr.append(bdr)
        sp = bdr.find(qn("w:bottom"))
        sp.set(qn("w:space"), str(max(0, min(31, round(e.bottom_rule.y - e.y1)))))
    return p


def _cell_margins(tc, left=0.0, right=0.0, top=0.0, bottom=0.0):
    tcPr = tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for side, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(max(0, round(v * 20))))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def _write_table(container, t: Table, fonts, base, geo, line_pitch_for):
    ncol = len(t.edges) - 1
    nrow = len(t.rows)
    try:
        table = container.add_table(rows=nrow, cols=ncol)
    except TypeError:   # колонтитулы требуют ширину
        table = container.add_table(rows=nrow, cols=ncol, width=Pt(t.edges[-1] - t.edges[0]))
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), str(round((t.edges[0] - geo["left"]) * 20)))
    ind.set(qn("w:type"), "dxa")
    tblPr.append(ind)
    cm = parse_xml(f'<w:tblCellMar {nsdecls("w")}><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>')
    tblPr.append(cm)

    widths = [t.edges[i + 1] - t.edges[i] for i in range(ncol)]
    grid = tbl.tblGrid
    for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(round(w * 20)))
    for row in table.rows:
        for ci, cell in enumerate(row.cells):
            cell.width = Pt(widths[ci])

    # объединения
    for ri, rd in enumerate(t.rows):
        for ci, n in rd["span"].items():
            if n > 1 and ci + n - 1 < ncol:
                try:
                    table.cell(ri, ci).merge(table.cell(ri, ci + n - 1))
                except Exception:
                    pass
    for ci in range(ncol):
        ri = 0
        while ri < nrow:
            rj = ri
            while rj + 1 < nrow and ci in t.rows[rj + 1]["vmerge"]:
                rj += 1
            if rj > ri:
                try:
                    table.cell(ri, ci).merge(table.cell(rj, ci))
                    for k in range(ri + 1, rj + 1):   # содержимое — в верхнюю ячейку
                        t.rows[ri]["cells"][ci] += t.rows[k]["cells"].pop(ci, [])
                except Exception:
                    pass
            ri = rj + 1

    for ri, rd in enumerate(t.rows):
        tr = table.rows[ri]
        tr.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        # Р7-Офис/OnlyOffice добавляет к высоте строки толщину линии над ней — вычитаем её заранее
        above = list(rd["top_border"].values()) + (list(t.rows[ri - 1]["bottom_border"].values()) if ri else [])
        top_bw = max((r.width for r in above), default=0) if R7_COMPAT else 0
        tr.height = Pt(max(1, rd["bottom"] - rd["top"] - top_bw))
        trPr = tr._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
        if ri < t.header_rows:
            trPr.append(OxmlElement("w:tblHeader"))
        # ячейки по сетке
        gcol = 0
        for tc in tr._tr.tc_lst:
            span = tc.grid_span
            ci = gcol
            gcol += span
            borders = []
            if any(k in rd["top_border"] for k in range(ci, ci + span)):
                borders.append(_border_xml("top", rd["top_border"][next(k for k in range(ci, ci + span) if k in rd["top_border"])]))
            if any(k in rd["bottom_border"] for k in range(ci, ci + span)):
                borders.append(_border_xml("bottom", rd["bottom_border"][next(k for k in range(ci, ci + span) if k in rd["bottom_border"])]))
            vb = rd.get("vborder", {})
            if ci in vb:
                borders.append(_border_xml("left", vb[ci]))
            if ci + span in vb:
                borders.append(_border_xml("right", vb[ci + span]))
            tcPr = tc.get_or_add_tcPr()
            if borders:
                tcPr.append(parse_xml(f'<w:tcBorders {nsdecls("w")}>{"".join(borders)}</w:tcBorders>'))
            chunks = rd["cells"].get(ci, [])
            if tc.vMerge == "continue":
                chunks = []
            cell_left = t.edges[ci]
            cell_right = t.edges[min(ci + span, ncol)]
            pad_l = min(8, max(0, min((c.x0 for c in chunks), default=cell_left + 2) - cell_left))
            if pad_l < 2:
                pad_l = 0
            ytop = min((c.y0 for c in chunks), default=rd["top"])
            ybot = max((c.y1 for c in chunks), default=rd["bottom"])
            space_top = ytop - rd["top"]
            space_bot = rd["bottom"] - ybot
            # Отступ текста от краёв ячейки по вертикали задаём интервалом абзаца, а не полями ячейки:
            # Р7-Офис/OnlyOffice прибавляет поля ячейки к высоте строки, а Word и LibreOffice — нет.
            # Интервал абзаца все программы считают одинаково.
            va = OxmlElement("w:vAlign")
            cell_sb = cell_sa = 0.0
            _cell_margins(tc, left=pad_l, right=0, top=0, bottom=0)
            if chunks and t.ruled and space_bot <= space_top + 1:
                cell_sa = min(10, max(0, space_bot - 1.5))       # текст прижат к линии снизу
                va.set(qn("w:val"), "bottom")
            else:
                cell_sb = min(24, max(0, space_top - 0.5)) if chunks else 0
                va.set(qn("w:val"), "top")
            tcPr.append(va)

            from docx.table import _Cell

            cell = _Cell(tc, table)
            p = cell.paragraphs[0]
            pf = p.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.widow_control = False
            if chunks:
                pf.space_before = Pt(round(cell_sb, 1))
                pf.space_after = Pt(round(cell_sa, 1))
                rows = _rows_of(chunks)
                pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                pf.line_spacing = Pt(round(line_pitch_for(rows), 1))
                # выравнивание внутри ячейки
                w = cell_right - cell_left
                xs0 = [r[0].x0 for r in rows]
                xs1 = [r[-1].x1 for r in rows]
                if all(abs((a + b) / 2 - (cell_left + cell_right) / 2) < 3 for a, b in zip(xs0, xs1)) and min(xs0) - cell_left > 6:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    _cell_margins(tc, 1, 1, 0, 0) if False else None
                elif all(cell_right - b < 4 for b in xs1) and min(xs0) - cell_left > w * 0.3:
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                tabs = _fill_paragraph(p, rows, fonts, base, cell_left + pad_l, wrap_right=cell_right - 1)
                if len(rows) >= 2 and p.alignment is None:
                    # переносить многострочный текст на той же ширине, что в PDF
                    ri_ = cell_right - max(r[-1].x1 for r in rows) - 3
                    if ri_ > 2:
                        pf.right_indent = Pt(round(ri_, 1))
                for c in tabs:
                    pf.tab_stops.add_tab_stop(Pt(round(c.x0 - cell_left - pad_l, 1)))
            else:
                pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                pf.line_spacing = Pt(1)
                r = p.add_run("")
                r.font.size = Pt(1)
    return table


def _spacer(container, height):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(max(1, round(height, 1)))
    p.add_run().font.size = Pt(1)
    # размер «знака абзаца» тоже минимальный, иначе пустая строка выше нужного
    ppr = p._p.get_or_add_pPr()
    ppr.append(parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'))
    return p


def _write_picture(container, e: Picture, geo, space_before):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Pt(max(0, round(e.img.x0 - geo["left"], 1)))
    pf.space_before = Pt(max(0, round(space_before, 1)))
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(round(e.img.y1 - e.img.y0 + 0.5, 1))
    p.add_run().add_picture(io.BytesIO(e.img.png), width=Pt(e.img.x1 - e.img.x0), height=Pt(e.img.y1 - e.img.y0))
    return p


def _join_page_numbers(chs):
    """«1 из» + «9» в соседних надписях → одна надпись, чтобы узнать номер страницы."""
    out = []
    for row in _rows_of(chs):
        i = 0
        while i < len(row):
            done = False
            for j in range(len(row) - 1, i, -1):
                txt = " ".join(c.text for c in row[i:j + 1])
                if PAGE_NUM.match(txt.strip()):
                    spans = []
                    for k, c in enumerate(row[i:j + 1]):
                        if k:
                            sp = dict(c.spans[0]); sp["text"] = " "; spans.append(sp)
                        spans += c.spans
                    merged = Chunk(spans, None)
                    out.append(merged)
                    i = j + 1
                    done = True
                    break
            if not done:
                out.append(row[i])
                i += 1
    return out


R7_COMPAT = True   # подстройка под Р7-Офис / OnlyOffice (главный редактор пользователя)
K_BASE = 0.8   # где внутри строки с точным интервалом Word ставит базовую линию (доля высоты строки)


class _FlowWriter:
    """Пишет элементы подряд и считает интервалы между ними по базовым линиям текста."""

    def __init__(self, container, fonts, base, geo, line_pitch_for):
        self.c, self.fonts, self.base, self.geo, self.lp = container, fonts, base, geo, line_pitch_for
        self.ref = ("edge", 0.0, 0.0)   # ("base", y базовой линии, интервал) или ("edge", y края, 0)
        self.last = None                 # "para" | "table"
        self.last_par = None

    def _gap_to_text(self, first_base, L):
        kind, y, Lp = self.ref
        if kind == "base":
            return first_base - y - (Lp * (1 - K_BASE) + L * K_BASE)
        return first_base - y - L * K_BASE

    def _gap_to_edge(self, y_edge):
        kind, y, Lp = self.ref
        return y_edge - y - (Lp * (1 - K_BASE) if kind == "base" else 0)

    def write(self, e, page_break=False):
        if e.kind == "para":
            L = self.lp(e.lines)
            sb = self._gap_to_text(e.lines[0][0].base, L)
            if sb < 0 and self.last_par is not None and self.last == "para":
                cur = self.last_par.paragraph_format.space_after
                cur = cur.pt if cur is not None else 0
                if cur > 0:
                    self.last_par.paragraph_format.space_after = Pt(max(0, round(cur + sb, 1)))
            p = _write_para(self.c, e, self.fonts, self.base, self.geo, max(0, sb), L)
            if not getattr(e, "split_across", False) and 1 < len(e.lines) <= 3:
                p.paragraph_format.keep_together = True      # короткий абзац не разрываем между страницами
            elif len(e.lines) > 3:
                # длинный абзац может переноситься частями (иначе он целиком уезжает на следующую страницу
                # и оставляет пустое место), но без одинокой строки внизу или вверху страницы
                p.paragraph_format.widow_control = True
            if page_break:
                p.paragraph_format.page_break_before = True
            if e.bottom_rule is not None:
                self.ref = ("edge", e.bottom_rule.y + e.bottom_rule.width, 0)
            else:
                self.ref = ("base", e.lines[-1][0].base, L)
            self.last, self.last_par = "para", p
            return p
        if e.kind == "image":
            sb = self._gap_to_edge(e.y0)
            p = _write_picture(self.c, e, self.geo, max(0, sb))
            if page_break:
                p.paragraph_format.page_break_before = True
            self.ref = ("edge", e.y1, 0)
            self.last, self.last_par = "para", p
            return p
        # таблица
        gap = self._gap_to_edge(e.y0)
        if self.last != "para" or page_break:
            sp = _spacer(self.c, max(1, gap))
            if page_break:
                sp.paragraph_format.page_break_before = True
        elif gap > 0.3:
            self.last_par.paragraph_format.space_after = Pt(round(gap, 1))
        t = _write_table(self.c, e, self.fonts, self.base, self.geo, self.lp)
        self.ref = ("edge", getattr(e, "_last_y1", e.y1), 0)
        self.last, self.last_par = "table", None
        return t

    def finish(self):
        if self.last != "para":
            _spacer(self.c, 1)


# =============================================================== главное
def _anchor_picture(run, png: bytes, x, y, w, h, uid: int):
    """Картинка за текстом с привязкой к странице (так Word хранит подложку)."""
    run.add_picture(io.BytesIO(png), width=Pt(w), height=Pt(h))
    inline = run._r.find(".//" + qn("wp:inline"))
    graphic = inline.find(qn("a:graphic"))
    emu = lambda v: int(round(v * 12700))
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp", "a", "pic", "r")} distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="0" behindDoc="1" locked="1" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{emu(x)}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{emu(y)}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{emu(w)}" cy="{emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        f'<wp:docPr id="{uid}" name="Подложка {uid}"/><wp:cNvGraphicFramePr/></wp:anchor>')
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


NEW_PAGE_HEAD = re.compile(r"^(\d{1,2}\.?\s*)?(реквизиты\s+(и\s+подписи\s+)?сторон|приложение\s*(№|n|\d))", re.I)


def _starts_new_page(e) -> bool:
    """Заголовок, который в договоре всегда начинается с новой страницы: «7. Реквизиты сторон», «Приложение № 1»."""
    if e.kind != "para":
        return False
    first = e.lines[0]
    text = " ".join(c.text for c in first).strip()
    return bool(NEW_PAGE_HEAD.match(text))


class TemplateEl:
    """Место в документе, куда вставляется готовая страница-образец из templates/."""
    kind = "template"

    def __init__(self, first_page, tpl, vals, npages):
        self.page, self._last_page = first_page, first_page + npages - 1
        self.tpl, self.vals = tpl, vals
        self.y0 = self.y1 = 0.0
        self.lines = [[]]


def _size_key(p):
    return (round(p["rect"].width), round(p["rect"].height))


def convert_structured(pdf_path: str, docx_path: str, password: str | None = None,
                       start: int = 0, end: int | None = None, embed_fonts: bool = True) -> None:
    import hashlib
    from docx.enum.section import WD_ORIENT, WD_SECTION

    src = pymupdf.open(pdf_path)
    if src.needs_pass:
        if not password or not src.authenticate(password):
            raise ValueError("Require password: PDF защищён паролем")
    fonts = _fonts(src, embed_fonts)
    pnos = list(range(start, min(end or len(src), len(src))))

    pages = []
    for pno in pnos:
        pg = src[pno]
        wm = _extract_watermark(pg)
        pages.append({"pno": pno, "rect": pg.rect, "chunks": _extract_chunks(pg),
                      "rules": _extract_rules(pg), "vlines": _extract_vlines(pg), "images": _extract_images(pg), "wm": wm,
                      "wm_sig": hashlib.md5(wm.png).hexdigest() if wm else None})
    page_by_no = {p["pno"]: p for p in pages}
    W, H = pages[0]["rect"].width, pages[0]["rect"].height

    # страницы-образцы («ОБРАЗЕЦ»), для которых есть готовый шаблон: их не переводим, а вставляем шаблон
    import templates_engine as TE
    try:
        tgroups = TE.find_template_groups(src, pnos, {p["pno"]: p["wm"] is not None for p in pages})
    except Exception:          # шаблоны — улучшение, а не обязательная часть: при сбое переводим как обычно
        tgroups = {}
    tpl_page = {first + k: first for first, (_, _, n) in tgroups.items() for k in range(n)}

    # --- колонтитулы
    rep_c, rep_r = _find_repeated(pages)
    footer_top, header_bot = H, 0.0
    for p in pages:
        ph = p["rect"].height
        for c in p["chunks"]:
            if (_norm(c.text), round(c.y0), round(c.x0 / 3)) in rep_c:
                if c.y0 > ph * 0.6:
                    footer_top = min(footer_top, c.y0)
                elif c.y1 < ph * 0.25:
                    header_bot = max(header_bot, c.y1)
        for r in p["rules"]:
            if (round(r.y), round(r.x0), round(r.x1)) in rep_r and r.y > ph * 0.6:
                footer_top = min(footer_top, r.y - 2)
    footer_items, header_items = None, None
    for p in pages:
        f_ch = [c for c in p["chunks"] if c.y0 >= footer_top - 0.5]
        f_ru = [r for r in p["rules"] if r.y >= footer_top - 0.5]
        h_ch = [c for c in p["chunks"] if c.y1 <= header_bot + 0.5] if header_bot else []
        if footer_items is None and f_ch:
            footer_items = (f_ch, f_ru, p)
        if header_items is None and h_ch:
            header_items = (h_ch, [r for r in p["rules"] if r.y <= header_bot + 2], p)
        p["chunks"] = [c for c in p["chunks"] if c.y0 < footer_top - 0.5 and not (header_bot and c.y1 <= header_bot + 0.5)]
        p["rules"] = [r for r in p["rules"] if r.y < footer_top - 0.5 and not (header_bot and r.y <= header_bot + 2)]
        p["images"] = [im for im in p["images"] if im.y0 < footer_top]

    # --- основной стиль текста
    allc = [c for p in pages for c in p["chunks"]]
    if not allc:
        raise ValueError("В PDF не найден текст (возможно, это скан)")
    style_count = Counter()
    for c in allc:
        for s in c.spans:
            style_count[(s["font"].split("+", 1)[-1], round(s["size"] * 2) / 2, s["color"])] += len(s["text"])
    (bfont, bsize, bcolor), _ = style_count.most_common(1)[0]
    binfo = fonts.get(bfont) or FontInfo(_guess_family(bfont))
    base = {"family": binfo.family, "size": bsize, "color": bcolor}

    # --- поля страницы: отдельно для каждого размера/ориентации страниц (книжные и альбомные листы)
    geos = {}
    for key in dict.fromkeys(_size_key(p) for p in pages):
        grp = [p for p in pages if _size_key(p) == key]
        pw, ph = grp[0]["rect"].width, grp[0]["rect"].height
        gc = [c for p in grp for c in p["chunks"]] or allc
        gim = [im for p in grp for im in p["images"]]
        g_left = max(18.0, min(min(c.x0 for c in gc), min((im.x0 for im in gim), default=pw)) - 0.5)
        g_rules = [r.x1 for p in grp for r in p["rules"]]
        g_right = min(pw - 18.0, max(max(c.x1 for c in gc), max(g_rules, default=0)) + 1)
        g_top = max(14.0, min(min(c.y0 for c in gc), min((im.y0 for im in gim), default=ph)) - 1)
        geos[key] = {"left": g_left, "right": g_right, "top": g_top, "W": pw, "H": ph}

    def geo_of(pno):
        return geos[_size_key(page_by_no[pno])]

    # типичный межстрочный интервал (база-база) относительно размера шрифта
    ratios = []
    for p in pages:
        rows = _rows_of(p["chunks"])
        for a, b in zip(rows, rows[1:]):
            if len(a) == 1 and len(b) == 1 and abs(a[0].size - b[0].size) < 0.3 and abs(a[0].x0 - b[0].x0) < 2:
                d = b[0].base - a[0].base
                if a[0].size * 0.9 < d < a[0].size * 1.8:
                    ratios.append(d / a[0].size)
    pitch_ratio = statistics.median(ratios) if ratios else 1.2

    def line_pitch_for(rows):
        if len(rows) >= 2:
            ds = [rows[k + 1][0].base - rows[k][0].base for k in range(len(rows) - 1)]
            ds = [d for d in ds if d > 0]
            if ds:
                return statistics.median(ds)
        return max(c.size for c in rows[0]) * pitch_ratio

    # общая правая граница основного текста для страниц одного размера:
    # место, где заканчивается больше всего длинных строк (строки, выровненные по ширине)
    for key, g in geos.items():
        cw = g["right"] - g["left"]
        ends = Counter(round(c.x1) for p in pages if _size_key(p) == key for c in p["chunks"]
                       if c.x1 - c.x0 > cw * 0.6)
        if ends:
            x, n = ends.most_common(1)[0]
            if n >= 8:
                g["body_right"] = x + 1

    # --- элементы по страницам
    used_rules: set = set()
    all_elems = []
    text_right = {}      # правый край основного текста каждой страницы
    for p in pages:
        g = geo_of(p["pno"])
        if p["pno"] in tpl_page:
            first = tpl_page[p["pno"]]
            all_elems.append([TemplateEl(first, *tgroups[first])] if p["pno"] == first else [])
            continue
        els = _layout_page(p, bsize, g["right"], used_rules)
        # правый край текста именно этой страницы: текст бывает уже, чем на других страницах того же размера
        # (берём край, на котором заканчивается больше всего строк, — отдельные надписи сбоку его не сдвигают)
        ends = Counter(round(c.x1) for c in p["chunks"])
        common = [x for x, n in ends.items() if n >= 3]
        p_right = (max(common) if common else max((c.x1 for c in p["chunks"]), default=g["right"])) + 1
        if g.get("body_right"):
            p_right = g["body_right"]
        if p_right < g["right"] and p_right > g["left"] + 0.85 * (g["right"] - g["left"]):
            m_right = p_right
        else:
            m_right = g["right"]
        text_right[p["pno"]] = m_right
        els = _merge_paragraph_lines(els, bsize, g["left"], m_right)
        all_elems.append(els)
    for g in geos.values():
        g["bottom"] = max((max((e.y1 for e in els if e.kind != "template"), default=g["top"])
                           for p, els in zip(pages, all_elems)
                           if geo_of(p["pno"]) is g), default=g["top"])

    # раздел Word = подряд идущие страницы одного размера с одинаковой подложкой
    def sec_key(pno):
        p = page_by_no[pno]
        if pno in tpl_page:                    # готовый шаблон — всегда свой раздел
            return (_size_key(p), "tpl:%d" % tpl_page[pno])
        return (_size_key(p), p["wm_sig"])

    # таблица, продолжающаяся на следующей странице → одна таблица с повторяющейся шапкой
    flat = []
    for pi, els in enumerate(all_elems):
        for k, e in enumerate(els):
            prev = flat[-1] if flat else None
            same_sec = prev is not None and sec_key(getattr(prev, "_last_page", prev.page)) == sec_key(e.page)
            if (k == 0 and e.kind == "table" and prev is not None and prev.kind == "table" and prev.page != e.page
                    and same_sec and len(prev.edges) == len(e.edges)
                    and all(abs(a - b) < 3 for a, b in zip(prev.edges, e.edges))):
                head_txt = [" ".join(c.text for cs in r["cells"].values() for c in cs) for r in prev.rows[:4]]
                drop = 0
                for r in e.rows[:4]:
                    txt = " ".join(c.text for cs in r["cells"].values() for c in cs)
                    if drop < len(head_txt) and txt == head_txt[drop]:
                        drop += 1
                    else:
                        break
                if drop:
                    prev.header_rows = max(prev.header_rows, drop)
                prev.rows += e.rows[drop:]
                prev._last_page = e.page
                prev._last_y1 = e.rows[-1]["bottom"]
                continue
            # абзац, продолжающийся на следующей странице
            if (k == 0 and e.kind == "para" and prev is not None and prev.kind == "para" and prev.page != e.page
                    and same_sec and len(e.lines[0]) == 1 and not _is_mark(e.lines[0][0])
                    and not _starts_new_page(e)
                    and abs(e.lines[0][0].x0 - prev.lines[-1][0].x0) < 3
                    and prev.lines[-1][-1].x1 >= text_right.get(prev.page, geo_of(prev.page)["right"]) - 6
                    and abs(e.lines[0][0].size - prev.lines[-1][0].size) < 0.6):
                prev.lines += e.lines
                prev.split_across = True
                prev._last_page = e.page      # абзац закончился уже на следующей странице
                continue
            flat.append(e)
    for e in flat:
        if e.kind == "para":
            e.wrap_right = text_right.get(e.page)

    # --- документ
    doc = Document()
    body = doc.element.body
    for el in list(body):
        if el.tag != qn("w:sectPr"):
            body.remove(el)

    def setup_section(sec, g):
        sec.orientation = WD_ORIENT.LANDSCAPE if g["W"] > g["H"] else WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = Pt(g["W"]), Pt(g["H"])
        sec.left_margin, sec.right_margin = Pt(g["left"]), Pt(g["W"] - g["right"])
        sec.top_margin = Pt(g["top"])
        # низ текста — там же, где самый низкий текст в PDF (с небольшим запасом), чтобы страницы заканчивались так же
        sec.bottom_margin = Pt(max(10.0, g["H"] - g["bottom"] - 3.5))
        sec.header_distance = Pt(max(10, g["top"] * 0.5))
        sec.footer_distance = Pt(10)

    first_key = sec_key(pages[0]["pno"])
    setup_section(doc.sections[0], geo_of(pages[0]["pno"]))
    sections = [(doc.sections[0], first_key, pages[0]["pno"])]

    # стили: «Обычный» = основной текст документа
    st = doc.styles["Normal"]
    st.font.name = base["family"]
    st.element.rPr.get_or_add_rFonts().set(qn("w:eastAsia"), base["family"])
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        st.element.rPr.rFonts.set(qn(a), base["family"])
    st.font.size = Pt(bsize)
    c = base["color"]
    st.font.color.rgb = RGBColor((c >> 16) & 255, (c >> 8) & 255, c & 255)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.0

    # --- основной текст
    page_bottom_limit = footer_top if footer_items else H - 30
    page_last_bottom = {}
    page_first_top = {p["pno"]: min((e.y0 for e in els), default=geo_of(p["pno"])["top"]) - 1
                      for p, els in zip(pages, all_elems)}
    for p, els in zip(pages, all_elems):
        page_last_bottom[p["pno"]] = max((e.y1 for e in els), default=geo_of(p["pno"])["top"])

    def new_section(g=None):
        """Новый раздел Word с новой страницы."""
        if writer.last == "template":
            # шаблон кончается крошечным абзацем — разрыв раздела ставим в него, иначе после
            # полностью заполненной страницы шаблона появилась бы пустая страница
            from docx.section import Section
            body = doc.element.body
            last = body[-2] if len(body) >= 2 else None
            if last is not None and last.tag == qn("w:p"):
                sentinel = body.sectPr
                last.set_sectPr(sentinel.clone())
                for ref in sentinel.xpath("w:headerReference|w:footerReference"):
                    sentinel.remove(ref)
                sec = Section(sentinel, doc.part)
                sec.start_type = WD_SECTION.NEW_PAGE
                if g is not None:
                    setup_section(sec, g)
                return sec
        if writer.last != "para":
            _spacer(doc, 1)      # разрыв раздела не должен стоять сразу после таблицы
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        brk = doc.element.body.findall(qn("w:p"))[-1]
        ppr = brk.get_or_add_pPr()
        ppr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'))
        ppr.append(parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'))
        if g is not None:
            setup_section(sec, g)
        return sec

    template_docs = {}
    g0 = geo_of(pages[0]["pno"])
    writer = _FlowWriter(doc, fonts, base, g0, line_pitch_for)
    writer.ref = ("edge", g0["top"], 0)
    cur_page = pages[0]["pno"]
    for e in flat:
        forced = False
        if e.kind == "template":
            # готовая страница-образец: свой раздел с размером, полями и подложкой из шаблона
            tdoc = TE.open_template(e.tpl)
            body_empty = not any(el.tag in (qn("w:p"), qn("w:tbl")) for el in doc.element.body)
            if body_empty:
                sec = doc.sections[0]
                sections[0] = (sec, sec_key(e.page), e.page)
            else:
                sec = new_section()
                sections.append((sec, sec_key(e.page), e.page))
            TE.apply_section(sec, tdoc)
            TE.insert_body(doc, tdoc, e.vals)
            template_docs[e.page] = tdoc
            writer.last, writer.last_par = "template", None
            cur_page = e._last_page
            continue
        if e.page == cur_page and writer.last is not None and _starts_new_page(e):
            forced = True
            writer.ref = ("edge", geo_of(e.page)["top"], 0)
        elif e.page != cur_page:
            g = geo_of(e.page)
            if sec_key(e.page) != sec_key(cur_page):
                # другой размер страницы или другая подложка → новый раздел Word с новой страницы
                sec = new_section(g)
                sections.append((sec, sec_key(e.page), e.page))
                writer.geo = g
                writer.last, writer.last_par = None, None
            else:
                # новая страница PDF: если предыдущая закончилась заметно раньше низа — разрыв страницы
                limit = page_bottom_limit if page_bottom_limit < g["H"] else g["H"] - 30
                # Пустой остаток внизу страницы — не повод для разрыва: в Word текст бывает чуть длиннее,
                # переносится на следующий лист, и после разрыва страница остаётся почти пустой.
                # Разрываем, только если страница в PDF почти пустая (больше 40%).
                # «Реквизиты сторон» и приложения — отдельное правило ниже.
                empty = limit - page_last_bottom.get(cur_page, g["top"])
                forced = empty > max(bsize * pitch_ratio * 4, g["H"] * 0.4)
            # «Реквизиты сторон» и приложения всегда начинаются с новой страницы
            if not forced and sec_key(e.page) == sec_key(cur_page) and _starts_new_page(e):
                forced = True
            if forced or sec_key(e.page) != sec_key(cur_page):
                writer.ref = ("edge", g["top"], 0)      # с новой страницы Word: отступ от верхнего поля
            else:
                # текст просто продолжается: верх этой страницы PDF — не отступ, а начало текста страницы
                writer.ref = ("edge", page_first_top.get(e.page, g["top"]), 0)
        writer.write(e, page_break=forced)
        cur_page = getattr(e, "_last_page", e.page)
    writer.finish()

    # --- колонтитулы
    def build_hf(container, items, geo, extra_png=None):
        for par in list(container.paragraphs):
            par._p.getparent().remove(par._p)
        els = []
        if items:
            chs, rls, p = items
            chs = _join_page_numbers(chs)
            pn = [c for c in chs if PAGE_NUM.match(c.text.strip())]
            fake = {"pno": p["pno"], "chunks": [c for c in chs if c not in pn], "rules": rls, "images": []}
            els = _layout_page(fake, bsize, geo["right"], set())
            els = _merge_paragraph_lines(els, bsize, geo["left"], geo["right"])
            els = sorted(els + [Para([[c]], p["pno"]) for c in pn], key=lambda e: e.y0)
        w = _FlowWriter(container, fonts, base, geo, line_pitch_for)
        w.ref = ("edge", min((e.y0 for e in els), default=0) - 1, 0)
        for e in els:
            line = e.lines[0] if e.kind == "para" else None
            m = PAGE_NUM.match(line[-1].text.strip()) if line and len(e.lines) == 1 and len(line) == 1 else None
            par = w.write(e)
            if m:      # номер страницы → автоматические поля Word
                s0 = line[-1].spans[0]
                for r in list(par.runs):
                    r._r.getparent().remove(r._r)
                pre = line[-1].text[:m.start(1)]
                if pre:
                    _set_run(par.add_run(pre), s0, fonts, base)
                _add_page_field(par, "PAGE", s0, fonts, base)
                _set_run(par.add_run(m.group(2)), s0, fonts, base)
                _add_page_field(par, "NUMPAGES", s0, fonts, base)
        if not els:
            sp = _spacer(container, 1)
        else:
            w.finish()
        if extra_png is not None:
            pars = container.paragraphs
            _anchor_picture(pars[0].add_run(), *extra_png)
        return max((e.y1 for e in els), default=geo["H"] - 20)

    # python-docx при добавлении раздела «переносит» объект раздела на последний — берём разделы заново
    sections = [(sec, key, pno) for sec, (_, key, pno) in zip(doc.sections, sections)]

    def simple_page_footer(sec):
        """Номер страницы «N/M» в правом нижнем углу — для страниц-шаблонов (у них свои поля страницы)."""
        s0 = None
        if footer_items:
            s0 = next((c.spans[0] for c in footer_items[0] if PAGE_NUM.match(c.text.strip())), None)
        s0 = s0 or {"font": bfont, "size": 8.0, "color": 0, "flags": 0, "text": ""}
        sec.footer.is_linked_to_previous = False
        ftr = sec.footer
        for par in list(ftr.paragraphs):
            par._p.getparent().remove(par._p)
        par = ftr.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _add_page_field(par, "PAGE", s0, fonts, base)
        _set_run(par.add_run("/"), s0, fonts, base)
        _add_page_field(par, "NUMPAGES", s0, fonts, base)

    # подвал: свой для каждого размера страницы (книжный/альбомный), иначе наследуется от прошлого раздела
    prev_size = None
    for sec, key, pno in sections:
        g = geo_of(pno)
        if isinstance(key[1], str) and key[1].startswith("tpl:"):
            simple_page_footer(sec)
            prev_size = "tpl"           # следующему разделу — снова свой подвал
            continue
        if key[0] != prev_size and (footer_items or prev_size is not None):
            if prev_size is not None:
                sec.footer.is_linked_to_previous = False
            items = footer_items if footer_items and footer_items[2]["rect"].height <= g["H"] + 1 else None
            fb = build_hf(sec.footer, items, g)
            if items:
                sec.footer_distance = Pt(max(4, g["H"] - fb - 2))
        prev_size = key[0]

    # шапка + подложка: свои для каждого раздела, если отличается размер или подложка
    prev = None
    wm_id = 5000
    for sec, key, pno in sections:
        if key != prev and (header_items or key[1] or prev is not None):
            if prev is not None:
                sec.header.is_linked_to_previous = False
            if isinstance(key[1], str) and key[1].startswith("tpl:"):
                wm_id = TE.copy_header(sec, template_docs[pno], wm_id + 1)     # подложка из шаблона
                prev = key
                continue
            g = geo_of(pno)
            wm = page_by_no[pno]["wm"]
            extra = None
            if wm is not None:
                wm_id += 1
                extra = (wm.png, wm.x0, wm.y0, wm.x1 - wm.x0, wm.y1 - wm.y0, wm_id)
            build_hf(sec.header, header_items, g, extra)
        prev = key

    doc.core_properties.author = ""
    doc.core_properties.comments = "Сконвертировано из PDF"
    from ooxml_order import normalize_document
    normalize_document(doc)   # порядок элементов по стандарту — иначе Word может не открыть файл
    doc.save(docx_path)
    if embed_fonts:
        _embed_fonts_into_docx(docx_path, fonts)
