"""Небольшие исправления для pdf2docx.

1. Пробелы на переносах строк. Многие PDF не хранят пробел в конце строки,
   и pdf2docx склеивал последнее слово строки с первым словом следующей
   («способзащитить»). Добавляем пробел, если строка не заканчивается
   пробелом или дефисом и это не принудительный перенос.
"""
from pdf2docx.text.Line import Line

_NO_SPACE_AFTER = "-‐‑­/"


def _needs_space(text: str) -> bool:
    if not text:
        return False
    last = text[-1]
    if last.isspace() or last in _NO_SPACE_AFTER:
        return False
    # Китайский/японский/корейский текст пишется без пробелов
    return ord(last) < 0x2E80


_original_make_docx = Line.make_docx


def _make_docx(self, p):
    _original_make_docx(self, p)
    if not self.line_break and _needs_space(self.text) and p.runs:
        p.runs[-1].text = p.runs[-1].text + " "


def apply():
    if Line.make_docx is not _make_docx:
        Line.make_docx = _make_docx
