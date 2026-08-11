"""
Порівняння двох .docx файлів з візуальним підсвічуванням різниці.

Десктопний застосунок на tkinter:
  - вибір/перетягування (drag-and-drop) старого й нового .docx файлів
  - глибоке порівняння тексту та форматування (шрифт, розмір, стиль,
    відступи, мова тощо) за допомогою python-docx + difflib
  - показ результату у вигляді стилізованого HTML-звіту
    (додане - зелене, видалене - червоне закреслене,
    зміна лише форматування - жовте підсвічування з підказкою)
  - навігація між знайденими різницями (кнопки "Попередня" / "Наступна")
"""

import os
import re
import html
import difflib
import tempfile
import webbrowser
import traceback
import itertools
from datetime import datetime

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:
    DND_AVAILABLE = False

try:
    from tkinterweb import HtmlFrame
    HTMLFRAME_AVAILABLE = True
except ImportError:
    HTMLFRAME_AVAILABLE = False

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


APP_TITLE = "Порівняння Word документів (.docx)"
WORD_RE = re.compile(r"\s+|\S+")


# --------------------------------------------------------------------------
# Читання документів: текст + форматування
# --------------------------------------------------------------------------

ALIGNMENT_LABELS = {
    WD_ALIGN_PARAGRAPH.LEFT: "ліворуч",
    WD_ALIGN_PARAGRAPH.CENTER: "за центром",
    WD_ALIGN_PARAGRAPH.RIGHT: "праворуч",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "за шириною",
    WD_ALIGN_PARAGRAPH.DISTRIBUTE: "за шириною (розподілено)",
    WD_ALIGN_PARAGRAPH.JUSTIFY_MED: "за шириною",
    WD_ALIGN_PARAGRAPH.JUSTIFY_HI: "за шириною",
    WD_ALIGN_PARAGRAPH.JUSTIFY_LOW: "за шириною",
    WD_ALIGN_PARAGRAPH.THAI_JUSTIFY: "за шириною",
}


def alignment_label(value) -> str:
    if value is None:
        return "за замовчуванням"
    return ALIGNMENT_LABELS.get(value, str(value))


def _length_cm(value):
    if value is None:
        return None
    try:
        return round(value.cm, 2)
    except AttributeError:
        return None


def _length_pt(value):
    if value is None:
        return None
    try:
        return round(value.pt, 1)
    except AttributeError:
        return None


def _run_lang(run):
    """Мова тексту, задана у форматуванні прогону (w:rPr/w:lang)."""
    rPr = run._element.find(qn("w:rPr"))
    if rPr is None:
        return None
    lang_el = rPr.find(qn("w:lang"))
    if lang_el is None:
        return None
    return lang_el.get(qn("w:val")) or lang_el.get(qn("w:bidi")) or lang_el.get(qn("w:eastAsia"))


def _run_color(run):
    try:
        color = run.font.color
        if color is not None and color.type is not None and color.rgb is not None:
            return str(color.rgb)
    except Exception:
        pass
    return None


def extract_run_info(run) -> dict:
    """Витягує текст і форматування (шрифт, розмір, жирний/курсив, мова тощо) прогону."""
    return {
        "text": run.text,
        "bold": bool(run.font.bold),
        "italic": bool(run.font.italic),
        "underline": run.font.underline if run.font.underline not in (None, False) else None,
        "font": run.font.name,
        "size": _length_pt(run.font.size),
        "color": _run_color(run),
        "lang": _run_lang(run),
    }


def extract_paragraph_format(paragraph) -> dict:
    """Витягує форматування абзацу: стиль, вирівнювання, відступи, інтервали."""
    pf = paragraph.paragraph_format
    style_name = None
    try:
        style_name = paragraph.style.name if paragraph.style is not None else None
    except Exception:
        pass
    return {
        "style": style_name,
        "alignment": paragraph.alignment,
        "left_indent": _length_cm(pf.left_indent),
        "right_indent": _length_cm(pf.right_indent),
        "first_line_indent": _length_cm(pf.first_line_indent),
        "space_before": _length_pt(pf.space_before),
        "space_after": _length_pt(pf.space_after),
    }


def read_docx_blocks(path: str) -> list[dict]:
    """Повертає список блоків документа (абзаци з форматуванням + рядки таблиць)."""
    try:
        document = Document(path)
    except PackageNotFoundError as exc:
        raise ValueError(f"Файл не є коректним .docx документом:\n{path}") from exc

    blocks: list[dict] = []
    for paragraph in document.paragraphs:
        blocks.append({
            "text": paragraph.text,
            "kind": "para",
            "runs": [extract_run_info(r) for r in paragraph.runs],
            "fmt": extract_paragraph_format(paragraph),
        })

    for table in document.tables:
        for row in table.rows:
            cells_text = [cell.text.strip() for cell in row.cells]
            if any(cells_text):
                blocks.append({
                    "text": " | ".join(cells_text),
                    "kind": "table",
                    "runs": None,
                    "fmt": None,
                })

    # Прибираємо порожні абзаци з країв, але зберігаємо порожні рядки
    # усередині документа - вони теж несуть інформацію про форматування.
    while blocks and blocks[0]["text"] == "":
        blocks.pop(0)
    while blocks and blocks[-1]["text"] == "":
        blocks.pop()

    return blocks


def split_words(text: str) -> list[str]:
    """Розбиває рядок на слова та пробіли (пробіли зберігаються як окремі токени)."""
    return WORD_RE.findall(text)


# --------------------------------------------------------------------------
# Опис відмінностей форматування у зрозумілому вигляді
# --------------------------------------------------------------------------

FORMAT_KEYS = ["bold", "italic", "underline", "font", "size", "color", "lang"]
FORMAT_LABELS = {
    "bold": "жирний",
    "italic": "курсив",
    "underline": "підкреслення",
    "font": "шрифт",
    "size": "розмір шрифту",
    "color": "колір тексту",
    "lang": "мова",
}

PARA_FMT_KEYS = ["alignment", "left_indent", "right_indent",
                 "first_line_indent", "space_before", "space_after"]
PARA_FMT_LABELS = {
    "alignment": "вирівнювання",
    "left_indent": "відступ зліва",
    "right_indent": "відступ справа",
    "first_line_indent": "відступ першого рядка",
    "space_before": "інтервал перед",
    "space_after": "інтервал після",
}
# Назва стилю абзацу ("style") свідомо не порівнюється: вона часто
# відрізняється лише через повторне збереження у Word (напр.
# "Body Text" -> "Основной текст" з іншим internal id), навіть коли
# візуально це той самий стиль, і лише створює шум.

# Атрибути, які на рівні прогону/абзацу зазвичай успадковуються від стилю
# документа. Якщо в одній версії значення задане явно, а в іншій - не
# задане (None, тобто успадковане), це НЕ обов'язково означає видиму
# відмінність - тому такі розбіжності показуються слабким маркером, а не
# як повноцінна зміна. "Жорсткою" зміна вважається, лише коли значення
# явно задані в обох версіях і відрізняються.
SOFT_RUN_KEYS = {"font", "size", "color", "lang"}
SOFT_PARA_KEYS = {"alignment", "left_indent", "right_indent",
                   "first_line_indent", "space_before", "space_after"}


def run_format_tuple(run_info: dict) -> tuple:
    return tuple(run_info[key] for key in FORMAT_KEYS)


def describe_value(key: str, value) -> str:
    if key in ("bold", "italic"):
        return "так" if value else "ні"
    if key == "underline":
        if value in (None, False):
            return "немає"
        if value is True:
            return "так"
        return str(getattr(value, "name", value))
    if value is None:
        return "за замовчуванням"
    if key == "size":
        return f"{value} пт"
    return str(value)


def describe_format_diff(old_fmt: tuple, new_fmt: tuple) -> tuple[list[str], list[str]]:
    """Повертає (жорсткі_відмінності, слабкі_відмінності) прогону."""
    hard, soft = [], []
    for key, old_v, new_v in zip(FORMAT_KEYS, old_fmt, new_fmt):
        if old_v == new_v:
            continue
        note = f"{FORMAT_LABELS[key]}: {describe_value(key, old_v)} → {describe_value(key, new_v)}"
        if key in SOFT_RUN_KEYS and (old_v is None or new_v is None):
            soft.append(note)
        else:
            hard.append(note)
    return hard, soft


def describe_para_value(key: str, value) -> str:
    if key == "alignment":
        return alignment_label(value)
    if value is None:
        return "за замовчуванням"
    if key in ("left_indent", "right_indent", "first_line_indent"):
        return f"{value} см"
    if key in ("space_before", "space_after"):
        return f"{value} пт"
    return str(value)


def describe_para_format_diff(old_fmt: dict, new_fmt: dict) -> tuple[list[str], list[str]]:
    """Повертає (жорсткі_відмінності, слабкі_відмінності) форматування абзацу."""
    hard, soft = [], []
    for key in PARA_FMT_KEYS:
        old_v = old_fmt.get(key)
        new_v = new_fmt.get(key)
        if old_v == new_v:
            continue
        note = f"{PARA_FMT_LABELS[key]}: {describe_para_value(key, old_v)} → {describe_para_value(key, new_v)}"
        if key in SOFT_PARA_KEYS and (old_v is None or new_v is None):
            soft.append(note)
        else:
            hard.append(note)
    return hard, soft


# --------------------------------------------------------------------------
# Побудова HTML-фрагментів з підсвіченими відмінностями
# --------------------------------------------------------------------------

def token_style(fmt: tuple, include_underline: bool = True) -> str:
    """Формує inline-стиль CSS, що відтворює реальне форматування прогону."""
    bold, italic, underline, font, size, color, lang = fmt
    styles = []
    if font:
        safe_font = font.replace(chr(34), "").replace(chr(39), "")
        styles.append(f"font-family:'{safe_font}'")
    if size:
        styles.append(f"font-size:{size}pt")
    if bold:
        styles.append("font-weight:700")
    if italic:
        styles.append("font-style:italic")
    if include_underline and underline:
        styles.append("text-decoration:underline")
    if color:
        styles.append(f"color:#{color}")

    attrs = f' style="{";".join(styles)}"' if styles else ""
    if lang:
        attrs += f' lang="{html.escape(lang)}"'
    return attrs


def render_token(word: str, fmt: tuple, kind: str, title: str = "") -> str:
    """Рендерить одне слово/пробіл із врахуванням його реального форматування."""
    if not word.strip():
        # Пробіл теж може бути відмінністю (напр. подвійний пробіл замість
        # одного) - для del/ins все одно підсвічуємо його фоном, інакше
        # така правка лишається повністю невидимою в звіті.
        if kind in ("del", "ins"):
            cls = "del" if kind == "del" else "ins"
            return f'<span class="{cls}">{html.escape(word)}</span>'
        return html.escape(word)

    text = html.escape(word)
    style = token_style(fmt, include_underline=(kind != "del"))
    cls_map = {"eq": None, "del": "del", "ins": "ins", "fmt": "fmtchg", "fmtsoft": "fmtsoft"}
    cls = cls_map[kind]
    cls_attr = f' class="{cls}"' if cls else ""
    title_attr = f' title="{html.escape(title)}"' if title else ""
    return f"<span{cls_attr}{style}{title_attr}>{text}</span>"


def paragraph_tokens(runs: list[dict]) -> list[tuple]:
    """Перетворює прогони абзацу на список (слово, форматування).

    Слова визначаються за ПОВНИМ текстом абзацу (об'єднанням усіх runs),
    а не по кожному run окремо. Це принципово важливо: той самий текст
    у різних збереженнях .docx нерідко розбивається на різну кількість
    runs (наприклад, слово "Предмет" може бути одним run в одному файлі
    і двома "П" + "редмет" в іншому). Якщо токенізувати по runs
    незалежно, такі суто технічні відмінності в розбитті виглядають як
    видалення й вставка тексту, хоча видимий текст ідентичний.
    """
    full_text = "".join(r["text"] for r in runs)

    spans: list[tuple[int, int, tuple]] = []
    pos = 0
    for r in runs:
        length = len(r["text"])
        if length:
            spans.append((pos, pos + length, run_format_tuple(r)))
        pos += length
    default_fmt = spans[-1][2] if spans else tuple(None for _ in FORMAT_KEYS)

    def fmt_at(offset: int) -> tuple:
        for start, end, fmt in spans:
            if start <= offset < end:
                return fmt
        return default_fmt

    tokens = []
    pos = 0
    for word in split_words(full_text):
        tokens.append((word, fmt_at(pos)))
        pos += len(word)
    return tokens


def render_paragraph_diff(old_runs: list[dict], new_runs: list[dict]) -> tuple[str, bool]:
    """Порівнює абзаци на рівні слів і форматування.

    Повертає (html, hard_changed), де hard_changed означає, що є реальна
    відмінність у тексті або "жорстка" відмінність форматування (обидві
    версії мають явно задане, але різне значення). Суто "слабкі"
    відмінності (значення задане в одній версії й успадковане в іншій)
    показуються приглушеним маркером, але не позначають абзац як змінений.
    """
    old_tokens = paragraph_tokens(old_runs)
    new_tokens = paragraph_tokens(new_runs)
    matcher = difflib.SequenceMatcher(None, old_tokens, new_tokens, autojunk=False)

    parts: list[str] = []
    hard_changed = False

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for word, fmt in old_tokens[i1:i2]:
                parts.append(render_token(word, fmt, "eq"))

        elif tag == "delete":
            hard_changed = True
            for word, fmt in old_tokens[i1:i2]:
                parts.append(render_token(word, fmt, "del"))

        elif tag == "insert":
            hard_changed = True
            for word, fmt in new_tokens[j1:j2]:
                parts.append(render_token(word, fmt, "ins"))

        elif tag == "replace":
            old_group = old_tokens[i1:i2]
            new_group = new_tokens[j1:j2]
            old_words = [w for w, _ in old_group]
            new_words = [w for w, _ in new_group]

            if old_words == new_words and old_group:
                # Той самий текст - відрізняється лише форматування.
                for (word, old_fmt), (_, new_fmt) in zip(old_group, new_group):
                    if not word.strip():
                        parts.append(html.escape(word))
                        continue
                    hard_notes, soft_notes = describe_format_diff(old_fmt, new_fmt)
                    if hard_notes:
                        hard_changed = True
                        parts.append(render_token(word, new_fmt, "fmt", "; ".join(hard_notes)))
                    elif soft_notes:
                        parts.append(render_token(word, new_fmt, "fmtsoft", "; ".join(soft_notes)))
                    else:
                        parts.append(render_token(word, new_fmt, "eq"))
            else:
                hard_changed = True
                for word, fmt in old_group:
                    parts.append(render_token(word, fmt, "del"))
                for word, fmt in new_group:
                    parts.append(render_token(word, fmt, "ins"))

    out = "".join(parts)
    return (out if out.strip() else "&nbsp;"), hard_changed


def block_full_html(block: dict, kind: str) -> str:
    """Рендерить цілий (доданий/видалений) блок з реальним форматуванням."""
    if block["kind"] == "para" and block["runs"] is not None:
        parts = [render_token(word, fmt, kind) for word, fmt in paragraph_tokens(block["runs"])]
        out = "".join(parts)
        return out if out.strip() else "&nbsp;"

    text = block["text"]
    if not text.strip():
        return "&nbsp;"
    cls = "del" if kind == "del" else "ins"
    return f'<span class="{cls}">{html.escape(text)}</span>'


def word_level_diff_html(old_text: str, new_text: str) -> str:
    """Просте порівняння на рівні слів (без форматування) - для рядків таблиць."""
    old_words = split_words(old_text)
    new_words = split_words(new_text)
    matcher = difflib.SequenceMatcher(None, old_words, new_words, autojunk=False)

    parts: list[str] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            parts.append(html.escape("".join(old_words[i1:i2])))
        elif tag == "delete":
            chunk = html.escape("".join(old_words[i1:i2]))
            if chunk.strip():
                parts.append(f'<span class="del">{chunk}</span>')
        elif tag == "insert":
            chunk = html.escape("".join(new_words[j1:j2]))
            if chunk.strip():
                parts.append(f'<span class="ins">{chunk}</span>')
        elif tag == "replace":
            old_chunk = html.escape("".join(old_words[i1:i2]))
            new_chunk = html.escape("".join(new_words[j1:j2]))
            if old_chunk.strip():
                parts.append(f'<span class="del">{old_chunk}</span>')
            if new_chunk.strip():
                parts.append(f'<span class="ins">{new_chunk}</span>')
    return "".join(parts) or "&nbsp;"


# --------------------------------------------------------------------------
# Побудова повного звіту порівняння
# --------------------------------------------------------------------------

def build_diff_html(old_blocks: list[dict], new_blocks: list[dict],
                     old_name: str, new_name: str) -> tuple[str, dict]:
    """Формує повний HTML-звіт порівняння двох списків блоків документа.

    Повертає (html, stats), де stats містить кількість доданих/видалених/
    змінених/незмінних абзаців. Кожен непорожній блок відмінності отримує
    клас "diffblock" та унікальний id для навігації по різницях.
    """
    old_texts = [b["text"] for b in old_blocks]
    new_texts = [b["text"] for b in new_blocks]
    matcher = difflib.SequenceMatcher(None, old_texts, new_texts, autojunk=False)

    rows: list[str] = []
    stats = {"added": 0, "removed": 0, "changed": 0, "equal": 0}
    counter = itertools.count(1)

    def render_removed(block: dict) -> str:
        stats["removed"] += 1
        diff_id = next(counter)
        text = block_full_html(block, "del")
        return f'<div class="para removed diffblock" id="diff-{diff_id}">{text}</div>'

    def render_added(block: dict) -> str:
        stats["added"] += 1
        diff_id = next(counter)
        text = block_full_html(block, "ins")
        return f'<div class="para added diffblock" id="diff-{diff_id}">{text}</div>'

    def render_matched(old_block: dict, new_block: dict) -> str:
        if old_block["kind"] == "para" and new_block["kind"] == "para":
            diff_html, hard_content_changed = render_paragraph_diff(old_block["runs"], new_block["runs"])
            hard_notes, soft_notes = describe_para_format_diff(old_block["fmt"], new_block["fmt"])
            changed = hard_content_changed or bool(hard_notes)

            note_html = ""
            if hard_notes:
                note_html += (f'<div class="fmt-note">Форматування абзацу: '
                               f'{html.escape("; ".join(hard_notes))}</div>')
            if soft_notes:
                note_html += (f'<div class="fmt-note-soft">Можлива відмінність форматування '
                               f'(успадковане значення): {html.escape("; ".join(soft_notes))}</div>')

            if changed:
                stats["changed"] += 1
                diff_id = next(counter)
                return (f'<div class="para changed diffblock" id="diff-{diff_id}">'
                        f'{note_html}<div class="para-text">{diff_html}</div></div>')

            stats["equal"] += 1
            return f'<div class="para equal">{note_html}<div class="para-text">{diff_html}</div></div>'

        old_text, new_text = old_block["text"], new_block["text"]
        if old_text == new_text:
            stats["equal"] += 1
            text = html.escape(old_text) if old_text.strip() else "&nbsp;"
            return f'<div class="para equal">{text}</div>'

        stats["changed"] += 1
        diff_id = next(counter)
        diff_html = word_level_diff_html(old_text, new_text)
        return f'<div class="para changed diffblock" id="diff-{diff_id}">{diff_html}</div>'

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                rows.append(render_matched(old_blocks[i1 + k], new_blocks[j1 + k]))

        elif tag == "delete":
            for block in old_blocks[i1:i2]:
                rows.append(render_removed(block))

        elif tag == "insert":
            for block in new_blocks[j1:j2]:
                rows.append(render_added(block))

        elif tag == "replace":
            old_slice = old_blocks[i1:i2]
            new_slice = new_blocks[j1:j2]
            common = min(len(old_slice), len(new_slice))

            for k in range(common):
                rows.append(render_matched(old_slice[k], new_slice[k]))
            for extra in old_slice[common:]:
                rows.append(render_removed(extra))
            for extra in new_slice[common:]:
                rows.append(render_added(extra))

    similarity = matcher.ratio() * 100
    timestamp = datetime.now().strftime("%d.%m.%Y %H:%M")

    report_html = HTML_TEMPLATE.format(
        old_name=html.escape(os.path.basename(old_name)),
        new_name=html.escape(os.path.basename(new_name)),
        timestamp=timestamp,
        similarity=f"{similarity:.1f}",
        added=stats["added"],
        removed=stats["removed"],
        changed=stats["changed"],
        body="\n".join(rows) if rows else '<div class="para equal">Документи не містять тексту.</div>',
    )
    return report_html, stats


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="uk">
<head>
<meta charset="utf-8">
<title>Звіт порівняння документів</title>
<style>
  body {{
    font-family: "Segoe UI", Calibri, Arial, sans-serif;
    background: #f4f5f7;
    color: #1f2328;
    margin: 0;
    padding: 24px;
    font-size: 14px;
    line-height: 1.55;
    text-align: justify;
  }}
  .header {{
    background: #ffffff;
    border: 1px solid #d9dce1;
    border-radius: 8px;
    padding: 16px 20px;
    margin-bottom: 18px;
  }}
  .header h1 {{
    font-size: 17px;
    margin: 0 0 8px 0;
  }}
  .files {{
    display: flex;
    gap: 24px;
    flex-wrap: wrap;
    font-size: 13px;
    color: #444;
    margin-bottom: 10px;
  }}
  .files b {{ color: #111; }}
  .stats {{
    display: flex;
    gap: 10px;
    flex-wrap: wrap;
    font-size: 12.5px;
  }}
  .badge {{
    padding: 3px 10px;
    border-radius: 12px;
    font-weight: 600;
  }}
  .badge.added {{ background: #daf5df; color: #1a7f37; }}
  .badge.removed {{ background: #fde1e1; color: #c22626; }}
  .badge.changed {{ background: #fff2cc; color: #9a6700; }}
  .badge.similarity {{ background: #e2e8ff; color: #2947c7; }}
  .timestamp {{ color: #888; font-size: 12px; margin-top: 6px; }}

  .document {{
    background: #ffffff;
    border: 1px solid #d9dce1;
    border-radius: 8px;
    padding: 18px 22px;
    text-align: justify;
  }}
  .para {{
    padding: 6px 10px;
    margin: 2px 0;
    border-radius: 4px;
    white-space: pre-wrap;
    word-wrap: break-word;
    text-align: justify;
    text-justify: inter-word;
  }}
  .para-text {{ text-align: justify; text-justify: inter-word; }}
  .para.equal {{ background: transparent; }}
  .para.added {{ background: #eaffee; border-left: 3px solid #2da44e; }}
  .para.removed {{ background: #ffeef0; border-left: 3px solid #cf222e; }}
  .para.changed {{ background: #fffaf0; border-left: 3px solid #d4a72c; }}

  .ins {{
    background: #baf3c2;
    color: #116329;
    text-decoration: none;
    border-radius: 2px;
    padding: 0 1px;
  }}
  .del {{
    background: #ffc9c9;
    color: #82071e;
    text-decoration: line-through;
    border-radius: 2px;
    padding: 0 1px;
  }}
  .fmtchg {{
    background: #fff3b8;
    border-bottom: 2px dotted #9a6700;
    border-radius: 2px;
    padding: 0 1px;
    cursor: help;
  }}
  .fmtsoft {{
    border-bottom: 1px dotted #9aa5b1;
    cursor: help;
  }}
  .fmt-note {{
    font-size: 12px;
    color: #9a6700;
    background: #fffaf0;
    border: 1px dashed #e2c15c;
    padding: 4px 8px;
    border-radius: 4px;
    margin-bottom: 6px;
    text-align: left;
  }}
  .fmt-note-soft {{
    font-size: 11.5px;
    color: #8b96a3;
    padding: 2px 8px;
    margin-bottom: 6px;
    text-align: left;
  }}
  .legend {{
    font-size: 12px;
    color: #555;
    margin-top: 14px;
  }}
</style>
</head>
<body>
  <div class="header">
    <h1>Звіт порівняння документів</h1>
    <div class="files">
      <div>Старий файл: <b>{old_name}</b></div>
      <div>Новий файл: <b>{new_name}</b></div>
    </div>
    <div class="stats">
      <span class="badge similarity">Схожість: {similarity}%</span>
      <span class="badge added">Додано абзаців: {added}</span>
      <span class="badge removed">Видалено абзаців: {removed}</span>
      <span class="badge changed">Змінено абзаців: {changed}</span>
    </div>
    <div class="timestamp">Сформовано: {timestamp}</div>
  </div>

  <div class="document">
    {body}
  </div>

  <div class="legend">
    <span class="ins">Доданий текст</span> &nbsp;&nbsp;
    <span class="del">Видалений текст</span> &nbsp;&nbsp;
    <span class="fmtchg">Змінено форматування (наведіть курсор для деталей)</span> &nbsp;&nbsp;
    <span class="fmtsoft">Можлива відмінність форматування (успадковане значення)</span>
  </div>
</body>
</html>
"""


# --------------------------------------------------------------------------
# GUI
# --------------------------------------------------------------------------

class DropZone(ttk.Frame):
    """Панель вибору файлу з підтримкою drag-and-drop і кліку для перегляду."""

    def __init__(self, master, title: str, accent: str, on_file_chosen, **kwargs):
        super().__init__(master, **kwargs)
        self.on_file_chosen = on_file_chosen
        self.file_path: str | None = None

        self.configure(relief="groove", borderwidth=2, padding=14)

        self.title_label = ttk.Label(self, text=title, font=("Segoe UI", 11, "bold"))
        self.title_label.pack(anchor="w")

        self.hint_label = ttk.Label(
            self,
            text="Перетягніть .docx файл сюди\nабо натисніть, щоб обрати"
            if DND_AVAILABLE else "Натисніть, щоб обрати .docx файл",
            justify="center",
            foreground="#666666",
        )
        self.hint_label.pack(expand=True, fill="both", pady=18)

        self.path_label = ttk.Label(self, text="Файл не обрано", foreground="#999999",
                                     wraplength=260, justify="left")
        self.path_label.pack(anchor="w", fill="x")

        self.accent = accent
        self._bind_click(self)
        self._bind_click(self.title_label)
        self._bind_click(self.hint_label)

        if DND_AVAILABLE:
            for widget in (self, self.hint_label, self.title_label):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)
                widget.dnd_bind("<<DragEnter>>", self._on_drag_enter)
                widget.dnd_bind("<<DragLeave>>", self._on_drag_leave)

    def _bind_click(self, widget):
        widget.bind("<Button-1>", lambda _e: self._browse())

    def _on_drag_enter(self, _event):
        self.configure(relief="solid")

    def _on_drag_leave(self, _event):
        self.configure(relief="groove")

    def _on_drop(self, event):
        self.configure(relief="groove")
        paths = self._parse_dnd_paths(event.data)
        if not paths:
            return
        path = paths[0]
        if not path.lower().endswith(".docx"):
            messagebox.showwarning(APP_TITLE, "Підтримуються лише файли .docx")
            return
        self._set_path(path)

    @staticmethod
    def _parse_dnd_paths(data: str) -> list[str]:
        # tkinterdnd2 обгортає шляхи з пробілами у фігурні дужки {...}
        return [p.strip("{}") for p in re.findall(r"\{[^}]*\}|\S+", data)]

    def _browse(self):
        path = filedialog.askopenfilename(
            title="Оберіть .docx файл",
            filetypes=[("Word документи", "*.docx")],
        )
        if path:
            self._set_path(path)

    def _set_path(self, path: str):
        self.file_path = path
        self.path_label.configure(text=path, foreground="#1f2328")
        self.on_file_chosen()


class DocxCompareApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1080x760")
        self.root.minsize(820, 560)

        self._last_html = ""
        self.diff_total = 0
        self.diff_index = -1

        self._build_layout()

    # ---- layout -----------------------------------------------------

    def _build_layout(self):
        style = ttk.Style()
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass

        top_frame = ttk.Frame(self.root, padding=(16, 14, 16, 6))
        top_frame.pack(side="top", fill="x")
        top_frame.columnconfigure(0, weight=1)
        top_frame.columnconfigure(1, weight=1)

        self.old_zone = DropZone(top_frame, "Старий документ", "#cf222e",
                                  self._update_compare_state)
        self.old_zone.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        self.new_zone = DropZone(top_frame, "Новий документ", "#2da44e",
                                  self._update_compare_state)
        self.new_zone.grid(row=0, column=1, sticky="nsew", padx=(8, 0))

        action_frame = ttk.Frame(self.root, padding=(16, 6, 16, 10))
        action_frame.pack(side="top", fill="x")

        self.compare_btn = ttk.Button(
            action_frame, text="Порівняти документи",
            command=self._run_compare, state="disabled")
        self.compare_btn.pack(side="left")

        self.save_btn = ttk.Button(
            action_frame, text="Зберегти HTML-звіт",
            command=self._save_report, state="disabled")
        self.save_btn.pack(side="left", padx=8)

        self.browser_btn = ttk.Button(
            action_frame, text="Відкрити у браузері",
            command=self._open_in_browser, state="disabled")
        self.browser_btn.pack(side="left")

        self.prev_diff_btn = ttk.Button(
            action_frame, text="▲ Попередня різниця",
            command=self._goto_prev_diff, state="disabled")
        self.prev_diff_btn.pack(side="left", padx=(16, 0))

        self.next_diff_btn = ttk.Button(
            action_frame, text="▼ Наступна різниця",
            command=self._goto_next_diff, state="disabled")
        self.next_diff_btn.pack(side="left", padx=(4, 0))

        self.diff_counter_label = ttk.Label(action_frame, text="", foreground="#666666")
        self.diff_counter_label.pack(side="left", padx=(8, 0))

        self.status_label = ttk.Label(action_frame, text="", foreground="#666666")
        self.status_label.pack(side="right")

        result_frame = ttk.Frame(self.root, padding=(16, 0, 16, 16))
        result_frame.pack(side="top", fill="both", expand=True)

        if HTMLFRAME_AVAILABLE:
            self.html_view = HtmlFrame(result_frame, messages_enabled=False)
            self.html_view.pack(fill="both", expand=True)
            self.html_view.load_html(self._placeholder_html())
        else:
            self.html_view = None
            self.text_view = tk.Text(result_frame, wrap="word", font=("Consolas", 10))
            self.text_view.pack(fill="both", expand=True)
            self.text_view.insert("1.0", "Модуль tkinterweb не знайдено.\n"
                                           "Результат буде відкрито у браузері.")
            self.text_view.configure(state="disabled")

        # Прив'язуємо клавіші для швидкої навігації по різницях.
        self.root.bind("<Alt-Down>", lambda _e: self._goto_next_diff())
        self.root.bind("<Alt-Up>", lambda _e: self._goto_prev_diff())

        # tkinterweb не показує стандартні браузерні спливаючі підказки
        # для атрибута title (він розпізнає лише тег <title> сторінки),
        # тому підказки з деталями форматування реалізовані вручну -
        # періодичним опитуванням елемента під курсором.
        self._tooltip_win = None
        self._tooltip_text = ""
        if self.html_view is not None:
            self._poll_tooltip()

    def _poll_tooltip(self):
        if self.html_view is not None:
            try:
                title = self.html_view.get_currently_hovered_node_attribute("title")
            except Exception:
                title = ""
            if title:
                self._show_tooltip(title)
            else:
                self._hide_tooltip()
        self.root.after(150, self._poll_tooltip)

    def _show_tooltip(self, text: str):
        x = self.root.winfo_pointerx() + 16
        y = self.root.winfo_pointery() + 12

        if self._tooltip_win is None:
            win = tk.Toplevel(self.root)
            win.overrideredirect(True)
            win.attributes("-topmost", True)
            label = tk.Label(
                win, text=text, justify="left", background="#ffffe1",
                foreground="#1f2328", relief="solid", borderwidth=1,
                font=("Segoe UI", 9), padx=6, pady=3, wraplength=420)
            label.pack()
            win.geometry(f"+{x}+{y}")
            self._tooltip_win = win
            self._tooltip_label = label
            self._tooltip_text = text
        else:
            if text != self._tooltip_text:
                self._tooltip_label.configure(text=text)
                self._tooltip_text = text
            self._tooltip_win.geometry(f"+{x}+{y}")

    def _hide_tooltip(self):
        if self._tooltip_win is not None:
            self._tooltip_win.destroy()
            self._tooltip_win = None
            self._tooltip_text = ""

    @staticmethod
    def _placeholder_html() -> str:
        return (
            "<html><body style='font-family:Segoe UI,Arial,sans-serif;"
            "color:#888;display:flex;align-items:center;justify-content:center;"
            "height:90vh;'><p>Оберіть два .docx файли та натисніть "
            "«Порівняти документи»</p></body></html>"
        )

    # ---- логіка -------------------------------------------------------

    def _update_compare_state(self):
        ready = bool(self.old_zone.file_path and self.new_zone.file_path)
        self.compare_btn.configure(state="normal" if ready else "disabled")

    def _run_compare(self):
        old_path = self.old_zone.file_path
        new_path = self.new_zone.file_path
        if not old_path or not new_path:
            return

        self.status_label.configure(text="Порівняння...")
        self.root.config(cursor="watch")
        self.root.update_idletasks()

        try:
            old_blocks = read_docx_blocks(old_path)
            new_blocks = read_docx_blocks(new_path)
            report_html, stats = build_diff_html(old_blocks, new_blocks, old_path, new_path)
        except ValueError as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            self.status_label.configure(text="Помилка")
            return
        except Exception:
            messagebox.showerror(
                APP_TITLE,
                "Не вдалося порівняти файли:\n" + traceback.format_exc(limit=2))
            self.status_label.configure(text="Помилка")
            return
        finally:
            self.root.config(cursor="")

        self._last_html = report_html
        self.diff_total = stats["added"] + stats["removed"] + stats["changed"]
        self.diff_index = -1

        if self.html_view is not None:
            self.html_view.load_html(report_html)
        else:
            self._open_in_browser()

        self.save_btn.configure(state="normal")
        self.browser_btn.configure(state="normal")

        nav_state = "normal" if (self.diff_total > 0 and self.html_view is not None) else "disabled"
        self.prev_diff_btn.configure(state=nav_state)
        self.next_diff_btn.configure(state=nav_state)
        self.diff_counter_label.configure(
            text=f"Різниць знайдено: {self.diff_total}" if self.diff_total else "Відмінностей не знайдено")

        self.status_label.configure(text="Готово")

    def _save_report(self):
        if not self._last_html:
            return
        path = filedialog.asksaveasfilename(
            title="Зберегти звіт порівняння",
            defaultextension=".html",
            filetypes=[("HTML файл", "*.html")],
            initialfile="diff_report.html",
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write(self._last_html)
            messagebox.showinfo(APP_TITLE, f"Звіт збережено:\n{path}")
        except OSError as exc:
            messagebox.showerror(APP_TITLE, f"Не вдалося зберегти файл:\n{exc}")

    def _open_in_browser(self):
        if not self._last_html:
            return
        fd, path = tempfile.mkstemp(suffix=".html", prefix="docx_diff_")
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(self._last_html)
        webbrowser.open(f"file://{path}")

    # ---- навігація по різницях -----------------------------------------

    def _goto_next_diff(self):
        if self.diff_total == 0 or self.html_view is None:
            return
        self.diff_index = (self.diff_index + 1) % self.diff_total
        self._scroll_to_diff()

    def _goto_prev_diff(self):
        if self.diff_total == 0 or self.html_view is None:
            return
        self.diff_index = (self.diff_index - 1) % self.diff_total
        self._scroll_to_diff()

    def _scroll_to_diff(self):
        try:
            self.html_view.yview_toelement(".diffblock", index=self.diff_index)
        except Exception:
            pass
        self.diff_counter_label.configure(text=f"Різниця {self.diff_index + 1} з {self.diff_total}")


def main():
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    DocxCompareApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
