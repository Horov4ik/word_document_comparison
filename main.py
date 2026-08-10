"""
Порівняння двох .docx файлів з візуальним підсвічуванням різниці.

Десктопний застосунок на tkinter:
  - вибір/перетягування (drag-and-drop) старого й нового .docx файлів
  - порівняння тексту за допомогою python-docx + difflib
  - показ результату у вигляді стилізованого HTML-звіту
    (додане - зелене, видалене - червоне закреслене)
"""

import os
import re
import sys
import html
import difflib
import tempfile
import webbrowser
import traceback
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


APP_TITLE = "Порівняння Word документів (.docx)"
WORD_RE = re.compile(r"\s+|\S+")


# --------------------------------------------------------------------------
# Читання та порівняння документів
# --------------------------------------------------------------------------

def read_docx_text_blocks(path: str) -> list[str]:
    """Повертає список текстових блоків (абзаци + текст таблиць) документа."""
    try:
        document = Document(path)
    except PackageNotFoundError as exc:
        raise ValueError(f"Файл не є коректним .docx документом:\n{path}") from exc

    blocks: list[str] = []
    for paragraph in document.paragraphs:
        blocks.append(paragraph.text)

    for table_index, table in enumerate(document.tables, start=1):
        for row in table.rows:
            cells_text = [cell.text.strip() for cell in row.cells]
            if any(cells_text):
                blocks.append(" | ".join(cells_text))

    # Прибираємо порожні абзаци з країв, але зберігаємо порожні рядки
    # усередині документа - вони теж несуть інформацію про форматування.
    while blocks and blocks[0] == "":
        blocks.pop(0)
    while blocks and blocks[-1] == "":
        blocks.pop()

    return blocks


def split_words(text: str) -> list[str]:
    """Розбиває рядок на слова та пробіли (пробіли зберігаються як окремі токени)."""
    return WORD_RE.findall(text)


def word_level_diff_html(old_text: str, new_text: str) -> str:
    """Повертає HTML-рядок з підсвіченими відмінностями на рівні слів."""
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


def build_diff_html(old_blocks: list[str], new_blocks: list[str],
                     old_name: str, new_name: str) -> str:
    """Формує повний HTML-звіт порівняння двох списків текстових блоків."""
    matcher = difflib.SequenceMatcher(None, old_blocks, new_blocks, autojunk=False)

    rows: list[str] = []
    stats = {"added": 0, "removed": 0, "changed": 0, "equal": 0}

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for block in old_blocks[i1:i2]:
                stats["equal"] += 1
                text = html.escape(block) if block.strip() else "&nbsp;"
                rows.append(f'<div class="para equal">{text}</div>')

        elif tag == "delete":
            for block in old_blocks[i1:i2]:
                stats["removed"] += 1
                text = html.escape(block) if block.strip() else "&nbsp;"
                rows.append(f'<div class="para removed">'
                             f'<span class="del">{text}</span></div>')

        elif tag == "insert":
            for block in new_blocks[j1:j2]:
                stats["added"] += 1
                text = html.escape(block) if block.strip() else "&nbsp;"
                rows.append(f'<div class="para added">'
                             f'<span class="ins">{text}</span></div>')

        elif tag == "replace":
            old_slice = old_blocks[i1:i2]
            new_slice = new_blocks[j1:j2]
            common = min(len(old_slice), len(new_slice))

            for k in range(common):
                stats["changed"] += 1
                diff_html = word_level_diff_html(old_slice[k], new_slice[k])
                rows.append(f'<div class="para changed">{diff_html}</div>')

            for extra in old_slice[common:]:
                stats["removed"] += 1
                text = html.escape(extra) if extra.strip() else "&nbsp;"
                rows.append(f'<div class="para removed">'
                             f'<span class="del">{text}</span></div>')

            for extra in new_slice[common:]:
                stats["added"] += 1
                text = html.escape(extra) if extra.strip() else "&nbsp;"
                rows.append(f'<div class="para added">'
                             f'<span class="ins">{text}</span></div>')

    similarity = matcher.ratio() * 100
    timestamp = datetime.now().strftime("%d.%m.%Y %H:%M")

    return HTML_TEMPLATE.format(
        old_name=html.escape(os.path.basename(old_name)),
        new_name=html.escape(os.path.basename(new_name)),
        timestamp=timestamp,
        similarity=f"{similarity:.1f}",
        added=stats["added"],
        removed=stats["removed"],
        changed=stats["changed"],
        body="\n".join(rows) if rows else '<div class="para equal">Документи не містять тексту.</div>',
    )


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
  }}
  .para {{
    padding: 6px 10px;
    margin: 2px 0;
    border-radius: 4px;
    white-space: pre-wrap;
    word-wrap: break-word;
  }}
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
    <span class="del">Видалений текст</span>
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

        self._build_layout()
        self._last_html = ""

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
            old_blocks = read_docx_text_blocks(old_path)
            new_blocks = read_docx_text_blocks(new_path)
            report_html = build_diff_html(old_blocks, new_blocks, old_path, new_path)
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

        if self.html_view is not None:
            self.html_view.load_html(report_html)
        else:
            self._open_in_browser()

        self.save_btn.configure(state="normal")
        self.browser_btn.configure(state="normal")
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


def main():
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    DocxCompareApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
