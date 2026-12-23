#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SarWord - Саратовский Word v1.1 (фикс форматирования Ж/К/Ч/Цвет)
Текстовый редактор. Совместим с Windows XP SP3 / Vista / 7 / 8 / 8.1 / 10.
"""

import os
import sys
import json
import datetime
import tempfile

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, colorchooser
    import tkinter.font as tkfont
except ImportError:
    import Tkinter as tk
    import ttk
    import tkFileDialog as filedialog
    import tkMessageBox as messagebox
    import tkColorChooser as colorchooser
    import tkFont as tkfont

APP_TITLE = "SarWord - Саратовский Word"
APP_VERSION = "1.1"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SETTINGS_FILE = os.path.join(SCRIPT_DIR, "settings.json")

DEFAULT_FONT = "Times New Roman"
DEFAULT_SIZE = 12
COLOR_BLACK = "#000000"


def load_settings():
    d = {"family": DEFAULT_FONT, "size": DEFAULT_SIZE, "wrap": True}
    try:
        if os.path.isfile(SETTINGS_FILE):
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                d.update(json.load(f))
    except Exception:
        pass
    return d


def save_settings(d):
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def decode_txt(raw):
    if raw.startswith(b"\xef\xbb\xbf"):
        try:
            return raw[3:].decode("utf-8")
        except Exception:
            pass
    for enc in ("utf-8", "cp1251", "cp866"):
        try:
            return raw.decode(enc)
        except Exception:
            pass
    return raw.decode("latin-1", errors="replace")


def _safe_remove(path):
    try:
        os.remove(path)
    except Exception:
        pass


class StyleTag(object):
    __slots__ = ("family", "size", "bold", "italic", "underline", "fg", "bg", "justify")

    def __init__(self, family=DEFAULT_FONT, size=DEFAULT_SIZE, bold=False,
                 italic=False, underline=False, fg=COLOR_BLACK, bg=None, justify=None):
        self.family = family
        self.size = size
        self.bold = bold
        self.italic = italic
        self.underline = underline
        self.fg = fg
        self.bg = bg
        self.justify = justify

    def key(self):
        return (self.family, self.size, self.bold, self.italic,
                self.underline, self.fg, self.bg, self.justify)

    def copy(self):
        return StyleTag(self.family, self.size, self.bold, self.italic,
                        self.underline, self.fg, self.bg, self.justify)

    def to_dict(self):
        return {"family": self.family, "size": self.size, "bold": self.bold,
                "italic": self.italic, "underline": self.underline,
                "fg": self.fg, "bg": self.bg, "justify": self.justify}

    @classmethod
    def from_dict(cls, d):
        return cls(d.get("family", DEFAULT_FONT), int(d.get("size", DEFAULT_SIZE)),
                   bool(d.get("bold")), bool(d.get("italic")),
                   bool(d.get("underline")), d.get("fg", COLOR_BLACK),
                   d.get("bg"), d.get("justify"))


class SarWord(tk.Tk):
    def __init__(self):
        tk.Tk.__init__(self)
        self.title(APP_TITLE)
        self.geometry("1100x740")
        self.minsize(760, 500)

        self.settings = load_settings()
        self.current_file = None
        self.modified = False

        self.tag_cache = {}
        self.tag_styles = {}
        self._font_refs = {}      # держим Font-объекты живыми!
        self._pending_style = None

        self.cur_family = tk.StringVar(value=self.settings["family"])
        self.cur_size = tk.StringVar(value=str(self.settings["size"]))

        self._build_menu()
        self._build_toolbar()
        self._build_text()
        self._build_statusbar()
        self._bind_keys()
        self._apply_wrap()
        self._update_status()
        self.protocol("WM_DELETE_WINDOW", self.quit_app)
        self.text.focus_set()

    # ---------- Интерфейс ----------
    def _build_menu(self):
        mb = tk.Menu(self)
        m = tk.Menu(mb, tearoff=0)
        m.add_command(label="Новый", accelerator="Ctrl+N", command=self.new_file)
        m.add_command(label="Открыть...", accelerator="Ctrl+O", command=self.open_file)
        m.add_command(label="Сохранить", accelerator="Ctrl+S", command=self.save_file)
        m.add_command(label="Сохранить как...", command=self.save_file_as)
        m.add_separator()
        m.add_command(label="Экспорт в RTF...", command=self.export_rtf)
        m.add_command(label="Экспорт в HTML...", command=self.export_html)
        m.add_separator()
        m.add_command(label="Печать...", accelerator="Ctrl+P", command=self.print_file)
        m.add_separator()
        m.add_command(label="Выход", command=self.quit_app)
        mb.add_cascade(label="Файл", menu=m)

        m = tk.Menu(mb, tearoff=0)
        m.add_command(label="Отменить", accelerator="Ctrl+Z", command=self.undo)
        m.add_command(label="Повторить", accelerator="Ctrl+Y", command=self.redo)
        m.add_separator()
        m.add_command(label="Вырезать", accelerator="Ctrl+X", command=self.cut)
        m.add_command(label="Копировать", accelerator="Ctrl+C", command=self.copy)
        m.add_command(label="Вставить", accelerator="Ctrl+V", command=self.paste)
        m.add_separator()
        m.add_command(label="Выделить всё", accelerator="Ctrl+A", command=self.select_all)
        m.add_separator()
        m.add_command(label="Найти...", accelerator="Ctrl+F", command=self.find_dialog)
        m.add_command(label="Заменить...", accelerator="Ctrl+H", command=self.replace_dialog)
        mb.add_cascade(label="Правка", menu=m)

        m = tk.Menu(mb, tearoff=0)
        m.add_command(label="Жирный", accelerator="Ctrl+B", command=self.toggle_bold)
        m.add_command(label="Курсив", accelerator="Ctrl+I", command=self.toggle_italic)
        m.add_command(label="Подчёркнутый", accelerator="Ctrl+U", command=self.toggle_underline)
        m.add_separator()
        m.add_command(label="Цвет текста...", command=self.choose_color)
        m.add_command(label="Убрать цвет", command=self.clear_color)
        m.add_separator()
        m.add_command(label="По левому краю", command=lambda: self.set_justify("left"))
        m.add_command(label="По центру", command=lambda: self.set_justify("center"))
        m.add_command(label="По правому краю", command=lambda: self.set_justify("right"))
        mb.add_cascade(label="Формат", menu=m)

        m = tk.Menu(mb, tearoff=0)
        self.var_wrap = tk.BooleanVar(value=bool(self.settings.get("wrap", True)))
        m.add_checkbutton(label="Перенос по словам", variable=self.var_wrap, command=self._apply_wrap)
        mb.add_cascade(label="Вид", menu=m)

        m = tk.Menu(mb, tearoff=0)
        m.add_command(label="О программе", command=self.about)
        mb.add_cascade(label="Справка", menu=m)
        self.config(menu=mb)

    def _build_toolbar(self):
        bar = tk.Frame(self, bg="#e8e8e8", bd=1, relief="raised")
        bar.pack(fill="x", side="top")
        tk.Label(bar, text="Шрифт:", bg="#e8e8e8").pack(side="left", padx=(6, 2), pady=4)
        try:
            fams = sorted(set(tkfont.families()))
        except Exception:
            fams = [DEFAULT_FONT, "Arial", "Courier New", "Verdana", "Tahoma"]
        self.font_combo = ttk.Combobox(bar, textvariable=self.cur_family,
                                        values=fams, width=22, state="readonly")
        self.font_combo.pack(side="left", padx=2, pady=4)
        self.font_combo.bind("<<ComboboxSelected>>", self._on_family_change)

        tk.Label(bar, text="Размер:", bg="#e8e8e8").pack(side="left", padx=(8, 2))
        sizes = ["8", "9", "10", "11", "12", "14", "16", "18", "20", "22", "24", "28", "32", "36", "48", "72"]
        self.size_combo = ttk.Combobox(bar, textvariable=self.cur_size,
                                        values=sizes, width=5, state="readonly")
        self.size_combo.pack(side="left", padx=2, pady=4)
        self.size_combo.bind("<<ComboboxSelected>>", self._on_size_change)

        tk.Frame(bar, width=8, bg="#e8e8e8").pack(side="left")
        tk.Button(bar, text="Ж", font=("Times New Roman", 12, "bold"),
                  width=3, command=self.toggle_bold, relief="raised").pack(side="left", padx=2, pady=3)
        tk.Button(bar, text="К", font=("Times New Roman", 12, "italic"),
                  width=3, command=self.toggle_italic, relief="raised").pack(side="left", padx=2, pady=3)
        tk.Button(bar, text="Ч", font=("Times New Roman", 12, "underline"),
                  width=3, command=self.toggle_underline, relief="raised").pack(side="left", padx=2, pady=3)

        tk.Frame(bar, width=8, bg="#e8e8e8").pack(side="left")
        tk.Button(bar, text="Цвет", width=6, command=self.choose_color).pack(side="left", padx=2)
        tk.Button(bar, text="×", width=2, command=self.clear_color).pack(side="left", padx=2)

        tk.Frame(bar, width=8, bg="#e8e8e8").pack(side="left")
        tk.Button(bar, text="Л", width=3, command=lambda: self.set_justify("left")).pack(side="left", padx=2)
        tk.Button(bar, text="Ц", width=3, command=lambda: self.set_justify("center")).pack(side="left", padx=2)
        tk.Button(bar, text="П", width=3, command=lambda: self.set_justify("right")).pack(side="left", padx=2)

        tk.Frame(bar, width=8, bg="#e8e8e8").pack(side="left")
        tk.Button(bar, text="↶", width=3, command=self.undo).pack(side="left", padx=2)
        tk.Button(bar, text="↷", width=3, command=self.redo).pack(side="left", padx=2)

    def _build_text(self):
        frame = tk.Frame(self)
        frame.pack(fill="both", expand=True, padx=4, pady=4)
        sb = tk.Scrollbar(frame)
        sb.pack(side="right", fill="y")
        self.text = tk.Text(frame, wrap="word", undo=True, autoseparators=True,
                             maxundo=-1,
                             font=(self.settings["family"], int(self.settings["size"])),
                             yscrollcommand=sb.set, padx=20, pady=20,
                             insertbackground="black", borderwidth=1, relief="solid")
        self.text.pack(side="left", fill="both", expand=True)
        sb.config(command=self.text.yview)
        self.text.bind("<<Modified>>", self._on_modified)
        self.text.bind("<Button-1>", self._on_text_click, add="+")

    def _build_statusbar(self):
        sb = tk.Frame(self, bg="#e8e8e8", bd=1, relief="sunken")
        sb.pack(fill="x", side="bottom")
        self.status_msg = tk.Label(sb, text="Готов", bg="#e8e8e8", anchor="w")
        self.status_msg.pack(side="left", padx=8)
        self.status_pos = tk.Label(sb, text="Стр 1, Стлб 1", bg="#e8e8e8")
        self.status_pos.pack(side="right", padx=8)
        self.status_count = tk.Label(sb, text="Символов: 0, Слов: 0", bg="#e8e8e8")
        self.status_count.pack(side="right", padx=8)

    def _bind_keys(self):
        self.bind_all("<Control-n>", lambda e: self.new_file())
        self.bind_all("<Control-o>", lambda e: self.open_file())
        self.bind_all("<Control-s>", lambda e: self.save_file())
        self.bind_all("<Control-S>", lambda e: self.save_file_as())
        self.bind_all("<Control-b>", lambda e: self.toggle_bold())
        self.bind_all("<Control-i>", lambda e: self.toggle_italic())
        self.bind_all("<Control-u>", lambda e: self.toggle_underline())
        self.bind_all("<Control-z>", lambda e: self.undo())
        self.bind_all("<Control-y>", lambda e: self.redo())
        self.bind_all("<Control-f>", lambda e: self.find_dialog())
        self.bind_all("<Control-h>", lambda e: self.replace_dialog())
        self.bind_all("<Control-p>", lambda e: self.print_file())
        self.bind_all("<Control-a>", lambda e: self.select_all())
        self.text.bind("<KeyRelease>", self._on_key_release)
        self.text.bind("<ButtonRelease-1>", lambda e: self._update_status())

    def _apply_wrap(self):
        self.text.config(wrap="word" if self.var_wrap.get() else "none")
        self.settings["wrap"] = self.var_wrap.get()
        save_settings(self.settings)

    # ---------- Теги и шрифты (ИСПРАВЛЕНО) ----------
    def _clear_style_tags(self):
        for t in list(self.tag_styles.keys()):
            try:
                self.text.tag_delete(t)
            except Exception:
                pass
        self.tag_cache.clear()
        self.tag_styles.clear()
        self._font_refs.clear()
        self._pending_style = None

    def _clear_all_tags(self):
        self._clear_style_tags()
        for t in ("just_left", "just_center", "just_right"):
            try:
                self.text.tag_delete(t)
            except Exception:
                pass

    def _ensure_tag(self, style):
        key = style.key()
        if key in self.tag_cache:
            return self.tag_cache[key]
        tag = "style_{}".format(len(self.tag_cache))
        try:
            f = tkfont.Font(
                family=style.family,
                size=style.size,
                weight="bold" if style.bold else "normal",
                slant="italic" if style.italic else "roman",
                underline=1 if style.underline else 0,
                overstrike=0
            )
            # ВАЖНО: храним ссылку, иначе Tk удалит шрифт!
            self._font_refs[tag] = f
            self.text.tag_configure(tag, font=f, foreground=style.fg)
        except Exception:
            self.text.tag_configure(tag, foreground=style.fg)
        if style.bg:
            self.text.tag_configure(tag, background=style.bg)
        if style.justify:
            self.text.tag_configure(tag, justify=style.justify)
        self.tag_cache[key] = tag
        self.tag_styles[tag] = style
        return tag

    def _get_style_at(self, pos):
        try:
            tags = self.text.tag_names(pos)
        except Exception:
            tags = ()
        for t in reversed(tags):
            if t in self.tag_styles:
                return self.tag_styles[t].copy()
        if self._pending_style is not None:
            base = self._pending_style.copy()
        else:
            try:
                sz = int(self.settings["size"])
            except Exception:
                sz = DEFAULT_SIZE
            base = StyleTag(family=self.settings["family"], size=sz)
        for t in ("just_left", "just_center", "just_right"):
            if t in tags:
                base.justify = t[5:]
                break
        return base

    def _has_selection(self):
        try:
            return self.text.index("sel.first") != self.text.index("sel.last")
        except tk.TclError:
            return False

    def _get_word_range(self, pos):
        candidates = [pos]
        try:
            prev = self.text.index(pos + " - 1c")
            if prev != pos:
                candidates.append(prev)
        except Exception:
            pass
        for p in candidates:
            try:
                s = self.text.index(p + " wordstart")
                e = self.text.index(p + " wordend")
                if s != e:
                    return s, e
            except Exception:
                pass
        return None, None

    def _get_target_range(self, word_if_empty=True):
        try:
            s = self.text.index("sel.first")
            e = self.text.index("sel.last")
            if s != e:
                return s, e
        except tk.TclError:
            pass
        if not word_if_empty:
            return None
        pos = self.text.index("insert")
        s, e = self._get_word_range(pos)
        if s and e and s != e:
            return s, e
        return None

    def _apply_style_to_range(self, start, end, new_style):
        if start == end:
            return False
        for t in list(self.tag_styles.keys()):
            self.text.tag_remove(t, start, end)
        tag = self._ensure_tag(new_style)
        self.text.tag_add(tag, start, end)
        return True

    def _apply_style_current(self, new_style, word_if_empty=True):
        rng = self._get_target_range(word_if_empty)
        if rng:
            s, e = rng
            had_sel = self._has_selection()
            self._apply_style_to_range(s, e, new_style)
            self._pending_style = None
            if not had_sel:
                self.text.tag_remove("sel", "1.0", "end")
                self.text.tag_add("sel", s, e)
            return True
        # Нет выделения и нет слова -> откладываем стиль для следующего ввода
        self._pending_style = new_style.copy()
        self._set_status("Стиль будет применён к следующему тексту")
        return False

    def _sel_start(self):
        try:
            return self.text.index("sel.first")
        except tk.TclError:
            pos = self.text.index("insert")
            s, e = self._get_word_range(pos)
            if s and e and s != e:
                return s
            return pos

    def _on_key_release(self, event=None):
        self._update_status()
        if self._pending_style is None:
            return
        try:
            if event is not None and (event.state & 0x0004):
                return  # Ctrl зажат (вставка и т.п.)
            keysym = event.keysym if event else ""
        except Exception:
            keysym = ""
        if keysym in ("Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R",
                      "Caps_Lock", "Left", "Right", "Up", "Down", "Home", "End",
                      "Prior", "Next", "Delete", "BackSpace", "Return", "Tab", "Escape"):
            return
        try:
            end = self.text.index("insert")
            start = self.text.index("insert - 1c")
            if start != end:
                ch = self.text.get(start, end)
                if ch and len(ch) == 1 and ord(ch) >= 32:
                    tag = self._ensure_tag(self._pending_style)
                    self.text.tag_add(tag, start, end)
        except Exception:
            pass

    def _on_text_click(self, event=None):
        self._pending_style = None
        return None

    # ---------- События выбора шрифта/размера ----------
    def _on_family_change(self, event=None):
        fam = self.cur_family.get()
        if not self._try_apply_to_selection("family", fam):
            self.settings["family"] = fam
            save_settings(self.settings)
            try:
                sz = int(self.settings["size"])
            except Exception:
                sz = DEFAULT_SIZE
            self.text.config(font=(fam, sz))
        self._update_status()

    def _on_size_change(self, event=None):
        try:
            sz = int(self.cur_size.get())
        except Exception:
            return
        if not self._try_apply_to_selection("size", sz):
            self.settings["size"] = sz
            save_settings(self.settings)
            try:
                self.text.config(font=(self.settings["family"], sz))
            except Exception:
                pass
        self._update_status()

    def _try_apply_to_selection(self, attr, value):
        try:
            s = self.text.index("sel.first")
            e = self.text.index("sel.last")
        except tk.TclError:
            return False
        if s == e:
            return False
        cur = self._get_style_at(s)
        setattr(cur, attr, value)
        self._apply_style_to_range(s, e, cur)
        return True

    # ---------- Ж / К / Ч / Цвет ----------
    def toggle_bold(self):
        cur = self._get_style_at(self._sel_start())
        cur.bold = not cur.bold
        self._apply_style_current(cur, word_if_empty=True)
        self._update_status()

    def toggle_italic(self):
        cur = self._get_style_at(self._sel_start())
        cur.italic = not cur.italic
        self._apply_style_current(cur, word_if_empty=True)
        self._update_status()

    def toggle_underline(self):
        cur = self._get_style_at(self._sel_start())
        cur.underline = not cur.underline
        self._apply_style_current(cur, word_if_empty=True)
        self._update_status()

    def choose_color(self):
        try:
            res = colorchooser.askcolor(title="Цвет текста")
        except Exception:
            return
        if not res:
            return
        rgb, hex_color = res
        if not hex_color:
            return
        cur = self._get_style_at(self._sel_start())
        cur.fg = hex_color
        self._apply_style_current(cur, word_if_empty=True)
        self._update_status()

    def clear_color(self):
        cur = self._get_style_at(self._sel_start())
        cur.fg = COLOR_BLACK
        self._apply_style_current(cur, word_if_empty=True)
        self._update_status()

    # ---------- Выравнивание ----------
    def set_justify(self, mode):
        try:
            line_start = self.text.index("insert linestart")
            line_end = self.text.index("insert lineend")
        except Exception:
            return
        try:
            s = self.text.index("sel.first linestart")
            e = self.text.index("sel.last lineend")
            line_start, line_end = s, e
        except tk.TclError:
            pass
        for t in ("just_left", "just_center", "just_right"):
            self.text.tag_remove(t, line_start, line_end + " + 1c")
        tag = "just_" + mode
        self.text.tag_configure(tag, justify=mode)
        self.text.tag_add(tag, line_start, line_end + " + 1c")
        self._update_status()

    # ---------- Правка ----------
    def undo(self):
        try:
            self.text.edit_undo()
        except tk.TclError:
            pass
        self._update_status()

    def redo(self):
        try:
            self.text.edit_redo()
        except tk.TclError:
            pass
        self._update_status()

    def cut(self):
        try:
            self.text.event_generate("<<Cut>>")
        except Exception:
            pass

    def copy(self):
        try:
            self.text.event_generate("<<Copy>>")
        except Exception:
            pass

    def paste(self):
        try:
            self.text.event_generate("<<Paste>>")
        except Exception:
            pass
        self._update_status()

    def select_all(self):
        self.text.tag_add("sel", "1.0", "end")
        self.text.mark_set("insert", "1.0")
        self.text.see("insert")

    # ---------- Файлы ----------
    def _confirm_save(self):
        if not self.modified:
            return True
        r = messagebox.askyesnocancel("SarWord", "Сохранить изменения в документе?")
        if r is None:
            return False
        if r:
            return self.save_file()
        return True

    def new_file(self):
        if not self._confirm_save():
            return
        self.text.delete("1.0", "end")
        self._clear_all_tags()
        self.current_file = None
        self.modified = False
        self.text.edit_reset()
        self._update_title()
        self._set_status("Новый документ")
        self._update_status()

    def open_file(self):
        if not self._confirm_save():
            return
        path = filedialog.askopenfilename(
            filetypes=[("SarWord Documents", "*.swd"),
                       ("Text files", "*.txt"),
                       ("All files", "*.*")])
        if not path:
            return
        try:
            ext = os.path.splitext(path)[1].lower()
            if ext == ".swd":
                self._open_swd(path)
            else:
                with open(path, "rb") as f:
                    data = decode_txt(f.read())
                self.text.delete("1.0", "end")
                self._clear_all_tags()
                self.text.insert("1.0", data)
            self.current_file = path
            self.modified = False
            self.text.edit_reset()
            self._update_title()
            self._set_status("Открыт: " + os.path.basename(path))
            self._update_status()
        except Exception as e:
            messagebox.showerror("Ошибка", "Не удалось открыть файл:\n{}".format(e))

    def _open_swd(self, path):
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        self.text.delete("1.0", "end")
        self._clear_all_tags()
        for seg in data.get("content", []):
            style = StyleTag.from_dict(seg.get("style", {}))
            tag = self._ensure_tag(style)
            try:
                self.text.insert("end", seg.get("text", ""), (tag,))
            except Exception:
                self.text.insert("end", seg.get("text", ""))

    def save_file(self):
        if not self.current_file:
            return self.save_file_as()
        return self._save_to(self.current_file)

    def save_file_as(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".swd",
            filetypes=[("SarWord Documents", "*.swd"),
                       ("Text files", "*.txt")])
        if not path:
            return False
        return self._save_to(path)

    def _save_to(self, path):
        try:
            ext = os.path.splitext(path)[1].lower()
            if ext == ".txt":
                content = self.text.get("1.0", "end-1c")
                with open(path, "w", encoding="utf-8-sig") as f:
                    f.write(content)
            else:
                self._save_swd(path)
            self.current_file = path
            self.modified = False
            self.text.edit_modified(False)
            self._update_title()
            self._set_status("Сохранено: " + os.path.basename(path))
            return True
        except Exception as e:
            messagebox.showerror("Ошибка", "Не удалось сохранить:\n{}".format(e))
            return False

    def _save_swd(self, path):
        events = self.text.dump("1.0", "end", text=True, tag=True)
        active = []
        content = []
        for ev in events:
            kind, val, idx = ev
            if kind == "tagon":
                active.append(val)
            elif kind == "tagoff":
                if val in active:
                    active.remove(val)
            elif kind == "text":
                style = self._style_from_active(active)
                content.append({"text": val, "style": style.to_dict()})
        data = {"version": 1, "content": content}
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    def _style_from_active(self, active):
        try:
            sz = int(self.settings["size"])
        except Exception:
            sz = DEFAULT_SIZE
        style = StyleTag(family=self.settings["family"], size=sz)
        for t in active:
            if t in self.tag_styles:
                st = self.tag_styles[t]
                style.family = st.family
                style.size = st.size
                style.bold = st.bold
                style.italic = st.italic
                style.underline = st.underline
                style.fg = st.fg
                if st.bg:
                    style.bg = st.bg
                if st.justify:
                    style.justify = st.justify
            elif t.startswith("just_"):
                style.justify = t[5:]
        return style

    # ---------- Экспорт RTF ----------
    def export_rtf(self):
        path = filedialog.asksaveasfilename(defaultextension=".rtf",
                                              filetypes=[("RTF files", "*.rtf")])
        if not path:
            return
        try:
            rtf = self._build_rtf()
            with open(path, "w", encoding="ascii", errors="replace") as f:
                f.write(rtf)
            self._set_status("Экспорт RTF: " + os.path.basename(path))
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def _build_rtf(self):
        events = self.text.dump("1.0", "end", text=True, tag=True)
        active = []
        fonts = {}
        font_list = []
        colors = {}
        color_list = []

        def get_font(name):
            if name not in fonts:
                fonts[name] = len(font_list)
                font_list.append(name)
            return fonts[name]

        def get_color(hexc):
            if hexc not in colors:
                colors[hexc] = len(color_list) + 1
                color_list.append(hexc)
            return colors[hexc]

        out = []
        cur = {"f": -1, "sz": 0, "b": False, "i": False, "u": False, "cf": 0}

        def emit(text):
            for ch in text:
                if ch == "\n":
                    out.append("\\par\n")
                elif ch == "\\":
                    out.append("\\\\")
                elif ch == "{":
                    out.append("\\{")
                elif ch == "}":
                    out.append("\\}")
                elif ord(ch) < 128:
                    out.append(ch)
                else:
                    code = ord(ch)
                    if code > 32767:
                        code -= 65536
                    out.append("\\u{}?".format(code))

        for ev in events:
            kind, val, idx = ev
            if kind == "tagon":
                active.append(val)
            elif kind == "tagoff":
                if val in active:
                    active.remove(val)
            elif kind == "text":
                st = self._style_from_active(active)
                fid = get_font(st.family)
                sz = int(st.size * 2)
                cf = get_color(st.fg) if st.fg != COLOR_BLACK else 0
                changes = []
                if fid != cur["f"]:
                    changes.append("\\f{}".format(fid))
                    cur["f"] = fid
                if sz != cur["sz"]:
                    changes.append("\\fs{}".format(sz))
                    cur["sz"] = sz
                if st.bold != cur["b"]:
                    changes.append("\\b" if st.bold else "\\b0")
                    cur["b"] = st.bold
                if st.italic != cur["i"]:
                    changes.append("\\i" if st.italic else "\\i0")
                    cur["i"] = st.italic
                if st.underline != cur["u"]:
                    changes.append("\\ul" if st.underline else "\\ulnone")
                    cur["u"] = st.underline
                if cf != cur["cf"]:
                    changes.append("\\cf{}".format(cf))
                    cur["cf"] = cf
                if changes:
                    out.append("{" + "".join(changes) + " ")
                    emit(val)
                    out.append("}")
                else:
                    emit(val)

        font_table = ""
        if font_list:
            font_table = "{\\fonttbl" + "".join(
                "{{\\f{} {};}}".format(i, n.replace(";", "").replace("\\", ""))
                for i, n in enumerate(font_list)) + "}\n"

        color_table = ""
        if color_list:
            parts = [";"]
            for h in color_list:
                r = int(h[1:3], 16)
                g = int(h[3:5], 16)
                b = int(h[5:7], 16)
                parts.append("\\red{}\\green{}\\blue{};".format(r, g, b))
            color_table = "{\\colortbl" + "".join(parts) + "}\n"

        return ("{\\rtf1\\ansi\\ansicpg1251\\deff0\n"
                + font_table + color_table + "".join(out) + "\n}")

    # ---------- Экспорт HTML ----------
    def export_html(self):
        path = filedialog.asksaveasfilename(defaultextension=".html",
                                              filetypes=[("HTML files", "*.html")])
        if not path:
            return
        try:
            html = self._build_html()
            with open(path, "w", encoding="utf-8") as f:
                f.write(html)
            self._set_status("Экспорт HTML: " + os.path.basename(path))
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def _build_html(self):
        events = self.text.dump("1.0", "end", text=True, tag=True)
        active = []
        out = []

        def esc(s):
            return (s.replace("&", "&amp;").replace("<", "&lt;")
                     .replace(">", "&gt;").replace('"', "&quot;")
                     .replace("\n", "<br>\n"))

        for ev in events:
            kind, val, idx = ev
            if kind == "tagon":
                active.append(val)
            elif kind == "tagoff":
                if val in active:
                    active.remove(val)
            elif kind == "text":
                st = self._style_from_active(active)
                styles = []
                if st.family != self.settings["family"]:
                    styles.append("font-family:'{}'".format(st.family))
                if st.size != int(self.settings["size"]):
                    styles.append("font-size:{}pt".format(st.size))
                if st.fg != COLOR_BLACK:
                    styles.append("color:{}".format(st.fg))
                out.append("<span style=\"{}\">".format("; ".join(styles)))
                if st.bold:
                    out.append("<b>")
                if st.italic:
                    out.append("<i>")
                if st.underline:
                    out.append("<u>")
                out.append(esc(val))
                if st.underline:
                    out.append("</u>")
                if st.italic:
                    out.append("</i>")
                if st.bold:
                    out.append("</b>")
                out.append("</span>")

        body = "".join(out) if out else ""
        return ("<!DOCTYPE html>\n<html><head><meta charset='utf-8'>"
                "<title>SarWord Export</title></head>\n<body>\n"
                + body + "\n</body></html>\n")

    # ---------- Печать ----------
    def print_file(self):
        try:
            content = self.text.get("1.0", "end-1c")
            if not content.strip():
                messagebox.showinfo("Печать", "Документ пуст.")
                return
            fd, tmp = tempfile.mkstemp(prefix="sarword_", suffix=".txt")
            try:
                with os.fdopen(fd, "w", encoding="utf-8-sig") as f:
                    f.write(content)
                if hasattr(os, "startfile") and os.name == "nt":
                    try:
                        os.startfile(tmp, "print")
                        self._set_status("Отправлено на печать")
                    except Exception as e:
                        messagebox.showerror("Печать", str(e))
                else:
                    messagebox.showinfo("Печать", "Файл: " + tmp)
            finally:
                try:
                    self.after(30000, lambda p=tmp: _safe_remove(p))
                except Exception:
                    pass
        except Exception as e:
            messagebox.showerror("Ошибка печати", str(e))

    # ---------- Поиск/Замена ----------
    def find_dialog(self):
        self._find_replace_dialog(False)

    def replace_dialog(self):
        self._find_replace_dialog(True)

    def _find_replace_dialog(self, with_replace):
        dlg = tk.Toplevel(self)
        dlg.title("Замена" if with_replace else "Поиск")
        dlg.geometry("420x{}".format(160 if with_replace else 110))
        dlg.transient(self)
        dlg.resizable(False, False)
        dlg.grab_set()

        tk.Label(dlg, text="Найти:").grid(row=0, column=0, padx=8, pady=8, sticky="e")
        find_var = tk.StringVar()
        tk.Entry(dlg, textvariable=find_var, width=40).grid(row=0, column=1, padx=8, pady=8, sticky="we")

        replace_var = tk.StringVar()
        if with_replace:
            tk.Label(dlg, text="Заменить на:").grid(row=1, column=0, padx=8, pady=8, sticky="e")
            tk.Entry(dlg, textvariable=replace_var, width=40).grid(row=1, column=1, padx=8, pady=8, sticky="we")

        state = {"last_index": "1.0"}

        def find_next():
            q = find_var.get()
            if not q:
                return
            pos = self.text.search(q, state["last_index"], nocase=True)
            if not pos:
                pos = self.text.search(q, "1.0", nocase=True)
            if not pos:
                messagebox.showinfo("Поиск", "Не найдено: " + q, parent=dlg)
                return
            endpos = "{}+{}c".format(pos, len(q))
            self.text.tag_remove("sel", "1.0", "end")
            self.text.tag_add("sel", pos, endpos)
            self.text.mark_set("insert", endpos)
            self.text.see(pos)
            state["last_index"] = endpos

        def do_replace():
            q = find_var.get()
            r = replace_var.get()
            if not q:
                return
            try:
                s = self.text.index("sel.first")
                e = self.text.index("sel.last")
            except tk.TclError:
                find_next()
                return
            cur = self.text.get(s, e)
            if cur == q:
                self.text.delete(s, e)
                self.text.insert(s, r)
                state["last_index"] = "{}+{}c".format(s, len(r))
            else:
                state["last_index"] = e
            find_next()

        row = 2 if with_replace else 1
        btns = tk.Frame(dlg)
        btns.grid(row=row, column=0, columnspan=2, pady=10)
        tk.Button(btns, text="Найти далее", command=find_next).pack(side="left", padx=4)
        if with_replace:
            tk.Button(btns, text="Заменить", command=do_replace).pack(side="left", padx=4)
        tk.Button(btns, text="Закрыть", command=dlg.destroy).pack(side="left", padx=4)

        try:
            sel = self.text.get("sel.first", "sel.last")
            find_var.set(sel)
        except tk.TclError:
            pass

        dlg.bind("<Return>", lambda e: find_next())
        dlg.focus_force()

    # ---------- Служебное ----------
    def _update_title(self):
        name = os.path.basename(self.current_file) if self.current_file else "Без имени"
        mod = " *" if self.modified else ""
        self.title("{}{} - {}".format(name, mod, APP_TITLE))

    def _on_modified(self, event=None):
        try:
            if self.text.edit_modified():
                self.modified = True
                self._update_title()
                self.text.edit_modified(False)
        except Exception:
            pass

    def _update_status(self):
        content = self.text.get("1.0", "end-1c")
        chars = len(content)
        words = len(content.split())
        pos = self.text.index("insert")
        line, col = pos.split(".")
        self.status_pos.config(text="Стр {}, Стлб {}".format(line, int(col) + 1))
        self.status_count.config(text="Символов: {}, Слов: {}".format(chars, words))

    def _set_status(self, msg):
        self.status_msg.config(text=msg)

    def about(self):
        messagebox.showinfo("О программе",
            "{}\nВерсия {}\n\n"
            "Саратовский Word — простой текстовый редактор.\n\n"
            "Совместимость: Windows XP SP3 / Vista / 7 / 8 / 8.1 / 10.\n"
            "Требует Python 3.x с Tkinter.\n\n"
            "Форматы:\n"
            "• .swd — родной (с сохранением форматирования)\n"
            "• .txt — простой текст\n"
            "• .rtf, .html — экспорт".format(APP_TITLE, APP_VERSION))

    def quit_app(self):
        if not self._confirm_save():
            return
        save_settings(self.settings)
        self.destroy()


def main():
    try:
        app = SarWord()
    except Exception as e:
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, "SarWord не смог запуститься:\n" + str(e), "SarWord", 0x10)
        except Exception:
            pass
        sys.exit(1)
    app.mainloop()


if __name__ == "__main__":
    main()