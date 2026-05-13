import json
import queue
import sys
import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox, ttk


APP_DIR = Path(__file__).resolve().parent
WINDOW_MIN_WIDTH = 1080
WINDOW_MIN_HEIGHT = 720
WORD_FORMAT_DOCX = 16
WORD_FORMAT_PDF = 17
ICON_ICO_NAME = "document_converter.ico"
ICON_PNG_NAME = "document_converter.png"


DEFAULT_THEME = {
    "app_title": "文档格式转换台",
    "hero_title": "PDF / Word 双向转换",
    "hero_subtitle": "支持 PDF 转 Word、Word 转 PDF，以及可保存的界面主题配置",
    "theme_name": "Aurora Mint",
    "window_bg": "#eef6f3",
    "panel_bg": "#f8fcfa",
    "card_bg": "#ffffff",
    "accent": "#1f8f6b",
    "accent_alt": "#165e49",
    "text_primary": "#17352c",
    "text_secondary": "#4d6a61",
    "border": "#d5e4de",
    "success": "#18794e",
    "warning": "#9a5b00",
    "error": "#b42318",
    "button_text": "#ffffff",
    "input_bg": "#ffffff",
    "title_font": "Microsoft YaHei UI",
    "body_font": "Microsoft YaHei UI",
    "title_size": 24,
    "body_size": 10,
}


PRESET_THEMES = {
    "Aurora Mint": {
        "window_bg": "#eef6f3",
        "panel_bg": "#f8fcfa",
        "card_bg": "#ffffff",
        "accent": "#1f8f6b",
        "accent_alt": "#165e49",
        "text_primary": "#17352c",
        "text_secondary": "#4d6a61",
        "border": "#d5e4de",
        "button_text": "#ffffff",
    },
    "Amber Studio": {
        "window_bg": "#faf3ea",
        "panel_bg": "#fffaf4",
        "card_bg": "#fffefe",
        "accent": "#b86010",
        "accent_alt": "#7e3d05",
        "text_primary": "#3f2410",
        "text_secondary": "#7a5c45",
        "border": "#ecd8c5",
        "button_text": "#ffffff",
    },
    "Slate Ocean": {
        "window_bg": "#edf2f7",
        "panel_bg": "#f8fbff",
        "card_bg": "#ffffff",
        "accent": "#2864a0",
        "accent_alt": "#183d61",
        "text_primary": "#1f3550",
        "text_secondary": "#5c7288",
        "border": "#d8e1eb",
        "button_text": "#ffffff",
    },
}


@dataclass
class TaskItem:
    mode: str
    source: Path
    target: Path


def resource_path(name: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", APP_DIR))
    return base / name


def runtime_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return APP_DIR


def theme_storage_path() -> Path:
    return runtime_dir() / "ui_theme.json"


def load_theme() -> dict:
    theme_path = theme_storage_path()
    if theme_path.exists():
        try:
            data = json.loads(theme_path.read_text(encoding="utf-8"))
            merged = DEFAULT_THEME.copy()
            merged.update(data)
            return merged
        except Exception:
            pass
    bundled_theme = resource_path("ui_theme.json")
    if bundled_theme.exists():
        try:
            data = json.loads(bundled_theme.read_text(encoding="utf-8"))
            merged = DEFAULT_THEME.copy()
            merged.update(data)
            return merged
        except Exception:
            pass
    return DEFAULT_THEME.copy()


def save_theme(theme: dict) -> None:
    theme_storage_path().write_text(json.dumps(theme, ensure_ascii=False, indent=2), encoding="utf-8")


def pick_default_target(source: Path, output_dir: Optional[Path], mode: str) -> Path:
    base_dir = output_dir if output_dir else source.parent
    if mode == "pdf_to_word":
        return base_dir / f"{source.stem}.docx"
    return base_dir / f"{source.stem}.pdf"


def detect_engine() -> Tuple[bool, str]:
    try:
        import win32com.client  # type: ignore
    except Exception as exc:
        return False, f"缺少 pywin32: {exc}"

    try:
        app = win32com.client.Dispatch("Word.Application")  # type: ignore[attr-defined]
        version = getattr(app, "Version", "unknown")
        app.Quit()
        return True, f"检测到 Microsoft Word，可用版本: {version}"
    except Exception as exc:
        return False, f"未能启动 Microsoft Word 自动化接口: {exc}"


def convert_with_word(task: TaskItem) -> None:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    word = None
    document = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        if task.mode == "pdf_to_word":
            document = word.Documents.Open(str(task.source), ConfirmConversions=False, ReadOnly=True)
            document.SaveAs2(str(task.target), FileFormat=WORD_FORMAT_DOCX)
        else:
            document = word.Documents.Open(str(task.source), ConfirmConversions=False, ReadOnly=True)
            document.ExportAsFixedFormat(str(task.target), ExportFormat=WORD_FORMAT_PDF)
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


class ThemeEditor(tk.Toplevel):
    COLOR_FIELDS = [
        ("window_bg", "窗口背景"),
        ("panel_bg", "侧栏背景"),
        ("card_bg", "卡片背景"),
        ("accent", "主色"),
        ("accent_alt", "深主色"),
        ("text_primary", "主文字"),
        ("text_secondary", "副文字"),
        ("border", "边框"),
        ("button_text", "按钮文字"),
    ]

    TEXT_FIELDS = [
        ("app_title", "窗口标题"),
        ("hero_title", "横幅标题"),
        ("hero_subtitle", "横幅副标题"),
        ("theme_name", "主题名称"),
        ("title_font", "标题字体"),
        ("body_font", "正文字体"),
    ]

    NUMBER_FIELDS = [
        ("title_size", "标题字号"),
        ("body_size", "正文字号"),
    ]

    def __init__(self, master: "ConverterApp") -> None:
        super().__init__(master)
        self.master_app = master
        self.title("自定义界面")
        self.geometry("520x760")
        self.resizable(False, True)
        self.configure(bg=master.theme["panel_bg"])
        self.transient(master)
        self.grab_set()

        self.vars = {}

        frame = tk.Frame(self, bg=master.theme["panel_bg"], padx=18, pady=18)
        frame.pack(fill="both", expand=True)

        title = tk.Label(
            frame,
            text="主题编辑器",
            font=(master.theme["title_font"], 18, "bold"),
            bg=master.theme["panel_bg"],
            fg=master.theme["text_primary"],
        )
        title.pack(anchor="w")

        subtitle = tk.Label(
            frame,
            text="可直接修改标题、字体、字号与主配色，保存后主界面立即生效。",
            font=(master.theme["body_font"], 10),
            bg=master.theme["panel_bg"],
            fg=master.theme["text_secondary"],
        )
        subtitle.pack(anchor="w", pady=(6, 16))

        preset_row = tk.Frame(frame, bg=master.theme["panel_bg"])
        preset_row.pack(fill="x", pady=(0, 14))
        tk.Label(
            preset_row,
            text="主题预设",
            bg=master.theme["panel_bg"],
            fg=master.theme["text_primary"],
            font=(master.theme["body_font"], 10, "bold"),
        ).pack(anchor="w")
        preset_box = ttk.Combobox(preset_row, values=list(PRESET_THEMES), state="readonly")
        preset_box.pack(fill="x", pady=(6, 0))
        preset_box.bind("<<ComboboxSelected>>", lambda _event: self.apply_preset(preset_box.get()))

        body = tk.Canvas(frame, highlightthickness=0, bg=master.theme["panel_bg"])
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=body.yview)
        content = tk.Frame(body, bg=master.theme["panel_bg"])
        content.bind(
            "<Configure>",
            lambda _event: body.configure(scrollregion=body.bbox("all")),
        )
        body.create_window((0, 0), window=content, anchor="nw")
        body.configure(yscrollcommand=scrollbar.set)
        body.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        for key, label in self.TEXT_FIELDS:
            self._add_entry(content, label, key, str(master.theme[key]))
        for key, label in self.NUMBER_FIELDS:
            self._add_entry(content, label, key, str(master.theme[key]))
        for key, label in self.COLOR_FIELDS:
            self._add_entry(content, label, key, str(master.theme[key]))

        action_row = tk.Frame(frame, bg=master.theme["panel_bg"], pady=12)
        action_row.pack(fill="x")
        ttk.Button(action_row, text="恢复默认", command=self.reset_default).pack(side="left")
        ttk.Button(action_row, text="保存主题", command=self.save).pack(side="right")

    def _add_entry(self, parent: tk.Widget, label: str, key: str, value: str) -> None:
        wrapper = tk.Frame(parent, bg=self.master_app.theme["panel_bg"], pady=5)
        wrapper.pack(fill="x")
        tk.Label(
            wrapper,
            text=label,
            width=12,
            anchor="w",
            bg=self.master_app.theme["panel_bg"],
            fg=self.master_app.theme["text_primary"],
            font=(self.master_app.theme["body_font"], 10, "bold"),
        ).pack(anchor="w")
        var = tk.StringVar(value=value)
        entry = ttk.Entry(wrapper, textvariable=var)
        entry.pack(fill="x", pady=(4, 0))
        self.vars[key] = var

    def apply_preset(self, name: str) -> None:
        preset = PRESET_THEMES.get(name)
        if not preset:
            return
        merged = self.master_app.theme.copy()
        merged.update(preset)
        merged["theme_name"] = name
        for key, value in merged.items():
            if key in self.vars:
                self.vars[key].set(str(value))

    def reset_default(self) -> None:
        for key, value in DEFAULT_THEME.items():
            if key in self.vars:
                self.vars[key].set(str(value))

    def save(self) -> None:
        theme = self.master_app.theme.copy()
        try:
            for key, var in self.vars.items():
                theme[key] = var.get().strip()
            theme["title_size"] = int(theme["title_size"])
            theme["body_size"] = int(theme["body_size"])
        except ValueError:
            messagebox.showerror("保存失败", "字号必须是整数。", parent=self)
            return

        save_theme(theme)
        self.master_app.theme = theme
        self.master_app.apply_theme()
        self.destroy()


class ConverterApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.theme = load_theme()
        self.log_queue: "queue.Queue[Tuple[str, str]]" = queue.Queue()
        self.worker: Optional[threading.Thread] = None
        self.tasks: List[TaskItem] = []
        self.current_mode = tk.StringVar(value="pdf_to_word")
        self.source_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="等待选择文件")
        self.engine_var = tk.StringVar(value="正在检测转换引擎...")
        self.progress_var = tk.DoubleVar(value=0)

        self.title(self.theme["app_title"])
        self.minsize(WINDOW_MIN_WIDTH, WINDOW_MIN_HEIGHT)
        self.geometry("1180x780")

        self.style = ttk.Style(self)
        self.configure(bg=self.theme["window_bg"])
        self._apply_window_icon()

        self._build_layout()
        self.apply_theme()
        self.after(100, self._drain_log_queue)
        self.after(200, self._refresh_engine_status)

    def _apply_window_icon(self) -> None:
        png_path = resource_path(ICON_PNG_NAME)
        ico_path = resource_path(ICON_ICO_NAME)
        try:
            if png_path.exists():
                icon_image = tk.PhotoImage(file=str(png_path))
                self.iconphoto(True, icon_image)
                self._icon_image = icon_image
            elif ico_path.exists():
                self.iconbitmap(str(ico_path))
        except Exception:
            pass

    def _build_layout(self) -> None:
        self.columnconfigure(0, weight=0)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        self.sidebar = tk.Frame(self, width=300, padx=22, pady=24)
        self.sidebar.grid(row=0, column=0, sticky="nsew")

        self.main = tk.Frame(self, padx=24, pady=24)
        self.main.grid(row=0, column=1, sticky="nsew")
        self.main.columnconfigure(0, weight=1)
        self.main.rowconfigure(2, weight=1)

        self._build_sidebar()
        self._build_main()

    def _build_sidebar(self) -> None:
        self.brand_title = tk.Label(self.sidebar, text=self.theme["hero_title"])
        self.brand_title.pack(anchor="w")

        self.brand_subtitle = tk.Label(
            self.sidebar,
            text=self.theme["hero_subtitle"],
            wraplength=248,
            justify="left",
        )
        self.brand_subtitle.pack(anchor="w", pady=(8, 18))

        card = tk.Frame(self.sidebar, padx=16, pady=16)
        card.pack(fill="x", pady=(0, 14))

        tk.Label(card, text="转换模式").pack(anchor="w")
        radio_wrap = tk.Frame(card)
        radio_wrap.pack(fill="x", pady=(8, 12))

        ttk.Radiobutton(
            radio_wrap,
            text="PDF 转 Word",
            value="pdf_to_word",
            variable=self.current_mode,
            command=self.on_mode_changed,
        ).pack(anchor="w")
        ttk.Radiobutton(
            radio_wrap,
            text="Word 转 PDF",
            value="word_to_pdf",
            variable=self.current_mode,
            command=self.on_mode_changed,
        ).pack(anchor="w", pady=(6, 0))

        ttk.Button(card, text="选择文件", command=self.pick_files).pack(fill="x")
        ttk.Button(card, text="选择输出目录", command=self.pick_output_dir).pack(fill="x", pady=(10, 0))
        ttk.Button(card, text="清空当前任务", command=self.clear_selection).pack(fill="x", pady=(10, 0))

        status_card = tk.Frame(self.sidebar, padx=16, pady=16)
        status_card.pack(fill="x", pady=(0, 14))

        tk.Label(status_card, text="转换引擎").pack(anchor="w")
        self.engine_label = tk.Label(status_card, textvariable=self.engine_var, wraplength=248, justify="left")
        self.engine_label.pack(anchor="w", pady=(8, 0))

        config_card = tk.Frame(self.sidebar, padx=16, pady=16)
        config_card.pack(fill="x")
        tk.Label(config_card, text="界面定制").pack(anchor="w")
        tk.Label(
            config_card,
            text="支持修改标题、字体、颜色和主题预设，配置自动保存到本地。",
            wraplength=248,
            justify="left",
        ).pack(anchor="w", pady=(8, 12))
        ttk.Button(config_card, text="打开主题编辑器", command=self.open_theme_editor).pack(fill="x")

    def _build_main(self) -> None:
        self.hero = tk.Frame(self.main, padx=24, pady=22)
        self.hero.grid(row=0, column=0, sticky="ew")
        self.hero.columnconfigure(0, weight=1)

        self.hero_title = tk.Label(self.hero, text=self.theme["hero_title"])
        self.hero_title.grid(row=0, column=0, sticky="w")

        self.hero_subtitle = tk.Label(
            self.hero,
            text="默认优先使用 Microsoft Word 自动化进行转换。若未安装 Office，工具会给出明确提示。",
            wraplength=680,
            justify="left",
        )
        self.hero_subtitle.grid(row=1, column=0, sticky="w", pady=(8, 16))

        action_bar = tk.Frame(self.hero)
        action_bar.grid(row=2, column=0, sticky="ew")
        action_bar.columnconfigure(0, weight=1)

        self.start_button = ttk.Button(action_bar, text="开始转换", command=self.start_conversion)
        self.start_button.grid(row=0, column=1, sticky="e")

        self.output_badge = tk.Label(action_bar, text="输出目录：跟随源文件")
        self.output_badge.grid(row=0, column=0, sticky="w")

        center = tk.Frame(self.main)
        center.grid(row=1, column=0, sticky="ew", pady=(18, 18))
        center.columnconfigure(0, weight=1)
        center.columnconfigure(1, weight=1)

        left = tk.Frame(center, padx=16, pady=16)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        right = tk.Frame(center, padx=16, pady=16)
        right.grid(row=0, column=1, sticky="nsew", padx=(10, 0))

        tk.Label(left, text="已选文件").pack(anchor="w")
        self.files_box = tk.Listbox(left, height=12, activestyle="none", exportselection=False)
        self.files_box.pack(fill="both", expand=True, pady=(10, 0))

        tk.Label(right, text="任务摘要").pack(anchor="w")
        self.summary_label = tk.Label(
            right,
            text="尚未选择文件。",
            wraplength=380,
            justify="left",
        )
        self.summary_label.pack(anchor="w", pady=(10, 12))

        ttk.Label(right, text="状态").pack(anchor="w")
        self.status_label = tk.Label(right, textvariable=self.status_var)
        self.status_label.pack(anchor="w", pady=(8, 12))

        self.progress = ttk.Progressbar(right, maximum=100, variable=self.progress_var)
        self.progress.pack(fill="x")

        bottom = tk.Frame(self.main, padx=18, pady=18)
        bottom.grid(row=2, column=0, sticky="nsew")
        bottom.columnconfigure(0, weight=1)
        bottom.rowconfigure(1, weight=1)

        tk.Label(bottom, text="运行日志").grid(row=0, column=0, sticky="w")
        self.log_box = tk.Text(bottom, height=18, wrap="word", relief="flat")
        self.log_box.grid(row=1, column=0, sticky="nsew", pady=(10, 0))

    def apply_theme(self) -> None:
        t = self.theme
        self.title(t["app_title"])
        self.configure(bg=t["window_bg"])
        self.style.theme_use("clam")
        self.style.configure(
            ".",
            font=(t["body_font"], t["body_size"]),
            background=t["panel_bg"],
            foreground=t["text_primary"],
        )
        self.style.configure(
            "TButton",
            padding=(14, 10),
            relief="flat",
            background=t["accent"],
            foreground=t["button_text"],
            borderwidth=0,
        )
        self.style.map(
            "TButton",
            background=[("active", t["accent_alt"])],
            foreground=[("disabled", "#d7e3de"), ("!disabled", t["button_text"])],
        )
        self.style.configure("TRadiobutton", background=t["card_bg"], foreground=t["text_primary"])
        self.style.configure("TLabel", background=t["card_bg"], foreground=t["text_primary"])
        self.style.configure(
            "TEntry",
            fieldbackground=t["input_bg"],
            foreground=t["text_primary"],
            bordercolor=t["border"],
            lightcolor=t["border"],
            darkcolor=t["border"],
        )
        self.style.configure(
            "TCombobox",
            fieldbackground=t["input_bg"],
            foreground=t["text_primary"],
            bordercolor=t["border"],
            lightcolor=t["border"],
            darkcolor=t["border"],
            arrowsize=14,
        )
        self.style.configure(
            "Horizontal.TProgressbar",
            troughcolor=t["panel_bg"],
            background=t["accent"],
            bordercolor=t["panel_bg"],
            lightcolor=t["accent"],
            darkcolor=t["accent"],
        )

        for frame in [self.sidebar, self.main]:
            frame.configure(bg=t["window_bg"])

        cards = [
            self.hero,
            self.files_box.master,
            self.summary_label.master,
            self.log_box.master,
        ]
        for widget in cards:
            widget.configure(bg=t["card_bg"], highlightbackground=t["border"], highlightthickness=1)

        side_cards = self.sidebar.winfo_children()[2:]
        for widget in side_cards:
            if isinstance(widget, tk.Frame):
                widget.configure(bg=t["card_bg"], highlightbackground=t["border"], highlightthickness=1)
                for child in widget.winfo_children():
                    self._paint_widget(child)

        for widget in [self.brand_title, self.brand_subtitle, self.hero_title, self.hero_subtitle, self.summary_label, self.status_label, self.output_badge, self.engine_label]:
            self._paint_widget(widget)

        self.brand_title.configure(
            font=(t["title_font"], t["title_size"], "bold"),
            text=t["hero_title"],
            bg=t["window_bg"],
            fg=t["text_primary"],
        )
        self.brand_subtitle.configure(
            font=(t["body_font"], t["body_size"]),
            text=t["hero_subtitle"],
            bg=t["window_bg"],
            fg=t["text_secondary"],
        )
        self.hero.configure(bg=t["accent"])
        self.hero_title.configure(
            font=(t["title_font"], t["title_size"] + 2, "bold"),
            bg=t["accent"],
            fg=t["button_text"],
            text=t["hero_title"],
        )
        self.hero_subtitle.configure(
            font=(t["body_font"], t["body_size"] + 1),
            bg=t["accent"],
            fg="#ecfffa",
        )
        self.output_badge.configure(
            font=(t["body_font"], t["body_size"]),
            bg=t["accent"],
            fg="#d8fff2",
        )
        self.files_box.configure(
            bg=t["input_bg"],
            fg=t["text_primary"],
            selectbackground=t["accent"],
            selectforeground=t["button_text"],
            highlightthickness=0,
            borderwidth=0,
            font=(t["body_font"], t["body_size"]),
        )
        self.log_box.configure(
            bg=t["input_bg"],
            fg=t["text_primary"],
            insertbackground=t["accent"],
            font=("Consolas", max(10, t["body_size"])),
        )

    def _paint_widget(self, widget: tk.Widget) -> None:
        if isinstance(widget, tk.Label):
            master = widget.master
            bg = self.theme["card_bg"]
            if master is self.sidebar:
                bg = self.theme["window_bg"]
            elif master is self.hero:
                bg = self.theme["accent"]
            widget.configure(bg=bg, fg=self.theme["text_primary"], font=(self.theme["body_font"], self.theme["body_size"]))
        elif isinstance(widget, tk.Frame):
            widget.configure(bg=self.theme["card_bg"])

    def _refresh_engine_status(self) -> None:
        available, message = detect_engine()
        self.engine_var.set(message)
        if available:
            self.write_log("INFO", message)
        else:
            self.write_log("WARN", message)

    def open_theme_editor(self) -> None:
        ThemeEditor(self)

    def on_mode_changed(self) -> None:
        mode_label = "PDF -> Word" if self.current_mode.get() == "pdf_to_word" else "Word -> PDF"
        self.status_var.set(f"当前模式：{mode_label}")
        self.update_summary()

    def pick_files(self) -> None:
        mode = self.current_mode.get()
        if mode == "pdf_to_word":
            filetypes = [("PDF 文件", "*.pdf")]
        else:
            filetypes = [("Word 文件", "*.docx;*.doc"), ("Word 文件", "*.docx"), ("Word 文件", "*.doc")]
        paths = filedialog.askopenfilenames(title="选择待转换文件", filetypes=filetypes)
        if not paths:
            return
        self.source_var.set(";".join(paths))
        self.files_box.delete(0, tk.END)
        for path in paths:
            self.files_box.insert(tk.END, path)
        self.update_summary()
        self.write_log("INFO", f"已加载 {len(paths)} 个文件。")

    def pick_output_dir(self) -> None:
        directory = filedialog.askdirectory(title="选择输出目录")
        if not directory:
            return
        self.output_var.set(directory)
        self.output_badge.configure(text=f"输出目录：{directory}")
        self.update_summary()

    def clear_selection(self) -> None:
        self.source_var.set("")
        self.output_var.set("")
        self.files_box.delete(0, tk.END)
        self.progress_var.set(0)
        self.status_var.set("等待选择文件")
        self.output_badge.configure(text="输出目录：跟随源文件")
        self.update_summary()
        self.write_log("INFO", "已清空当前任务。")

    def update_summary(self) -> None:
        files = [item for item in self.source_var.get().split(";") if item]
        if not files:
            self.summary_label.configure(text="尚未选择文件。")
            return
        mode_text = "PDF 转 Word" if self.current_mode.get() == "pdf_to_word" else "Word 转 PDF"
        output_text = self.output_var.get() if self.output_var.get() else "跟随原文件目录"
        self.summary_label.configure(
            text=f"模式：{mode_text}\n文件数量：{len(files)}\n输出目录：{output_text}\n支持批量处理，转换结果会逐个写入目标目录。"
        )

    def build_tasks(self) -> List[TaskItem]:
        files = [Path(item) for item in self.source_var.get().split(";") if item]
        output_dir = Path(self.output_var.get()) if self.output_var.get() else None
        return [TaskItem(self.current_mode.get(), source, pick_default_target(source, output_dir, self.current_mode.get())) for source in files]

    def start_conversion(self) -> None:
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("任务进行中", "当前已有转换任务正在运行。")
            return

        self.tasks = self.build_tasks()
        if not self.tasks:
            messagebox.showwarning("未选择文件", "请先选择要转换的文件。")
            return

        available, message = detect_engine()
        self.engine_var.set(message)
        if not available:
            messagebox.showerror(
                "无法开始转换",
                "当前未检测到可用的 Microsoft Word 自动化环境。\n\n"
                "如果本机已安装 Word，请直接双击运行生成的 exe 再试；\n"
                "若仍失败，请确认 Office 已正确安装且首次启动已完成。\n\n"
                f"详细信息：{message}",
            )
            return

        self.progress_var.set(0)
        self.status_var.set("准备开始转换...")
        self.start_button.configure(state="disabled")
        self.worker = threading.Thread(target=self._worker_main, daemon=True)
        self.worker.start()

    def _worker_main(self) -> None:
        total = len(self.tasks)
        for index, task in enumerate(self.tasks, start=1):
            try:
                self.log_queue.put(("INFO", f"[{index}/{total}] 开始处理：{task.source.name}"))
                convert_with_word(task)
                self.log_queue.put(("INFO", f"[{index}/{total}] 转换完成：{task.target}"))
                progress = index / total * 100
                self.log_queue.put(("PROGRESS", str(progress)))
                self.log_queue.put(("STATUS", f"已完成 {index}/{total}"))
            except Exception as exc:
                detail = "".join(traceback.format_exception_only(type(exc), exc)).strip()
                self.log_queue.put(("ERROR", f"[{index}/{total}] 失败：{task.source}\n{detail}"))
                progress = index / total * 100
                self.log_queue.put(("PROGRESS", str(progress)))
                self.log_queue.put(("STATUS", f"处理完成，但存在失败项 {index}/{total}"))
        self.log_queue.put(("DONE", ""))

    def _drain_log_queue(self) -> None:
        try:
            while True:
                level, message = self.log_queue.get_nowait()
                if level == "PROGRESS":
                    self.progress_var.set(float(message))
                elif level == "STATUS":
                    self.status_var.set(message)
                elif level == "DONE":
                    self.start_button.configure(state="normal")
                    self.status_var.set("任务结束")
                    self.write_log("INFO", "全部任务处理结束。")
                else:
                    self.write_log(level, message)
        except queue.Empty:
            pass
        self.after(120, self._drain_log_queue)

    def write_log(self, level: str, message: str) -> None:
        self.log_box.insert("end", f"[{level}] {message}\n")
        self.log_box.see("end")


def main() -> None:
    app = ConverterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
