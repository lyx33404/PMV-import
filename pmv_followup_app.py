from __future__ import annotations

import calendar
import json
import re
import shutil
import sys
from datetime import date, datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


APP_TITLE = "PMV多中心随访数据录入软件"
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", APP_DIR))
BASE_DIR = APP_DIR
DATA_DIR = APP_DIR / "data"
EXPORT_DIR = APP_DIR / "exports"
RECORDS_FILE = DATA_DIR / "records.json"
TEMPLATE_NAME = "PMV多中心随访表单.xlsx"
FONT_FAMILY = "Microsoft YaHei"
COLORS = {
    "bg": "#F2F6FC",
    "surface": "#EEF4FF",
    "card": "#FFFFFF",
    "primary": "#1677FF",
    "primary_dark": "#0958D9",
    "accent": "#00A870",
    "accent_dark": "#008858",
    "border": "#C9D7E8",
    "border_strong": "#94A8C3",
    "text": "#111827",
    "muted": "#4B5563",
    "error": "#B91C1C",
    "section": "#EAF2FF",
    "input": "#FFFFFF",
    "input_focus": "#EAF5FF",
    "sidebar": "#FFFFFF",
    "sidebar_active": "#EAF2FF",
    "sidebar_line": "#DFE8F4",
    "header_meta": "#DCEBFF",
}


def clean_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\n", " / ")).strip()


def compact_label(text: str, limit: int = 120) -> str:
    text = clean_text(text)
    return text if len(text) <= limit else text[:limit] + "..."


def parse_choices(text: str) -> list[tuple[str, str]]:
    text = clean_text(text)
    choices: list[tuple[str, str]] = []
    pattern = re.compile(r"(?<!\d)(\d+)\s*[=＝]\s*([^，,；;、/]+)")
    for code, label in pattern.findall(text):
        label = label.strip()
        if label:
            choices.append((code, f"{code} - {label}"))
    if choices:
        return choices

    if "4" in text and "3" in text and "2" in text and "1" in text and "0" in text:
        labels = {4: "最高/无问题", 3: "较好", 2: "一般", 1: "较差", 0: "最差/经常"}
        return [(str(i), f"{i} - {labels[i]}") for i in (4, 3, 2, 1, 0)]
    if "2" in text and "1" in text and "0" in text:
        return [("2", "2 - 较好/没有"), ("1", "1 - 偶尔/一般"), ("0", "0 - 较差/经常")]
    return []


def looks_numeric(text: str) -> bool:
    keys = ("年龄", "时间", "费用", "收入", "数量", "得分", "时长", "天", "月", "年")
    return any(key in text for key in keys)


def choices_are_numeric(choices: list[tuple[str, str]]) -> bool:
    return bool(choices) and all(str(code).strip().replace(".", "", 1).isdigit() for code, _ in choices)


class ScrollFrame(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, style="Card.TFrame")
        self._mouse_inside = False
        self.canvas = tk.Canvas(self, highlightthickness=0, background=COLORS["card"])
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.body = ttk.Frame(self.canvas, style="FormBody.TFrame")
        self.window_id = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        self.body.bind("<Configure>", self._on_body_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind("<Enter>", self._activate_mousewheel)
        self.body.bind("<Enter>", self._activate_mousewheel)
        self.canvas.bind("<Leave>", self._deactivate_mousewheel)
        self.bind_all("<MouseWheel>", self._on_mousewheel, add="+")
        self.bind_all("<Button-4>", self._on_mousewheel, add="+")
        self.bind_all("<Button-5>", self._on_mousewheel, add="+")

    def _on_body_configure(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        self.canvas.itemconfigure(self.window_id, width=event.width)

    def _activate_mousewheel(self, _event=None):
        self._mouse_inside = True

    def _deactivate_mousewheel(self, event=None):
        x = self.winfo_pointerx()
        y = self.winfo_pointery()
        widget = self.winfo_containing(x, y)
        if widget is None or not str(widget).startswith(str(self)):
            self._mouse_inside = False

    def bind_child_mousewheel(self, widget):
        widget.bind("<Enter>", self._activate_mousewheel, add="+")
        widget.bind("<Leave>", self._deactivate_mousewheel, add="+")

    def _on_mousewheel(self, event):
        if not self._mouse_inside:
            return
        if getattr(event, "num", None) == 4:
            units = -3
        elif getattr(event, "num", None) == 5:
            units = 3
        else:
            delta = event.delta or 0
            units = int(-1 * (delta / 120)) if delta else 0
        if units:
            self.canvas.yview_scroll(units, "units")
            return "break"


class DatePickerPopup(tk.Toplevel):
    def __init__(self, parent, target_var: tk.StringVar, mode: str):
        super().__init__(parent)
        self.target_var = target_var
        self.mode = mode
        self.title("选择日期")
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.configure(background=COLORS["card"])
        self.selected_year, self.selected_month = self._initial_year_month()
        self.year_var = tk.StringVar(value=str(self.selected_year))
        self.month_var = tk.StringVar(value=f"{self.selected_month:02d}")
        self._build()
        self._render_days()
        self.grab_set()
        self.focus_set()

    def _initial_year_month(self) -> tuple[int, int]:
        value = self.target_var.get().strip()
        for fmt in ("%Y-%m-%d", "%Y-%m"):
            try:
                parsed = datetime.strptime(value, fmt)
                return parsed.year, parsed.month
            except ValueError:
                pass
        today = date.today()
        return today.year, today.month

    def _build(self):
        top = ttk.Frame(self, style="Card.TFrame")
        top.pack(fill="x", padx=12, pady=(12, 6))
        ttk.Button(top, text="<", command=lambda: self._move_month(-1)).pack(side="left")
        picker = ttk.Frame(top, style="Card.TFrame")
        picker.pack(side="left", expand=True)
        current_year = date.today().year
        self.year_combo = ttk.Combobox(
            picker,
            textvariable=self.year_var,
            values=[str(year) for year in range(current_year - 120, current_year + 6)],
            width=8,
            state="readonly",
            style="Form.TCombobox",
        )
        self.year_combo.pack(side="left", padx=(10, 4))
        ttk.Label(picker, text="年", style="Title.TLabel").pack(side="left")
        self.month_combo = ttk.Combobox(
            picker,
            textvariable=self.month_var,
            values=[f"{month:02d}" for month in range(1, 13)],
            width=5,
            state="readonly",
            style="Form.TCombobox",
        )
        self.month_combo.pack(side="left", padx=(12, 4))
        ttk.Label(picker, text="月", style="Title.TLabel").pack(side="left")
        self.year_combo.bind("<<ComboboxSelected>>", self._jump_to_selected_month)
        self.month_combo.bind("<<ComboboxSelected>>", self._jump_to_selected_month)
        ttk.Button(top, text=">", command=lambda: self._move_month(1)).pack(side="right")

        self.days_frame = ttk.Frame(self, style="Card.TFrame")
        self.days_frame.pack(padx=12, pady=8)
        for col, text in enumerate(("一", "二", "三", "四", "五", "六", "日")):
            ttk.Label(self.days_frame, text=text, style="Muted.TLabel", anchor="center", width=4).grid(
                row=0, column=col, padx=2, pady=2
            )

        bottom = ttk.Frame(self, style="Card.TFrame")
        bottom.pack(fill="x", padx=12, pady=(2, 12))
        ttk.Button(bottom, text="今天", command=self._select_today).pack(side="left")
        ttk.Button(bottom, text="清空", command=self._clear).pack(side="left", padx=6)
        if self.mode == "month":
            ttk.Button(bottom, text="选择本月", style="Primary.TButton", command=self._select_month).pack(side="right")

    def _render_days(self):
        self.year_var.set(str(self.selected_year))
        self.month_var.set(f"{self.selected_month:02d}")
        for child in self.days_frame.grid_slaves():
            if int(child.grid_info()["row"]) > 0:
                child.destroy()
        weeks = calendar.Calendar(firstweekday=0).monthdayscalendar(self.selected_year, self.selected_month)
        for row, week in enumerate(weeks, start=1):
            for col, day in enumerate(week):
                if day == 0:
                    ttk.Label(self.days_frame, text="", style="Muted.TLabel", width=4).grid(row=row, column=col, padx=2, pady=2)
                    continue
                button = ttk.Button(
                    self.days_frame,
                    text=str(day),
                    width=4,
                    command=lambda d=day: self._select_day(d),
                )
                button.grid(row=row, column=col, padx=2, pady=2)

    def _move_month(self, offset: int):
        month = self.selected_month + offset
        year = self.selected_year
        if month < 1:
            year -= 1
            month = 12
        elif month > 12:
            year += 1
            month = 1
        self.selected_year = year
        self.selected_month = month
        self._render_days()

    def _jump_to_selected_month(self, _event=None):
        try:
            self.selected_year = int(self.year_var.get())
            self.selected_month = int(self.month_var.get())
        except ValueError:
            return
        self._render_days()

    def _select_today(self):
        today = date.today()
        self.selected_year = today.year
        self.selected_month = today.month
        if self.mode == "month":
            self._select_month()
        else:
            self._select_day(today.day)

    def _select_month(self):
        self.target_var.set(f"{self.selected_year:04d}-{self.selected_month:02d}")
        self.destroy()

    def _select_day(self, day: int):
        if self.mode == "month":
            self._select_month()
        else:
            self.target_var.set(f"{self.selected_year:04d}-{self.selected_month:02d}-{day:02d}")
            self.destroy()

    def _clear(self):
        self.target_var.set("")
        self.destroy()


class DateInput(ttk.Frame):
    def __init__(self, parent, variable: tk.StringVar, mode: str):
        super().__init__(parent, style="FormBody.TFrame")
        self.variable = variable
        self.mode = mode
        self.entry = ttk.Entry(self, textvariable=variable, width=36, style="Form.TEntry")
        self.entry.pack(side="left", fill="x", expand=True, ipady=3)
        ttk.Button(self, text="选择", style="Ghost.TButton", command=self.open_picker).pack(side="left", padx=(8, 0))
        self.entry.bind("<Double-Button-1>", lambda _event: self.open_picker())

    def open_picker(self):
        DatePickerPopup(self, self.variable, self.mode)


class FieldForm(ttk.Frame):
    def __init__(self, parent, fields: list[dict], title: str = ""):
        super().__init__(parent, style="Card.TFrame")
        self.fields = fields
        self.vars: dict[str, tk.StringVar] = {}
        self.widgets: dict[str, tk.Widget] = {}
        self.scroll = ScrollFrame(self)
        self.scroll.pack(fill="both", expand=True)
        if title:
            header = ttk.Frame(self.scroll.body, style="FormBody.TFrame")
            header.grid(row=0, column=0, columnspan=2, sticky="ew", padx=24, pady=(22, 10))
            ttk.Label(header, text=title, style="PageTitle.TLabel").pack(anchor="w")
            ttk.Label(header, text="按原始 Excel 表结构生成，录入后可保存本地记录并导出 Excel。", style="Muted.TLabel").pack(
                anchor="w", pady=(3, 0)
            )
        self._build(start_row=1 if title else 0)

    def _build(self, start_row: int = 0):
        row = start_row
        current_group = None
        for field in self.fields:
            group = field.get("group", "")
            if group and group != current_group:
                current_group = group
                ttk.Label(self.scroll.body, text=group, style="Section.TLabel").grid(
                    row=row, column=0, columnspan=2, sticky="we", padx=24, pady=(18, 8), ipady=8
                )
                row += 1

            key = field["key"]
            var = tk.StringVar()
            self.vars[key] = var
            label_box = ttk.Frame(self.scroll.body, style="FormBody.TFrame")
            label_box.grid(row=row, column=0, sticky="nw", padx=(26, 16), pady=8)
            ttk.Label(
                label_box,
                text=compact_label(field["label"], 160),
                style="FieldLabel.TLabel",
                wraplength=460,
                justify="left",
            ).pack(side="left", anchor="nw")
            if field.get("required"):
                ttk.Label(label_box, text=" *", style="Required.TLabel").pack(side="left", anchor="nw")

            choices = field.get("choices") or []
            if field.get("kind") == "text":
                widget = tk.Text(
                    self.scroll.body,
                    height=4,
                    width=52,
                    wrap="word",
                    background=COLORS["input"],
                    foreground=COLORS["text"],
                    insertbackground=COLORS["primary"],
                    relief="solid",
                    borderwidth=1,
                    font=(FONT_FAMILY, 10),
                    padx=10,
                    pady=8,
                )
                widget.grid(row=row, column=1, sticky="we", padx=(0, 26), pady=8)
            elif field.get("kind") in {"date", "month"}:
                widget = DateInput(self.scroll.body, var, field["kind"])
                widget.grid(row=row, column=1, sticky="we", padx=(0, 26), pady=8)
            elif choices:
                widget = ttk.Combobox(
                    self.scroll.body,
                    textvariable=var,
                    values=[label for _, label in choices],
                    state="normal" if choices_are_numeric(choices) else "readonly",
                    width=46,
                    style="Form.TCombobox",
                )
                widget.grid(row=row, column=1, sticky="we", padx=(0, 26), pady=8, ipady=3)
            else:
                widget = ttk.Entry(self.scroll.body, textvariable=var, width=48, style="Form.TEntry")
                widget.grid(row=row, column=1, sticky="we", padx=(0, 26), pady=8, ipady=4)
            self.scroll.bind_child_mousewheel(label_box)
            self.scroll.bind_child_mousewheel(widget)
            self.widgets[key] = widget
            row += 1

        self.scroll.body.columnconfigure(0, minsize=380)
        self.scroll.body.columnconfigure(1, weight=1)

    def values(self) -> dict:
        output = {}
        for field in self.fields:
            key = field["key"]
            widget = self.widgets[key]
            if isinstance(widget, tk.Text):
                value = widget.get("1.0", "end").strip()
            else:
                value = self.vars[key].get().strip()
            choices = field.get("choices") or []
            for code, label in choices:
                if value == label:
                    value = code
                    break
            output[key] = value
        return output

    def set_values(self, data: dict):
        for field in self.fields:
            key = field["key"]
            raw = str(data.get(key, "") or "")
            choices = field.get("choices") or []
            for code, label in choices:
                if raw == code:
                    raw = label
                    break
            widget = self.widgets[key]
            if isinstance(widget, tk.Text):
                widget.delete("1.0", "end")
                widget.insert("1.0", raw)
            else:
                self.vars[key].set(raw)

    def clear(self):
        self.set_values({})

    def validate(self) -> list[str]:
        errors = []
        values = self.values()
        for field in self.fields:
            key = field["key"]
            value = values.get(key, "")
            if field.get("required") and not value:
                errors.append(f"{field['label']} 为必填项")
            if value and field.get("kind") == "number":
                try:
                    float(value)
                except ValueError:
                    errors.append(f"{field['label']} 必须填写数字")
            if value and field.get("kind") == "date":
                try:
                    datetime.strptime(value, "%Y-%m-%d")
                except ValueError:
                    errors.append(f"{field['label']} 必须为 YYYY-MM-DD 格式")
            if value and field.get("kind") == "month":
                try:
                    datetime.strptime(value, "%Y-%m")
                except ValueError:
                    errors.append(f"{field['label']} 必须为 YYYY-MM 格式")
            if value and field.get("choices") and value not in {c for c, _ in field["choices"]}:
                errors.append(f"{field['label']} 必须从下拉选项中选择")
        return errors


class LifeQualityFrame(ttk.Frame):
    def __init__(self, parent, schema: dict):
        super().__init__(parent, style="Card.TFrame")
        self.schema = schema
        self.age_group = tk.StringVar(value="1-5")
        top = ttk.Frame(self, style="Toolbar.TFrame")
        top.pack(fill="x", padx=18, pady=14, ipady=4)
        ttk.Label(top, text="年龄版本", style="ToolbarLabel.TLabel").pack(side="left")
        ttk.Radiobutton(top, text="1-5岁", variable=self.age_group, value="1-5", command=self._show).pack(
            side="left", padx=12
        )
        ttk.Radiobutton(top, text="6-15岁", variable=self.age_group, value="6-15", command=self._show).pack(
            side="left", padx=4
        )
        ttk.Label(top, text="切换版本后仅填写当前年龄段量表", style="ToolbarMuted.TLabel").pack(side="left", padx=16)
        self.container = ttk.Frame(self, style="Card.TFrame")
        self.container.pack(fill="both", expand=True)
        self.forms = {
            "1-5": FieldForm(self.container, schema["生活质量1-5"], "生活质量量表（1-5岁）"),
            "6-15": FieldForm(self.container, schema["生活质量6-15"], "生活质量量表（6-15岁）"),
        }
        self._show()

    def _show(self):
        for form in self.forms.values():
            form.pack_forget()
        self.forms[self.age_group.get()].pack(fill="both", expand=True)

    def values(self) -> dict:
        group = self.age_group.get()
        return {"age_group": group, "answers": self.forms[group].values()}

    def set_values(self, data: dict):
        group = data.get("age_group", "1-5")
        if group not in self.forms:
            group = "1-5"
        self.age_group.set(group)
        for key, form in self.forms.items():
            form.set_values(data.get("answers", {}) if key == group else {})
        self._show()

    def clear(self):
        self.age_group.set("1-5")
        for form in self.forms.values():
            form.clear()
        self._show()

    def validate(self) -> list[str]:
        return self.forms[self.age_group.get()].validate()


class ScoreScaleFrame(ttk.Frame):
    def __init__(self, parent, fields: list[dict], title: str, score_label: str, level_func):
        super().__init__(parent, style="Card.TFrame")
        self.fields = fields
        self.level_func = level_func
        self.form = FieldForm(self, fields, title)
        self.form.pack(fill="both", expand=True)
        bottom = ttk.Frame(self, style="ScoreBar.TFrame")
        bottom.pack(fill="x", padx=18, pady=(0, 16), ipady=10)
        self.total_var = tk.StringVar(value="0")
        self.level_var = tk.StringVar(value="")
        ttk.Label(bottom, text=score_label, style="ScoreBarLabel.TLabel").pack(side="left", padx=(14, 4))
        ttk.Label(bottom, textvariable=self.total_var, style="ScoreValue.TLabel").pack(side="left", padx=8)
        ttk.Label(bottom, textvariable=self.level_var, style="ScoreLevel.TLabel").pack(side="left", padx=20)
        ttk.Button(bottom, text="计算得分", style="Primary.TButton", command=self.refresh_score).pack(
            side="right", padx=14
        )

    def values(self) -> dict:
        self.refresh_score()
        return {
            "answers": self.form.values(),
            "total": self.total_var.get(),
            "level": self.level_var.get(),
        }

    def set_values(self, data: dict):
        self.form.set_values(data.get("answers", {}))
        self.total_var.set(str(data.get("total", "0")))
        self.level_var.set(str(data.get("level", "")))
        self.refresh_score()

    def clear(self):
        self.form.clear()
        self.total_var.set("0")
        self.level_var.set("")

    def validate(self) -> list[str]:
        return self.form.validate()

    def refresh_score(self):
        total = 0
        for value in self.form.values().values():
            if str(value).strip():
                try:
                    total += int(float(value))
                except ValueError:
                    pass
        self.total_var.set(str(total))
        self.level_var.set(self.level_func(total))


class RoundedTab(tk.Canvas):
    def __init__(self, parent, text: str, command, width: int = 154):
        super().__init__(
            parent,
            width=width,
            height=42,
            highlightthickness=0,
            background=COLORS["bg"],
            bd=0,
        )
        self.text = text
        self.command = command
        self.selected = False
        self.hover = False
        self.configure(cursor="hand2")
        self.bind("<Button-1>", lambda _event: self.command())
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self._draw()

    def set_selected(self, selected: bool):
        self.selected = selected
        self._draw()

    def _on_enter(self, _event=None):
        self.hover = True
        self._draw()

    def _on_leave(self, _event=None):
        self.hover = False
        self._draw()

    def _rounded_rect(self, x1, y1, x2, y2, radius, **kwargs):
        points = [
            x1 + radius, y1,
            x2 - radius, y1,
            x2, y1,
            x2, y1 + radius,
            x2, y2 - radius,
            x2, y2,
            x2 - radius, y2,
            x1 + radius, y2,
            x1, y2,
            x1, y2 - radius,
            x1, y1 + radius,
            x1, y1,
        ]
        return self.create_polygon(points, smooth=True, **kwargs)

    def _draw(self):
        self.delete("all")
        if self.selected:
            fill = COLORS["primary"]
            outline = COLORS["primary_dark"]
            text_color = "#FFFFFF"
        elif self.hover:
            fill = COLORS["input_focus"]
            outline = COLORS["primary"]
            text_color = COLORS["primary_dark"]
        else:
            fill = "#FFFFFF"
            outline = COLORS["border_strong"]
            text_color = COLORS["muted"]
        self._rounded_rect(2, 4, int(self["width"]) - 2, 40, 12, fill=fill, outline=outline, width=1)
        self.create_text(
            int(self["width"]) // 2,
            22,
            text=self.text,
            fill=text_color,
            font=(FONT_FAMILY, 10, "bold" if self.selected else "normal"),
        )


class RoundedTabBar(ttk.Frame):
    def __init__(self, parent, notebook: ttk.Notebook):
        super().__init__(parent, style="TabBar.TFrame")
        self.notebook = notebook
        self.tabs: list[RoundedTab] = []

    def add(self, text: str, index: int):
        width = max(118, min(188, 36 + len(text) * 15))
        tab = RoundedTab(self, text=text, width=width, command=lambda i=index: self.select(i))
        tab.pack(side="left", padx=(0, 8), pady=(0, 8))
        self.tabs.append(tab)
        self._sync()

    def select(self, index: int):
        self.notebook.select(index)
        self._sync()

    def _sync(self, _event=None):
        try:
            current = self.notebook.index(self.notebook.select())
        except tk.TclError:
            current = 0
        for index, tab in enumerate(self.tabs):
            tab.set_selected(index == current)


class PMVApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1180x760")
        self.minsize(980, 620)
        DATA_DIR.mkdir(exist_ok=True)
        EXPORT_DIR.mkdir(exist_ok=True)
        self.template_path = self._find_template()
        self.schema = self._load_schema()
        self.records = self._load_records()
        self.current_key: str | None = None
        self.current_record_var = tk.StringVar(value="当前记录：未选择")
        self.status_var = tk.StringVar(value="就绪")
        self.export_status_var = tk.StringVar(value="尚未导出")
        self.record_filter_var = tk.StringVar(value="")
        self.visible_record_keys: list[str] = []
        self._setup_style()
        self._build()
        self._refresh_record_list()

    def _find_template(self) -> Path:
        for root in (APP_DIR, RESOURCE_DIR):
            direct = root / TEMPLATE_NAME
            if direct.exists():
                return direct
            files = list(root.glob("*.xlsx"))
            if files:
                return files[0]
        raise FileNotFoundError("未找到 PMV Excel 模板，请将 xlsx 文件放在程序同一目录。")

    def _setup_style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        self.configure(background=COLORS["bg"])
        self.option_add("*Font", (FONT_FAMILY, 10))
        self.option_add("*TkDefaultFont", (FONT_FAMILY, 10))
        self.option_add("*TkTextFont", (FONT_FAMILY, 10))
        self.option_add("*TkMenuFont", (FONT_FAMILY, 10))

        style.configure("App.TFrame", background=COLORS["bg"])
        style.configure("Surface.TFrame", background=COLORS["surface"])
        style.configure("Card.TFrame", background=COLORS["card"], borderwidth=1, relief="solid")
        style.configure("FormBody.TFrame", background=COLORS["card"])
        style.configure("Toolbar.TFrame", background=COLORS["section"], borderwidth=1, relief="solid")
        style.configure("ScoreBar.TFrame", background=COLORS["section"], borderwidth=1, relief="solid")
        style.configure("Header.TFrame", background=COLORS["primary"])
        style.configure("Sidebar.TFrame", background=COLORS["sidebar"], borderwidth=1, relief="solid")
        style.configure("SidebarBand.TFrame", background=COLORS["sidebar_active"], borderwidth=1, relief="solid")
        style.configure("SidebarList.TFrame", background=COLORS["sidebar"], borderwidth=1, relief="solid")
        style.configure("TabBar.TFrame", background=COLORS["bg"])

        style.configure("Brand.TLabel", font=(FONT_FAMILY, 9, "bold"), background=COLORS["primary"], foreground="#E3F0FF")
        style.configure("AppTitle.TLabel", font=(FONT_FAMILY, 19, "bold"), background=COLORS["primary"], foreground="#FFFFFF")
        style.configure("HeaderMeta.TLabel", font=(FONT_FAMILY, 9), background=COLORS["primary"], foreground=COLORS["header_meta"])
        style.configure("Title.TLabel", font=(FONT_FAMILY, 14, "bold"), background=COLORS["card"], foreground=COLORS["text"])
        style.configure("PageTitle.TLabel", font=(FONT_FAMILY, 16, "bold"), background=COLORS["card"], foreground=COLORS["text"])
        style.configure("Muted.TLabel", font=(FONT_FAMILY, 9), background=COLORS["card"], foreground=COLORS["muted"])
        style.configure("ToolbarMuted.TLabel", font=(FONT_FAMILY, 9), background=COLORS["section"], foreground=COLORS["muted"])
        style.configure("SidebarMuted.TLabel", font=(FONT_FAMILY, 9), background=COLORS["card"], foreground=COLORS["muted"])
        style.configure("SidebarBandTitle.TLabel", font=(FONT_FAMILY, 13, "bold"), background=COLORS["sidebar_active"], foreground=COLORS["primary_dark"])
        style.configure("SidebarBandText.TLabel", font=(FONT_FAMILY, 9), background=COLORS["sidebar_active"], foreground=COLORS["muted"])
        style.configure("ToolbarLabel.TLabel", font=(FONT_FAMILY, 10, "bold"), background=COLORS["section"], foreground=COLORS["text"])
        style.configure("Section.TLabel", font=(FONT_FAMILY, 11, "bold"), background=COLORS["section"], foreground=COLORS["primary_dark"])
        style.configure("FieldLabel.TLabel", font=(FONT_FAMILY, 10), background=COLORS["card"], foreground=COLORS["text"])
        style.configure("Required.TLabel", font=(FONT_FAMILY, 10, "bold"), background=COLORS["card"], foreground=COLORS["error"])
        style.configure("ScoreBarLabel.TLabel", font=(FONT_FAMILY, 11, "bold"), background=COLORS["section"], foreground=COLORS["primary_dark"])
        style.configure("ScoreValue.TLabel", font=(FONT_FAMILY, 16, "bold"), background=COLORS["section"], foreground=COLORS["accent"])
        style.configure("ScoreLevel.TLabel", font=(FONT_FAMILY, 11, "bold"), background=COLORS["section"], foreground=COLORS["text"])

        style.configure("TNotebook", background=COLORS["bg"], borderwidth=0, tabmargins=(0, 0, 0, 0))
        style.layout("Hidden.TNotebook.Tab", [])
        style.configure("Hidden.TNotebook", background=COLORS["bg"], borderwidth=0)
        style.configure("TNotebook.Tab", padding=(20, 11), font=(FONT_FAMILY, 10), background="#E3EBF6", foreground=COLORS["muted"])
        style.map(
            "TNotebook.Tab",
            background=[("selected", COLORS["card"]), ("active", "#F8FBFF")],
            foreground=[("selected", COLORS["primary_dark"]), ("active", COLORS["text"])],
        )
        style.configure("Form.TEntry", fieldbackground=COLORS["input"], foreground=COLORS["text"], padding=(10, 7), bordercolor=COLORS["border_strong"], lightcolor=COLORS["border"], darkcolor=COLORS["border"])
        style.map("Form.TEntry", fieldbackground=[("focus", COLORS["input_focus"])], bordercolor=[("focus", COLORS["primary"])])
        style.configure("Form.TCombobox", fieldbackground=COLORS["input"], foreground=COLORS["text"], padding=(10, 7), bordercolor=COLORS["border_strong"], arrowcolor=COLORS["primary"])
        style.map("Form.TCombobox", fieldbackground=[("readonly", COLORS["input"]), ("focus", COLORS["input_focus"])], bordercolor=[("focus", COLORS["primary"])])
        style.configure("TScrollbar", background="#C7D5E8", troughcolor=COLORS["bg"], arrowcolor=COLORS["primary"], bordercolor=COLORS["bg"])
        style.configure("TButton", font=(FONT_FAMILY, 10), padding=(11, 6), background="#F7FAFE", foreground=COLORS["text"], bordercolor=COLORS["border_strong"])
        style.map("TButton", background=[("active", "#EAF2FF")], foreground=[("disabled", "#A6B0BF")])
        style.configure("Ghost.TButton", font=(FONT_FAMILY, 10), padding=(10, 6), background="#EEF4FF", foreground=COLORS["primary_dark"], bordercolor="#AFC7EA")
        style.map("Ghost.TButton", background=[("active", "#E0ECFF")])
        style.configure("Primary.TButton", font=(FONT_FAMILY, 10, "bold"), padding=(12, 6), background=COLORS["primary"], foreground="#FFFFFF", bordercolor=COLORS["primary"])
        style.map("Primary.TButton", background=[("active", COLORS["primary_dark"]), ("disabled", "#B7C8E3")], foreground=[("disabled", "#F3F6FA")])
        style.configure("Accent.TButton", font=(FONT_FAMILY, 10, "bold"), padding=(12, 6), background=COLORS["accent"], foreground="#FFFFFF", bordercolor=COLORS["accent"])
        style.map("Accent.TButton", background=[("active", COLORS["accent_dark"])])

    def _load_schema(self) -> dict:
        wb = load_workbook(self.template_path, data_only=False)
        return {
            "pmv": self._extract_pmv_fields(wb["PMV家庭随访量表"]),
            "生活质量1-5": self._extract_life_fields(wb["生活质量1-5"], 3),
            "生活质量6-15": self._extract_life_fields(wb["生活质量6-15"], 2),
            "bi": self._extract_bi_fields(wb["BI生活自理能力量表"]),
            "zarit": self._extract_zarit_fields(wb["照顾者负担量表"]),
        }

    def _extract_pmv_fields(self, ws) -> list[dict]:
        fields = []
        for col in range(1, ws.max_column + 1):
            label = clean_text(ws.cell(5, col).value)
            if not label:
                continue
            group = clean_text(ws.cell(4, col).value) or clean_text(ws.cell(3, col).value)
            choices = parse_choices(label)
            fields.append(
                {
                    "key": f"c{col}",
                    "label": label,
                    "group": group,
                    "choices": choices,
                    "kind": "number" if looks_numeric(label) and not choices else "entry",
                    "required": col == 1,
                    "column": col,
                }
            )
        return fields

    def _extract_life_fields(self, ws, header_row: int) -> list[dict]:
        fields = []
        for col in range(1, ws.max_column + 1):
            label = clean_text(ws.cell(header_row, col).value)
            if not label:
                continue
            is_meta = col <= (4 if header_row == 3 else 6)
            if is_meta:
                continue
            fields.append(
                {
                    "key": f"c{col}",
                    "label": label,
                    "group": self._question_group(label),
                    "choices": parse_choices(label),
                    "kind": "entry",
                    "required": False,
                    "column": col,
                }
            )
        return fields

    def _question_group(self, label: str) -> str:
        match = re.search(r"([一二三四五六七八九十]+、[^/]+)", label)
        if match:
            return match.group(1)
        return "题目"

    def _extract_bi_fields(self, ws) -> list[dict]:
        fields = []
        for row in range(3, 13):
            item = clean_text(ws.cell(row, 3).value)
            if not item:
                continue
            scores = []
            for col in range(4, 9):
                text = clean_text(ws.cell(row, col).value).replace("√", "").strip()
                nums = re.findall(r"\d+", text)
                if nums:
                    score = nums[0]
                    if score not in [c for c, _ in scores]:
                        header = clean_text(ws.cell(2, col).value) or "选项"
                        scores.append((score, f"{score} - {header}"))
            fields.append(
                {
                    "key": f"r{row}",
                    "label": item,
                    "group": "Barthel指数评定量表",
                    "choices": scores,
                    "required": False,
                    "row": row,
                }
            )
        return fields

    def _extract_zarit_fields(self, ws) -> list[dict]:
        headers = [clean_text(ws.cell(2, col).value) for col in range(2, 7)]
        fields = []
        for row in range(3, 25):
            item = clean_text(ws.cell(row, 1).value)
            if not item:
                continue
            choices = []
            for idx, header in enumerate(headers):
                label = re.sub(r"/", "", header).strip()
                choices.append((str(idx), f"{idx} - {label}"))
            fields.append(
                {
                    "key": f"r{row}",
                    "label": item,
                    "group": "Zarit照顾者负担量表",
                    "choices": choices,
                    "required": False,
                    "row": row,
                }
            )
        return fields

    def _build(self):
        root = ttk.Frame(self, style="App.TFrame")
        root.pack(fill="both", expand=True)

        header = ttk.Frame(root, style="Header.TFrame")
        header.pack(fill="x")
        brand = ttk.Frame(header, style="Header.TFrame")
        brand.pack(side="left", padx=22, pady=14)
        ttk.Label(brand, text="PMV FOLLOW-UP", style="Brand.TLabel").pack(anchor="w")
        ttk.Label(brand, text=APP_TITLE, style="AppTitle.TLabel").pack(anchor="w", pady=(2, 0))
        header_meta = ttk.Frame(header, style="Header.TFrame")
        header_meta.pack(side="right", padx=22, pady=14)
        ttk.Label(header_meta, textvariable=self.current_record_var, style="HeaderMeta.TLabel").pack(anchor="e")
        ttk.Label(header_meta, textvariable=self.status_var, style="HeaderMeta.TLabel").pack(anchor="e", pady=(2, 0))

        content = ttk.Frame(root, style="App.TFrame")
        content.pack(fill="both", expand=True, padx=18, pady=18)
        left = ttk.Frame(content, width=306, style="Sidebar.TFrame")
        self.sidebar = left
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)
        right = ttk.Frame(content, style="App.TFrame")
        right.pack(side="right", fill="both", expand=True)

        side_head = ttk.Frame(left, style="SidebarBand.TFrame")
        side_head.pack(fill="x", padx=14, pady=(14, 10), ipady=8)
        ttk.Label(side_head, text="随访记录", style="SidebarBandTitle.TLabel").pack(anchor="w", padx=14, pady=(8, 2))
        ttk.Label(side_head, text="搜索、选择或管理本地记录", style="SidebarBandText.TLabel").pack(
            anchor="w", padx=14, pady=(0, 8)
        )
        search = ttk.Entry(left, textvariable=self.record_filter_var, style="Form.TEntry")
        search.pack(fill="x", padx=16, pady=(2, 8), ipady=3)
        self.record_filter_var.trace_add("write", lambda *_: self._refresh_record_list())

        footer = ttk.Frame(left, style="Sidebar.TFrame")
        footer.pack(side="bottom", fill="x", padx=16, pady=(0, 12))
        ttk.Label(footer, textvariable=self.export_status_var, style="SidebarMuted.TLabel", wraplength=258).pack(
            side="bottom", fill="x", pady=(8, 0)
        )
        btns = ttk.Frame(footer, style="Sidebar.TFrame")
        btns.pack(side="bottom", fill="x")
        ttk.Button(btns, text="新建记录", style="Ghost.TButton", command=self.new_record).pack(fill="x", pady=2)
        ttk.Button(btns, text="保存记录", style="Primary.TButton", command=self.save_record).pack(fill="x", pady=2)
        ttk.Button(btns, text="导出当前 Excel", style="Accent.TButton", command=self.export_current).pack(fill="x", pady=2)
        ttk.Button(btns, text="导出全部 Excel", command=self.export_all).pack(fill="x", pady=2)

        list_frame = ttk.Frame(left, style="SidebarList.TFrame")
        list_frame.pack(fill="both", expand=True, padx=16, pady=(0, 8))
        list_scroll = ttk.Scrollbar(list_frame, orient="vertical")
        self.record_list = tk.Listbox(
            list_frame,
            width=30,
            height=8,
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            highlightbackground=COLORS["sidebar_line"],
            highlightcolor=COLORS["primary"],
            background="#FBFDFF",
            foreground=COLORS["text"],
            selectbackground=COLORS["sidebar_active"],
            selectforeground=COLORS["primary_dark"],
            activestyle="none",
            font=(FONT_FAMILY, 10),
            selectborderwidth=0,
            yscrollcommand=list_scroll.set,
        )
        list_scroll.configure(command=self.record_list.yview)
        list_scroll.pack(side="right", fill="y")
        self.record_list.pack(side="left", fill="both", expand=True, padx=(1, 0), pady=1)
        self.record_list.bind("<<ListboxSelect>>", self._on_select_record)
        self._bind_sidebar_mousewheel(left)
        self.bind_all("<MouseWheel>", self._on_sidebar_mousewheel, add="+")
        self.bind_all("<Button-4>", self._on_sidebar_mousewheel, add="+")
        self.bind_all("<Button-5>", self._on_sidebar_mousewheel, add="+")

        self.notebook = ttk.Notebook(right, style="Hidden.TNotebook")
        self.tab_bar = RoundedTabBar(right, self.notebook)
        self.tab_bar.pack(fill="x")
        self.notebook.pack(fill="both", expand=True)

        main_fields = [
            {"key": "record_id", "label": "编号/住院号", "group": "主量表", "required": True},
            {"key": "patient_name", "label": "姓名", "group": "主量表", "required": False},
            {"key": "gender", "label": "性别", "group": "主量表", "choices": [("1", "1 - 男"), ("2", "2 - 女")]},
            {"key": "birth_month", "label": "出生年月（YYYY-MM）", "group": "主量表", "kind": "month", "required": False},
            {"key": "visit_date", "label": "随访日期（YYYY-MM-DD）", "group": "主量表", "kind": "date", "required": False},
            {"key": "center", "label": "中心/医院", "group": "主量表", "required": False},
            {"key": "followup_time", "label": "评估时机", "group": "主量表", "choices": [("出院时", "出院时"), ("出院后90天", "出院后90天"), ("出院后1年", "出院后1年")]},
            {"key": "notes", "label": "备注", "group": "主量表", "kind": "text"},
        ]
        self.main_form = FieldForm(self.notebook, main_fields, "主量表")
        self.pmv_form = FieldForm(self.notebook, self.schema["pmv"], "PMV家庭随访量表")
        self.life_frame = LifeQualityFrame(self.notebook, self.schema)
        self.bi_frame = ScoreScaleFrame(
            self.notebook, self.schema["bi"], "生活自理能力量表（Barthel指数）", "BI总分：", self._bi_level
        )
        self.zarit_frame = ScoreScaleFrame(
            self.notebook, self.schema["zarit"], "照顾者负担量表（Zarit）", "Zarit总分：", self._zarit_level
        )
        for tab_text, frame in (
            ("主量表", self.main_form),
            ("PMV家庭随访量表", self.pmv_form),
            ("生活质量量表", self.life_frame),
            ("生活自理能力量表", self.bi_frame),
            ("照顾者负担量表", self.zarit_frame),
        ):
            self.notebook.add(frame, text=tab_text)
            self.tab_bar.add(tab_text, self.notebook.index(frame))
        self.notebook.bind("<<NotebookTabChanged>>", self.tab_bar._sync, add="+")

    def _bind_sidebar_mousewheel(self, widget):
        widget.bind("<MouseWheel>", self._on_sidebar_mousewheel, add="+")
        widget.bind("<Button-4>", self._on_sidebar_mousewheel, add="+")
        widget.bind("<Button-5>", self._on_sidebar_mousewheel, add="+")
        for child in widget.winfo_children():
            self._bind_sidebar_mousewheel(child)

    def _on_sidebar_mousewheel(self, event):
        if not hasattr(self, "record_list"):
            return
        widget = self.winfo_containing(self.winfo_pointerx(), self.winfo_pointery())
        if widget is None or not str(widget).startswith(str(getattr(self, "sidebar", ""))):
            return
        if getattr(event, "num", None) == 4:
            units = -3
        elif getattr(event, "num", None) == 5:
            units = 3
        else:
            delta = event.delta or 0
            units = int(-1 * (delta / 120)) if delta else 0
        if units:
            self.record_list.yview_scroll(units, "units")
            return "break"

    def _load_records(self) -> dict:
        if not RECORDS_FILE.exists():
            return {}
        try:
            return json.loads(RECORDS_FILE.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            backup = RECORDS_FILE.with_suffix(".broken.json")
            shutil.copy2(RECORDS_FILE, backup)
            return {}

    def _write_records(self):
        DATA_DIR.mkdir(exist_ok=True)
        RECORDS_FILE.write_text(json.dumps(self.records, ensure_ascii=False, indent=2), encoding="utf-8")

    def _refresh_record_list(self):
        query = self.record_filter_var.get().strip().lower() if hasattr(self, "record_filter_var") else ""
        self.record_list.delete(0, "end")
        self.visible_record_keys = []
        for key, record in sorted(self.records.items()):
            main = record.get("main", {})
            name = main.get("patient_name", "")
            display = f"{key} {name}".strip()
            if query and query not in display.lower():
                continue
            self.visible_record_keys.append(key)
            self.record_list.insert("end", display)
        self._update_status()

    def _update_status(self, message: str | None = None):
        if self.current_key:
            record = self.records.get(self.current_key, {})
            name = record.get("main", {}).get("patient_name", "")
            self.current_record_var.set(f"当前记录：{self.current_key} {name}".strip())
        else:
            self.current_record_var.set("当前记录：未选择")
        if message:
            self.status_var.set(message)
        else:
            self.status_var.set(f"本地记录 {len(self.records)} 条")

    def _record_key_from_main(self, main: dict) -> str:
        key = main.get("record_id", "").strip()
        return key or datetime.now().strftime("record_%Y%m%d_%H%M%S")

    def _collect_record(self) -> dict:
        return {
            "main": self.main_form.values(),
            "pmv": self.pmv_form.values(),
            "life": self.life_frame.values(),
            "bi": self.bi_frame.values(),
            "zarit": self.zarit_frame.values(),
            "updated_at": datetime.now().isoformat(timespec="seconds"),
        }

    def _validate_all(self) -> list[str]:
        errors = []
        for form in (self.main_form, self.pmv_form):
            errors.extend(form.validate())
        errors.extend(self.life_frame.validate())
        errors.extend(self.bi_frame.validate())
        errors.extend(self.zarit_frame.validate())
        return errors

    def save_record(self):
        errors = self._validate_all()
        if errors:
            messagebox.showerror("数据校验未通过", "\n".join(errors[:12]))
            return
        record = self._collect_record()
        key = self._record_key_from_main(record["main"])
        if self.current_key and self.current_key != key and self.current_key in self.records:
            self.records.pop(self.current_key)
        self.records[key] = record
        self.current_key = key
        self._write_records()
        self._refresh_record_list()
        self._update_status(f"已保存：{key}（{datetime.now().strftime('%H:%M:%S')}）")
        messagebox.showinfo("保存成功", f"记录 {key} 已保存。")

    def new_record(self):
        self.current_key = None
        self.main_form.clear()
        self.pmv_form.clear()
        self.life_frame.clear()
        self.bi_frame.clear()
        self.zarit_frame.clear()
        self.record_list.selection_clear(0, "end")
        self._update_status("已新建空白记录")

    def _on_select_record(self, _event=None):
        selection = self.record_list.curselection()
        if not selection:
            return
        index = selection[0]
        if index >= len(self.visible_record_keys):
            return
        key = self.visible_record_keys[index]
        record = self.records.get(key)
        if not record:
            return
        self.current_key = key
        self.main_form.set_values(record.get("main", {}))
        self.pmv_form.set_values(record.get("pmv", {}))
        self.life_frame.set_values(record.get("life", {}))
        self.bi_frame.set_values(record.get("bi", {}))
        self.zarit_frame.set_values(record.get("zarit", {}))
        self._update_status(f"已载入：{key}")

    def export_current(self):
        if not self.current_key:
            self.save_record()
        if not self.current_key:
            return
        path = self._export_records({self.current_key: self.records[self.current_key]})
        self.export_status_var.set(f"最近导出：{path}")
        self._update_status(f"已导出当前记录：{self.current_key}")
        messagebox.showinfo("导出完成", f"已导出：\n{path}")

    def export_all(self):
        if not self.records:
            messagebox.showwarning("没有数据", "请先保存至少一条记录。")
            return
        path = self._export_records(self.records)
        self.export_status_var.set(f"最近导出：{path}")
        self._update_status("已导出全部记录")
        messagebox.showinfo("导出完成", f"已导出：\n{path}")

    def _export_records(self, records: dict) -> Path:
        EXPORT_DIR.mkdir(exist_ok=True)
        wb = Workbook()
        wb.remove(wb.active)
        self._write_sheet(wb, "主量表", self._main_headers(), [r.get("main", {}) for r in records.values()])
        self._write_sheet(
            wb,
            "PMV家庭随访量表",
            self.schema["pmv"],
            [r.get("pmv", {}) for r in records.values()],
        )
        for group, sheet_name in (("1-5", "生活质量1-5"), ("6-15", "生活质量6-15")):
            rows = [r.get("life", {}).get("answers", {}) for r in records.values() if r.get("life", {}).get("age_group") == group]
            self._write_sheet(wb, sheet_name, self.schema[sheet_name], rows)
        self._write_score_sheet(wb, "BI生活自理能力量表", self.schema["bi"], [r.get("bi", {}) for r in records.values()])
        self._write_score_sheet(wb, "照顾者负担量表", self.schema["zarit"], [r.get("zarit", {}) for r in records.values()])
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = EXPORT_DIR / f"PMV_followup_export_{stamp}.xlsx"
        wb.save(path)
        return path

    def _main_headers(self) -> list[dict]:
        return [
            {"key": "record_id", "label": "编号/住院号"},
            {"key": "patient_name", "label": "姓名"},
            {"key": "gender", "label": "性别"},
            {"key": "birth_month", "label": "出生年月"},
            {"key": "visit_date", "label": "随访日期"},
            {"key": "center", "label": "中心/医院"},
            {"key": "followup_time", "label": "评估时机"},
            {"key": "notes", "label": "备注"},
        ]

    def _write_sheet(self, wb, name: str, fields: list[dict], rows: list[dict]):
        ws = wb.create_sheet(name)
        ws.append([f["label"] for f in fields])
        for row in rows:
            ws.append([row.get(f["key"], "") for f in fields])
        self._format_sheet(ws)

    def _write_score_sheet(self, wb, name: str, fields: list[dict], rows: list[dict]):
        ws = wb.create_sheet(name)
        ws.append([*(f["label"] for f in fields), "总分", "分级"])
        for row in rows:
            answers = row.get("answers", {})
            ws.append([*(answers.get(f["key"], "") for f in fields), row.get("total", ""), row.get("level", "")])
        self._format_sheet(ws)

    def _format_sheet(self, ws):
        header_fill = PatternFill("solid", fgColor="0F766E")
        for cell in ws[1]:
            cell.font = Font(color="FFFFFF", bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        for col in range(1, ws.max_column + 1):
            letter = get_column_letter(col)
            ws.column_dimensions[letter].width = 18 if col <= 6 else 26
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.auto_filter.ref = ws.dimensions

    def _bi_level(self, total: int) -> str:
        if total <= 40:
            return "重度依赖"
        if total <= 60:
            return "中度依赖"
        if total <= 99:
            return "轻度依赖"
        return "无依赖"

    def _zarit_level(self, total: int) -> str:
        if total < 21:
            return "无负担或轻度负担"
        if total <= 39:
            return "中度负担"
        return "重度负担"


def main():
    try:
        app = PMVApp()
    except Exception as exc:
        messagebox.showerror("启动失败", str(exc))
        return
    app.mainloop()


if __name__ == "__main__":
    main()
