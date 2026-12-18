# -*- coding: utf-8 -*-
"""出納憑證黏存單產製系統（桌面版）
南投縣草屯地政事務所收入（支出）憑證黏存單：填欄位即時預覽，一鍵產出 Word。
現代化介面（customtkinter）。支援多種表單：內建憑證黏存單，
使用者可自行新增表單種類（上傳 docx 範本，範本裡用 {{欄位名}} 當佔位符，
程式自動偵測欄位），表單定義存本機 forms.json＋forms 資料夾，不需改程式碼。
外觀（深色/淺色、主色、字體大小）可調整，設定存 settings.json。
右側預覽照表單版面繪製，輸入即時反映。
資料只存本機，不上傳網路。
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tkinter as tk
from datetime import date, datetime
from tkinter import filedialog, messagebox

try:
    import customtkinter as ctk
except ImportError:  # 缺套件時給清楚提示，不要閃退看不懂
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "缺少套件",
        "缺少 customtkinter 套件，無法開啟現代化介面。\n"
        "請關閉後重新雙擊 start.bat（會自動安裝），\n"
        "或手動執行：pip install customtkinter",
    )
    raise SystemExit(1)

import doc_generator
import updater
from version import DISPLAY_VERSION

# 打包 exe（PyInstaller）時：設定與產出放在 exe 旁邊，範本在打包資源裡
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SETTINGS_PATH = os.path.join(BASE_DIR, "settings.json")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
FORMS_PATH = os.path.join(BASE_DIR, "forms.json")      # 使用者自訂表單定義
FORMS_DIR = os.path.join(BASE_DIR, "forms")            # 使用者上傳的表單範本 docx
BUILTIN_FORM = {"id": "voucher", "name": "憑證黏存單（一般）", "builtin": True}
# 出納表單項目分類（使用者資料夾分類，預先內建，可自行新增/刪除，存 forms.json）
# 用途格式佔位符：{起年}{起月}{起日}／{迄年}{迄月}{迄日}=起迄日期（可跨月跨年），
# 舊 {年}{月} 相容（帶起日年月）；選分類時依日期欄位自動組好
DEFAULT_CATEGORIES = [
    {"name": "五日縣庫繳款書", "purpose": "{起年}.{起月}.{起日}~{迄年}.{迄月}.{迄日}五日縣庫繳款書"},
    {"name": "公保費", "purpose": "{年}年{月}月公保費"},
    {"name": "其他收入納庫", "purpose": "{起年}.{起月}.{起日}~{迄年}.{迄月}.{迄日}其他收入納庫"},
    {"name": "健保", "purpose": "{年}年{月}月健保費"},
    {"name": "執行業務所得扣繳稅額", "purpose": "{年}年{月}月執行業務所得扣繳稅額"},
    {"name": "勞保", "purpose": "{年}年{月}月勞保費"},
    {"name": "勞退提繳", "purpose": "{年}年{月}月勞退提繳"},
    {"name": "補充保費", "purpose": "{年}年{月}月補充保費"},
    {"name": "獎金、津貼、補助費", "purpose": "{年}年{月}月獎金、津貼、補助費"},
    {"name": "薪資所得扣繳稅額", "purpose": "{年}年{月}月薪資所得扣繳稅額"},
    {"name": "舊制勞退", "purpose": "{年}年{月}月舊制勞退"},
]
# 舊版預設用途格式（forms.json 裡還是舊格式且未被使用者改過時，自動升級成新格式）
OLD_DEFAULT_PURPOSES = {
    "五日縣庫繳款書": ("○○○.○.○~○○○.○.○五日縣庫繳款書",
                       "{年}.{月}.{起日}~{年}.{月}.{迄日}五日縣庫繳款書"),
    "公保費": "○○○年○○月公保費",
    "其他收入納庫": ("○○○.○.○~○○○.○.○其他收入納庫",
                     "{年}.{月}.{起日}~{年}.{月}.{迄日}其他收入納庫"),
    "健保": "○○○年○○月健保費",
    "執行業務所得扣繳稅額": "○○○年○○月執行業務所得扣繳稅額",
    "勞保": "○○○年○○月勞保費",
    "勞退提繳": "○○○年○○月勞退提繳",
    "補充保費": "○○○年○○月補充保費",
    "獎金、津貼、補助費": "獎金、津貼、補助費",
    "薪資所得扣繳稅額": "○○○年○○月薪資所得扣繳稅額",
    "舊制勞退": "○○○年○○月舊制勞退提繳",
}


def render_purpose(template, start, end=None):
    """把用途格式佔位符換成實際日期。start/end 為 (民國年, 月, 日)，
    起迄各自年月日，可跨月跨年（例如 115.12.28~116.1.3其他收入納庫）。
    佔位符：{起年}{起月}{起日}{迄年}{迄月}{迄日}；舊 {年}{月} 相容（帶起日年月）；
    舊版 ○○○ 寫法也相容。end 省略時等同 start。"""
    start_year, start_month, start_day = start
    end_year, end_month, end_day = end if end is not None else start
    text = str(template or "")
    text = text.replace(
        "○○○.○.○~○○○.○.○",
        f"{start_year}.{start_month}.{start_day}~{end_year}.{end_month}.{end_day}")
    text = text.replace("○○○年○○月", f"{start_year}年{start_month}月")
    for key, value in (("{起年}", start_year), ("{起月}", start_month),
                       ("{起日}", start_day),
                       ("{迄年}", end_year), ("{迄月}", end_month),
                       ("{迄日}", end_day),
                       ("{年}", start_year), ("{月}", start_month)):
        text = text.replace(key, str(value))
    return text
FONT_NAME = "Microsoft JhengHei"
PAPER_FONT = "DFKai-SB"  # 標楷體，預覽比照列印表單

# 主色選項：名稱 -> (主色, 深一點的 hover 色)
ACCENTS = {
    "藍色": ("#2563eb", "#1d4ed8"),
    "綠色": ("#059669", "#047857"),
    "紫色": ("#7c3aed", "#6d28d9"),
    "橘色": ("#ea580c", "#c2410c"),
    "灰色": ("#475569", "#334155"),
}
MODES = {"淺色": "light", "深色": "dark", "跟隨系統": "system"}
FONT_SCALES = {"小": 0.9, "標準": 1.0, "大": 1.18}
DEFAULT_APPEARANCE = {"mode": "淺色", "accent": "藍色", "font_size": "標準"}

NOTES = [
    "1.機關：全銜。", "2.時間：年 月 日。", "3.印章：商號正式印章。",
    "4.地址：縣市街巷門牌。", "5.財務或營繕：名稱規格數量。",
    "6.單位：儘可能用標準制。", "7.金額：單價總價需相符。",
    "8.實收：中文大寫。", "9.用途：詳細具體。",
    "10.印花：照規定貼並銷印。", "11.更改：商號加章負責。",
    "12.無效：擦刮、挖補塗滅、鉛筆書寫、墨跡不勻。",
    "13.外文：應翻中文。", "14.外幣：應折合新台幣及註折合率。",
    "15.旅費：附旅費報告表。", "16.工程費：附合同圖說。",
    "17.單據印就：「萬」「千」單位其不需應用者加作「○」。",
]
SIGN_LABELS = ["經手人", "驗收、證明", "保管", "業務單位課長", "主計", "主任"]


def load_settings():
    try:
        with open(SETTINGS_PATH, encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        data = {}
    data.setdefault("subjects", [])
    data.setdefault("purposes", [])
    data["use_date"] = bool(data.get("use_date", True))
    data["open_after_generate"] = bool(data.get("open_after_generate", True))
    appearance = dict(DEFAULT_APPEARANCE)
    appearance.update(data.get("appearance") or {})
    if appearance["mode"] not in MODES:
        appearance["mode"] = DEFAULT_APPEARANCE["mode"]
    if appearance["accent"] not in ACCENTS:
        appearance["accent"] = DEFAULT_APPEARANCE["accent"]
    if appearance["font_size"] not in FONT_SCALES:
        appearance["font_size"] = DEFAULT_APPEARANCE["font_size"]
    data["appearance"] = appearance
    return data


def save_settings(settings):
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def open_with_default_app(path):
    """用系統預設程式開啟檔案（Windows 用 os.startfile，macOS/Linux 相容寫法）。"""
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606 - Windows 預設程式開啟
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def load_forms():
    """回傳 (項目分類清單, 自訂表單清單)。第一次使用帶入內建 11 種出納項目。"""
    categories = [dict(c) for c in DEFAULT_CATEGORIES]
    forms = []
    try:
        with open(FORMS_PATH, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            if isinstance(data.get("categories"), list):
                categories = [c for c in data["categories"]
                              if c.get("name")]
                defaults = {c["name"]: c["purpose"] for c in DEFAULT_CATEGORIES}
                for cat in categories:  # 舊版預設格式自動升級，使用者改過的不動
                    old = OLD_DEFAULT_PURPOSES.get(cat["name"])
                    if cat.get("purpose") == old or (
                            isinstance(old, tuple) and cat.get("purpose") in old):
                        cat["purpose"] = defaults[cat["name"]]
            raw_forms = data.get("forms", [])
        else:
            raw_forms = data
        for form in raw_forms:
            if form.get("id") and form.get("name") and form.get("template"):
                form.setdefault("fields", [])
                forms.append(form)
    except Exception:
        pass
    return categories, forms


def save_forms(categories, forms):
    try:
        with open(FORMS_PATH, "w", encoding="utf-8") as f:
            json.dump({"categories": categories, "forms": forms},
                      f, ensure_ascii=False, indent=2)
    except Exception:
        pass


class App(ctk.CTk):
    def __init__(self):
        self.settings = load_settings()
        appearance = self.settings["appearance"]
        ctk.set_appearance_mode(MODES[appearance["mode"]])
        ctk.set_default_color_theme("blue")
        super().__init__()
        self.title(f"出納憑證黏存單產製系統 {DISPLAY_VERSION}")
        self.geometry("1180x780")
        self.minsize(1020, 680)

        self.vars = {key: tk.StringVar() for key in
                     ("voucher_no", "subject", "amount", "purpose", "voucher_word_no")}
        today = date.today()
        # 起日與迄日各自年月日（民國年），可跨月跨年；預設起日今天、迄日今天
        self.date_vars = {
            "start_year": tk.StringVar(value=str(today.year - 1911)),
            "start_month": tk.StringVar(value=str(today.month)),
            "start_day": tk.StringVar(value=str(today.day)),
            "end_year": tk.StringVar(value=str(today.year - 1911)),
            "end_month": tk.StringVar(value=str(today.month)),
            "end_day": tk.StringVar(value=str(today.day)),
        }
        for var in self.date_vars.values():
            var.trace_add("write", lambda *_: self._on_date_changed())
        self.use_date = tk.BooleanVar(value=self.settings.get("use_date", True))
        self.open_after_generate = tk.BooleanVar(
            value=self.settings.get("open_after_generate", True))
        self.date_widgets = []
        self.include_chinese = tk.BooleanVar(value=False)
        for var in self.vars.values():
            var.trace_add("write", lambda *_: self._refresh())
        self.include_chinese.trace_add("write", lambda *_: self._refresh())
        self.categories, self.forms = load_forms()
        self.current_form_id = "voucher"   # voucher=憑證黏存單，cat:名稱=項目分類，form:id=自訂表單
        self._last_preset_purpose = ""
        self.custom_vars = {}   # (form_id, 欄位名) -> StringVar，切換表單保留已填內容
        self._template_lines = {}
        self._resize_job = None
        self._build_ui()

    # ---------- 外觀 ----------
    @property
    def accent(self):
        return ACCENTS[self.settings["appearance"]["accent"]]

    def _font(self, size, bold=False):
        scale = FONT_SCALES[self.settings["appearance"]["font_size"]]
        return ctk.CTkFont(family=FONT_NAME, size=max(10, round(size * scale)),
                           weight="bold" if bold else "normal")

    def _apply_appearance(self):
        ctk.set_appearance_mode(MODES[self.settings["appearance"]["mode"]])
        save_settings(self.settings)
        self._build_ui()  # 重建畫面套用主色與字體大小，欄位內容保留

    def _open_appearance_dialog(self):
        dialog = ctk.CTkToplevel(self)
        dialog.title("外觀設定")
        dialog.geometry("360x330")
        dialog.transient(self)
        dialog.grab_set()
        appearance = self.settings["appearance"]

        ctk.CTkLabel(dialog, text="外觀設定", font=self._font(16, bold=True)).pack(
            anchor="w", padx=20, pady=(18, 4))
        ctk.CTkLabel(dialog, text="選了立即套用，下次開啟自動記住。",
                     font=self._font(11), text_color=("gray40", "gray65")).pack(
            anchor="w", padx=20, pady=(0, 12))

        def section(label, options, key):
            ctk.CTkLabel(dialog, text=label, font=self._font(12, bold=True)).pack(
                anchor="w", padx=20, pady=(8, 4))
            seg = ctk.CTkSegmentedButton(
                dialog, values=options, font=self._font(12),
                selected_color=self.accent[0], selected_hover_color=self.accent[1],
                command=lambda value, k=key: self._set_appearance(k, value))
            seg.set(appearance[key])
            seg.pack(anchor="w", padx=20)

        section("主題", list(MODES), "mode")
        section("主色", list(ACCENTS), "accent")
        section("字體大小", list(FONT_SCALES), "font_size")
        ctk.CTkButton(dialog, text="完成", font=self._font(12), width=100,
                      fg_color=self.accent[0], hover_color=self.accent[1],
                      command=dialog.destroy).pack(anchor="e", padx=20, pady=18)

    def _set_appearance(self, key, value):
        self.settings["appearance"][key] = value
        self._apply_appearance()

    # ---------- 畫面 ----------
    def _build_ui(self):
        for child in self.winfo_children():
            child.destroy()
        accent, accent_hover = self.accent

        # 頂部標題列
        header = ctk.CTkFrame(self, corner_radius=0, fg_color=accent)
        header.pack(fill="x")
        ctk.CTkLabel(header, text="出納憑證黏存單", font=self._font(19, bold=True),
                     text_color="white").pack(side="left", padx=(20, 8), pady=12)
        ctk.CTkLabel(header, text=DISPLAY_VERSION, font=self._font(11),
                     text_color="#dbeafe").pack(side="left", pady=(16, 12))
        ctk.CTkButton(header, text="🎨 外觀設定", font=self._font(12), width=104,
                      fg_color="white", text_color=accent, hover_color="#e2e8f0",
                      command=self._open_appearance_dialog).pack(side="right", padx=(6, 16), pady=10)
        ctk.CTkButton(header, text="🔄 檢查更新", font=self._font(12), width=104,
                      fg_color="white", text_color=accent, hover_color="#e2e8f0",
                      command=lambda: updater.check_for_updates(self)).pack(side="right", pady=10)

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=16, pady=16)

        # 左側填寫卡片
        left = ctk.CTkFrame(body, corner_radius=16, width=370)
        left.pack(side="left", fill="y", padx=(0, 16))
        left.pack_propagate(False)
        ctk.CTkLabel(left, text="表單項目", font=self._font(15, bold=True)).pack(
            anchor="w", padx=20, pady=(18, 2))
        ctk.CTkLabel(left, text="選項目後填欄位，按「產出 Word」存到 output 資料夾。",
                     font=self._font(11), text_color=("gray40", "gray65")).pack(
            anchor="w", padx=20, pady=(0, 8))

        self.form_menu = ctk.CTkOptionMenu(
            left, values=self._form_menu_values(), font=self._font(13), height=38,
            corner_radius=10, fg_color=accent, button_color=accent_hover,
            button_hover_color=accent_hover, command=self._on_form_selected)
        self.form_menu.set(self._current_form_label())
        self.form_menu.pack(fill="x", padx=20)

        manage = ctk.CTkFrame(left, fg_color="transparent")
        manage.pack(fill="x", padx=20, pady=(8, 0))
        for text, cmd in (("＋新增表單", self._open_add_form_dialog),
                          ("＋新增分類", lambda: self._open_category_dialog()),
                          ("修改分類", self._open_edit_category_dialog),
                          ("刪除", self._delete_current)):
            ctk.CTkButton(manage, text=text, font=self._font(11), height=30,
                          corner_radius=9, fg_color=("gray85", "gray30"),
                          text_color=("gray15", "gray90"),
                          hover_color=("gray75", "gray40"),
                          command=cmd).pack(side="left", expand=True, fill="x", padx=2)
        ctk.CTkButton(left, text="還原預設分類", font=self._font(11), height=30,
                      corner_radius=9, fg_color="transparent",
                      text_color=("gray40", "gray65"),
                      hover_color=("gray85", "gray30"),
                      command=self._restore_default_categories).pack(
            fill="x", padx=20, pady=(6, 0))

        self.fields_frame = ctk.CTkScrollableFrame(left, fg_color="transparent",
                                                   corner_radius=0)
        self.fields_frame.pack(fill="both", expand=True, padx=4, pady=(6, 0))
        self._build_fields()

        ctk.CTkCheckBox(left, text="產出後自動開啟", font=self._font(12),
                        variable=self.open_after_generate,
                        command=self._on_open_after_generate_changed,
                        fg_color=accent, hover_color=accent_hover,
                        corner_radius=6).pack(anchor="w", padx=20, pady=(14, 2))
        ctk.CTkButton(left, text="產出 Word", font=self._font(14, bold=True), height=44,
                      corner_radius=12, fg_color=accent, hover_color=accent_hover,
                      command=self._generate).pack(fill="x", padx=20, pady=(8, 8))
        ctk.CTkButton(left, text="清空本表", font=self._font(12), height=36,
                      corner_radius=12, fg_color=("gray85", "gray30"),
                      text_color=("gray15", "gray90"),
                      hover_color=("gray75", "gray40"),
                      command=self._clear).pack(fill="x", padx=20, pady=(0, 18))

        # 右側預覽卡片：照表單版面繪製的白紙
        right = ctk.CTkFrame(body, corner_radius=16)
        right.pack(side="right", fill="both", expand=True)
        ctk.CTkLabel(right, text="即時預覽（與產出 Word 相同版面）",
                     font=self._font(13, bold=True)).pack(anchor="w", padx=18, pady=(14, 6))
        self.canvas = tk.Canvas(right, highlightthickness=0, bg="#e8eaed")
        self.canvas.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        self.canvas.bind("<Configure>", self._on_canvas_resize)
        self._refresh()


    # ---------- 表單項目（分類＋自訂表單） ----------
    def _form_menu_values(self):
        values = [BUILTIN_FORM["name"]]
        values += [c["name"] for c in self.categories]
        values += [f["name"] for f in self.forms]
        return values

    def _current_form(self):
        """回傳目前選的自訂表單 dict；憑證黏存單（含項目分類）回傳 None。"""
        if self.current_form_id.startswith("form:"):
            fid = self.current_form_id[5:]
            return next((f for f in self.forms if f["id"] == fid), None)
        return None

    def _current_form_label(self):
        form = self._current_form()
        if form:
            return form["name"]
        if self.current_form_id.startswith("cat:"):
            return self.current_form_id[4:]
        return BUILTIN_FORM["name"]

    def _on_form_selected(self, label):
        form = next((f for f in self.forms if f["name"] == label), None)
        category = next((c for c in self.categories if c["name"] == label), None)
        if form:
            self.current_form_id = "form:" + form["id"]
        elif category:
            self.current_form_id = "cat:" + category["name"]
            # 依分類用途格式＋年月欄位自動組用途說明（用途欄空白或還是上次自動帶入值時才帶，不蓋使用者打的）
            preset = self._render_category_purpose(category)
            if preset and self.vars["purpose"].get() in ("", self._last_preset_purpose):
                self.vars["purpose"].set(preset)
                self._last_preset_purpose = preset
        else:
            self.current_form_id = "voucher"
        self._build_fields()
        self._refresh()


    # ---------- 年月與用途自動組字 ----------
    def _date_values(self):
        def num(key, default):
            try:
                return int(self.date_vars[key].get().strip())
            except Exception:
                return default
        today = date.today()
        start = (num("start_year", today.year - 1911),
                 num("start_month", today.month),
                 num("start_day", today.day))
        end = (num("end_year", today.year - 1911),
               num("end_month", today.month),
               num("end_day", today.day))
        return start, end

    def _render_category_purpose(self, category):
        if not self.use_date.get():
            # 不使用日期：用途說明只帶分類名稱本身，不組年月/日期區間
            return category.get("name", "")
        return render_purpose(category.get("purpose", ""), *self._date_values())

    def _apply_date_state(self):
        state = "normal" if self.use_date.get() else "disabled"
        for widget in getattr(self, "date_widgets", []):
            try:
                widget.configure(state=state)
            except Exception:
                pass

    def _on_use_date_changed(self):
        self.settings["use_date"] = bool(self.use_date.get())
        save_settings(self.settings)
        self._apply_date_state()
        category = self._current_category()
        if category is not None:
            preset = self._render_category_purpose(category)
            if self.vars["purpose"].get() in ("", self._last_preset_purpose):
                self.vars["purpose"].set(preset)
                self._last_preset_purpose = preset
        self._refresh()

    def _on_open_after_generate_changed(self):
        self.settings["open_after_generate"] = bool(self.open_after_generate.get())
        save_settings(self.settings)

    def _current_category(self):
        if self.current_form_id.startswith("cat:"):
            name = self.current_form_id[4:]
            return next((c for c in self.categories if c["name"] == name), None)
        return None

    def _on_date_changed(self):
        category = self._current_category()
        if category is not None:
            preset = self._render_category_purpose(category)
            if self.vars["purpose"].get() in ("", self._last_preset_purpose):
                self.vars["purpose"].set(preset)
                self._last_preset_purpose = preset
        self._refresh()

    def _restore_default_categories(self):
        if not messagebox.askyesno(
                "還原預設分類",
                "把項目分類還原成內建 11 種？自訂新增的分類會被移除，"
                "自訂表單與其他設定不受影響。", parent=self):
            return
        self.categories = [dict(c) for c in DEFAULT_CATEGORIES]
        save_forms(self.categories, self.forms)
        self.current_form_id = "voucher"
        self._last_preset_purpose = ""
        self._build_ui()

    def _open_edit_category_dialog(self):
        category = self._current_category()
        if category is None:
            messagebox.showinfo("修改分類", "請先在表單項目選單選一個項目分類，再按「修改分類」。",
                                parent=self)
            return
        self._open_category_dialog(existing=category)

    def _custom_var(self, form_id, field):
        key = (form_id, field)
        if key not in self.custom_vars:
            var = tk.StringVar()
            var.trace_add("write", lambda *_: self._refresh())
            self.custom_vars[key] = var
        return self.custom_vars[key]

    def _build_fields(self):
        frame = getattr(self, "fields_frame", None)
        if frame is None:
            return
        for child in frame.winfo_children():
            child.destroy()
        accent, accent_hover = self.accent
        form = self._current_form()
        self.date_widgets = []
        self.subject_box = self.purpose_box = None
        self.amount_hint = None
        if form is not None:
            ctk.CTkLabel(frame, text=f"自訂表單：{form['name']}",
                         font=self._font(11), text_color=("gray40", "gray65")).pack(
                anchor="w", padx=16, pady=(8, 0))
            if not form["fields"]:
                ctk.CTkLabel(frame, text="這個範本沒有 {{欄位名}} 佔位符，產出會是原範本。",
                             font=self._font(11), wraplength=300, justify="left").pack(
                    anchor="w", padx=16, pady=8)
            for field in form["fields"]:
                ctk.CTkLabel(frame, text=field, font=self._font(12, bold=True)).pack(
                    anchor="w", padx=16, pady=(10, 3))
                ctk.CTkEntry(frame, textvariable=self._custom_var(form["id"], field),
                             font=self._font(13), height=36, corner_radius=10).pack(
                    fill="x", padx=16)
            return

        # 使用日期勾選：不勾選時用途說明只帶分類名稱，起迄日期欄位停用
        ctk.CTkCheckBox(frame, text="使用日期（勾選才帶年月／日期區間）",
                        font=self._font(12), variable=self.use_date,
                        command=self._on_use_date_changed,
                        fg_color=accent, hover_color=accent_hover,
                        corner_radius=6).pack(anchor="w", padx=16, pady=(12, 2))
        # 起迄日期欄位：起日與迄日各自年月日，可跨月跨年；
        # 選分類後用途說明依此自動組好（例如 115年12月公保費、115.12.28~116.1.3其他收入納庫）
        ctk.CTkLabel(frame, text="起迄日期（用途說明自動帶入，可跨月跨年）",
                     font=self._font(12, bold=True)).pack(
            anchor="w", padx=16, pady=(10, 3))
        self.date_widgets = []
        for prefix, label in (("start", "起日"), ("end", "迄日")):
            date_row = ctk.CTkFrame(frame, fg_color="transparent")
            date_row.pack(fill="x", padx=16, pady=(0, 4))
            ctk.CTkLabel(date_row, text=label, font=self._font(12, bold=True),
                         width=36).pack(side="left")
            year_entry = ctk.CTkEntry(
                date_row, textvariable=self.date_vars[f"{prefix}_year"], width=58,
                font=self._font(13), height=36, corner_radius=10)
            year_entry.pack(side="left")
            self.date_widgets.append(year_entry)
            ctk.CTkLabel(date_row, text="年", font=self._font(12)).pack(side="left", padx=3)
            month_box = ctk.CTkComboBox(
                date_row, variable=self.date_vars[f"{prefix}_month"], width=72,
                values=[str(m) for m in range(1, 13)],
                font=self._font(13), height=36, corner_radius=10,
                button_color=accent, button_hover_color=accent_hover)
            month_box.pack(side="left")
            self.date_widgets.append(month_box)
            ctk.CTkLabel(date_row, text="月", font=self._font(12)).pack(side="left", padx=3)
            day_entry = ctk.CTkEntry(
                date_row, textvariable=self.date_vars[f"{prefix}_day"], width=48,
                font=self._font(13), height=36, corner_radius=10)
            day_entry.pack(side="left")
            self.date_widgets.append(day_entry)
            ctk.CTkLabel(date_row, text="日", font=self._font(12)).pack(side="left", padx=3)
        self._apply_date_state()

        fields = [
            ("voucher_no", "憑證編號", "例如：1151101-06"),
            ("subject", "預算科目", "可下拉選常用科目，也可直接打字"),
            ("amount", "金額（元）", "例如：323091，可含角分"),
            ("purpose", "用途說明", "選分類後自動組好，也可直接修改"),
            ("voucher_word_no", "傳票號數（支字第__號）", "只填號碼"),
        ]
        for key, label, hint in fields:
            ctk.CTkLabel(frame, text=label, font=self._font(12, bold=True)).pack(
                anchor="w", padx=16, pady=(10, 3))
            if key in ("subject", "purpose"):
                values = self.settings.get(
                    "subjects" if key == "subject" else "purposes", [])
                box = ctk.CTkComboBox(frame, variable=self.vars[key], values=values,
                                      font=self._font(13), height=36, corner_radius=10,
                                      button_color=accent, button_hover_color=accent_hover)
                box.pack(fill="x", padx=16)
                if key == "subject":
                    self.subject_box = box
                else:
                    self.purpose_box = box
            else:
                ctk.CTkEntry(frame, textvariable=self.vars[key], font=self._font(13),
                             height=36, corner_radius=10,
                             placeholder_text=hint).pack(fill="x", padx=16)
            if key == "amount":
                self.amount_hint = ctk.CTkLabel(
                    frame, text="", font=self._font(11), text_color=accent,
                    wraplength=300, justify="left")
                self.amount_hint.pack(anchor="w", padx=16, pady=(3, 0))
        ctk.CTkCheckBox(frame, text="用途說明加註中文大寫金額", font=self._font(12),
                        variable=self.include_chinese, fg_color=accent,
                        hover_color=accent_hover, corner_radius=6).pack(
            anchor="w", padx=16, pady=(16, 10))

    def _open_add_form_dialog(self):
        dialog = ctk.CTkToplevel(self)
        dialog.title("新增表單種類")
        dialog.geometry("440x420")
        dialog.transient(self)
        dialog.grab_set()
        accent, accent_hover = self.accent
        ctk.CTkLabel(dialog, text="新增表單種類", font=self._font(16, bold=True)).pack(
            anchor="w", padx=20, pady=(18, 4))
        ctk.CTkLabel(
            dialog, font=self._font(11), text_color=("gray40", "gray65"),
            justify="left", wraplength=400,
            text="先在 Word 範本裡把要填的位置寫成 {{欄位名}}，例如 {{姓名}}、{{金額}}，"
                 "程式會自動偵測欄位，產出時換成你填的內容。").pack(
            anchor="w", padx=20, pady=(0, 10))

        ctk.CTkLabel(dialog, text="表單名稱", font=self._font(12, bold=True)).pack(
            anchor="w", padx=20, pady=(6, 3))
        name_var = tk.StringVar()
        ctk.CTkEntry(dialog, textvariable=name_var, font=self._font(13), height=36,
                     corner_radius=10, placeholder_text="例如：出納日報表").pack(
            fill="x", padx=20)

        ctk.CTkLabel(dialog, text="Word 範本（.docx）", font=self._font(12, bold=True)).pack(
            anchor="w", padx=20, pady=(12, 3))
        path_var = tk.StringVar()
        row = ctk.CTkFrame(dialog, fg_color="transparent")
        row.pack(fill="x", padx=20)
        ctk.CTkEntry(row, textvariable=path_var, font=self._font(12), height=36,
                     corner_radius=10).pack(side="left", fill="x", expand=True)
        detected = ctk.CTkLabel(dialog, text="", font=self._font(11),
                                text_color=accent, wraplength=400, justify="left")

        def browse():
            path = filedialog.askopenfilename(
                parent=dialog, title="選擇 Word 範本",
                filetypes=[("Word 文件", "*.docx")])
            if not path:
                return
            path_var.set(path)
            if not name_var.get().strip():
                name_var.set(os.path.splitext(os.path.basename(path))[0])
            try:
                fields = doc_generator.extract_placeholders(path)
            except Exception as exc:
                detected.configure(text=f"讀取範本失敗：{exc}")
                return
            detected.configure(
                text=("偵測到欄位：" + "、".join(fields)) if fields else
                "範本裡沒有 {{欄位名}} 佔位符，請先在 Word 裡加上再選一次。")

        ctk.CTkButton(row, text="選擇檔案", font=self._font(12), width=92, height=36,
                      corner_radius=10, fg_color=accent, hover_color=accent_hover,
                      command=browse).pack(side="left", padx=(8, 0))
        detected.pack(anchor="w", padx=20, pady=(8, 0))

        def save():
            name = name_var.get().strip()
            path = path_var.get().strip()
            if not name:
                messagebox.showwarning("未填名稱", "請填表單名稱。", parent=dialog)
                return
            if name in self._form_menu_values():
                messagebox.showwarning("名稱重複", "已經有同名的表單項目，請換一個名稱。", parent=dialog)
                return
            if not os.path.isfile(path):
                messagebox.showwarning("未選範本", "請選擇 Word 範本檔案（.docx）。", parent=dialog)
                return
            try:
                fields = doc_generator.extract_placeholders(path)
            except Exception as exc:
                messagebox.showerror("讀取失敗", f"範本讀取失敗：{exc}", parent=dialog)
                return
            form_id = datetime.now().strftime("%Y%m%d%H%M%S")
            os.makedirs(FORMS_DIR, exist_ok=True)
            template_name = form_id + ".docx"
            shutil.copyfile(path, os.path.join(FORMS_DIR, template_name))
            self.forms.append({"id": form_id, "name": name,
                               "template": template_name, "fields": fields})
            save_forms(self.categories, self.forms)
            dialog.destroy()
            self.current_form_id = "form:" + form_id
            self._build_ui()
            messagebox.showinfo("完成", f"已新增表單「{name}」，欄位：{'、'.join(fields) or '（無）'}",
                                parent=self)

        ctk.CTkButton(dialog, text="新增表單", font=self._font(13, bold=True), height=40,
                      corner_radius=11, fg_color=accent, hover_color=accent_hover,
                      command=save).pack(fill="x", padx=20, pady=(16, 18))

    def _open_category_dialog(self, existing=None):
        dialog = ctk.CTkToplevel(self)
        dialog.title("修改項目分類" if existing else "新增項目分類")
        dialog.geometry("400x380")
        dialog.transient(self)
        dialog.grab_set()
        accent, accent_hover = self.accent
        ctk.CTkLabel(dialog, text="修改項目分類" if existing else "新增項目分類",
                     font=self._font(16, bold=True)).pack(
            anchor="w", padx=20, pady=(18, 4))
        ctk.CTkLabel(dialog, font=self._font(11), text_color=("gray40", "gray65"),
                     wraplength=360, justify="left",
                     text="分類是憑證黏存單的用途項目。用途格式可用 {起年}{起月}{起日}{迄年}{迄月}{迄日}"
                          "（舊 {年}{月} 也可），選分類時依起迄日期自動組好，可跨月跨年；"
                          "例如 {年}年{月}月公保費 → 115年12月公保費。").pack(
            anchor="w", padx=20, pady=(0, 10))
        ctk.CTkLabel(dialog, text="分類名稱", font=self._font(12, bold=True)).pack(
            anchor="w", padx=20, pady=(6, 3))
        name_var = tk.StringVar(value=existing["name"] if existing else "")
        ctk.CTkEntry(dialog, textvariable=name_var, font=self._font(13), height=36,
                     corner_radius=10, placeholder_text="例如：地價稅").pack(
            fill="x", padx=20)
        ctk.CTkLabel(dialog, text="預設用途說明格式", font=self._font(12, bold=True)).pack(
            anchor="w", padx=20, pady=(12, 3))
        purpose_var = tk.StringVar(value=existing.get("purpose", "") if existing else "")
        ctk.CTkEntry(dialog, textvariable=purpose_var, font=self._font(13), height=36,
                     corner_radius=10,
                     placeholder_text="例如：{年}年{月}月地價稅").pack(fill="x", padx=20)

        def save():
            name = name_var.get().strip()
            if not name:
                messagebox.showwarning("未填名稱", "請填分類名稱。", parent=dialog)
                return
            others = [v for v in self._form_menu_values()
                      if not existing or v != existing["name"]]
            if name in others:
                messagebox.showwarning("名稱重複", "已經有同名的表單項目，請換一個名稱。", parent=dialog)
                return
            if existing:
                existing["name"] = name
                existing["purpose"] = purpose_var.get().strip()
            else:
                self.categories.append({"name": name, "purpose": purpose_var.get().strip()})
            save_forms(self.categories, self.forms)
            dialog.destroy()
            self._last_preset_purpose = self.vars["purpose"].get()
            self._on_form_selected(name)
            self._build_ui()

        ctk.CTkButton(dialog, text="儲存分類" if existing else "新增分類",
                      font=self._font(13, bold=True), height=40,
                      corner_radius=11, fg_color=accent, hover_color=accent_hover,
                      command=save).pack(fill="x", padx=20, pady=(18, 18))

    def _delete_current(self):
        form = self._current_form()
        if form is not None:
            if not messagebox.askyesno(
                    "刪除表單", f"確定刪除自訂表單「{form['name']}」？範本檔也會一起刪除。",
                    parent=self):
                return
            self.forms = [f for f in self.forms if f["id"] != form["id"]]
            try:
                os.remove(os.path.join(FORMS_DIR, form["template"]))
            except Exception:
                pass
            self._template_lines.pop(form["id"], None)
        elif self.current_form_id.startswith("cat:"):
            name = self.current_form_id[4:]
            if not messagebox.askyesno(
                    "刪除分類", f"確定刪除項目分類「{name}」？之後可再自行新增。",
                    parent=self):
                return
            self.categories = [c for c in self.categories if c["name"] != name]
        else:
            messagebox.showinfo("不能刪除", "「憑證黏存單（一般）」是內建表單，不能刪除。",
                                parent=self)
            return
        save_forms(self.categories, self.forms)
        self.current_form_id = "voucher"
        self._build_ui()

    def _on_canvas_resize(self, _event):
        if self._resize_job:
            self.after_cancel(self._resize_job)
        self._resize_job = self.after(80, self._draw_preview)

    # ---------- 資料與預覽 ----------
    def _amount(self):
        return doc_generator.parse_amount(self.vars["amount"].get())

    def _refresh(self):
        if not hasattr(self, "canvas"):
            return
        if self._current_form() is not None:
            self._draw_custom_preview()
            return
        amount = self._amount()
        if hasattr(self, "amount_hint"):
            if amount is None:
                self.amount_hint.configure(
                    text="金額未填或超過百萬位上限" if self.vars["amount"].get().strip() else "")
            else:
                self.amount_hint.configure(
                    text=f"中文大寫：{doc_generator.amount_to_chinese(amount)}")
        self._draw_preview()

    def _draw_preview(self):
        if self._current_form() is not None:
            self._draw_custom_preview()
            return
        canvas = getattr(self, "canvas", None)
        if canvas is None or not canvas.winfo_exists():
            return
        width, height = canvas.winfo_width(), canvas.winfo_height()
        if width < 80 or height < 80:
            return
        canvas.delete("all")
        # A4 直式紙張，置中、留邊距，帶淡淡陰影
        paper_w = min(width - 36, (height - 36) / 1.4142)
        paper_h = paper_w * 1.4142
        x0, y0 = (width - paper_w) / 2, (height - paper_h) / 2
        s = paper_w / 794.0  # 以 A4 794px 寬為基準縮放
        canvas.create_rectangle(x0 + 4, y0 + 5, x0 + paper_w + 4, y0 + paper_h + 5,
                                fill="#c9ccd1", outline="")
        canvas.create_rectangle(x0, y0, x0 + paper_w, y0 + paper_h,
                                fill="white", outline="#b6b9bf")

        def F(size, bold=False):
            return (PAPER_FONT, max(7, round(size * s)), "bold" if bold else "normal")

        def text(x, y, value, size=13, bold=False, anchor="center", wrap=None):
            canvas.create_text(x0 + x * s, y0 + y * s, text=value, font=F(size, bold),
                               fill="#111111", anchor=anchor,
                               width=(wrap * s if wrap else 0), justify="center")

        def rect(x, y, w, h, **kw):
            kw.setdefault("outline", "#111111")
            canvas.create_rectangle(x0 + x * s, y0 + y * s,
                                    x0 + (x + w) * s, y0 + (y + h) * s,
                                    width=max(1, s), **kw)

        amount = self._amount()
        cells = doc_generator.amount_cells(amount) if amount is not None else [""] * 9
        purpose = self.vars["purpose"].get()
        if self.include_chinese.get() and amount is not None:
            purpose = (purpose + "\n" if purpose else "") + \
                "金額大寫：" + doc_generator.amount_to_chinese(amount)

        text(397, 58, "南投縣草屯地政事務所收入（支出）憑證黏存單", 21, bold=True)

        # 主表格：憑證編號 / 預算科目 / 金額 9 格 / 用途說明
        tx, ty = 56, 92
        col_w = [92, 112] + [36] * 9 + [154]
        total_w = sum(col_w)  # 682
        xs = [tx]
        for w in col_w:
            xs.append(xs[-1] + w)
        header_h, unit_h, value_h = 36, 24, 52
        rect(tx, ty, total_w, header_h + unit_h + value_h)
        for x in xs[1:-1]:
            canvas.create_line(x0 + x * s, y0 + ty * s,
                               x0 + x * s, y0 + (ty + header_h + unit_h + value_h) * s,
                               fill="#111111", width=max(1, s))
        # 標題列：金額跨 9 格
        text((xs[0] + xs[1]) / 2, ty + (header_h + unit_h) / 2, "憑證編號", 13)
        text((xs[1] + xs[2]) / 2, ty + (header_h + unit_h) / 2, "預算科目", 13)
        text((xs[2] + xs[11]) / 2, ty + header_h / 2, "金　　　　額", 14)
        text((xs[11] + xs[12]) / 2, ty + (header_h + unit_h) / 2, "用途說明", 13)
        canvas.create_line(x0 + xs[2] * s, y0 + (ty + header_h) * s,
                           x0 + xs[11] * s, y0 + (ty + header_h) * s,
                           fill="#111111", width=max(1, s))
        for i, unit in enumerate(doc_generator.AMOUNT_UNITS):
            text((xs[2 + i] + xs[3 + i]) / 2, ty + header_h + unit_h / 2, unit, 11)
        canvas.create_line(x0 + tx * s, y0 + (ty + header_h + unit_h) * s,
                           x0 + (tx + total_w) * s, y0 + (ty + header_h + unit_h) * s,
                           fill="#111111", width=max(1, s))
        vy = ty + header_h + unit_h + value_h / 2
        text((xs[0] + xs[1]) / 2, vy, self.vars["voucher_no"].get(), 13, wrap=86)
        text((xs[1] + xs[2]) / 2, vy, self.vars["subject"].get(), 13, wrap=106)
        for i, cell in enumerate(cells):
            text((xs[2 + i] + xs[3 + i]) / 2, vy, cell, 16)
        text((xs[11] + xs[12]) / 2, vy, purpose, 12, wrap=146)

        no = self.vars["voucher_word_no"].get().strip()
        text(tx + total_w, ty + header_h + unit_h + value_h + 24,
             f"傳票號數：支字    {no}    號" if no else "傳票號數：支字　　　　　號",
             13, anchor="e")

        # 簽章欄六格
        sy = ty + header_h + unit_h + value_h + 48
        sign_w = total_w / 6
        rect(tx, sy, total_w, 34 + 58)
        for i, label in enumerate(SIGN_LABELS):
            cx = tx + sign_w * i
            if i:
                canvas.create_line(x0 + cx * s, y0 + sy * s,
                                   x0 + cx * s, y0 + (sy + 92) * s,
                                   fill="#111111", width=max(1, s))
            text(cx + sign_w / 2, sy + 17, label, 12)
        canvas.create_line(x0 + tx * s, y0 + (sy + 34) * s,
                           x0 + (tx + total_w) * s, y0 + (sy + 34) * s,
                           fill="#111111", width=max(1, s))

        # 憑證黏貼處
        py = sy + 92 + 26
        text(397, py, "…………憑…………………證……………………黏…………………貼…………………處…………", 13)
        rect(tx, py + 22, total_w, 430, dash=(5, 4), outline="#9aa0a6")

        # 注意事項
        ny = py + 22 + 430 + 30
        text(tx, ny, "提高工作效率注意憑證內容具備事項：", 12, anchor="w")
        col_x = [tx, tx + total_w / 2 + 8]
        for i, note in enumerate(NOTES):
            col, row = divmod(i, 9)
            text(col_x[col], ny + 24 + row * 21, note, 10.5, anchor="w",
                 wrap=total_w / 2 - 16)

    # ---------- 產出 ----------

    def _draw_custom_preview(self):
        """自訂表單預覽：白紙上呈現範本文字，{{欄位}} 即時換成填寫內容。"""
        canvas = getattr(self, "canvas", None)
        form = self._current_form()
        if canvas is None or form is None or not canvas.winfo_exists():
            return
        width, height = canvas.winfo_width(), canvas.winfo_height()
        if width < 80 or height < 80:
            return
        canvas.delete("all")
        paper_w = min(width - 36, (height - 36) / 1.4142)
        paper_h = paper_w * 1.4142
        x0, y0 = (width - paper_w) / 2, (height - paper_h) / 2
        s = paper_w / 794.0
        canvas.create_rectangle(x0 + 4, y0 + 5, x0 + paper_w + 4, y0 + paper_h + 5,
                                fill="#c9ccd1", outline="")
        canvas.create_rectangle(x0, y0, x0 + paper_w, y0 + paper_h,
                                fill="white", outline="#b6b9bf")
        if form["id"] not in self._template_lines:
            self._template_lines[form["id"]] = doc_generator.extract_text_lines(
                os.path.join(FORMS_DIR, form["template"]))
        values = {f: self._custom_var(form["id"], f).get() for f in form["fields"]}
        lines = []
        for line in self._template_lines[form["id"]]:
            lines.append(re.sub(r"\{\{\s*([^{}]+?)\s*\}\}",
                                lambda m: values.get(m.group(1).strip(), "＿＿＿＿"),
                                line))
        if not lines:
            lines = [form["name"], "", "（範本沒有文字內容）"]
        y = 64
        for i, line in enumerate(lines[:42]):
            size = 20 if i == 0 else 13
            canvas.create_text(x0 + 56 * s, y0 + y * s, text=line,
                               font=(PAPER_FONT, max(7, round(size * s)),
                                     "bold" if i == 0 else "normal"),
                               fill="#111111", anchor="nw", width=682 * s)
            y += 34 if i == 0 else 26
            if y > 1060:
                break

    def _clear(self):
        form = self._current_form()
        if form is not None:
            for field in form["fields"]:
                self._custom_var(form["id"], field).set("")
            return
        for var in self.vars.values():
            var.set("")
        today = date.today()
        for prefix in ("start", "end"):
            self.date_vars[f"{prefix}_year"].set(str(today.year - 1911))
            self.date_vars[f"{prefix}_month"].set(str(today.month))
            self.date_vars[f"{prefix}_day"].set(str(today.day))
        self.include_chinese.set(False)
        self._last_preset_purpose = ""
        category = self._current_category()
        if category is not None:
            preset = self._render_category_purpose(category)
            self.vars["purpose"].set(preset)
            self._last_preset_purpose = preset

    def _remember(self, key, value):
        value = value.strip()
        if not value:
            return
        items = self.settings.setdefault(key, [])
        if value in items:
            items.remove(value)
        items.insert(0, value)
        del items[30:]


    def _finish_generate(self, path):
        """產出成功後：依勾選自動開啟 Word 檔；開啟失敗只提示，不算產出失敗。"""
        message = f"已產出：\n{path}"
        if self.open_after_generate.get():
            try:
                open_with_default_app(path)
            except Exception as exc:
                message += (f"\n\n無法自動開啟檔案（{exc}），"
                            "請到 output 資料夾手動開啟。")
        messagebox.showinfo("完成", message, parent=self)

    def _generate_custom(self, form):
        values = {f: self._custom_var(form["id"], f).get().strip()
                  for f in form["fields"]}
        stamp = date.today().strftime("%Y%m%d")
        safe_name = re.sub(r'[\\/:*?"<>|]', "_", form["name"])
        path = os.path.join(OUTPUT_DIR, f"{safe_name}_{stamp}.docx")
        template_path = os.path.join(FORMS_DIR, form["template"])
        try:
            doc_generator.generate_custom(template_path, values, path)
        except PermissionError:
            alt = f"{safe_name}_{stamp}_{datetime.now():%H%M%S}.docx"
            path = os.path.join(OUTPUT_DIR, alt)
            try:
                doc_generator.generate_custom(template_path, values, path)
            except Exception as exc:
                messagebox.showerror("產出失敗", f"Word 產出失敗：{exc}", parent=self)
                return
        except Exception as exc:
            messagebox.showerror("產出失敗", f"Word 產出失敗：{exc}", parent=self)
            return
        self._finish_generate(path)

    def _generate(self):
        form = self._current_form()
        if form is not None:
            self._generate_custom(form)
            return
        amount = self._amount()
        if amount is None:
            messagebox.showwarning("金額有誤", "請填正確金額（0 以上、百萬位以內，可含角分）。", parent=self)
            return
        data = {
            "voucher_no": self.vars["voucher_no"].get().strip(),
            "subject": self.vars["subject"].get().strip(),
            "amount": amount,
            "purpose": self.vars["purpose"].get().strip(),
            "voucher_word_no": self.vars["voucher_word_no"].get().strip(),
            "include_chinese": self.include_chinese.get(),
        }
        stamp = date.today().strftime("%Y%m%d")
        safe_no = re.sub(r'[\\/:*?"<>|]', "_", data["voucher_no"]) or "未編號"
        path = os.path.join(OUTPUT_DIR, f"憑證黏存單_{stamp}_{safe_no}.docx")
        try:
            doc_generator.generate(data, path)
        except PermissionError:
            alt = f"憑證黏存單_{stamp}_{safe_no}_{datetime.now():%H%M%S}.docx"
            path = os.path.join(OUTPUT_DIR, alt)
            try:
                doc_generator.generate(data, path)
            except PermissionError:
                messagebox.showerror(
                    "產出失敗",
                    "無法寫入 output 資料夾。\n"
                    "請確認：1) 程式資料夾不是唯讀（不要放在壓縮檔或系統資料夾裡執行）"
                    "2) 同名 Word 檔沒有正被開啟。\n"
                    f"目標路徑：{path}",
                    parent=self,
                )
                return
            except Exception as exc:
                messagebox.showerror("產出失敗", f"Word 產出失敗：{exc}", parent=self)
                return
        except Exception as exc:
            messagebox.showerror("產出失敗", f"Word 產出失敗：{exc}", parent=self)
            return
        self._remember("subjects", data["subject"])
        self._remember("purposes", data["purpose"])
        save_settings(self.settings)
        if self.subject_box is not None:
            self.subject_box.configure(values=self.settings.get("subjects", []))
        if self.purpose_box is not None:
            self.purpose_box.configure(values=self.settings.get("purposes", []))
        self._finish_generate(path)


if __name__ == "__main__":
    App().mainloop()
