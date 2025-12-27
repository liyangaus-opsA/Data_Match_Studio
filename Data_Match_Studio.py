"""
Data Match Studio
"""

import tkinter as tk
from tkinter import messagebox, filedialog
import xlwings as xw
import webbrowser
import keyboard
import time
import threading
import queue
import os
import sys
import urllib.parse
from difflib import SequenceMatcher
import ctypes
from ctypes import windll

# --- Configuration & Constants ---

THEME = {
    "bg_window": "#F0F4F9",
    "bg_content": "#FFFFFF",
    "primary": "#0B57D0",
    "text_main": "#1F1F1F",
    "text_common": "#5F6368",
    "text_candidate": "#757575",
    "border": "#E0E3E7",
    "accent_red": "#B3261E",
    "accent_green": "#146C2E",
    "accent_yellow": "#FFD79D",
    "paused_bg": "#FFF3E0",
    "diff_p": "#137333",
    "diff_o": "#C5221F",
    "title_bar": "#E3E3E3",
    "hover_close": "#E81123",
    "hover_btn": "#D1D1D1"
}

APP_ID = 'opensource.datamatch.studio.v1.0'

# --- Helper Functions ---

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# --- UI Components ---

class StyledButton(tk.Button):
    """ Custom Flat Button with Hover Effects """
    def __init__(self, master, **kwargs):
        bg = kwargs.pop('bg', "#D3E3FD")
        fg = kwargs.pop('fg', "#041E49")
        active_bg = kwargs.pop('activebackground', "#C2D7FC")
        super().__init__(master, **kwargs)
        self.configure(bg=bg, fg=fg, relief="flat", bd=0, font=("Segoe UI", 9, "bold"),
                       activebackground=active_bg, activeforeground=fg, cursor="hand2", padx=12, pady=5)
        self.bind("<Enter>", lambda e: self.config(bg=active_bg))
        self.bind("<Leave>", lambda e: self.config(bg=bg))

class TitleBarButton(tk.Button):
    """ Minimalist Window Control Button (Close/Min/Max) """
    def __init__(self, master, text, command, hover_color=THEME["hover_btn"], normal_fg="#1F1F1F", **kwargs):
        super().__init__(master, text=text, command=command, relief="flat", bd=0,
                         bg=THEME["bg_window"], fg=normal_fg, font=("Segoe UI", 10),
                         activebackground=hover_color, cursor="hand2", width=4, **kwargs)
        self.hover_color = hover_color
        self.bg_color = THEME["bg_window"]
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)

    def on_enter(self, e):
        self.config(bg=self.hover_color)
        if self.hover_color == THEME["hover_close"]: self.config(fg="white")

    def on_leave(self, e):
        self.config(bg=self.bg_color, fg=self["fg"] if self.hover_color != THEME["hover_close"] else "#1F1F1F")

# --- Main Application ---

class DataMatchApp:
    def __init__(self, root):
        self.root = root
        
        # 1. System Integration
        self._setup_appid()
        
        # 2. Window Configuration
        self.root.title("Data Match Studio")
        self.root.geometry("700x900")
        self.root.configure(bg=THEME["bg_window"])
        
        self.icon_path = resource_path("icon.ico")
        self._setup_icon()
        
        # 3. Frameless Window Setup
        self.root.overrideredirect(True)
        self.is_minimized = False
        
        # Event bindings for window management
        self.root.bind("<Map>", self._on_window_map)
        self.root.after(10, self._force_taskbar_style)
        
        # 4. App State
        self.wb = None
        self.sheet = None
        self.current_row = 2
        self.tabs_opened = 0
        self.is_processing = False
        self.excel_file_path = None
        
        self.is_paused = False
        self.manual_pause = False
        self.is_topmost = False
        self.is_maximized = False
        
        self.actions_since_save = 0
        self.auto_save_interval = 500
        self.search_engine = "google"
        
        self.msg_queue = queue.Queue()
        
        # Default Column Mapping
        self.col_panjiva_name = 'A'
        self.col_orbis_name = 'G'
        self.col_panjiva_city = 'D'
        self.col_orbis_city = 'I'
        self.col_result_same = 'L'

        self._init_ui()
        self._start_threads()

    def _init_ui(self):
        """ Initialize all UI widgets """
        # Custom Title Bar
        self.title_bar = tk.Frame(self.root, bg=THEME["bg_window"], relief="flat", height=35)
        self.title_bar.pack(fill="x", side="top")
        self.title_bar.pack_propagate(False)
        self.title_bar.bind("<ButtonPress-1>", self._start_move)
        self.title_bar.bind("<B1-Motion>", self._do_move)
        self.title_bar.bind("<Double-Button-1>", lambda e: self._toggle_maximize())

        tk.Label(self.title_bar, text=" Data Match Studio", bg=THEME["bg_window"], fg=THEME["text_main"], font=("Segoe UI", 10, "bold")).pack(side="left", padx=10)

        # Window Controls
        TitleBarButton(self.title_bar, text="✕", command=self._close_app, hover_color=THEME["hover_close"]).pack(side="right")
        TitleBarButton(self.title_bar, text="□", command=self._toggle_maximize).pack(side="right")
        TitleBarButton(self.title_bar, text="─", command=self._minimize_app).pack(side="right")
        self.btn_pin = TitleBarButton(self.title_bar, text="📌", command=self._toggle_topmost, normal_fg="#999999")
        self.btn_pin.pack(side="right")

        # Top Toolbar
        self.frame_top = tk.Frame(self.root, bg=THEME["bg_window"], pady=8)
        self.frame_top.pack(fill="x", padx=15)
        StyledButton(self.frame_top, text="📂 加载文件", command=self.select_file_workflow).pack(side="left")
        self.btn_engine = StyledButton(self.frame_top, text="🔍 Google", command=self._cycle_search_engine, bg="#FFFFFF", fg=THEME["text_main"], activebackground="#F2F2F2")
        self.btn_engine.pack(side="left", padx=10)
        StyledButton(self.frame_top, text="⚙️ 列号", command=self.open_settings_window, bg="#FFFFFF", fg=THEME["text_main"], activebackground="#F2F2F2").pack(side="right")

        # Control Panel
        self.frame_control = tk.Frame(self.root, bg=THEME["bg_window"], pady=5)
        self.frame_control.pack(fill="x", padx=15)
        ctrl_inner = tk.Frame(self.frame_control, bg=THEME["bg_window"])
        ctrl_inner.pack(anchor="center")
        
        tk.Label(ctrl_inner, text="Row:", bg=THEME["bg_window"], font=("Segoe UI", 11, "bold")).pack(side="left")
        self.entry_row = tk.Entry(ctrl_inner, width=6, font=("Segoe UI", 11), relief="solid", bd=1, justify="center")
        self.entry_row.insert(0, "2")
        self.entry_row.pack(side="left", padx=5)
        StyledButton(ctrl_inner, text="Go", command=self._manual_jump_row, bg="#FFFFFF", fg="black", activebackground="#F0F0F0").pack(side="left", padx=5)
        self.btn_pause = StyledButton(ctrl_inner, text="⏸️ (6)", command=self._toggle_manual_pause, bg=THEME["accent_yellow"], fg="#5C4000", activebackground="#FFE0B2")
        self.btn_pause.pack(side="left", padx=15)

        self.lbl_warning = tk.Label(self.root, text="", bg=THEME["bg_window"], fg=THEME["accent_red"], font=("Segoe UI", 10, "bold"))
        self.lbl_warning.pack(pady=(5, 0))

        # Main Data Card
        self.card_frame = tk.Frame(self.root, bg=THEME["bg_content"], highlightbackground=THEME["border"], highlightthickness=1)
        self.card_frame.pack(fill="both", expand=True, padx=20, pady=10)
        self.card_frame.columnconfigure(1, weight=1)

        tk.Label(self.card_frame, text="Panjiva vs Orbis", font=("Segoe UI", 9, "bold"), fg="#444746", bg=THEME["bg_content"]).grid(row=0, column=0, columnspan=2, sticky="w", padx=15, pady=(10,0))
        
        header_right = tk.Frame(self.card_frame, bg=THEME["bg_content"])
        header_right.grid(row=0, column=2, sticky="e", padx=15, pady=(10,0))
        self.btn_copy = tk.Button(header_right, text="📋", font=("Segoe UI", 10), bg=THEME["bg_content"], bd=0, cursor="hand2", command=self._copy_current_match)
        self.btn_copy.pack(side="left", padx=(0, 10))
        self._create_tooltip(self.btn_copy, "复制当前两个公司名 (快捷键: 7)")
        
        self.lbl_similarity = tk.Label(header_right, text="Sim: -", font=("Segoe UI", 16, "bold"), bg=THEME["bg_content"], fg="#999")
        self.lbl_similarity.pack(side="left")

        # Diff View
        self.frame_diff = tk.Frame(self.card_frame, bg=THEME["bg_content"])
        self.frame_diff.grid(row=1, column=0, columnspan=3, sticky="nsew", padx=15, pady=(5, 0))
        self.txt_panjiva = self._create_readonly_text(self.frame_diff, 2)
        self.txt_panjiva.pack(fill="x", pady=0)
        self.txt_orbis = self._create_readonly_text(self.frame_diff, 2)
        self.txt_orbis.pack(fill="x", pady=(1, 0))

        # Candidate Preview
        self.frame_preview = tk.Frame(self.card_frame, bg=THEME["bg_content"])
        self.frame_preview.grid(row=2, column=0, columnspan=3, sticky="nsew", padx=15, pady=(0, 15))

        # Details
        self.frame_details = tk.Frame(self.root, bg="#E8EAED", pady=8, padx=10)
        self.frame_details.pack(fill="x", padx=20, pady=(0, 15))
        self.lbl_title_p_city = tk.Label(self.frame_details, text="P-City:", bg="#E8EAED", fg=THEME["text_common"], font=("Segoe UI", 9))
        self.lbl_title_p_city.grid(row=0, column=0, sticky="e", padx=5)
        self.lbl_p_city = tk.Label(self.frame_details, text="-", font=("Segoe UI", 10, "bold"), bg="#E8EAED", fg=THEME["text_main"], justify="left")
        self.lbl_p_city.grid(row=0, column=1, sticky="w")
        self.lbl_title_o_city = tk.Label(self.frame_details, text="O-City:", bg="#E8EAED", fg=THEME["text_common"], font=("Segoe UI", 9))
        self.lbl_title_o_city.grid(row=1, column=0, sticky="e", padx=5)
        self.lbl_o_city = tk.Label(self.frame_details, text="-", font=("Segoe UI", 10, "bold"), bg="#E8EAED", fg=THEME["text_main"], justify="left")
        self.lbl_o_city.grid(row=1, column=1, sticky="w")

        # Footer
        self.lbl_feedback = tk.Label(self.root, text="系统就绪，请加载文件...", font=("Segoe UI", 10, "bold"), bg=THEME["bg_window"], fg=THEME["primary"])
        self.lbl_feedback.pack(side="bottom", pady=(0, 5))
        tk.Label(self.root, text="紧急停止: [Ctrl+Alt+K]", bg=THEME["bg_window"], fg=THEME["accent_red"], font=("Segoe UI", 8)).pack(side="bottom", fill="x")
        self._create_legend_panel()

        # Focus Events
        self.root.bind("<FocusOut>", self._on_focus_out)
        self.root.bind("<FocusIn>", self._on_focus_in)

    def _start_threads(self):
        """ Start background threads for keyboard and queue processing """
        threading.Thread(target=self._start_keyboard_listener, daemon=True).start()
        self.root.after(200, self.select_file_workflow)
        self._check_queue_loop()

    # --- Windows Integration Logic ---

    def _setup_appid(self):
        """ Explicitly set AppUserModelID to ensure separate taskbar icon """
        if sys.platform.startswith('win'):
            try:
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
            except Exception: pass

    def _setup_icon(self):
        """ Load .ico file if available """
        if os.path.exists(self.icon_path):
            try:
                self.root.iconbitmap(self.icon_path)
            except Exception: pass

    def _force_taskbar_style(self):
        """ Force the frameless window to appear in the Taskbar using Win32 API """
        if not sys.platform.startswith('win'): return
        try:
            hwnd = windll.user32.GetParent(self.root.winfo_id())
            # GWL_EXSTYLE = -20
            style = windll.user32.GetWindowLongW(hwnd, -20)
            # Remove WS_EX_TOOLWINDOW (0x80), Add WS_EX_APPWINDOW (0x40000)
            style = style & ~0x00000080 | 0x00040000
            windll.user32.SetWindowLongW(hwnd, -20, style)
            # Re-draw to apply
            self.root.wm_withdraw()
            self.root.after(10, self.root.wm_deiconify)
        except Exception: pass

    # --- Window Management Logic ---

    def _minimize_app(self):
        """ Minimize logic: Restore border momentarily to allow standard Windows minimizing """
        self.is_minimized = True
        self.root.overrideredirect(False)
        self.root.iconify()

    def _on_window_map(self, event):
        """ Restore logic: When un-minimized, re-enable frameless mode and force taskbar icon """
        if event.widget == self.root and self.is_minimized:
            if self.root.state() == 'normal':
                self.root.overrideredirect(True)
                self.is_minimized = False
                self.root.after(50, self._force_taskbar_style)

    def _start_move(self, event):
        self.x = event.x
        self.y = event.y

    def _do_move(self, event):
        deltax = event.x - self.x
        deltay = event.y - self.y
        x = self.root.winfo_x() + deltax
        y = self.root.winfo_y() + deltay
        self.root.geometry(f"+{x}+{y}")

    def _close_app(self):
        os._exit(0)

    def _toggle_maximize(self):
        if not self.is_maximized:
            self.prev_geom = self.root.geometry()
            width = self.root.winfo_screenwidth()
            height = self.root.winfo_screenheight()
            self.root.geometry(f"{width}x{height}+0+0")
            self.is_maximized = True
        else:
            self.root.geometry(self.prev_geom)
            self.is_maximized = False

    def _toggle_topmost(self):
        self.is_topmost = not self.is_topmost
        self.root.attributes('-topmost', self.is_topmost)
        color = THEME["primary"] if self.is_topmost else "#999999"
        self.btn_pin.config(fg=color)

    # --- UI Helpers ---

    def _create_readonly_text(self, parent, height):
        t = tk.Text(parent, height=height, width=50, bd=0, bg=THEME["bg_content"], font=("Segoe UI", 12))
        t.tag_config("common", foreground=THEME["text_common"])
        t.tag_config("diff_p", foreground=THEME["diff_p"], font=("Segoe UI", 12, "bold"))
        t.tag_config("diff_o", foreground=THEME["diff_o"], font=("Segoe UI", 12, "bold"))
        t.configure(state="disabled", highlightthickness=0)
        return t

    def _create_tooltip(self, widget, text):
        widget.bind("<Enter>", lambda e: self.lbl_feedback.config(text=text, fg=THEME["text_common"]))
        widget.bind("<Leave>", lambda e: self.lbl_feedback.config(text="业务进行中..." if not self.is_paused else "已暂停", fg=THEME["primary"]))

    def _create_legend_panel(self):
        frame_legend = tk.LabelFrame(self.root, text=" 操作图例 ", font=("Segoe UI", 8), bg=THEME["bg_window"], padx=5, pady=2)
        frame_legend.pack(side="bottom", fill="x", padx=20, pady=5)
        legends = [("0", "不是", "#d93025"), ("1", "是", "#188038"), ("2", "不知", "#5f6368"),
                   ("3", "子母", "#f29900"), ("4", "同母", "#1967d2"), ("5", "分别搜", "#9334e6"), ("6", "暂停", "#000000"), ("7", "复制", "#0B57D0")]
        for i, (key, desc, color) in enumerate(legends):
            row, col = (0, i) if i < 4 else (1, i-4)
            item = tk.Frame(frame_legend, bg=THEME["bg_window"])
            item.grid(row=row, column=col, padx=4, pady=2, sticky="w")
            tk.Label(item, text=f" {key} ", bg=color, fg="white", font=("Segoe UI", 8, "bold"), width=3).pack(side="left")
            tk.Label(item, text=desc, bg=THEME["bg_window"], fg=THEME["text_main"], font=("Segoe UI", 8)).pack(side="left", padx=2)

    def _update_pause_ui(self):
        bg = THEME["paused_bg"] if self.is_paused else THEME["bg_window"]
        msg = "⛔ 已暂停 (按6继续)" if (self.is_paused and self.manual_pause) else ("🔒 失去焦点自动暂停" if self.is_paused else "业务进行中...")
        self.root.configure(bg=bg)
        self.frame_control.configure(bg=bg)
        self.title_bar.configure(bg=bg)
        self.lbl_feedback.config(text=msg, fg=THEME["accent_red"] if self.is_paused else THEME["primary"], bg=bg)

    def _cycle_search_engine(self):
        engines = ["google", "bing", "baidu"]
        next_idx = (engines.index(self.search_engine) + 1) % len(engines)
        self.search_engine = engines[next_idx]
        self.btn_engine.config(text=f"🔍 {self.search_engine.capitalize()}")

    # --- Business Logic ---

    def _copy_current_match(self):
        try:
            p = self.txt_panjiva.get("1.0", "end-1c")
            o = self.txt_orbis.get("1.0", "end-1c")
            clip_text = f"{p}\t{o}"
            self.root.clipboard_clear()
            self.root.clipboard_append(clip_text)
            self.lbl_feedback.config(text="✅ 已复制到剪贴板", fg=THEME["accent_green"])
        except Exception: pass

    def _check_auto_save(self):
        self.actions_since_save += 1
        if self.actions_since_save >= self.auto_save_interval:
            try:
                self.wb.save()
                self.actions_since_save = 0
                self.lbl_feedback.config(text="💾 触发自动保存", fg=THEME["primary"])
            except Exception as e:
                self.lbl_feedback.config(text=f"⚠️ 自动保存失败: {e}", fg=THEME["accent_red"])

    def _render_diff_view(self, str_p, str_o):
        self.txt_panjiva.configure(state="normal")
        self.txt_orbis.configure(state="normal")
        self.txt_panjiva.delete("1.0", "end")
        self.txt_orbis.delete("1.0", "end")
        
        s_p = str(str_p).strip().upper() if str_p else ""
        s_o = str(str_o).strip().upper() if str_o else ""
        
        matcher = SequenceMatcher(None, s_p, s_o)
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            seg_p, seg_o = s_p[i1:i2], s_o[j1:j2]
            if tag == 'equal':
                self.txt_panjiva.insert("end", seg_p, "common")
                self.txt_orbis.insert("end", seg_o, "common")
            elif tag == 'replace':
                self.txt_panjiva.insert("end", seg_p, "diff_p")
                self.txt_orbis.insert("end", seg_o, "diff_o")
            elif tag == 'delete': self.txt_panjiva.insert("end", seg_p, "diff_p")
            elif tag == 'insert': self.txt_orbis.insert("end", seg_o, "diff_o")

        self.txt_panjiva.configure(state="disabled")
        self.txt_orbis.configure(state="disabled")

        ratio = matcher.ratio()
        percent = int(ratio * 100)
        color = THEME["accent_green"] if percent >= 85 else (THEME["accent_red"] if percent <= 40 else "#E37400")
        self.lbl_similarity.config(text=f"{percent}%", fg=color)
        return percent

    def _render_candidate_widget(self, parent, base_p, candidate_o):
        t = tk.Text(parent, height=1, width=60, bd=0, bg=THEME["bg_content"], font=("Segoe UI", 10), cursor="arrow")
        t.tag_config("common", foreground=THEME["text_candidate"])
        t.tag_config("diff", foreground=THEME["diff_o"], font=("Segoe UI", 10, "bold"))
        
        s_p, s_o = str(base_p).strip().upper(), str(candidate_o).strip().upper()
        matcher = SequenceMatcher(None, s_p, s_o)
        t.insert("end", "↓ ", "common")
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == 'equal': t.insert("end", s_o[j1:j2], "common")
            elif tag in ['replace', 'insert']: t.insert("end", s_o[j1:j2], "diff")

        t.configure(state="disabled", highlightthickness=0)
        t.pack(fill="x", pady=0, anchor="w")

    # --- Excel Interactions ---

    def _safe_excel_read_chunk(self, row_start, row_end):
        try:
            p_vals = self.sheet.range(f'{self.col_panjiva_name}{row_start}:{self.col_panjiva_name}{row_end}').value
            o_vals = self.sheet.range(f'{self.col_orbis_name}{row_start}:{self.col_orbis_name}{row_end}').value
            p_list = [p_vals] if not isinstance(p_vals, list) else p_vals
            o_list = [o_vals] if not isinstance(o_vals, list) else o_vals
            return p_list, o_list
        except Exception: return [], []

    def _safe_excel_read_single(self, range_addr):
        try: return self.sheet.range(range_addr).value
        except Exception: return None

    def _safe_excel_write(self, range_addr, value):
        for _ in range(3):
            try:
                self.sheet.range(range_addr).value = value
                self._check_auto_save()
                return True
            except Exception: time.sleep(0.3)
        messagebox.showwarning("超时", "Excel 忙碌")
        return False

    def load_row_data(self):
        try:
            self.tabs_opened = 0
            p_vals, o_vals = self._safe_excel_read_chunk(self.current_row, self.current_row + 100)
            
            current_p = str(p_vals[0]).strip() if p_vals and p_vals[0] else ""
            current_o = str(o_vals[0]).strip() if o_vals and o_vals[0] else ""
            
            val_pc = self._safe_excel_read_single(f'{self.col_panjiva_city}{self.current_row}')
            val_oc = self._safe_excel_read_single(f'{self.col_orbis_city}{self.current_row}')
            exist = self._safe_excel_read_single(f'{self.col_result_same}{self.current_row}')
            
            self.entry_row.delete(0, tk.END); self.entry_row.insert(0, str(self.current_row))
            self.lbl_warning.config(text=f"⚠️ Row {self.current_row} 已有结果: {exist}" if exist is not None else "")
            
            sim_percent = self._render_diff_view(current_p, current_o)
            self.lbl_p_city.config(text=str(val_pc) if val_pc else "")
            self.lbl_o_city.config(text=str(val_oc) if val_oc else "")
            self.lbl_feedback.config(text=f"已加载 Row {self.current_row} (Sim: {sim_percent}%)", fg=THEME["primary"])

            for widget in self.frame_preview.winfo_children(): widget.destroy()
            
            for i in range(1, min(len(p_vals), len(o_vals))):
                np, no = str(p_vals[i]).strip() if p_vals[i] else "", str(o_vals[i]).strip() if o_vals[i] else ""
                if np == current_p:
                    if no: self._render_candidate_widget(self.frame_preview, current_p, no)
                else: break 
        except Exception as e:
            self.lbl_warning.config(text=f"读取错误: {e}")

    def select_file_workflow(self):
        self.lbl_feedback.config(text="请选择 Excel 文件...", fg=THEME["primary"])
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")])
        if file_path:
            self.excel_file_path = file_path
            if self._connect_excel():
                self._auto_match_columns()
                self.open_settings_window(True)
        else: self.lbl_feedback.config(text="未选择文件", fg=THEME["text_common"])

    def _connect_excel(self):
        try:
            self.wb = xw.Book(self.excel_file_path)
            self.sheet = self.wb.sheets.active 
            filename = os.path.basename(self.excel_file_path)
            self.lbl_feedback.config(text=f"已连接: {filename}", fg=THEME["accent_green"])
            return True
        except Exception as e:
            messagebox.showerror("错误", f"{e}")
            return False

    def _auto_match_columns(self):
        try:
            headers = self.sheet.range("A1").expand("right").value
            if not headers: return
            targets = {'panjiva_shpname': 'col_panjiva_name', 'orbis_name_internat': 'col_orbis_name',
                       'panjiva_city_clean': 'col_panjiva_city', 'orbis_city_clean': 'col_orbis_city', 'same': 'col_result_same'}
            for idx, header in enumerate(headers):
                h = str(header).strip().lower()
                if header and h in targets:
                    setattr(self, targets[h], self.sheet.range((1, idx+1)).get_address(False, False).replace("1", ""))
        except Exception: pass

    def open_settings_window(self, is_startup=False):
        win = tk.Toplevel(self.root)
        win.title("列号配置"); win.geometry("380x480"); win.grab_set()
        tk.Label(win, text="请确认 Excel 列号", font=("Segoe UI", 12, "bold")).pack(pady=15)
        f = tk.Frame(win); f.pack()
        
        def entry(lbl, val, r):
            tk.Label(f, text=lbl).grid(row=r, column=0, sticky="e", pady=8)
            e = tk.Entry(f, width=8); e.insert(0, val); e.grid(row=r, column=1, pady=8)
            return e
        
        vals = [entry(k, getattr(self, v), i) for i, (k, v) in enumerate([
            ("panjiva_shpName:", "col_panjiva_name"), ("orbis_NAME_INTERNAT:", "col_orbis_name"),
            ("panjiva_city:", "col_panjiva_city"), ("orbis_city:", "col_orbis_city"), ("结果列 (same):", "col_result_same")
        ], 1)]

        def save():
            attrs = ["col_panjiva_name", "col_orbis_name", "col_panjiva_city", "col_orbis_city", "col_result_same"]
            for i, attr in enumerate(attrs): setattr(self, attr, vals[i].get().upper())
            win.destroy()
            if is_startup: self._auto_detect_start_row()
            else: self.load_row_data()
        StyledButton(win, text="确认 (Enter)", command=save, bg=THEME["primary"], fg="white").pack(pady=20)
        win.bind('<Return>', lambda e: save())

    def _auto_detect_start_row(self):
        try:
            last = self.sheet.range(f'{self.col_result_same}{self.sheet.cells.last_cell.row}').end('up').row
            self.current_row = max(2, last + 1)
            self.load_row_data()
        except Exception: 
            self.current_row = 2; self.load_row_data()

    # --- Actions ---

    def _logic_write_next(self, key):
        if self.is_processing: return
        self.is_processing = True
        try:
            if self._safe_excel_write(f'{self.col_result_same}{self.current_row}', int(key)):
                if self.tabs_opened:
                    time.sleep(0.1)
                    [keyboard.send('ctrl+w') or time.sleep(0.1) for _ in range(self.tabs_opened)]
                self.lbl_feedback.config(text=f"✅ 已写入: [{key}]", fg=THEME["accent_green"])
                self.current_row += 1
                self.load_row_data()
        except Exception as e: messagebox.showerror("Err", str(e))
        finally: self.is_processing = False

    def _logic_undo(self):
        if self.current_row > 2:
            self.current_row -= 1
            if self._safe_excel_write(f'{self.col_result_same}{self.current_row}', None):
                self.lbl_feedback.config(text="↩️ 已撤回", fg=THEME["accent_red"])
                self.load_row_data()

    def _logic_expand_search(self):
        self.is_processing = True
        try:
            vp = self._safe_excel_read_single(f'{self.col_panjiva_name}{self.current_row}')
            vo = self._safe_excel_read_single(f'{self.col_orbis_name}{self.current_row}')
            
            if self.search_engine == "google": base_url = "https://www.google.com/search?q="
            elif self.search_engine == "bing": base_url = "https://www.bing.com/search?q="
            else: base_url = "https://www.baidu.com/s?wd="
            
            cnt = 0
            for name in [vp, vo]:
                if name:
                    webbrowser.open(f"{base_url}{urllib.parse.quote_plus(str(name).strip())}")
                    cnt += 1
            
            if cnt > 0:
                self.tabs_opened += cnt
                self.lbl_feedback.config(text=f"🔍 已在 {self.search_engine.capitalize()} 搜索", fg="#9334e6")
            else: self.lbl_feedback.config(text="⚠️ 名字为空", fg=THEME["accent_red"])
        finally: self.is_processing = False

    def _manual_jump_row(self):
        try: 
            self.current_row = int(self.entry_row.get())
            self.load_row_data()
        except Exception: pass

    def _toggle_manual_pause(self):
        self.manual_pause = not self.manual_pause
        self.is_paused = self.manual_pause
        self._update_pause_ui()

    def _on_focus_out(self, event):
        if not self.is_paused:
            self.is_paused = True
            self._update_pause_ui()

    def _on_focus_in(self, event):
        if not self.manual_pause:
            self.is_paused = False
            self._update_pause_ui()

    # --- Input Handling ---

    def _check_queue_loop(self):
        try:
            while True:
                key = self.msg_queue.get_nowait()
                if key == 'kill': os._exit(1)
                if key == '6': self._toggle_manual_pause(); continue
                if self.is_paused or not self.sheet: continue
                if key == 'undo': self._logic_undo()
                elif key == 'prev': 
                    if self.current_row > 2: self.current_row -= 1; self.load_row_data()
                elif key == 'next': self.current_row += 1; self.load_row_data()
                elif key == '5': self._logic_expand_search()
                elif key == '7': self._copy_current_match()
                elif key in ['0', '1', '2', '3', '4']: self._logic_write_next(key)
        except queue.Empty: pass
        self.root.after(50, self._check_queue_loop)

    def _start_keyboard_listener(self):
        while True:
            try:
                event = keyboard.read_event()
                if event.event_type == keyboard.KEY_DOWN:
                    if keyboard.is_pressed('ctrl+alt+k'): os._exit(1)
                    if event.name == 'z' and keyboard.is_pressed('ctrl'): self.msg_queue.put('undo')
                    elif event.name == 'left': self.msg_queue.put('prev')
                    elif event.name == 'right': self.msg_queue.put('next')
                    elif event.name in ['0','1','2','3','4','5','6','7']:
                        if not keyboard.is_pressed('ctrl'): self.msg_queue.put(event.name)
                time.sleep(0.05)
            except Exception: break

if __name__ == "__main__":
    root = tk.Tk()
    app = DataMatchApp(root)
    
    # Handle safe shutdown
    import signal
    signal.signal(signal.SIGINT, lambda x, y: os._exit(1))
    root.protocol("WM_DELETE_WINDOW", lambda: os._exit(0))
    
    root.mainloop()