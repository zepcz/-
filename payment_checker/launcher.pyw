# -*- coding: utf-8 -*-
"""
支付材料审核系统 - 图形化启动器
双击 launcher.pyw 即可启动
支持：文件选择 / 拖拽文件 / 查看历史报告
"""
import sys
import os
import subprocess
import threading
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

SCRIPT_DIR = Path(__file__).parent
CHECKER_SCRIPT = SCRIPT_DIR / "payment_checker.py"
ARCHIVE_SCRIPT  = SCRIPT_DIR / "archive_manager.py"
HISTORY_DIR = SCRIPT_DIR / "history"

# ── 颜色 & 样式 ──────────────────────────────────────
BG_COLOR      = "#1e2433"
CARD_COLOR    = "#2a3347"
ACCENT_COLOR  = "#4f8ef7"
SUCCESS_COLOR = "#3ecf8e"
WARN_COLOR    = "#f0a500"
ERROR_COLOR   = "#e85d75"
TEXT_COLOR    = "#e8ecf0"
MUTED_COLOR   = "#8a96a8"
FONT_MAIN     = ("Microsoft YaHei UI", 10)
FONT_TITLE    = ("Microsoft YaHei UI", 16, "bold")
FONT_SUBTITLE = ("Microsoft YaHei UI", 10)
FONT_MONO     = ("Consolas", 9)


class PaymentCheckerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("支付材料审核系统 v1.0")
        self.geometry("900x680")
        self.minsize(760, 560)
        self.configure(bg=BG_COLOR)
        self.resizable(True, True)

        # 设置窗口图标（忽略失败）
        try:
            self.iconbitmap(default="")
        except Exception:
            pass

        # 状态
        self.selected_file = tk.StringVar(value="")
        self.is_running = False

        self._build_ui()
        self._enable_drag_drop()

    # ── UI 构建 ──────────────────────────────────────

    def _build_ui(self):
        # ── 顶部标题栏 ──
        header = tk.Frame(self, bg=ACCENT_COLOR, height=4)
        header.pack(fill="x")

        title_frame = tk.Frame(self, bg=BG_COLOR, pady=18)
        title_frame.pack(fill="x", padx=30)

        tk.Label(title_frame, text="支付材料审核系统",
                 font=FONT_TITLE, bg=BG_COLOR, fg=TEXT_COLOR).pack(side="left")
        tk.Label(title_frame, text=" v1.0",
                 font=FONT_SUBTITLE, bg=BG_COLOR, fg=MUTED_COLOR).pack(side="left", padx=4)

        tk.Label(title_frame, text="医疗科研项目支付材料自动核查",
                 font=FONT_SUBTITLE, bg=BG_COLOR, fg=MUTED_COLOR).pack(side="right")

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=20)

        # ── 主体区域（左右布局）──
        main = tk.Frame(self, bg=BG_COLOR)
        main.pack(fill="both", expand=True, padx=20, pady=12)

        # 左侧：操作区
        left = tk.Frame(main, bg=BG_COLOR, width=260)
        left.pack(side="left", fill="y", padx=(0, 12))
        left.pack_propagate(False)

        self._build_left_panel(left)

        # 右侧：日志输出区
        right = tk.Frame(main, bg=BG_COLOR)
        right.pack(side="left", fill="both", expand=True)

        self._build_right_panel(right)

        # ── 底部状态栏 ──
        status_bar = tk.Frame(self, bg=CARD_COLOR, height=30)
        status_bar.pack(fill="x", side="bottom")
        status_bar.pack_propagate(False)

        self.status_label = tk.Label(
            status_bar, text="就绪 — 请选择或拖拽压缩包文件",
            font=("Microsoft YaHei UI", 9), bg=CARD_COLOR, fg=MUTED_COLOR, anchor="w"
        )
        self.status_label.pack(side="left", padx=12, pady=5)

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            status_bar, variable=self.progress_var,
            mode="indeterminate", length=120
        )
        self.progress_bar.pack(side="right", padx=12, pady=5)

    def _build_left_panel(self, parent):
        """左侧操作面板"""
        # ── 文件选择卡片 ──
        card1 = tk.Frame(parent, bg=CARD_COLOR, bd=0, pady=14, padx=14)
        card1.pack(fill="x", pady=(0, 10))

        tk.Label(card1, text="选择压缩包", font=("Microsoft YaHei UI", 10, "bold"),
                 bg=CARD_COLOR, fg=TEXT_COLOR).pack(anchor="w")
        tk.Label(card1, text="支持 .zip / .rar 格式",
                 font=("Microsoft YaHei UI", 8), bg=CARD_COLOR, fg=MUTED_COLOR).pack(anchor="w", pady=(2, 8))

        # 拖拽区域
        self.drop_zone = tk.Label(
            card1,
            text="将文件拖拽到此处\n\n或点击下方按钮选择",
            font=("Microsoft YaHei UI", 9), bg="#1e2d45",
            fg=MUTED_COLOR, relief="flat", bd=2,
            width=26, height=5, cursor="hand2"
        )
        self.drop_zone.pack(fill="x", pady=(0, 8))
        self.drop_zone.bind("<Button-1>", lambda e: self._select_file())

        self.file_label = tk.Label(
            card1, textvariable=self.selected_file,
            font=("Microsoft YaHei UI", 8), bg=CARD_COLOR,
            fg=SUCCESS_COLOR, wraplength=220, justify="left"
        )
        self.file_label.pack(anchor="w", pady=(0, 8))

        btn_select = tk.Button(
            card1, text="浏览文件...",
            font=FONT_MAIN, bg=ACCENT_COLOR, fg="white",
            relief="flat", bd=0, padx=10, pady=7,
            cursor="hand2", activebackground="#3a7ae0",
            command=self._select_file
        )
        btn_select.pack(fill="x")

        # ── 执行按钮卡片 ──
        card2 = tk.Frame(parent, bg=CARD_COLOR, bd=0, pady=14, padx=14)
        card2.pack(fill="x", pady=(0, 10))

        tk.Label(card2, text="执行审核", font=("Microsoft YaHei UI", 10, "bold"),
                 bg=CARD_COLOR, fg=TEXT_COLOR).pack(anchor="w", pady=(0, 8))

        self.run_btn = tk.Button(
            card2, text="▶  开始审核",
            font=("Microsoft YaHei UI", 11, "bold"),
            bg=SUCCESS_COLOR, fg="white",
            relief="flat", bd=0, padx=10, pady=10,
            cursor="hand2", activebackground="#2fb87a",
            command=self._start_check
        )
        self.run_btn.pack(fill="x", pady=(0, 6))

        # 档案管理器按钮
        tk.Button(
            card2, text="📁  打开档案管理器",
            font=("Microsoft YaHei UI", 10),
            bg="#3a5a9a", fg="white",
            relief="flat", bd=0, padx=10, pady=7,
            cursor="hand2", activebackground="#2e4a8a",
            command=self._open_archive_manager
        ).pack(fill="x")

        self.stop_btn = tk.Button(
            card2, text="■  停止",
            font=FONT_MAIN,
            bg="#3a3f50", fg=MUTED_COLOR,
            relief="flat", bd=0, padx=10, pady=7,
            cursor="hand2",
            command=self._stop_check,
            state="disabled"
        )
        self.stop_btn.pack(fill="x")

        # ── 历史报告卡片 ──
        card3 = tk.Frame(parent, bg=CARD_COLOR, bd=0, pady=14, padx=14)
        card3.pack(fill="x", pady=(0, 10))

        tk.Label(card3, text="历史报告", font=("Microsoft YaHei UI", 10, "bold"),
                 bg=CARD_COLOR, fg=TEXT_COLOR).pack(anchor="w", pady=(0, 8))

        btn_history = tk.Button(
            card3, text="打开输出目录",
            font=FONT_MAIN, bg="#3a3f50", fg=TEXT_COLOR,
            relief="flat", bd=0, padx=10, pady=7,
            cursor="hand2",
            command=self._open_output_dir
        )
        btn_history.pack(fill="x", pady=(0, 4))

        btn_clear = tk.Button(
            card3, text="清空日志",
            font=FONT_MAIN, bg="#3a3f50", fg=MUTED_COLOR,
            relief="flat", bd=0, padx=10, pady=7,
            cursor="hand2",
            command=self._clear_log
        )
        btn_clear.pack(fill="x")

        # ── 说明卡片 ──
        card4 = tk.Frame(parent, bg=CARD_COLOR, bd=0, pady=12, padx=14)
        card4.pack(fill="x")

        tk.Label(card4, text="费用规则", font=("Microsoft YaHei UI", 9, "bold"),
                 bg=CARD_COLOR, fg=MUTED_COLOR).pack(anchor="w", pady=(0, 4))

        rules = [
            ("医生入组（V0）", "500 元/人"),
            ("医生随访（V1~V8）", "200 元/人"),
            ("患者入组/随访", "70 元/次"),
            ("V0→V1 间隔", "无限制"),
            ("V1→V2 及以后间隔", "> 3个月"),
        ]
        for label, val in rules:
            row = tk.Frame(card4, bg=CARD_COLOR)
            row.pack(fill="x", pady=1)
            tk.Label(row, text=label, font=("Microsoft YaHei UI", 8),
                     bg=CARD_COLOR, fg=MUTED_COLOR).pack(side="left")
            tk.Label(row, text=val, font=("Microsoft YaHei UI", 8, "bold"),
                     bg=CARD_COLOR, fg=TEXT_COLOR).pack(side="right")

    def _build_right_panel(self, parent):
        """右侧日志输出面板"""
        header = tk.Frame(parent, bg=CARD_COLOR, pady=8, padx=12)
        header.pack(fill="x", pady=(0, 4))

        tk.Label(header, text="审核日志",
                 font=("Microsoft YaHei UI", 10, "bold"),
                 bg=CARD_COLOR, fg=TEXT_COLOR).pack(side="left")

        self.result_badge = tk.Label(
            header, text="",
            font=("Microsoft YaHei UI", 9, "bold"),
            bg=CARD_COLOR, fg=TEXT_COLOR, padx=8, pady=2
        )
        self.result_badge.pack(side="right")

        self.log_text = scrolledtext.ScrolledText(
            parent,
            font=FONT_MONO,
            bg="#141925", fg=TEXT_COLOR,
            insertbackground=TEXT_COLOR,
            relief="flat", bd=0,
            wrap="word",
            state="disabled"
        )
        self.log_text.pack(fill="both", expand=True)

        # 日志颜色标签
        self.log_text.tag_config("ok",    foreground=SUCCESS_COLOR)
        self.log_text.tag_config("warn",  foreground=WARN_COLOR)
        self.log_text.tag_config("error", foreground=ERROR_COLOR)
        self.log_text.tag_config("info",  foreground=ACCENT_COLOR)
        self.log_text.tag_config("head",  foreground=TEXT_COLOR, font=("Consolas", 9, "bold"))
        self.log_text.tag_config("muted", foreground=MUTED_COLOR)

        # ── 人工确认区 ──
        self._confirm_frame = tk.Frame(parent, bg=CARD_COLOR, pady=10, padx=14)
        self._confirm_frame.pack(fill="x", pady=(6, 0))

        hdr_row = tk.Frame(self._confirm_frame, bg=CARD_COLOR)
        hdr_row.pack(fill="x")
        tk.Label(hdr_row, text="人工逐条审核确认",
                 font=("Microsoft YaHei UI", 10, "bold"),
                 bg=CARD_COLOR, fg=TEXT_COLOR).pack(side="left")
        self._confirm_summary_lbl = tk.Label(
            hdr_row, text="",
            font=("Microsoft YaHei UI", 9), bg=CARD_COLOR, fg=MUTED_COLOR
        )
        self._confirm_summary_lbl.pack(side="right")

        self._confirm_hint = tk.Label(
            self._confirm_frame,
            text="审核完成后，将在此处列出每条异常，请逐条确认（不通过的费用将在Excel中标红）",
            font=("Microsoft YaHei UI", 9), bg=CARD_COLOR, fg=MUTED_COLOR
        )
        self._confirm_hint.pack(anchor="w", pady=(2, 6))

        # 可滚动的异常条目区域
        self._issues_canvas_frame = tk.Frame(self._confirm_frame, bg=CARD_COLOR)
        self._issues_canvas_frame.pack(fill="x")

        self._issues_scrollbar = tk.Scrollbar(self._issues_canvas_frame, orient="vertical")
        self._issues_canvas = tk.Canvas(
            self._issues_canvas_frame, bg=CARD_COLOR,
            height=0, highlightthickness=0,
            yscrollcommand=self._issues_scrollbar.set
        )
        self._issues_scrollbar.config(command=self._issues_canvas.yview)

        self._issues_inner = tk.Frame(self._issues_canvas, bg=CARD_COLOR)
        self._issues_canvas_win = self._issues_canvas.create_window(
            (0, 0), window=self._issues_inner, anchor="nw"
        )
        self._issues_inner.bind("<Configure>", self._on_issues_frame_resize)
        self._issues_canvas.bind("<Configure>", self._on_issues_canvas_resize)

        # 底部：全部通过 / 提交Excel 按钮
        bottom_row = tk.Frame(self._confirm_frame, bg=CARD_COLOR)
        bottom_row.pack(fill="x", pady=(8, 0))

        self._btn_all_pass = tk.Button(
            bottom_row, text="✔  全部通过",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=SUCCESS_COLOR, fg="white",
            relief="flat", bd=0, padx=14, pady=7,
            cursor="hand2", state="disabled",
            command=self._confirm_all_pass
        )
        self._btn_all_pass.pack(side="left", padx=(0, 8))

        self._btn_submit_confirm = tk.Button(
            bottom_row, text="📝  提交人工确认到Excel",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=ACCENT_COLOR, fg="white",
            relief="flat", bd=0, padx=14, pady=7,
            cursor="hand2", state="disabled",
            command=self._submit_manual_confirm
        )
        self._btn_submit_confirm.pack(side="left")

        self._confirm_result_lbl = tk.Label(
            bottom_row, text="", font=("Microsoft YaHei UI", 9, "bold"),
            bg=CARD_COLOR, fg=TEXT_COLOR, padx=10
        )
        self._confirm_result_lbl.pack(side="left", padx=8)

        # 内部状态
        self._last_excel_path = None
        self._last_doctor_name = None
        self._last_docx_path = None
        self._pending_output = None   # 审核完成后的待生成数据
        self._issue_items = []      # list of {"text":str, "type":str, "var":tk.StringVar, "pass_btn", "fail_btn"}


    # ── 功能逻辑 ──────────────────────────────────────

    def _enable_drag_drop(self):
        """启用 tkinterdnd2 拖拽（可选，不可用时降级）"""
        try:
            from tkinterdnd2 import DND_FILES, TkinterDnD
            # 如果能导入，重新初始化为 TkinterDnD
            # 注意：已经是 tk.Tk，降级为文件选择
        except ImportError:
            pass

        # 绑定拖拽（Windows 原生支持通过 drop target）
        # 这里用鼠标悬停视觉反馈代替
        self.drop_zone.bind("<Enter>", lambda e: self.drop_zone.config(bg="#2a3d55"))
        self.drop_zone.bind("<Leave>", lambda e: self.drop_zone.config(bg="#1e2d45"))

    def _select_file(self):
        path = filedialog.askopenfilename(
            title="选择压缩包",
            filetypes=[
                ("压缩包", "*.zip *.rar"),
                ("ZIP文件", "*.zip"),
                ("RAR文件", "*.rar"),
                ("所有文件", "*.*"),
            ]
        )
        if path:
            self._set_file(path)

    def _set_file(self, path: str):
        """设置选中的文件"""
        name = Path(path).name
        self.selected_file.set(name)
        self._file_path = path
        self.drop_zone.config(
            text=f"已选择:\n{name}",
            fg=SUCCESS_COLOR
        )
        self._set_status(f"已选择: {name}")

    def _start_check(self):
        if self.is_running:
            return

        path = getattr(self, "_file_path", "")
        if not path:
            messagebox.showwarning("请选择文件", "请先选择或拖入一个压缩包文件（.zip / .rar）")
            return

        if not Path(path).exists():
            messagebox.showerror("文件不存在", f"找不到文件:\n{path}")
            return

        self.is_running = True
        self.run_btn.config(state="disabled", bg="#2a3347", text="▶  审核中...")
        self.stop_btn.config(state="normal", fg=ERROR_COLOR)
        self.result_badge.config(text="", bg=CARD_COLOR)
        self.progress_bar.start(10)
        self._set_status("正在审核，请稍候...")
        self._clear_log()

        self._process = None
        t = threading.Thread(target=self._run_checker, args=(path,), daemon=True)
        t.start()

    def _run_checker(self, path: str):
        """在线程中运行审核程序，实时显示输出"""
        try:
            cmd = [sys.executable, str(CHECKER_SCRIPT), path]
            self._process = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                encoding="utf-8",
                errors="replace",
                cwd=str(SCRIPT_DIR),
                creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
            )

            result_ok = None
            all_output_lines = []
            for line in self._process.stdout:
                line = line.rstrip("\n").rstrip("\r")
                all_output_lines.append(line)
                # 隐藏内部标记行，不显示在日志
                if not (line.startswith("[ISSUE]") or line.startswith("[EXCEL_PATH]")
                    or line.startswith("[PENDING_OUTPUT]") or line.startswith("[DOCTORS]")):
                    self._append_log(line)
                # 检测审核结论
                if "审核通过" in line or "材料完整" in line or ">>> 审核通过" in line:
                    result_ok = True
                elif "审核未通过" in line or ">>> 审核未通过" in line:
                    result_ok = False

            self._process.wait()

            # 解析 PENDING_OUTPUT（包含 excel_path/summary_path/payment_records 等待确认后生成）
            pending_output = None
            for line in all_output_lines:
                if line.startswith("[PENDING_OUTPUT]") and "[/PENDING_OUTPUT]" in line:
                    try:
                        import json as _json
                        raw = line.split("[PENDING_OUTPUT]")[1].split("[/PENDING_OUTPUT]")[0]
                        pending_output = _json.loads(raw)
                    except Exception:
                        pass
                    break

            # 从 pending_output 或兼容旧标记中取路径
            excel_path = pending_output.get("excel_path") if pending_output else None
            if not excel_path:
                for line in all_output_lines:
                    if line.startswith("[EXCEL_PATH]") and "[/EXCEL_PATH]" in line:
                        excel_path = line.split("[EXCEL_PATH]")[1].split("[/EXCEL_PATH]")[0].strip()
                        break

            docx_path = pending_output.get("summary_path") if pending_output else None
            if not docx_path:
                for line in all_output_lines:
                    if line.startswith("[DOCX_PATH]") and "[/DOCX_PATH]" in line:
                        docx_path = line.split("[DOCX_PATH]")[1].split("[/DOCX_PATH]")[0].strip()
                        break

            # 解析医生姓名
            doctor_name = None
            for line in all_output_lines:
                import re as _re
                m = _re.search(r'推断医生姓名（来自文件名）:\s*(.+)', line)
                if m:
                    doctor_name = m.group(1).strip()
                    break

            # 解析每条异常（[ISSUE]type=error|描述[/ISSUE]）
            import re as _re
            issues_parsed = []
            for line in all_output_lines:
                m = _re.match(r'\[ISSUE\]type=(\w+)\|(.+)\[/ISSUE\]', line)
                if m:
                    issues_parsed.append({"type": m.group(1), "text": m.group(2).strip()})

            def done():
                self.is_running = False
                self.run_btn.config(state="normal", bg=SUCCESS_COLOR, text="▶  开始审核")
                self.stop_btn.config(state="disabled", fg=MUTED_COLOR)
                self.progress_bar.stop()
                self.progress_var.set(100)

                if result_ok is True:
                    self.result_badge.config(text=" 审核通过 ", bg=SUCCESS_COLOR, fg="white")
                    self._set_status("审核完成 — 材料合规，已生成Excel + Word留痕报告，已自动归档")
                elif result_ok is False:
                    self.result_badge.config(text=" 审核未通过 ", bg=ERROR_COLOR, fg="white")
                    self._set_status("审核完成 — 存在问题，请查看日志并逐条确认")
                else:
                    self.result_badge.config(text=" 完成 ", bg=ACCENT_COLOR, fg="white")
                    self._set_status("审核完成")

                # 保存状态
                self._last_excel_path = excel_path
                self._last_doctor_name = doctor_name
                self._last_docx_path = docx_path
                self._pending_output = pending_output   # 含生成文件所需全部数据

                # 渲染逐条确认列表
                self._render_issue_list(issues_parsed)

            self.after(0, done)

        except Exception as e:
            def err():
                self.is_running = False
                self.run_btn.config(state="normal", bg=SUCCESS_COLOR, text="▶  开始审核")
                self.stop_btn.config(state="disabled", fg=MUTED_COLOR)
                self.progress_bar.stop()
                self._append_log(f"[启动失败] {e}", tag="error")
                self._set_status(f"错误: {e}")
            self.after(0, err)


    def _stop_check(self):
        if self._process:
            try:
                self._process.terminate()
            except Exception:
                pass
        self.is_running = False
        self.run_btn.config(state="normal", bg=SUCCESS_COLOR, text="▶  开始审核")
        self.stop_btn.config(state="disabled", fg=MUTED_COLOR)
        self.progress_bar.stop()
        self._append_log("  [已中止] 用户手动停止审核", tag="warn")
        self._set_status("已停止")

    def _append_log(self, text: str, tag: str = None):
        """向日志区域追加一行文字，自动着色"""
        def _do():
            self.log_text.config(state="normal")

            # 自动推断颜色标签
            if tag:
                t = tag
            elif any(k in text for k in ["[OK]", "审核通过", "合规", "已生成", "存在"]):
                t = "ok"
            elif any(k in text for k in ["[缺失]", "[不合规]", "缺失", "不合规", "未通过", "[错误]"]):
                t = "error"
            elif any(k in text for k in ["[警告]", "警告", "需人工", "请人工"]):
                t = "warn"
            elif any(k in text for k in ["===", "---", "1.", "2.", "3.", "4.", "5.", "6.", "7.", "8."]):
                t = "head"
            elif any(k in text for k in ["[信息]", "[合计]", "提取", "识别", "首次"]):
                t = "info"
            else:
                t = None

            self.log_text.insert("end", text + "\n", t)
            self.log_text.see("end")
            self.log_text.config(state="disabled")

        self.after(0, _do)

    def _clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")
        self.result_badge.config(text="", bg=CARD_COLOR)

    def _set_status(self, msg: str):
        self.status_label.config(text=msg)

    def _on_issues_frame_resize(self, event):
        """内部frame大小改变时更新canvas滚动区"""
        self._issues_canvas.configure(scrollregion=self._issues_canvas.bbox("all"))
        h = min(self._issues_inner.winfo_reqheight(), 200)
        self._issues_canvas.configure(height=max(h, 0))

    def _on_issues_canvas_resize(self, event):
        """canvas宽度变化时让内部frame跟随"""
        self._issues_canvas.itemconfig(self._issues_canvas_win, width=event.width)

    def _render_issue_list(self, issues_parsed: list):
        """
        审核完成后，渲染逐条异常确认列表。
        issues_parsed: [{"type": "error"/"warn", "text": str}, ...]
        """
        # 清空旧内容
        for w in self._issues_inner.winfo_children():
            w.destroy()
        self._issue_items = []

        if not issues_parsed:
            # 无异常 —— 直接显示"全部通过"
            tk.Label(self._issues_inner,
                     text="✔ 系统未发现异常，材料合规",
                     font=("Microsoft YaHei UI", 9), bg=CARD_COLOR,
                     fg=SUCCESS_COLOR).pack(anchor="w", pady=4)
            self._confirm_summary_lbl.config(text="0条异常")
            self._btn_all_pass.config(state="normal")
            self._btn_submit_confirm.config(state="normal")
            self._confirm_result_lbl.config(text="")
            # 展开canvas
            self._issues_canvas.pack(side="left", fill="x", expand=True)
        else:
            self._confirm_summary_lbl.config(text=f"共 {len(issues_parsed)} 条异常需确认")
            self._append_log(f"\n── 发现 {len(issues_parsed)} 条异常，请逐条确认 ──", tag="warn")

            for idx, issue in enumerate(issues_parsed):
                itype = issue["type"]
                text  = issue["text"]

                row_bg = "#2e1e1e" if itype == "error" else "#2a2a1a"
                row = tk.Frame(self._issues_inner, bg=row_bg, pady=4, padx=6)
                row.pack(fill="x", pady=2)

                # 序号 + 描述
                prefix = "❌" if itype == "error" else "⚠"
                prefix_color = ERROR_COLOR if itype == "error" else WARN_COLOR
                tk.Label(row, text=f"{prefix} {idx+1}.",
                         font=("Microsoft YaHei UI", 9, "bold"),
                         bg=row_bg, fg=prefix_color, width=5).pack(side="left")

                tk.Label(row, text=text,
                         font=("Microsoft YaHei UI", 9),
                         bg=row_bg, fg=TEXT_COLOR,
                         wraplength=320, justify="left",
                         anchor="w").pack(side="left", fill="x", expand=True, padx=(2, 8))

                # 状态变量
                var = tk.StringVar(value="待确认")

                status_lbl = tk.Label(row, textvariable=var,
                                      font=("Microsoft YaHei UI", 8, "bold"),
                                      bg=row_bg, fg=MUTED_COLOR, width=8)
                status_lbl.pack(side="right", padx=(0, 4))

                # 通过 / 不通过 按钮（紧凑小按钮）
                fail_btn = tk.Button(
                    row, text="✘",
                    font=("Microsoft YaHei UI", 9, "bold"),
                    bg="#6b2020", fg="white",
                    relief="flat", bd=0, padx=6, pady=3,
                    cursor="hand2"
                )
                fail_btn.pack(side="right", padx=2)

                pass_btn = tk.Button(
                    row, text="✔",
                    font=("Microsoft YaHei UI", 9, "bold"),
                    bg="#1a5c35", fg="white",
                    relief="flat", bd=0, padx=6, pady=3,
                    cursor="hand2"
                )
                pass_btn.pack(side="right", padx=2)

                item = {
                    "text": text, "type": itype,
                    "var": var, "status_lbl": status_lbl,
                    "pass_btn": pass_btn, "fail_btn": fail_btn,
                    "row_bg": row_bg, "row": row
                }
                self._issue_items.append(item)

                # 绑定点击
                pass_btn.config(command=lambda i=item: self._on_issue_confirm(i, "通过"))
                fail_btn.config(command=lambda i=item: self._on_issue_confirm(i, "不通过"))

            # 展开canvas并显示滚动条（超过3条时）
            self._issues_canvas.pack(side="left", fill="x", expand=True)
            if len(issues_parsed) > 3:
                self._issues_scrollbar.pack(side="right", fill="y")

        self._btn_all_pass.config(state="normal")
        self._btn_submit_confirm.config(state="normal")
        self._confirm_result_lbl.config(text="")

    def _on_issue_confirm(self, item: dict, result: str):
        """单条异常的确认操作"""
        item["var"].set(result)
        if result == "通过":
            item["status_lbl"].config(fg=SUCCESS_COLOR)
            item["pass_btn"].config(bg="#0e7a3e", relief="sunken")
            item["fail_btn"].config(bg="#6b2020", relief="flat")
        else:
            item["status_lbl"].config(fg=ERROR_COLOR)
            item["pass_btn"].config(bg="#1a5c35", relief="flat")
            item["fail_btn"].config(bg="#c0392b", relief="sunken")

        # 更新汇总提示
        total = len(self._issue_items)
        confirmed = sum(1 for i in self._issue_items if i["var"].get() != "待确认")
        failed = sum(1 for i in self._issue_items if i["var"].get() == "不通过")
        self._confirm_summary_lbl.config(
            text=f"共 {total} 条 | 已确认 {confirmed} | 不通过 {failed}"
        )

    def _confirm_all_pass(self):
        """全部标为通过"""
        for item in self._issue_items:
            self._on_issue_confirm(item, "通过")

    def _submit_manual_confirm(self):
        """提交人工确认结果，生成 Excel/Word 并归档"""
        # 检查是否有待处理数据（新模式：pending_output）或已有Excel（旧模式）
        pd_data = getattr(self, "_pending_output", None)
        has_pending = bool(pd_data and pd_data.get("all_payment_records"))
        has_excel   = bool(self._last_excel_path and Path(self._last_excel_path).exists())
        if not has_pending and not has_excel:
            self._append_log("  [提示] 暂无可处理的审核数据，请先完成审核", tag="warn")
            return

        # 收集不通过的条目
        failed_issues = [i["text"] for i in self._issue_items if i["var"].get() == "不通过"]
        pending = [i["text"] for i in self._issue_items if i["var"].get() == "待确认"]

        if pending:
            from tkinter import messagebox as _mb
            if not _mb.askyesno("还有未确认的条目",
                                 f"还有 {len(pending)} 条未确认，确定直接提交吗？\n"
                                 "（未确认的条目将视为通过）"):
                return

        overall_confirm = "不通过" if failed_issues else "通过"
        self._confirm_result_lbl.config(
            text=f"{'✘ 不通过' if failed_issues else '✔ 通过'} — 已提交",
            fg=ERROR_COLOR if failed_issues else SUCCESS_COLOR
        )
        self._btn_submit_confirm.config(state="disabled")
        self._append_log(
            f"  [人工确认] 提交结论：{overall_confirm}（{len(failed_issues)} 条不通过）",
            tag="warn" if failed_issues else "ok"
        )

        # 后台生成 Excel + Word + 归档
        def _update():
            results = []
            errors  = []
            pd = getattr(self, "_pending_output", None) or {}

            excel_path   = pd.get("excel_path") or self._last_excel_path
            trace_path   = pd.get("trace_path")
            summary_path = pd.get("summary_path")
            archive_src  = pd.get("archive_path")
            period_label = pd.get("period_label", "")
            batch_name   = pd.get("batch_name", "")
            doctors      = pd.get("doctors", [])
            overall_ok   = pd.get("overall_ok", True)
            tp_excel     = pd.get("tp_excel")
            pay_records  = pd.get("all_payment_records", [])
            chk_issues   = pd.get("all_issues_for_excel", [])

            sys.path.insert(0, str(SCRIPT_DIR))

            # ── 1. 生成 Excel（manual_confirm 已直接写入，不再二次调用 _update_excel_manual_confirm）──
            if excel_path and pay_records:
                try:
                    from payment_calculator import generate_excel
                    generate_excel(
                        doctor_name    = f"本期全体医生（{len(doctors)}人）" if doctors else "未知",
                        records        = pay_records,
                        output_path    = excel_path,
                        check_issues   = chk_issues,
                        signature_info = None,
                        manual_confirm = overall_confirm,
                    )
                    results.append(f"Excel已生成：{Path(excel_path).name}")
                except Exception as e:
                    errors.append(f"Excel生成失败: {e}")

                # 第三方费用对比（可选）
                if excel_path and tp_excel and Path(tp_excel).exists():
                    try:
                        from compare_third_party import load_third_party_excel, compare_fees, append_compare_sheet
                        tp_records = load_third_party_excel(tp_excel)
                        if tp_records:
                            compare_result = compare_fees(pay_records, tp_records)
                            append_compare_sheet(excel_path, compare_result, Path(tp_excel).name)
                            results.append("第三方费用对比Sheet已附加")
                    except Exception as e:
                        errors.append(f"第三方对比失败: {e}")
            elif self._last_excel_path and Path(self._last_excel_path).exists():
                # 旧模式：Excel 已生成，只追加确认结论
                try:
                    from payment_calculator import _update_excel_manual_confirm
                    _update_excel_manual_confirm(self._last_excel_path, overall_confirm, failed_issues)
                    results.append(f"Excel已更新：{Path(self._last_excel_path).name}")
                    excel_path = self._last_excel_path
                except Exception as e:
                    errors.append(f"Excel更新失败: {e}")

            # ── 2. 生成 Word 报告 ──

            # 图片已由 payment_checker 直接写入 output_dir/images/，直接取路径即可
            dr_results_meta = pd.get("all_doctor_results_meta", [])
            # tmp_img_dir 现在就是 output_dir/images/ 的路径
            tmp_img_dir_val = pd.get("tmp_img_dir", "")
            images_output_dir = Path(tmp_img_dir_val) if tmp_img_dir_val else None
            if images_output_dir and not images_output_dir.exists():
                # 降级：用 trace_path 旁边的 images/ 目录
                images_output_dir = Path(trace_path).parent / "images" if trace_path else None

            # 2b. 留痕凭证Word（含图片截图）
            if trace_path and dr_results_meta:
                try:
                    from report_docx import generate_trace_report
                    from datetime import datetime as _dt
                    generate_trace_report(
                        archive_name       = Path(archive_src).name if archive_src else "",
                        audit_time         = _dt.now().strftime("%Y-%m-%d %H:%M:%S"),
                        all_doctor_results = dr_results_meta,
                        output_path        = trace_path,
                        images_output_dir  = str(images_output_dir) if images_output_dir else None,
                    )
                    results.append(f"留痕凭证Word已生成：{Path(trace_path).name}")
                except Exception as e:
                    errors.append(f"留痕Word生成失败: {e}")

            # 2b. 审核报告Word（纯文字汇总）
            if summary_path and pay_records:
                try:
                    from report_docx import generate_audit_summary
                    from datetime import datetime as _dt
                    generate_audit_summary(
                        archive_name        = Path(archive_src).name if archive_src else "",
                        audit_time          = _dt.now().strftime("%Y-%m-%d %H:%M:%S"),
                        all_doctor_results  = dr_results_meta,
                        all_payment_records = pay_records,
                        all_issues          = chk_issues,
                        all_warnings        = [],
                        overall_ok          = overall_ok,
                        output_path         = summary_path,
                        compare_results     = [],
                        third_party_excel   = "",
                    )
                    results.append(f"审核报告Word已生成：{Path(summary_path).name}")
                    # 再追加人工确认结论区块
                    try:
                        from report_docx import update_docx_manual_confirm
                        update_docx_manual_confirm(summary_path, overall_confirm, failed_issues)
                    except Exception:
                        pass
                except Exception as e:
                    errors.append(f"Word生成失败: {e}")
            elif self._last_docx_path and Path(self._last_docx_path).exists():
                try:
                    from report_docx import update_docx_manual_confirm
                    update_docx_manual_confirm(self._last_docx_path, overall_confirm, failed_issues)
                    results.append(f"Word已更新：{Path(self._last_docx_path).name}")
                    summary_path = self._last_docx_path
                except Exception as e:
                    errors.append(f"Word更新失败: {e}")

            # ── 3. 自动归档 ──
            if archive_src and (excel_path or summary_path):
                try:
                    from archive_manager import archive_files
                    archived_dir = archive_files(
                        doctor_name  = batch_name or "未知",
                        period_label = period_label or "unknown",
                        archive_path = archive_src,
                        excel_path   = excel_path,
                        docx_path    = summary_path,
                        notes        = f"包含医生：{', '.join(doctors)}" if doctors else "",
                        audit_result = overall_confirm,
                    )
                    results.append(f"已归档至：{Path(archived_dir).name}")
                except Exception as e:
                    errors.append(f"归档失败: {e}")

            # 图片已直接保存在 output_dir/images/，无需清理临时目录

            def _done():
                for msg in results:
                    self._append_log(f"  [OK] {msg}", tag="ok")
                for msg in errors:
                    self._append_log(f"  [警告] {msg}", tag="warn")
                status_parts = "、".join(results) if results else "完成"
                self._set_status(f"人工确认完成（{overall_confirm}），{status_parts}")
            self.after(0, _done)

        threading.Thread(target=_update, daemon=True).start()



    def _open_archive_manager(self):
        """启动档案管理器"""
        try:
            PYTHON = sys.executable.replace("python.exe", "pythonw.exe")
            if not Path(PYTHON).exists():
                PYTHON = sys.executable
            subprocess.Popen(
                [PYTHON, str(ARCHIVE_SCRIPT)],
                creationflags=0x00000008  # DETACHED_PROCESS
            )
        except Exception as e:
            messagebox.showerror("启动失败", f"无法打开档案管理器：{e}")

    def _open_output_dir(self):
        path = getattr(self, "_file_path", "")
        if path:
            folder = str(Path(path).parent)
        else:
            folder = str(SCRIPT_DIR)
        try:
            os.startfile(folder)
        except Exception as e:
            messagebox.showerror("无法打开", str(e))

    # ── 拖拽支持（Windows）────────────────────────────

    def _on_drop(self, event):
        """处理文件拖拽"""
        path = event.data.strip().strip("{").strip("}")
        if path:
            self._set_file(path)


# ── 主入口 ────────────────────────────────────────────
if __name__ == "__main__":
    # 尝试使用 tkinterdnd2 以支持真正的拖拽
    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES

        class DnDApp(PaymentCheckerApp, TkinterDnD.Tk):
            def __init__(self):
                TkinterDnD.Tk.__init__(self)
                PaymentCheckerApp.__init__(self)
                # 注册拖拽
                self.drop_zone.drop_target_register(DND_FILES)
                self.drop_zone.dnd_bind("<<Drop>>", self._on_drop)

        app = DnDApp()
    except Exception:
        # 降级为普通Tk（不支持拖拽但功能完整）
        app = PaymentCheckerApp()

    # 窗口居中
    app.update_idletasks()
    w, h = 900, 680
    x = (app.winfo_screenwidth() - w) // 2
    y = (app.winfo_screenheight() - h) // 2
    app.geometry(f"{w}x{h}+{x}+{y}")

    app.mainloop()
