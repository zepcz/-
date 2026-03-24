# -*- coding: utf-8 -*-
"""
档案管理器 — 按期次管理审核材料
功能：
  - 将每次审核的原始压缩包 + Excel + Word 报告归档到指定目录
  - 提供人工备注（在 notes.txt 里记录）
  - 图形化界面，可浏览各期数据、打开文件、添加备注
"""
import sys
import os
import shutil
import json
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext


# ─────────────────────────────────────────────────────────
#  档案目录结构
#
#  D:\支付优化\档案\
#    2026_04_张医生\
#      原始材料\张医生_2026年4月.zip
#      输出\支付明细_张医生_20260401.xlsx
#      输出\审核报告_张医生_20260401.docx
#      notes.json       ← 人工备注+元数据
#    2026_04_李医生\
#      ...
# ─────────────────────────────────────────────────────────

ARCHIVE_ROOT = Path("D:/支付优化/档案")


def ensure_archive_root():
    ARCHIVE_ROOT.mkdir(parents=True, exist_ok=True)


def _period_dir(doctor_name: str, period_label: str) -> Path:
    """返回期次目录路径，如：D:/支付优化/档案/2026_04_张医生"""
    safe = period_label.replace(" ", "_").replace("/", "_").replace("\\", "_")
    return ARCHIVE_ROOT / f"{safe}_{doctor_name}"


def archive_files(
    doctor_name: str,
    period_label: str,          # 例如 "2026_04"
    archive_path: str = None,   # 原始压缩包
    excel_path: str  = None,    # 输出Excel
    docx_path: str   = None,    # 输出Word
    notes: str = "",
    audit_result: str = "",     # "通过" / "未通过"
) -> str:
    """
    将本次审核文件归档到期次目录，返回期次目录路径
    """
    ensure_archive_root()
    period_dir = _period_dir(doctor_name, period_label)
    raw_dir  = period_dir / "原始材料"
    out_dir  = period_dir / "输出"
    raw_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    copied = []
    if archive_path and Path(archive_path).exists():
        dst = raw_dir / Path(archive_path).name
        if str(Path(archive_path).resolve()) != str(dst.resolve()):
            shutil.copy2(archive_path, dst)
        copied.append(str(dst))

    if excel_path and Path(excel_path).exists():
        dst = out_dir / Path(excel_path).name
        if str(Path(excel_path).resolve()) != str(dst.resolve()):
            shutil.copy2(excel_path, dst)
        copied.append(str(dst))

    if docx_path and Path(docx_path).exists():
        dst = out_dir / Path(docx_path).name
        if str(Path(docx_path).resolve()) != str(dst.resolve()):
            shutil.copy2(docx_path, dst)
        copied.append(str(dst))

    # 写 notes.json
    notes_path = period_dir / "notes.json"
    meta = {}
    if notes_path.exists():
        try:
            meta = json.loads(notes_path.read_text(encoding="utf-8"))
        except Exception:
            meta = {}

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    entry = {
        "time":         now,
        "doctor":       doctor_name,
        "period":       period_label,
        "audit_result": audit_result,
        "notes":        notes,
        "files":        copied,
    }
    if "history" not in meta:
        meta["history"] = []
    meta["history"].insert(0, entry)
    meta["latest"] = entry

    notes_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    return str(period_dir)


def list_archives() -> list:
    """列出所有已归档的期次"""
    ensure_archive_root()
    results = []
    for d in sorted(ARCHIVE_ROOT.iterdir(), reverse=True):
        if not d.is_dir():
            continue
        notes_path = d / "notes.json"
        meta = {}
        if notes_path.exists():
            try:
                meta = json.loads(notes_path.read_text(encoding="utf-8"))
            except Exception:
                pass
        latest = meta.get("latest", {})

        raw_files = list((d / "原始材料").iterdir()) if (d / "原始材料").exists() else []
        out_files = list((d / "输出").iterdir()) if (d / "输出").exists() else []

        results.append({
            "dir":          str(d),
            "name":         d.name,
            "doctor":       latest.get("doctor", "-"),
            "period":       latest.get("period", "-"),
            "audit_result": latest.get("audit_result", "-"),
            "time":         latest.get("time", "-"),
            "notes":        latest.get("notes", ""),
            "raw_files":    [str(f) for f in raw_files],
            "out_files":    [str(f) for f in out_files],
        })
    return results


def save_note(dir_path: str, note: str):
    """更新人工备注"""
    notes_path = Path(dir_path) / "notes.json"
    meta = {}
    if notes_path.exists():
        try:
            meta = json.loads(notes_path.read_text(encoding="utf-8"))
        except Exception:
            meta = {}
    if "latest" not in meta:
        meta["latest"] = {}
    meta["latest"]["notes"] = note
    notes_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")


# ─────────────────────────────────────────────────────────
#  图形界面
# ─────────────────────────────────────────────────────────

class ArchiveManager(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("支付材料档案管理器")
        self.geometry("1100x680")
        self.configure(bg="#1e1e2e")
        self.resizable(True, True)
        self._build_ui()
        self._refresh()

    def _build_ui(self):
        # ── 顶栏 ──────────────────────────────────────
        top = tk.Frame(self, bg="#12122a", pady=8)
        top.pack(fill=tk.X)
        tk.Label(top, text="  支付材料档案管理器", bg="#12122a",
                 fg="#7ecfff", font=("Microsoft YaHei", 14, "bold")).pack(side=tk.LEFT)
        tk.Button(top, text="+ 手动归档文件", bg="#2e75b6", fg="white",
                  font=("Microsoft YaHei", 10), relief=tk.FLAT,
                  command=self._manual_archive, padx=12).pack(side=tk.RIGHT, padx=10)
        tk.Button(top, text="刷新", bg="#444466", fg="white",
                  font=("Microsoft YaHei", 10), relief=tk.FLAT,
                  command=self._refresh, padx=10).pack(side=tk.RIGHT, padx=4)

        # ── 主分割 ────────────────────────────────────
        main = tk.PanedWindow(self, orient=tk.HORIZONTAL,
                               bg="#1e1e2e", sashwidth=4)
        main.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        # 左侧：期次列表
        left_frame = tk.Frame(main, bg="#1e1e2e")
        main.add(left_frame, width=380)

        tk.Label(left_frame, text="期次列表", bg="#1e1e2e",
                 fg="#aaaacc", font=("Microsoft YaHei", 10, "bold")).pack(anchor=tk.W)

        cols = ("医生", "期次", "审核结果", "时间")
        self.tree = ttk.Treeview(left_frame, columns=cols,
                                  show="headings", height=28)
        col_w = {"医生": 80, "期次": 80, "审核结果": 80, "时间": 130}
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=col_w[c], anchor=tk.CENTER)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview",
                         background="#252540", foreground="#ccccee",
                         fieldbackground="#252540", rowheight=24,
                         font=("Microsoft YaHei", 9))
        style.configure("Treeview.Heading",
                         background="#2e3060", foreground="white",
                         font=("Microsoft YaHei", 9, "bold"))
        style.map("Treeview", background=[("selected", "#3a5a9a")])

        self.tree.tag_configure("pass",  foreground="#88ee88")
        self.tree.tag_configure("fail",  foreground="#ff8888")
        self.tree.tag_configure("other", foreground="#cccccc")

        sb = ttk.Scrollbar(left_frame, orient=tk.VERTICAL,
                            command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        # 右侧：详情面板
        right_frame = tk.Frame(main, bg="#1e1e2e")
        main.add(right_frame)

        # 详情区
        detail_lbl = tk.Label(right_frame, text="详情", bg="#1e1e2e",
                               fg="#aaaacc", font=("Microsoft YaHei", 10, "bold"))
        detail_lbl.pack(anchor=tk.W)

        self.detail_text = scrolledtext.ScrolledText(
            right_frame, height=10, bg="#252540", fg="#ccccee",
            font=("Consolas", 9), relief=tk.FLAT, state=tk.DISABLED)
        self.detail_text.pack(fill=tk.X, padx=2, pady=4)

        # 文件列表
        tk.Label(right_frame, text="文件列表（双击打开）", bg="#1e1e2e",
                 fg="#aaaacc", font=("Microsoft YaHei", 10, "bold")).pack(anchor=tk.W)

        self.file_listbox = tk.Listbox(right_frame, bg="#252540", fg="#ccccee",
                                        font=("Consolas", 9), height=8,
                                        selectbackground="#3a5a9a", relief=tk.FLAT)
        self.file_listbox.pack(fill=tk.X, padx=2, pady=4)
        self.file_listbox.bind("<Double-Button-1>", self._open_file)

        # 备注区
        tk.Label(right_frame, text="人工备注（修改后点保存）", bg="#1e1e2e",
                 fg="#aaaacc", font=("Microsoft YaHei", 10, "bold")).pack(anchor=tk.W)

        self.notes_text = scrolledtext.ScrolledText(
            right_frame, height=6, bg="#252540", fg="#ffffcc",
            font=("Microsoft YaHei", 9), relief=tk.FLAT)
        self.notes_text.pack(fill=tk.BOTH, expand=True, padx=2, pady=4)

        btn_row = tk.Frame(right_frame, bg="#1e1e2e")
        btn_row.pack(fill=tk.X, pady=4)
        tk.Button(btn_row, text="保存备注", bg="#2e75b6", fg="white",
                  font=("Microsoft YaHei", 10), relief=tk.FLAT,
                  command=self._save_note, padx=12).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_row, text="打开档案文件夹", bg="#444466", fg="white",
                  font=("Microsoft YaHei", 10), relief=tk.FLAT,
                  command=self._open_dir, padx=10).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_row, text="🗑 删除此档案", bg="#8b2222", fg="white",
                  font=("Microsoft YaHei", 10), relief=tk.FLAT,
                  command=self._delete_archive, padx=10).pack(side=tk.RIGHT, padx=4)

        self._current_dir = None
        self._archives = []

    def _refresh(self):
        self._archives = list_archives()
        self.tree.delete(*self.tree.get_children())
        for a in self._archives:
            result = a.get("audit_result", "-")
            tag = "pass" if "通过" in result else ("fail" if "未通过" in result else "other")
            self.tree.insert("", tk.END,
                              values=(a["doctor"], a["period"], result, a["time"][:16]),
                              iid=a["dir"], tags=(tag,))

    def _on_select(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        dir_path = sel[0]
        self._current_dir = dir_path
        archive = next((a for a in self._archives if a["dir"] == dir_path), None)
        if not archive:
            return

        # 填详情
        self.detail_text.config(state=tk.NORMAL)
        self.detail_text.delete(1.0, tk.END)
        lines = [
            f"医生：{archive['doctor']}",
            f"期次：{archive['period']}",
            f"审核结果：{archive['audit_result']}",
            f"时间：{archive['time']}",
            f"目录：{archive['dir']}",
        ]
        self.detail_text.insert(tk.END, "\n".join(lines))
        self.detail_text.config(state=tk.DISABLED)

        # 填文件列表
        self.file_listbox.delete(0, tk.END)
        all_files = archive["raw_files"] + archive["out_files"]
        for f in all_files:
            self.file_listbox.insert(tk.END, f"  {Path(f).name}  [{Path(f).parent.name}]")
        self._current_files = all_files

        # 填备注
        self.notes_text.delete(1.0, tk.END)
        self.notes_text.insert(tk.END, archive.get("notes", ""))

    def _open_file(self, event):
        idx = self.file_listbox.curselection()
        if not idx or not hasattr(self, "_current_files"):
            return
        fpath = self._current_files[idx[0]]
        if Path(fpath).exists():
            os.startfile(fpath)
        else:
            messagebox.showerror("错误", f"文件不存在：\n{fpath}")

    def _save_note(self):
        if not self._current_dir:
            messagebox.showwarning("提示", "请先选择一条记录")
            return
        note = self.notes_text.get(1.0, tk.END).strip()
        save_note(self._current_dir, note)
        # 刷新本地缓存
        for a in self._archives:
            if a["dir"] == self._current_dir:
                a["notes"] = note
        messagebox.showinfo("已保存", "备注已更新")

    def _open_dir(self):
        if not self._current_dir:
            messagebox.showwarning("提示", "请先选择一条记录")
            return
        if Path(self._current_dir).exists():
            os.startfile(self._current_dir)
        else:
            messagebox.showerror("错误", f"目录不存在：{self._current_dir}")

    def _delete_archive(self):
        """删除选中的档案目录（程序生成的输出文件），原始源文件保留不动"""
        if not self._current_dir:
            messagebox.showwarning("提示", "请先选择一条记录")
            return
        archive = next((a for a in self._archives if a["dir"] == self._current_dir), None)
        name = archive["name"] if archive else self._current_dir

        confirm = messagebox.askyesno(
            "确认删除",
            f"将永久删除档案：\n\n【档案】{name}\n\n原始源文件不受影响，仅删除程序生成的档案目录。\n此操作不可撤销，确定要删除吗？",
            icon="warning"
        )
        if not confirm:
            return

        errors = []
        # 只删除档案目录（含生成的Excel、Word、截图等输出文件）
        try:
            shutil.rmtree(self._current_dir, ignore_errors=False)
        except Exception as e:
            errors.append(f"档案目录: {e}")

        self._current_dir = None
        self.detail_text.config(state=tk.NORMAL)
        self.detail_text.delete(1.0, tk.END)
        self.detail_text.config(state=tk.DISABLED)
        self.file_listbox.delete(0, tk.END)
        self.notes_text.delete(1.0, tk.END)
        self._refresh()

        if errors:
            messagebox.showwarning(
                "部分删除失败",
                f"档案「{name}」已删除，但以下文件删除失败：\n" + "\n".join(errors)
            )
        else:
            messagebox.showinfo("已删除", f"档案「{name}」已成功删除（原始源文件已保留）")

    def _manual_archive(self):
        """手动归档：选择文件并指定期次"""
        dlg = _ManualArchiveDialog(self)
        self.wait_window(dlg)
        self._refresh()


class _ManualArchiveDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("手动归档")
        self.geometry("520x420")
        self.configure(bg="#1e1e2e")
        self.resizable(False, False)
        self._build()

    def _build(self):
        def lbl(text):
            tk.Label(self, text=text, bg="#1e1e2e", fg="#aaaacc",
                     font=("Microsoft YaHei", 9)).pack(anchor=tk.W, padx=16, pady=(8, 0))

        def entry_row():
            e = tk.Entry(self, bg="#252540", fg="white", insertbackground="white",
                          font=("Microsoft YaHei", 10), relief=tk.FLAT)
            e.pack(fill=tk.X, padx=16, ipady=4)
            return e

        lbl("医生姓名")
        self.doctor_e = entry_row()

        lbl("期次标签（如 2026_04）")
        self.period_e = entry_row()

        lbl("审核结果")
        self.result_e = entry_row()
        self.result_e.insert(0, "通过")

        for label, attr in [
            ("原始压缩包（zip/rar）", "archive_v"),
            ("支付明细Excel", "excel_v"),
            ("审核Word报告", "docx_v"),
        ]:
            lbl(label)
            var = tk.StringVar()
            setattr(self, attr, var)
            row = tk.Frame(self, bg="#1e1e2e")
            row.pack(fill=tk.X, padx=16)
            e = tk.Entry(row, textvariable=var, bg="#252540", fg="white",
                          insertbackground="white", font=("Microsoft YaHei", 9),
                          relief=tk.FLAT)
            e.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=3)
            tk.Button(row, text="浏览", bg="#444466", fg="white",
                       font=("Microsoft YaHei", 9), relief=tk.FLAT,
                       command=lambda v=var, lbl=label: self._browse(v, lbl)).pack(
                           side=tk.LEFT, padx=4)

        lbl("备注")
        self.notes_e = tk.Text(self, height=3, bg="#252540", fg="#ffffcc",
                                font=("Microsoft YaHei", 9), relief=tk.FLAT)
        self.notes_e.pack(fill=tk.X, padx=16)

        tk.Button(self, text="确认归档", bg="#2e75b6", fg="white",
                   font=("Microsoft YaHei", 10, "bold"), relief=tk.FLAT,
                   command=self._do_archive, pady=6).pack(pady=12)

    def _browse(self, var, label):
        if "压缩" in label:
            ft = [("压缩文件", "*.zip *.rar"), ("所有文件", "*.*")]
        elif "Excel" in label:
            ft = [("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        elif "Word" in label:
            ft = [("Word文件", "*.docx"), ("所有文件", "*.*")]
        else:
            ft = [("所有文件", "*.*")]
        path = filedialog.askopenfilename(filetypes=ft)
        if path:
            var.set(path)

    def _do_archive(self):
        doctor = self.doctor_e.get().strip()
        period = self.period_e.get().strip()
        if not doctor or not period:
            messagebox.showerror("错误", "医生姓名和期次标签不能为空")
            return
        try:
            result = archive_files(
                doctor_name    = doctor,
                period_label   = period,
                archive_path   = self.archive_v.get() or None,
                excel_path     = self.excel_v.get()   or None,
                docx_path      = self.docx_v.get()    or None,
                notes          = self.notes_e.get(1.0, tk.END).strip(),
                audit_result   = self.result_e.get().strip(),
            )
            messagebox.showinfo("归档成功", f"已归档至：\n{result}")
            self.destroy()
        except Exception as e:
            messagebox.showerror("归档失败", str(e))


if __name__ == "__main__":
    app = ArchiveManager()
    app.mainloop()
