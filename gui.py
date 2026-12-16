#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据脱敏工具 v4
- 选择一个具体文件（.xlsx / .xlsm / .xls / .csv / .tsv）
- 按 sheet 读取表头，每个 sheet 单独勾选要脱敏的字段
- 输出到指定文件夹
- 手机号隐藏中间4位，身份证隐藏后8位，邮箱隐藏 @ 前最后4位
- 姓名/卡号/ID/银行卡/金融账号/物流单号/车牌号等用稳定编号 token，保留同源
"""
import os
import queue
import subprocess
import sys
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import desensitize_generic as core


class ScrollableFrame(ttk.Frame):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.canvas = tk.Canvas(self, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        self.inner.bind("<Configure>", self._on_inner_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

    def _on_inner_configure(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        self.canvas.itemconfigure(self.window_id, width=event.width)

    def _on_mousewheel(self, event):
        if event.delta:
            step = -1 * (event.delta // 120) if abs(event.delta) >= 120 else -1 if event.delta > 0 else 1
            self.canvas.yview_scroll(step, "units")

    def bind_wheel_recursive(self, widget=None):
        widget = widget if widget is not None else self
        widget.bind("<MouseWheel>", self._on_mousewheel, add="+")
        for child in widget.winfo_children():
            self.bind_wheel_recursive(child)


class App:
    def __init__(self, root):
        self.root = root
        self.root.title("数据脱敏工具 v4")
        self.root.geometry("1040x700")
        self.root.minsize(900, 620)

        style = ttk.Style()
        for theme in ("aqua" if sys.platform == "darwin" else "vista", "clam"):
            try:
                style.theme_use(theme)
                break
            except tk.TclError:
                continue

        self.file_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.keep_mapping_var = tk.BooleanVar(value=False)
        self.open_after_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="请选择要脱敏的 Excel / CSV / TSV 文件")
        self.busy = False
        self.file_info = None
        self.check_vars = {}       # sheet -> {列号: BooleanVar}
        self.column_meta = {}      # sheet -> {列号: column dict}
        self.sheet_tabs = {}
        self.result_queue = queue.Queue()

        self._build_ui()
        self._show_placeholder()

    # ---------------- UI ----------------
    def _build_ui(self):
        pad = {"padx": 12, "pady": 6}

        header = ttk.Frame(self.root)
        header.pack(fill="x", **pad)
        ttk.Label(header, text="数据脱敏工具 v4", font=("", 18, "bold")).pack(anchor="w")
        ttk.Label(
            header,
            text="离线运行 · 支持 xlsx/xlsm/xls/csv/tsv · 按 Sheet 勾选字段 · 原文件不改动",
            foreground="#555555",
        ).pack(anchor="w", pady=(2, 0))

        top = ttk.LabelFrame(self.root, text="文件")
        top.pack(fill="x", **pad)

        ttk.Label(top, text="待脱敏文件：").grid(row=0, column=0, sticky="w", padx=10, pady=8)
        self.file_entry = ttk.Entry(top, textvariable=self.file_var, state="readonly")
        self.file_entry.grid(row=0, column=1, sticky="ew", padx=6, pady=8)
        self.choose_file_btn = ttk.Button(top, text="选择文件…", command=self.choose_file)
        self.choose_file_btn.grid(row=0, column=2, padx=10, pady=8)

        ttk.Label(top, text="输出文件夹：").grid(row=1, column=0, sticky="w", padx=10, pady=8)
        self.output_entry = ttk.Entry(top, textvariable=self.output_var)
        self.output_entry.grid(row=1, column=1, sticky="ew", padx=6, pady=8)
        self.choose_output_btn = ttk.Button(top, text="选择文件夹…", command=self.choose_output)
        self.choose_output_btn.grid(row=1, column=2, padx=10, pady=8)
        top.columnconfigure(1, weight=1)

        options = ttk.Frame(self.root)
        options.pack(fill="x", padx=12)
        self.open_after_cb = ttk.Checkbutton(
            options, text="成功后打开输出文件夹", variable=self.open_after_var
        )
        self.open_after_cb.pack(side="left")
        self.keep_mapping_cb = ttk.Checkbutton(
            options, text="生成对照表（含原值，敏感；默认不勾）", variable=self.keep_mapping_var
        )
        self.keep_mapping_cb.pack(side="left", padx=18)

        legend = ttk.Label(
            self.root,
            text=(
                "表头按每个 Sheet 第一行读取。掩码规则：手机号保留前3后4；"
                "身份证保留前10位；邮箱隐藏 @ 前最后4位；姓名/卡号/ID 等替换为编号 token。"
                "不选中的字段保持原样。"
            ),
            foreground="#555555",
            wraplength=980,
        )
        legend.pack(fill="x", padx=16, pady=(0, 2))

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=6)

        controls = ttk.Frame(self.root)
        controls.pack(fill="x", padx=12, pady=(0, 6))
        self.start_btn = ttk.Button(controls, text="开始脱敏", command=lambda: self.start(dry_run=False))
        self.start_btn.pack(side="left")
        self.preview_btn = ttk.Button(controls, text="预演（不写文件）", command=lambda: self.start(dry_run=True))
        self.preview_btn.pack(side="left", padx=10)
        self.progress = ttk.Progressbar(controls, mode="indeterminate", length=180)
        self.progress.pack(side="right")

        self.status_label = ttk.Label(
            self.root, textvariable=self.status_var, relief="sunken", anchor="w", padding=(10, 5)
        )
        self.status_label.pack(fill="x", side="bottom")

        log_frame = ttk.LabelFrame(self.root, text="运行结果")
        log_frame.pack(fill="x", side="bottom", padx=12, pady=(0, 6))
        self.log = tk.Text(
            log_frame,
            wrap="word",
            height=5,
            font=("Menlo" if sys.platform == "darwin" else "Consolas", 10),
            state="disabled",
        )
        self.log.pack(fill="both", expand=True, padx=10, pady=8)

    def _show_placeholder(self):
        for tab in self.notebook.tabs():
            self.notebook.forget(tab)
        frame = ttk.Frame(self.notebook)
        label = ttk.Label(
            frame,
            text="请选择一个 .xlsx / .xlsm / .xls / .csv / .tsv 文件，这里会按 Sheet 显示表头和可勾选的字段。",
            foreground="#777777",
        )
        label.place(relx=0.5, rely=0.4, anchor="center")
        self.notebook.add(frame, text="未选择文件")

    def append_log(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text)
        self.log.see("end")
        self.log.configure(state="disabled")

    # ---------------- 选择文件/目录 ----------------
    def choose_file(self):
        if self.busy:
            return
        path = filedialog.askopenfilename(
            title="选择要脱敏的文件",
            filetypes=[
                ("Excel / CSV / TSV", "*.xlsx *.xlsm *.xls *.csv *.tsv"),
                ("Excel 工作簿", "*.xlsx *.xlsm"),
                ("Excel 97-2003", "*.xls"),
                ("CSV / TSV", "*.csv *.tsv"),
            ],
        )
        if path:
            self.load_file(path)

    def load_file(self, path):
        path = str(Path(path).expanduser().resolve())
        self.root.configure(cursor="watch")
        self.root.update_idletasks()
        try:
            info = core.inspect_file(path)
        except Exception as exc:
            messagebox.showerror("读取失败", str(exc))
            return
        finally:
            self.root.configure(cursor="")

        self.file_info = info
        self.file_var.set(path)
        file_path = Path(path)
        self.output_var.set(str(file_path.parent / (file_path.stem + "_脱敏")))
        self._build_tabs(info)
        if file_path.suffix.lower() == ".xls":
            self.status_var.set("已读取表头（.xls 将转为 .xlsx 输出），请确认每个 Sheet 要脱敏的字段")
        else:
            self.status_var.set("已读取表头，请确认每个 Sheet 要脱敏的字段")

    def choose_output(self):
        current = self.output_var.get().strip()
        initial = current if current and Path(current).is_dir() else str(Path.home())
        folder = filedialog.askdirectory(title="选择输出文件夹", initialdir=initial)
        if folder:
            self.output_var.set(folder)

    # ---------------- 按 Sheet 生成勾选页 ----------------
    def _build_tabs(self, info):
        for tab in self.notebook.tabs():
            self.notebook.forget(tab)
        self.check_vars = {}
        self.column_meta = {}
        self.sheet_tabs = {}

        if not info.get("sheets"):
            self._show_placeholder()
            return

        for sheet in info["sheets"]:
            name = sheet["name"]
            state = sheet.get("state", "visible")
            label = f"{name} · {sheet.get('row_count', 0)}行"
            if state and state != "visible":
                label += "（隐藏）"
            frame = ScrollableFrame(self.notebook)
            self.notebook.add(frame, text=label)
            self.sheet_tabs[name] = frame

            head = ttk.Frame(frame.inner)
            head.pack(fill="x", padx=10, pady=(10, 4))
            ttk.Label(head, text=f"工作表：{name}").pack(side="left")
            ttk.Button(
                head, text="全部不选", command=lambda s=name: self._set_sheet(s, False)
            ).pack(side="right", padx=5)
            ttk.Button(
                head, text="全选所有列", command=lambda s=name: self._set_sheet(s, True)
            ).pack(side="right")
            ttk.Button(
                head, text="全选敏感列", command=lambda s=name: self._select_defaults(s)
            ).pack(side="right", padx=5)

            columns = sheet.get("columns", [])
            if not columns:
                ttk.Label(frame.inner, text="该 Sheet 没有可识别的表头字段。", foreground="#777777").pack(
                    anchor="w", padx=12, pady=8
                )
                continue

            self.check_vars[name] = {}
            self.column_meta[name] = {}
            for col in columns:
                var = tk.BooleanVar(value=bool(col.get("default_selected")))
                self.check_vars[name][col["index"]] = var
                self.column_meta[name][col["index"]] = col
                row_frame = ttk.Frame(frame.inner)
                row_frame.pack(fill="x", padx=10, pady=2)
                ttk.Checkbutton(
                    row_frame,
                    text=f"{col['letter']}  {col['header']}",
                    variable=var,
                ).pack(side="left", anchor="w")
                ttk.Label(
                    row_frame,
                    text=col.get("label", ""),
                    foreground="#777777",
                ).pack(side="left", anchor="w", padx=12)

        if self.notebook.tabs():
            self.notebook.select(0)
        for frame in self.sheet_tabs.values():
            frame.bind_wheel_recursive()

    def _select_defaults(self, sheet_name):
        meta = self.column_meta.get(sheet_name, {})
        for idx, var in self.check_vars.get(sheet_name, {}).items():
            if meta.get(idx, {}).get("default_selected"):
                var.set(True)

    def _set_sheet(self, sheet_name, value):
        for var in self.check_vars.get(sheet_name, {}).values():
            var.set(value)

    # ---------------- 执行 ----------------
    def _snapshot_selections(self):
        selections = {}
        for sheet_name, vars_map in self.check_vars.items():
            selected = [idx for idx, var in vars_map.items() if var.get()]
            if selected:
                selections[sheet_name] = sorted(selected)
        return selections

    def set_busy(self, busy):
        self.busy = busy
        state = "disabled" if busy else "normal"
        self.choose_file_btn.configure(state=state)
        self.choose_output_btn.configure(state=state)
        self.start_btn.configure(state=state)
        self.preview_btn.configure(state=state)
        if busy:
            self.progress.start(10)
        else:
            self.progress.stop()

    def start(self, dry_run):
        if self.busy:
            return
        if not self.file_info:
            messagebox.showwarning("缺少文件", "请先选择一个要脱敏的文件。")
            return
        input_file = self.file_var.get().strip()
        if not Path(input_file).is_file():
            messagebox.showwarning("文件不存在", f"找不到：\n{input_file}")
            return
        output_dir = self.output_var.get().strip()
        if not output_dir:
            messagebox.showwarning("缺少输出目录", "请选择输出文件夹。")
            return
        output_path = Path(output_dir).expanduser()
        if not output_path.is_absolute():
            output_path = Path(input_file).resolve().parent / output_path
        output_dir = str(output_path.resolve())
        self.output_var.set(output_dir)
        if Path(output_dir).exists() and not Path(output_dir).is_dir():
            messagebox.showwarning("输出目录无效", f"这个路径不是文件夹：\n{output_dir}")
            return
        selections = self._snapshot_selections()
        if not selections:
            messagebox.showwarning("没有选择字段", "请至少勾选一个要脱敏的字段。")
            return

        if not dry_run:
            out_path = core.output_path_for(input_file, output_dir)
            if out_path.exists():
                if not messagebox.askyesno("覆盖确认", f"输出文件已存在，是否覆盖？\n\n{out_path}"):
                    return

        keep_mapping = bool(self.keep_mapping_var.get())
        self.set_busy(True)
        self.status_var.set("正在预演…" if dry_run else "正在脱敏…")
        self.append_log("\n" + "=" * 60 + "\n")
        self.append_log(("【预演】" if dry_run else "【脱敏】") + f" {Path(input_file).name}\n")

        def worker():
            try:
                result = core.run_file(
                    input_file,
                    output_dir,
                    selections,
                    dry_run=dry_run,
                    keep_mapping=keep_mapping,
                )
                self.result_queue.put(("ok", result, dry_run))
            except Exception as exc:
                detail = traceback.format_exc()
                self.result_queue.put(("error", str(exc), detail))

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(100, self._poll_result)

    def _poll_result(self):
        try:
            kind, payload, extra = self.result_queue.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_result)
            return
        if kind == "ok":
            self.finish(payload, extra)
        else:
            self.fail(payload, extra)

    def finish(self, result, dry_run):
        report = result["report"]
        counts = report.get("汇总", {}).get("替换次数", {})
        fallbacks = report.get("汇总", {}).get("回退整格token", {})
        mapping_path = result.get("mapping_path")

        if dry_run:
            self.append_log("预演完成（未写入文件）。\n")
        else:
            self.append_log(f"输出文件：{result.get('output')}\n")
        if counts:
            self.append_log(
                "替换统计：" + "；".join(f"{k} {v}" for k, v in counts.items()) + "\n"
            )
        else:
            self.append_log("没有发生替换。\n")
        if fallbacks:
            self.append_log("未匹配规则、回退为整格 token：" + str(fallbacks) + "\n")
        skipped_formula = report.get("汇总", {}).get("跳过公式单元格", 0)
        if skipped_formula:
            self.append_log(f"跳过公式单元格：{skipped_formula}（保留原公式）\n")
        if mapping_path:
            self.append_log(f"对照表：{mapping_path}\n")
        if not dry_run:
            self.append_log(
                "报告文件：" +
                str(Path(result["output"]).parent / (Path(result["output"]).stem + "_报告.json")) +
                "\n"
            )

        self.set_busy(False)
        if dry_run:
            self.status_var.set("预演完成（未写入文件）")
            return

        self.status_var.set("脱敏完成")
        if mapping_path:
            messagebox.showwarning(
                "对照表提示",
                "已生成含原值的对照表，请隔离保存：\n\n" + mapping_path,
            )
        else:
            messagebox.showinfo("完成", f"脱敏完成。\n\n{result.get('output')}")
        if self.open_after_var.get() and result.get("output"):
            self.open_folder(str(Path(result["output"]).parent))

    def fail(self, msg, detail):
        self.append_log("\n" + detail + "\n")
        self.set_busy(False)
        self.status_var.set("执行失败")
        messagebox.showerror("执行失败", msg)

    @staticmethod
    def open_folder(path):
        try:
            if sys.platform == "darwin":
                subprocess.run(["open", path], check=False)
            elif os.name == "nt":
                os.startfile(path)
            else:
                subprocess.run(["xdg-open", path], check=False)
        except Exception:
            pass


def main():
    root = tk.Tk()
    app = App(root)
    if len(sys.argv) >= 2 and Path(sys.argv[1]).is_file():
        app.load_file(sys.argv[1])
    root.mainloop()


if __name__ == "__main__":
    main()
