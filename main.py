import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
import random
import csv
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook
from openpyxl import Workbook

MAX_DISPLAY = 30  # 滚动/定格最多显示 30 人


def read_names_from_excel(file_path: str) -> list[str]:
    """
    读取 Excel 名单：
    - 优先找表头为：姓名 / 名字 / Name / name 的列
    - 找不到则默认读第一列
    - 自动去空、去重（保留顺序）
    """
    wb = load_workbook(file_path, read_only=True, data_only=True)
    ws = wb.active

    header = []
    try:
        for cell in ws[1]:
            header.append(str(cell.value).strip() if cell.value is not None else "")
    except Exception:
        header = []

    name_col_idx = None
    for i, h in enumerate(header):
        if h in ("姓名", "名字", "Name", "name"):
            name_col_idx = i + 1
            break

    if name_col_idx is None:
        name_col_idx = 1

    names = []

    # 假设第一行是表头：从第2行读
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=name_col_idx).value
        if v is None:
            continue
        s = str(v).strip()
        if s:
            names.append(s)

    # 如果读不到：从第1行读（可能无表头）
    if not names:
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=name_col_idx).value
            if v is None:
                continue
            s = str(v).strip()
            if s:
                names.append(s)

    # 去重但保留顺序
    seen = set()
    deduped = []
    for n in names:
        if n not in seen:
            seen.add(n)
            deduped.append(n)

    return deduped


def export_rows_to_file(save_path: str, sheet_title: str, rows: list[tuple]):
    """
    根据扩展名导出 CSV 或 XLSX
    """
    p = Path(save_path)
    ext = p.suffix.lower()

    if ext == ".csv":
        with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            for row in rows:
                w.writerow(list(row))
    elif ext == ".xlsx":
        wb = Workbook()
        ws = wb.active
        ws.title = (sheet_title or "Sheet1")[:31]
        for row in rows:
            ws.append(list(row))
        wb.save(save_path)
    else:
        raise ValueError("请使用 .csv 或 .xlsx 作为文件扩展名")


class App(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("抽取名单（Windows 64位 EXE）")
        self.geometry("1020x720")
        self.resizable(False, False)

        # 数据
        self.all_names: list[str] = []
        self.drawn: list[str] = []
        self.current_screen: list[str] = []
        self.last_picked: list[str] = []

        # 定时器
        self.rolling = False
        self.roll_job = None

        self._build_ui()

    def _build_ui(self):
        style = ttk.Style()

        # Windows 下优先用系统主题（可用的就用）
        for theme in ("vista", "xpnative", "winnative"):
            try:
                style.theme_use(theme)
                break
            except Exception:
                pass

        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        # ===== 顶部控制区 =====
        top = ttk.Frame(root)
        top.pack(fill="x")

        ttk.Button(top, text="导入Excel名单", command=self.load_excel, width=14).pack(side="left")

        ttk.Label(top, text="抽取人数：").pack(side="left", padx=(14, 6))
        self.count_var = tk.StringVar(value="10")
        ttk.Entry(top, textvariable=self.count_var, width=6).pack(side="left")

        self.start_btn = ttk.Button(top, text="开始", command=self.start_roll, width=10, state="disabled")
        self.start_btn.pack(side="left", padx=(16, 6))

        self.stop_btn = ttk.Button(top, text="结束（定格）", command=self.stop_and_freeze, width=12, state="disabled")
        self.stop_btn.pack(side="left", padx=6)

        ttk.Button(top, text="重置", command=self.reset, width=10).pack(side="left", padx=(16, 6))

        ttk.Separator(root).pack(fill="x", pady=10)

        # ===== 中部：横向卡片滚动区 =====
        mid = ttk.Frame(root)
        mid.pack(fill="x", expand=False)

        self.title_label = ttk.Label(
            mid,
            text=f"滚动显示（最多 {MAX_DISPLAY} 人，结束时定格）：",
            font=("Segoe UI", 12, "bold")
        )
        self.title_label.pack(anchor="w")

        self.card_area = ttk.Frame(mid)
        self.card_area.pack(fill="x", pady=(10, 8))

        self.status = ttk.Label(mid, text="未导入名单", font=("Segoe UI", 10))
        self.status.pack(anchor="w", pady=(2, 0))

        ttk.Separator(root).pack(fill="x", pady=10)

        # ===== 下部：结果显示窗口 =====
        bottom = ttk.Frame(root)
        bottom.pack(fill="both", expand=True)

        ttk.Label(bottom, text="累计抽取结果：", font=("Segoe UI", 12, "bold")).pack(anchor="w")

        self.result_list = tk.Listbox(bottom, height=12, font=("Consolas", 11))
        self.result_list.pack(fill="both", expand=True, pady=(8, 10))

        # ===== 最下：导出功能 =====
        export_bar = ttk.Frame(root)
        export_bar.pack(fill="x")

        ttk.Button(export_bar, text="导出本次结果", command=self.export_last_picked).pack(side="left")
        ttk.Button(export_bar, text="导出累计结果", command=self.export_all_drawn).pack(side="left", padx=10)

        self._render_cards(["（请先导入Excel）"])

    # ---------- 工具 ----------
    def _get_requested_n(self) -> int:
        try:
            n = int(self.count_var.get().strip())
        except Exception:
            raise ValueError("抽取人数必须是整数")
        if n <= 0:
            raise ValueError("抽取人数必须大于 0")
        return n

    def _remaining_names(self) -> list[str]:
        drawn_set = set(self.drawn)
        return [x for x in self.all_names if x not in drawn_set]

    def _clear_cards(self):
        for w in self.card_area.winfo_children():
            w.destroy()

    def _render_cards(self, names: list[str]):
        """
        横向卡片展示：最多 MAX_DISPLAY 张
        """
        self._clear_cards()
        names = names[:MAX_DISPLAY]
        n = max(1, len(names))

        cols = min(10, n)  # 一行最多 10 列，超过自动换行
        for c in range(cols):
            self.card_area.columnconfigure(c, weight=1, uniform="col")

        font = ("Segoe UI", 14, "bold")
        pad_x, pad_y = 8, 8

        for i, name in enumerate(names):
            r = i // cols
            c = i % cols
            lbl = tk.Label(
                self.card_area,
                text=name,
                font=font,
                padx=10,
                pady=10,
                relief="groove",
                bd=2,
                bg="#ffffff",
                fg="#111111",
                anchor="center"
            )
            lbl.grid(row=r, column=c, padx=pad_x, pady=pad_y, sticky="nsew")

    def _effective_n(self) -> int:
        """
        实际用于滚动/定格的 N：
        - 输入 N
        - 限制 <= MAX_DISPLAY
        - 限制 <= remaining
        """
        n = self._get_requested_n()
        n = min(n, MAX_DISPLAY)
        remaining = self._remaining_names()
        if not remaining:
            return 0
        return min(n, len(remaining))

    def _default_export_name(self, prefix: str) -> str:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        return f"{prefix}_{ts}.xlsx"

    # ---------- 业务 ----------
    def load_excel(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        if not file_path:
            return

        try:
            names = read_names_from_excel(file_path)
            if not names:
                messagebox.showerror("读取失败", "未读取到姓名。请确认Excel中有姓名列（建议列名为“姓名”）。")
                return

            self.all_names = names
            self.drawn = []
            self.current_screen = []
            self.last_picked = []

            self.result_list.delete(0, tk.END)
            self._render_cards(["已导入名单，点击“开始”滚动"])

            self.start_btn.config(state="normal")
            self.stop_btn.config(state="disabled")

            self.status.config(text=f"已导入：{Path(file_path).name} | 总人数：{len(self.all_names)}")
        except Exception as e:
            messagebox.showerror("错误", f"读取Excel失败：\n{e}")

    def _roll_once(self):
        if not self.rolling or not self.all_names:
            return

        try:
            n = self._effective_n()
        except ValueError as e:
            messagebox.showerror("输入错误", str(e))
            self.rolling = False
            self.start_btn.config(state="normal")
            self.stop_btn.config(state="disabled")
            return

        remaining = self._remaining_names()
        if not remaining:
            messagebox.showinfo("提示", "名单已全部抽完。点击“重置”可重新抽取。")
            self.rolling = False
            self.start_btn.config(state="normal")
            self.stop_btn.config(state="disabled")
            return

        if n <= 0:
            messagebox.showinfo("提示", "没有剩余可抽取人员。")
            self.rolling = False
            self.start_btn.config(state="normal")
            self.stop_btn.config(state="disabled")
            return

        self.current_screen = random.sample(remaining, n)
        self._render_cards(self.current_screen)

        self.roll_job = self.after(60, self._roll_once)

    def start_roll(self):
        if not self.all_names:
            messagebox.showwarning("提示", "请先导入Excel名单。")
            return

        try:
            n_req = self._get_requested_n()
        except ValueError as e:
            messagebox.showerror("输入错误", str(e))
            return

        remaining = self._remaining_names()
        if not remaining:
            messagebox.showinfo("提示", "名单已全部抽完。点击“重置”可重新抽取。")
            return

        n_eff = min(n_req, MAX_DISPLAY, len(remaining))
        tip = f"抽取人数：{n_eff}"
        if n_req > MAX_DISPLAY:
            tip += f"（已按最多 {MAX_DISPLAY} 人）"

        self.rolling = True
        self.start_btn.config(state="disabled")
        self.stop_btn.config(state="normal")
        self.status.config(text=f"滚动中…（点击“结束（定格）”）| {tip} | 剩余：{len(remaining)} / 总：{len(self.all_names)}")
        self._roll_once()

    def stop_and_freeze(self):
        if not self.rolling:
            return

        self.rolling = False
        if self.roll_job is not None:
            try:
                self.after_cancel(self.roll_job)
            except Exception:
                pass
            self.roll_job = None

        if not self.current_screen:
            messagebox.showinfo("提示", "当前屏幕没有可定格的名单，请先点击“开始”。")
            self.start_btn.config(state="normal")
            self.stop_btn.config(state="disabled")
            return

        picked = self.current_screen[:MAX_DISPLAY]

        drawn_set = set(self.drawn)
        picked = [x for x in picked if x not in drawn_set]
        if not picked:
            messagebox.showinfo("提示", "当前屏幕名单都已抽过，请再滚动一下再结束。")
            self.start_btn.config(state="normal")
            self.stop_btn.config(state="disabled")
            return

        self.drawn.extend(picked)
        self.last_picked = picked[:]

        self._render_cards(picked)

        self.result_list.delete(0, tk.END)
        for i, name in enumerate(self.drawn, start=1):
            self.result_list.insert(tk.END, f"{i:03d}. {name}")

        remaining = self._remaining_names()
        self.start_btn.config(state="normal")
        self.stop_btn.config(state="disabled")
        self.status.config(text=f"本次定格 {len(picked)} 人 | 已抽 {len(self.drawn)} / {len(self.all_names)} | 剩余 {len(remaining)}")

    def reset(self):
        self.rolling = False
        if self.roll_job is not None:
            try:
                self.after_cancel(self.roll_job)
            except Exception:
                pass
            self.roll_job = None

        self.drawn = []
        self.current_screen = []
        self.last_picked = []

        self.result_list.delete(0, tk.END)

        if self.all_names:
            self._render_cards(["已重置，点击“开始”滚动"])
            self.start_btn.config(state="normal")
            self.stop_btn.config(state="disabled")
            self.status.config(text=f"已重置 | 总人数：{len(self.all_names)}")
        else:
            self._render_cards(["（请先导入Excel）"])
            self.start_btn.config(state="disabled")
            self.stop_btn.config(state="disabled")
            self.status.config(text="未导入名单")

    # ---------- 导出 ----------
    def export_last_picked(self):
        if not self.last_picked:
            messagebox.showinfo("提示", "暂无“本次结果”。请先开始并结束定格一次。")
            return

        save_path = filedialog.asksaveasfilename(
            title="导出本次抽取结果（保存为 .xlsx 或 .csv）",
            initialfile=self._default_export_name("本次抽取结果"),
            defaultextension=".xlsx",
            filetypes=[("Excel (.xlsx)", "*.xlsx"), ("CSV (.csv)", "*.csv")]
        )
        if not save_path:
            return

        try:
            rows = [("序号", "姓名")]
            for i, name in enumerate(self.last_picked, start=1):
                rows.append((i, name))
            export_rows_to_file(save_path, "本次结果", rows)
            messagebox.showinfo("导出成功", f"已导出：\n{save_path}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    def export_all_drawn(self):
        if not self.drawn:
            messagebox.showinfo("提示", "暂无累计结果可导出。")
            return

        save_path = filedialog.asksaveasfilename(
            title="导出累计抽取结果（保存为 .xlsx 或 .csv）",
            initialfile=self._default_export_name("累计抽取结果"),
            defaultextension=".xlsx",
            filetypes=[("Excel (.xlsx)", "*.xlsx"), ("CSV (.csv)", "*.csv")]
        )
        if not save_path:
            return

        try:
            rows = [("序号", "姓名")]
            for i, name in enumerate(self.drawn, start=1):
                rows.append((i, name))
            export_rows_to_file(save_path, "累计结果", rows)
            messagebox.showinfo("导出成功", f"已导出：\n{save_path}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))


if __name__ == "__main__":
    App().mainloop()

