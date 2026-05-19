import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import List, Optional

import win32com.client as win32


def excel_to_pdf_one_page(
    xlsx_path: str,
    pdf_path: str,
    left_footer_text: str = "FROM EQP-0052-07",
    middle_footer_text: str = "PART IV-A-" + "&P",
    right_footer_text: str = "Effective Date: JAN/20/2025",
    first_page_number: int = 1,
    r2_text: Optional[str] = None,
):
    """
    功能：
    - 固定使用 ActiveSheet
    - 每頁重複列印 Header 區：A1:R4（含圖片/Shapes）
    - 欄位塞同一頁寬：FitToPagesWide=1
    - Rows 自動分頁：FitToPagesTall=False
    - 邊界以「公分」設定
    - Footer：左/中(含頁碼)/右，微軟正黑體 12pt
    - 方向：Landscape（橫向）

    需求：Windows + 已安裝 Excel + pip install pywin32
    """

    xlsx_path = os.path.abspath(xlsx_path)
    pdf_path = os.path.abspath(pdf_path)

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    wb = None
    try:
        wb = excel.Workbooks.Open(xlsx_path)
        ws = wb.ActiveSheet

        if r2_text is not None and r2_text.strip():
            r2_cell = ws.Range("R2")
            r2_cell.MergeArea.Cells(1, 1).Value = r2_text

        ps = ws.PageSetup
        # ========= 頁碼起始（讓 &P 從指定數字開始） =========
        # Excel 常數：xlDownThenOver = 1, xlOverThenDown = 2
        ps.Order = 1

        # FirstPageNumber：-4105 表示自動；給正整數則固定從該數開始
        if first_page_number is None:
            ps.FirstPageNumber = -4105  # xlAutomatic
        else:
            n = int(first_page_number)
            if n < 1:
                n = 1
            ps.FirstPageNumber = n

        # ========= 版面穩定化（降低偏移差異） =========
        ps.CenterHorizontally = False
        ps.CenterVertically = False

        # 方向：xlLandscape = 2
        ps.Orientation = 2

        # 欄位塞一頁寬；列不限制頁數
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = False

        # ========= Header：每頁重複列印 A1:R4（列 1~4） =========
        # (1) 設定每頁重複列印的標題列
        # ps.PrintTitleRows = "$1:$4"

        # (2) PrintArea：強制從 A1 開始，避免 UsedRange 從第 5 列才起算導致 header 沒被包含
        used = ws.UsedRange
        last_row = used.Row + used.Rows.Count - 1
        last_col = used.Column + used.Columns.Count - 1
        bottom_right = ws.Cells(last_row, last_col).Address  # 例如 "$R$120"
        bottom_right = bottom_right.replace("$", "")         # 變成 "R120"
        ps.PrintArea = f"A1:{bottom_right}"

        # (3) 保險：確保所有 Shapes（含圖片）會列印
        try:
            for shp in ws.Shapes:
                try:
                    shp.PrintObject = True
                except Exception:
                    pass
        except Exception:
            # 部分情況 ws.Shapes 存取可能受保護/相容性影響
            pass

        # ========= 自訂邊界（公分） =========
        # 你最新的設定（看起來你在調左右邊界）
        ps.TopMargin    = excel.CentimetersToPoints(1.0)   # T
        ps.HeaderMargin = excel.CentimetersToPoints(1.0)   # A (Header)
        ps.LeftMargin   = excel.CentimetersToPoints(0.6)   # L
        ps.RightMargin  = excel.CentimetersToPoints(0.35)  # R
        ps.BottomMargin = excel.CentimetersToPoints(3.1)   # B
        ps.FooterMargin = excel.CentimetersToPoints(0.8)   # F

        # ========= Footer：微軟正黑體 12pt =========
        font_tag = '&"微軟正黑體"&12'
        # 只有使用者有輸入才覆蓋；留空則保留原 Excel footer
        if left_footer_text is not None and left_footer_text.strip():
            ps.LeftFooter = font_tag + left_footer_text

        if middle_footer_text is not None and middle_footer_text.strip():
            ps.CenterFooter = font_tag + middle_footer_text

        if right_footer_text is not None and right_footer_text.strip():
            ps.RightFooter = font_tag + right_footer_text

        # ========= 匯出 PDF =========
        xlTypePDF = 0
        ws.ExportAsFixedFormat(
            Type=xlTypePDF,
            Filename=pdf_path,
            Quality=0,  # 0=standard
            IncludeDocProperties=True,
            IgnorePrintAreas=False,  # 依照 PrintArea + PrintTitleRows
            OpenAfterPublish=False
        )

    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            excel.Quit()
        except Exception:
            pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel → PDF Converter (pywin32 + Excel)")
        self.geometry("680x660")
        self.minsize(680, 660)

        self.xlsx_files: List[str] = []
        self.output_dir: str = ""

        self.left_footer_var = tk.StringVar(value="FROM EQP-0052-07")
        self.middle_footer_var = tk.StringVar(value="PART IV-A-" + "&P")
        self.right_footer_var = tk.StringVar(value="Effective Date: JAN/20/2025")
        self.first_page_var = tk.StringVar(value="1")
        self.r2_text_var = tk.StringVar(value="")

        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 10, "pady": 8}

        # 1) 選檔
        frm_files = ttk.LabelFrame(self, text="1) 選取 XLSX 檔案（可多選）")
        frm_files.pack(fill="both", expand=False, **pad)

        ttk.Button(frm_files, text="選取檔案…", command=self.pick_files).grid(
            row=0, column=0, sticky="w", padx=10, pady=8
        )
        ttk.Button(frm_files, text="清除列表", command=self.clear_files).grid(
            row=0, column=1, sticky="w", padx=10, pady=8
        )

        self.lbl_count = ttk.Label(frm_files, text="已選取：0 個檔案")
        self.lbl_count.grid(row=0, column=2, sticky="w", padx=10, pady=8)

        self.lst_files = tk.Listbox(frm_files, height=7)
        self.lst_files.grid(row=1, column=0, columnspan=3, sticky="nsew", padx=10, pady=8)

        frm_files.grid_columnconfigure(2, weight=1)
        frm_files.grid_rowconfigure(1, weight=1)

        # 2) 輸出資料夾
        frm_out = ttk.LabelFrame(self, text="2) 輸出位置（資料夾）")
        frm_out.pack(fill="both", expand=False, **pad)

        ttk.Button(frm_out, text="選擇資料夾…", command=self.pick_output_dir).grid(
            row=0, column=0, sticky="w", padx=10, pady=8
        )
        self.lbl_out = ttk.Label(frm_out, text="未選擇輸出資料夾")
        self.lbl_out.grid(row=0, column=1, sticky="w", padx=10, pady=8)
        frm_out.grid_columnconfigure(1, weight=1)

        # 3) footer
        frm_footer = ttk.LabelFrame(self, text="3) 自訂頁尾文字（Left / Middle / Right） 註:頁數用&P表示")
        frm_footer.pack(fill="both", expand=False, **pad)

        ttk.Label(frm_footer, text="LeftFooter：").grid(row=0, column=0, sticky="e", padx=10, pady=6)
        ttk.Entry(frm_footer, textvariable=self.left_footer_var, width=74).grid(
            row=0, column=1, sticky="we", padx=10, pady=6
        )
        
        ttk.Label(frm_footer, text="MiddleFooter：").grid(row=1, column=0, sticky="e", padx=10, pady=6)
        ttk.Entry(frm_footer, textvariable=self.middle_footer_var, width=74).grid(
            row=1, column=1, sticky="we", padx=10, pady=6
        )

        ttk.Label(frm_footer, text="RightFooter：").grid(row=2, column=0, sticky="e", padx=10, pady=6)
        ttk.Entry(frm_footer, textvariable=self.right_footer_var, width=74).grid(
            row=2, column=1, sticky="we", padx=10, pady=6
        )
        
        ttk.Label(frm_footer, text="頁碼起始：").grid(row=3, column=0, sticky="e", padx=10, pady=6)
        ttk.Entry(frm_footer, textvariable=self.first_page_var, width=20).grid(
            row=3, column=1, sticky="w", padx=10, pady=6
        )

        # ttk.Label(frm_footer, text="CenterFooter 固定：PART IV-A-&P（頁碼自動）").grid(
        #     row=2, column=1, sticky="w", padx=10, pady=6
        # )
        frm_footer.grid_columnconfigure(1, weight=1)

        # 4) R2 文字
        frm_r2 = ttk.LabelFrame(self, text="4) Registered By")
        frm_r2.pack(fill="both", expand=False, **pad)

        ttk.Label(frm_r2, text="Name：").grid(row=0, column=0, sticky="e", padx=10, pady=6)
        ttk.Entry(frm_r2, textvariable=self.r2_text_var, width=74).grid(
            row=0, column=1, sticky="we", padx=10, pady=6
        )
        frm_r2.grid_columnconfigure(1, weight=1)

        # 5) 執行 + 進度
        frm_run = ttk.LabelFrame(self, text="執行（含進度）")
        frm_run.pack(fill="both", expand=True, **pad)

        self.btn_run = ttk.Button(frm_run, text="開始轉檔", command=self.run_convert)
        self.btn_run.grid(row=0, column=0, sticky="w", padx=10, pady=6)

        self.progress = ttk.Progressbar(frm_run, orient="horizontal", mode="determinate")
        self.progress.grid(row=0, column=1, sticky="we", padx=10, pady=6)

        self.lbl_progress = ttk.Label(frm_run, text="0 / 0")
        self.lbl_progress.grid(row=0, column=2, sticky="e", padx=10, pady=6)

        self.txt_log = tk.Text(frm_run, height=12, wrap="word")
        self.txt_log.grid(row=1, column=0, columnspan=3, sticky="nsew", padx=10, pady=8)

        frm_run.grid_columnconfigure(1, weight=1)
        frm_run.grid_rowconfigure(1, weight=1)

    def log(self, msg: str):
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.update_idletasks()

    def pick_files(self):
        paths = filedialog.askopenfilenames(
            title="選取 Excel 檔案（.xlsx）",
            filetypes=[("Excel Workbook (*.xlsx)", "*.xlsx")],
        )
        if not paths:
            return

        added = 0
        for p in paths:
            p = os.path.abspath(p)
            if p.lower().endswith(".xlsx") and p not in self.xlsx_files:
                self.xlsx_files.append(p)
                self.lst_files.insert("end", p)
                added += 1

        self.lbl_count.config(text=f"已選取：{len(self.xlsx_files)} 個檔案（本次新增 {added}）")

    def clear_files(self):
        self.xlsx_files = []
        self.lst_files.delete(0, "end")
        self.lbl_count.config(text="已選取：0 個檔案")
        self.log("已清除檔案列表。")

    def pick_output_dir(self):
        d = filedialog.askdirectory(title="選擇輸出資料夾")
        if not d:
            return
        self.output_dir = os.path.abspath(d)
        self.lbl_out.config(text=self.output_dir)
        self.log(f"輸出資料夾：{self.output_dir}")

    def _set_progress(self, done: int, total: int):
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = done
        self.lbl_progress.config(text=f"{done} / {total}")

    def run_convert(self):
        if not self.xlsx_files:
            messagebox.showerror("缺少輸入", "請先選取至少一個 .xlsx 檔案。")
            return
        if not self.output_dir:
            messagebox.showerror("缺少輸出位置", "請先選擇輸出資料夾。")
            return

        left_footer = self.left_footer_var.get().strip()
        middle_footer = self.middle_footer_var.get().strip()
        right_footer = self.right_footer_var.get().strip()
        r2_text = self.r2_text_var.get()
        if not r2_text.strip():
            r2_text = None

        # 頁碼起始
        s = self.first_page_var.get().strip()
        try:
            first_page_number = int(s) if s else 1
        except ValueError:
            first_page_number = 1

        # if left_footer == "":
        #     messagebox.showerror("輸入錯誤", "LeftFooter 不能為空。")
        #     return
        # if middle_footer == "":
        #     messagebox.showerror("輸入錯誤", "MiddleFooter 不能為空。")
        #     return
        # if right_footer == "":
        #     messagebox.showerror("輸入錯誤", "RightFooter 不能為空。")
        #     return

        total = len(self.xlsx_files)
        self._set_progress(0, total)

        self.btn_run.config(state="disabled")
        self.log("開始轉檔…")

        def worker():
            ok = 0
            fail = 0
            done = 0

            for xlsx_path in self.xlsx_files:
                base = os.path.splitext(os.path.basename(xlsx_path))[0]
                pdf_path = os.path.join(self.output_dir, base + ".pdf")

                try:
                    self._log_threadsafe(f"[RUN] {xlsx_path} -> {pdf_path}")
                    excel_to_pdf_one_page(
                        xlsx_path=xlsx_path,
                        pdf_path=pdf_path,
                        left_footer_text=left_footer,
                        middle_footer_text=middle_footer,
                        right_footer_text=right_footer,
                        first_page_number=first_page_number,
                        r2_text=r2_text,
                    )
                    self._log_threadsafe(f"[OK ] 輸出完成：{pdf_path}")
                    ok += 1
                except Exception as e:
                    self._log_threadsafe(f"[ERR] 轉檔失敗：{xlsx_path}\n      {repr(e)}")
                    fail += 1

                done += 1
                self._progress_threadsafe(done, total)

            self._log_threadsafe(f"完成。成功 {ok}，失敗 {fail}")
            self._enable_button_threadsafe()

        threading.Thread(target=worker, daemon=True).start()

    def _log_threadsafe(self, msg: str):
        self.after(0, lambda: self.log(msg))

    def _progress_threadsafe(self, done: int, total: int):
        self.after(0, lambda: self._set_progress(done, total))

    def _enable_button_threadsafe(self):
        self.after(0, lambda: self.btn_run.config(state="normal"))


if __name__ == "__main__":
    App().mainloop()
