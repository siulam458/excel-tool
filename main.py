import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from copy import copy
import openpyxl

class ExcelMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("多簿提取到一表 - 自定义工具")
        self.root.geometry("560x580")
        self.root.resizable(False, False)

        # 变量初始化
        self.folder_path = tk.StringVar()
        self.sheet_mode = tk.StringVar(value="all")
        self.sheet_names = tk.StringVar(value="表一,表二")
        self.ignore_hidden = tk.BooleanVar(value=True)
        
        self.range_mode = tk.StringVar(value="all")
        self.start_cell = tk.StringVar(value="A1")
        self.end_cell = tk.StringVar(value="C4")
        self.start_row = tk.IntVar(value=1)
        self.end_row = tk.IntVar(value=10)
        
        self.extract_type = tk.StringVar(value="all")
        self.direction = tk.StringVar(value="vertical")

        self.create_widgets()

    def create_widgets(self):
        pad_opts = {'padx': 15, 'pady': 6}

        # --- 第1步：选择文件夹 ---
        frame1 = tk.LabelFrame(self.root, text="第1步：选择Excel所在文件夹", font=("微软雅黑", 10, "bold"))
        frame1.pack(fill="x", **pad_opts)
        
        tk.Entry(frame1, textvariable=self.folder_path, width=52).pack(side="left", padx=10, pady=10)
        tk.Button(frame1, text="浏览文件夹", command=self.select_folder, bg="#e1e1e1").pack(side="left", padx=5)

        # --- 第2步：选择工作表 ---
        frame2 = tk.LabelFrame(self.root, text="第2步：工作表筛选", font=("微软雅黑", 10, "bold"))
        frame2.pack(fill="x", **pad_opts)

        tk.Radiobutton(frame2, text="全部工作表", variable=self.sheet_mode, value="all").grid(row=0, column=0, sticky="w", padx=10, pady=3)
        tk.Radiobutton(frame2, text="指定表名（英文逗号分隔）：", variable=self.sheet_mode, value="specific").grid(row=1, column=0, sticky="w", padx=10, pady=3)
        tk.Entry(frame2, textvariable=self.sheet_names, width=32).grid(row=1, column=1, sticky="w", pady=3)
        tk.Checkbutton(frame2, text="忽略隐藏工作表", variable=self.ignore_hidden).grid(row=2, column=0, sticky="w", padx=10, pady=3)

        # --- 第3步：提取区域 ---
        frame3 = tk.LabelFrame(self.root, text="第3步：设置提取区域", font=("微软雅黑", 10, "bold"))
        frame3.pack(fill="x", **pad_opts)

        tk.Radiobutton(frame3, text="整个有效数据区域", variable=self.range_mode, value="all").grid(row=0, column=0, columnspan=4, sticky="w", padx=10, pady=3)
        
        tk.Radiobutton(frame3, text="指定单元格区域：从", variable=self.range_mode, value="range").grid(row=1, column=0, sticky="w", padx=10, pady=3)
        tk.Entry(frame3, textvariable=self.start_cell, width=8).grid(row=1, column=1)
        tk.Label(frame3, text="到").grid(row=1, column=2)
        tk.Entry(frame3, textvariable=self.end_cell, width=8).grid(row=1, column=3, sticky="w")

        tk.Radiobutton(frame3, text="指定行范围：第", variable=self.range_mode, value="rows").grid(row=2, column=0, sticky="w", padx=10, pady=3)
        tk.Spinbox(frame3, from_=1, to=99999, textvariable=self.start_row, width=6).grid(row=2, column=1)
        tk.Label(frame3, text="行 到 第").grid(row=2, column=2)
        tk.Spinbox(frame3, from_=1, to=99999, textvariable=self.end_row, width=6).grid(row=2, column=3, sticky="w")

        # --- 第4步：提取选项与排列 ---
        frame4 = tk.LabelFrame(self.root, text="第4步：提取选项与排列方向", font=("微软雅黑", 10, "bold"))
        frame4.pack(fill="x", **pad_opts)

        tk.Label(frame4, text="提取内容：").grid(row=0, column=0, sticky="w", padx=10, pady=4)
        tk.Radiobutton(frame4, text="提取全部（含公式、字体、边框、底色）", variable=self.extract_type, value="all").grid(row=0, column=1, columnspan=2, sticky="w")
        tk.Radiobutton(frame4, text="仅提取纯数值（速度最快）", variable=self.extract_type, value="values").grid(row=1, column=1, columnspan=2, sticky="w")

        tk.Label(frame4, text="排列方向：").grid(row=2, column=0, sticky="w", padx=10, pady=4)
        tk.Radiobutton(frame4, text="竖向排列（向下追加）", variable=self.direction, value="vertical").grid(row=2, column=1, sticky="w")
        tk.Radiobutton(frame4, text="横向排列（向右拼接）", variable=self.direction, value="horizontal").grid(row=2, column=2, sticky="w")

        # --- 执行按钮与状态 ---
        self.status_label = tk.Label(self.root, text="准备就绪，请选择文件夹后点击开始", fg="gray")
        self.status_label.pack(pady=5)

        tk.Button(self.root, text="开始提取并合并", command=self.run_merge, bg="#0078D7", fg="white", font=("微软雅黑", 11, "bold"), width=25, height=2).pack(pady=5)

    def select_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.folder_path.set(folder)

    def copy_cell_style(self, src_cell, dst_cell):
        if src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.border = copy(src_cell.border)
            dst_cell.alignment = copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format

    def run_merge(self):
        folder = self.folder_path.get()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("提示", "请先选择有效的文件夹！")
            return

        files = [f for f in os.listdir(folder) if f.endswith(('.xlsx', '.xlsm')) and not f.startswith('~$') and f != "汇总提取结果.xlsx"]
        if not files:
            messagebox.showwarning("提示", "该文件夹下没有找到 .xlsx 或 .xlsm 文件！")
            return

        self.status_label.config(text="正在处理中，请稍候...", fg="blue")
        self.root.update()

        out_wb = openpyxl.Workbook()
        out_ws = out_wb.active
        out_ws.title = "合并汇总"

        cur_row_offset = 1
        cur_col_offset = 1
        data_only_flag = (self.extract_type.get() == "values")
        target_sheets = [s.strip() for s in self.sheet_names.get().split(",") if s.strip()]

        try:
            for file in files:
                file_path = os.path.join(folder, file)
                wb = openpyxl.load_workbook(file_path, data_only=data_only_flag)

                for sheetname in wb.sheetnames:
                    ws = wb[sheetname]
                    if self.ignore_hidden.get() and ws.sheet_state != 'visible':
                        continue
                    if self.sheet_mode.get() == "specific" and sheetname not in target_sheets:
                        continue

                    rmode = self.range_mode.get()
                    if rmode == "all":
                        min_r, min_c, max_r, max_c = 1, 1, ws.max_row, ws.max_column
                    elif rmode == "range":
                        cell_range = ws[self.start_cell.get().upper() : self.end_cell.get().upper()]
                        min_r = cell_range[0][0].row
                        min_c = cell_range[0][0].column
                        max_r = cell_range[-1][-1].row
                        max_c = cell_range[-1][-1].column
                    elif rmode == "rows":
                        min_r = self.start_row.get()
                        max_r = min(self.end_row.get(), ws.max_row)
                        min_c, max_c = 1, ws.max_column

                    if max_r < min_r or max_c < min_c:
                        continue

                    for r_idx, r in enumerate(range(min_r, max_r + 1)):
                        for c_idx, c in enumerate(range(min_c, max_c + 1)):
                            src_cell = ws.cell(row=r, column=c)
                            
                            if self.direction.get() == "vertical":
                                dst_r = cur_row_offset + r_idx
                                dst_c = 1 + c_idx
                            else:
                                dst_r = 1 + r_idx
                                dst_c = cur_col_offset + c_idx

                            dst_cell = out_ws.cell(row=dst_r, column=dst_c, value=src_cell.value)
                            if self.extract_type.get() == "all":
                                self.copy_cell_style(src_cell, dst_cell)

                    if self.direction.get() == "vertical":
                        cur_row_offset += (max_r - min_r + 1)
                    else:
                        cur_col_offset += (max_c - min_c + 1)

                wb.close()

            save_path = os.path.join(folder, "汇总提取结果.xlsx")
            out_wb.save(save_path)
            self.status_label.config(text="提取完成！", fg="green")
            messagebox.showinfo("成功", f"处理完成！结果已保存至：\n{save_path}")

        except Exception as e:
            self.status_label.config(text="出错啦！", fg="red")
            messagebox.showerror("错误", f"处理过程中发生错误：\n{str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelMergerApp(root)
    root.mainloop()
