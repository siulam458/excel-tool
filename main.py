import os
import csv
import tkinter as tk
from tkinter import filedialog, messagebox
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string
from openpyxl.utils.cell import coordinate_from_string
import xlrd


class UnifiedCell:
    """统一封装不同格式表格的单元格数据与样式"""
    def __init__(self, value, src_openpyxl_cell=None):
        self.value = value
        self.src_cell = src_openpyxl_cell


def parse_range_coords(start_str, end_str):
    col1_str, row1 = coordinate_from_string(start_str.strip().upper())
    col2_str, row2 = coordinate_from_string(end_str.strip().upper())
    col1 = column_index_from_string(col1_str)
    col2 = column_index_from_string(col2_str)
    return min(row1, row2), min(col1, col2), max(row1, row2), max(col1, col2)


def load_workbook_sheets(file_path, data_only_flag, ignore_hidden):
    """
    统一读取 .xlsx, .xlsm, .xls, .csv
    返回列表: [(sheet_name, rows_matrix), ...]
    其中 rows_matrix 为二维列表，元素为 UnifiedCell
    """
    ext = os.path.splitext(file_path)[1].lower()
    sheets_data = []

    if ext in ('.xlsx', '.xlsm'):
        wb = openpyxl.load_workbook(file_path, data_only=data_only_flag)
        for sheetname in wb.sheetnames:
            ws = wb[sheetname]
            if ignore_hidden and ws.sheet_state != 'visible':
                continue
            matrix = []
            for r in range(1, ws.max_row + 1):
                row_cells = []
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=r, column=c)
                    row_cells.append(UnifiedCell(cell.value, cell))
                matrix.append(row_cells)
            sheets_data.append((sheetname, matrix))
        wb.close()

    elif ext == '.xls':
        wb = xlrd.open_workbook(file_path)
        for sheet in wb.sheets():
            # sheet.visibility: 0=可见, 1=隐藏, 2=深度隐藏
            if ignore_hidden and sheet.visibility != 0:
                continue
            matrix = []
            for r in range(sheet.nrows):
                row_cells = []
                for c in range(sheet.ncols):
                    cell = sheet.cell(r, c)
                    val = cell.value
                    # 处理 xls 日期类型避免变成纯数字
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            val = xlrd.xldate_as_datetime(val, wb.datemode)
                        except Exception:
                            pass
                    elif cell.ctype == xlrd.XL_CELL_EMPTY:
                        val = None
                    row_cells.append(UnifiedCell(val, None))
                matrix.append(row_cells)
            sheets_data.append((sheet.name, matrix))

    elif ext == '.csv':
        content_rows = None
        for enc in ('utf-8-sig', 'gb18030', 'gbk', 'utf-8'):
            try:
                with open(file_path, 'r', encoding=enc, newline='') as f:
                    reader = csv.reader(f)
                    content_rows = list(reader)
                break
            except UnicodeDecodeError:
                continue
        if content_rows is not None:
            matrix = []
            for row in content_rows:
                row_cells = [UnifiedCell(val if val != "" else None, None) for val in row]
                matrix.append(row_cells)
            sheets_data.append(("CSV默认表", matrix))

    return sheets_data


class ExcelMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("多簿提取到一表 - 增强版")
        self.root.geometry("580x670")
        self.root.resizable(False, False)

        # 变量初始化
        self.folder_path = tk.StringVar()
        self.sheet_mode = tk.StringVar(value="all")
        self.sheet_names = tk.StringVar(value="表一,表二")
        self.ignore_hidden = tk.BooleanVar(value=True)

        self.range_mode = tk.StringVar(value="all")
        self.start_cell = tk.StringVar(value="P24")
        self.end_cell = tk.StringVar(value="Y25")
        self.start_row = tk.IntVar(value=1)
        self.end_row = tk.IntVar(value=10)

        self.extract_type = tk.StringVar(value="all")
        self.direction = tk.StringVar(value="vertical")
        self.add_filename = tk.BooleanVar(value=True)
        self.smart_header = tk.BooleanVar(value=True)

        self.create_widgets()

    def create_widgets(self):
        pad_opts = {'padx': 15, 'pady': 6}

        # --- 第1步：选择文件夹 ---
        frame1 = tk.LabelFrame(self.root, text="第1步：选择表格所在文件夹（支持 .xlsx / .xlsm / .xls / .csv）", font=("微软雅黑", 10, "bold"))
        frame1.pack(fill="x", **pad_opts)

        tk.Entry(frame1, textvariable=self.folder_path, width=54).pack(side="left", padx=10, pady=10)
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

        # --- 第4步：高级选项与排列 ---
        frame4 = tk.LabelFrame(self.root, text="第4步：表头对齐、来源标注与排列选项", font=("微软雅黑", 10, "bold"))
        frame4.pack(fill="x", **pad_opts)

        tk.Checkbutton(
            frame4,
            text="在第一列自动添加原文件名",
            variable=self.add_filename,
            font=("微软雅黑", 9, "bold"),
            fg="#005A9E"
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=10, pady=3)

        tk.Checkbutton(
            frame4,
            text="智能表头对齐（提取区域首行为表头，相同合并、不同表头自动动态插列）",
            variable=self.smart_header,
            font=("微软雅黑", 9, "bold"),
            fg="#005A9E"
        ).grid(row=1, column=0, columnspan=3, sticky="w", padx=10, pady=3)

        tk.Label(frame4, text="提取内容：").grid(row=2, column=0, sticky="w", padx=10, pady=4)
        tk.Radiobutton(frame4, text="提取全部（含公式及格式）", variable=self.extract_type, value="all").grid(row=2, column=1, sticky="w")
        tk.Radiobutton(frame4, text="仅提取纯数值", variable=self.extract_type, value="values").grid(row=2, column=2, sticky="w")

        tk.Label(frame4, text="排列方向：").grid(row=3, column=0, sticky="w", padx=10, pady=4)
        tk.Radiobutton(frame4, text="竖向排列（向下追加）", variable=self.direction, value="vertical").grid(row=3, column=1, sticky="w")
        tk.Radiobutton(frame4, text="横向排列（普通模式有效）", variable=self.direction, value="horizontal").grid(row=3, column=2, sticky="w")

        # --- 执行按钮与状态 ---
        self.status_label = tk.Label(self.root, text="准备就绪，请选择文件夹后点击开始", fg="gray")
        self.status_label.pack(pady=5)

        tk.Button(
            self.root,
            text="开始提取并合并",
            command=self.run_merge,
            bg="#0078D7",
            fg="white",
            font=("微软雅黑", 11, "bold"),
            width=25,
            height=2
        ).pack(pady=5)

    def select_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.folder_path.set(folder)

    def copy_cell_style(self, unified_cell, dst_cell):
        src_cell = unified_cell.src_cell
        if src_cell is not None and src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.border = copy(src_cell.border)
            dst_cell.alignment = copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format

    def slice_matrix(self, matrix):
        """根据用户设定的提取区域裁剪二维矩阵"""
        if not matrix:
            return []
        total_rows = len(matrix)
        total_cols = max(len(r) for r in matrix)

        rmode = self.range_mode.get()
        if rmode == "all":
            min_r, min_c, max_r, max_c = 1, 1, total_rows, total_cols
        elif rmode == "range":
            min_r, min_c, max_r, max_c = parse_range_coords(self.start_cell.get(), self.end_cell.get())
            max_r = min(max_r, total_rows)
            max_c = min(max_c, total_cols)
        elif rmode == "rows":
            min_r = self.start_row.get()
            max_r = min(self.end_row.get(), total_rows)
            min_c, max_c = 1, total_cols

        if max_r < min_r or max_c < min_c:
            return []

        sliced = []
        for r in range(min_r - 1, max_r):
            row_slice = []
            for c in range(min_c - 1, max_c):
                if c < len(matrix[r]):
                    row_slice.append(matrix[r][c])
                else:
                    row_slice.append(UnifiedCell(None, None))
            sliced.append(row_slice)
        return sliced

    def run_merge(self):
        folder = self.folder_path.get()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("提示", "请先选择有效的文件夹！")
            return

        valid_exts = ('.xlsx', '.xlsm', '.xls', '.csv')
        files = [
            f for f in os.listdir(folder)
            if f.lower().endswith(valid_exts) and not f.startswith('~$') and f != "汇总提取结果.xlsx"
        ]
        if not files:
            messagebox.showwarning("提示", "该文件夹下没有找到支持的表格文件！")
            return

        self.status_label.config(text="正在处理中，请稍候...", fg="blue")
        self.root.update()

        out_wb = openpyxl.Workbook()
        out_ws = out_wb.active
        out_ws.title = "合并汇总"

        data_only_flag = (self.extract_type.get() == "values")
        target_sheets = [s.strip() for s in self.sheet_names.get().split(",") if s.strip()]
        use_smart_header = self.smart_header.get()
        include_filename = self.add_filename.get()

        # 智能表头模式变量
        master_headers = []
        header_col_map = {}  # header_name -> 1-based column index in out_ws
        if use_smart_header:
            if include_filename:
                master_headers.append("来源文件名")
                header_col_map["来源文件名"] = 1
            cur_row_offset = 2  # 第1行留给表头，数据从第2行开始写
        else:
            cur_row_offset = 1
            cur_col_offset = 1

        try:
            for file in files:
                file_path = os.path.join(folder, file)
                sheets_data = load_workbook_sheets(file_path, data_only_flag, self.ignore_hidden.get())

                for sheetname, matrix in sheets_data:
                    if self.sheet_mode.get() == "specific" and sheetname not in target_sheets:
                        continue

                    sliced_data = self.slice_matrix(matrix)
                    if not sliced_data:
                        continue

                    # ================= 模式A：智能表头对齐 + 动态插列 =================
                    if use_smart_header:
                        if len(sliced_data) < 2:
                            # 只有表头没有数据行时，也登记表头
                            header_row_cells = sliced_data[0]
                            data_rows_cells = []
                        else:
                            header_row_cells = sliced_data[0]
                            data_rows_cells = sliced_data[1:]

                        # 解析当前表的表头并映射到目标列
                        local_to_target_col = {}
                        seen_in_this_sheet = {}

                        for c_idx, h_cell in enumerate(header_row_cells):
                            raw_h = h_cell.value
                            h_name = str(raw_h).strip() if raw_h is not None else ""

                            # 如果表头为空且该列在当前表全为空数据，则跳过不建空列
                            if h_name == "":
                                col_has_data = any(
                                    r_cells[c_idx].value is not None and str(r_cells[c_idx].value).strip() != ""
                                    for r_cells in data_rows_cells
                                )
                                if not col_has_data:
                                    continue
                                h_name = f"未命名列_{c_idx + 1}"

                            # 防止同一张表内有重名表头导致覆盖
                            if h_name in seen_in_this_sheet:
                                seen_in_this_sheet[h_name] += 1
                                unique_h_name = f"{h_name}_{seen_in_this_sheet[h_name]}"
                            else:
                                seen_in_this_sheet[h_name] = 1
                                unique_h_name = h_name

                            # 如果是新表头，动态追加到右侧新列
                            if unique_h_name not in header_col_map:
                                master_headers.append(unique_h_name)
                                new_col_idx = len(master_headers)
                                header_col_map[unique_h_name] = new_col_idx

                            local_to_target_col[c_idx] = header_col_map[unique_h_name]

                        # 写入数据行
                        for r_cells in data_rows_cells:
                            if include_filename:
                                out_ws.cell(row=cur_row_offset, column=1, value=file)

                            for c_idx, target_col in local_to_target_col.items():
                                u_cell = r_cells[c_idx]
                                dst_cell = out_ws.cell(row=cur_row_offset, column=target_col, value=u_cell.value)
                                if self.extract_type.get() == "all":
                                    self.copy_cell_style(u_cell, dst_cell)

                            cur_row_offset += 1

                    # ================= 模式B：普通直接拼接模式 =================
                    else:
                        if self.direction.get() == "vertical":
                            for r_idx, r_cells in enumerate(sliced_data):
                                dst_r = cur_row_offset + r_idx
                                col_shift = 0
                                if include_filename:
                                    out_ws.cell(row=dst_r, column=1, value=file)
                                    col_shift = 1
                                for c_idx, u_cell in enumerate(r_cells):
                                    dst_cell = out_ws.cell(row=dst_r, column=1 + col_shift + c_idx, value=u_cell.value)
                                    if self.extract_type.get() == "all":
                                        self.copy_cell_style(u_cell, dst_cell)
                            cur_row_offset += len(sliced_data)
                        else:
                            row_shift = 0
                            if include_filename:
                                out_ws.cell(row=1, column=cur_col_offset, value=file)
                                row_shift = 1
                            for r_idx, r_cells in enumerate(sliced_data):
                                for c_idx, u_cell in enumerate(r_cells):
                                    dst_cell = out_ws.cell(row=1 + row_shift + r_idx, column=cur_col_offset + c_idx, value=u_cell.value)
                                    if self.extract_type.get() == "all":
                                        self.copy_cell_style(u_cell, dst_cell)
                            cur_col_offset += len(sliced_data[0])

            # 智能表头模式下，最后统一把动态收集到的完整表头写入第1行并加粗高亮
            if use_smart_header and master_headers:
                header_font = Font(bold=True, color="000000")
                header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
                for col_idx, h_text in enumerate(master_headers, start=1):
                    cell = out_ws.cell(row=1, column=col_idx, value=h_text)
                    cell.font = header_font
                    cell.fill = header_fill

            save_path = os.path.join(folder, "汇总提取结果.xlsx")
            out_wb.save(save_path)
            self.status_label.config(text="提取完成！", fg="green")
            messagebox.showinfo("成功", f"处理完成！共处理 {len(files)} 个文件。\n结果已保存至：\n{save_path}")

        except Exception as e:
            self.status_label.config(text="出错啦！", fg="red")
            messagebox.showerror("错误", f"处理过程中发生错误：\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelMergerApp(root)
    root.mainloop()
