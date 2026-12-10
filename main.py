import os
import io
import csv
import tkinter as tk
from tkinter import filedialog, messagebox
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string
from openpyxl.utils.cell import coordinate_from_string
import xlrd
import msoffcrypto


class UnifiedCell:
    """统一封装不同格式表格的单元格数据与样式"""
    def __init__(self, value, src_openpyxl_cell=None):
        self.value = value
        self.src_cell = src_openpyxl_cell


def parse_range_coords(range_str):
    """解析 'A5' 或 'P24:Y25' 为 (min_r, min_c, max_r, max_c)"""
    range_str = range_str.strip().upper()
    if ":" in range_str:
        start_str, end_str = range_str.split(":", 1)
    else:
        start_str, end_str = range_str, range_str
    col1_str, row1 = coordinate_from_string(start_str.strip())
    col2_str, row2 = coordinate_from_string(end_str.strip())
    col1 = column_index_from_string(col1_str)
    col2 = column_index_from_string(col2_str)
    return min(row1, row2), min(col1, col2), max(row1, row2), max(col1, col2)


def get_decrypted_stream(file_path, password):
    """检测文件是否加密，若加密则使用密码在内存中解密并返回字节流"""
    with open(file_path, "rb") as f:
        office_file = msoffcrypto.OfficeFile(f)
        if office_file.is_encrypted():
            if not password:
                raise ValueError("文件已加密，但未填写打开密码")
            decrypted = io.BytesIO()
            office_file.load_key(password=password)
            office_file.decrypt(decrypted)
            decrypted.seek(0)
            return decrypted
    return None


def load_workbook_sheets(file_path, data_only_flag, ignore_hidden, password=""):
    """
    统一读取 .xlsx, .xlsm, .xls, .csv（支持自动密码解密）
    返回列表: [(sheet_name, rows_matrix), ...]
    """
    ext = os.path.splitext(file_path)[1].lower()
    sheets_data = []

    if ext in ('.xlsx', '.xlsm'):
        stream = get_decrypted_stream(file_path, password)
        target_source = stream if stream is not None else file_path
        wb = openpyxl.load_workbook(target_source, data_only=data_only_flag)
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
        stream = get_decrypted_stream(file_path, password)
        if stream is not None:
            wb = xlrd.open_workbook(file_contents=stream.read())
        else:
            wb = xlrd.open_workbook(file_path)

        for sheet in wb.sheets():
            if ignore_hidden and sheet.visibility != 0:
                continue
            matrix = []
            for r in range(sheet.nrows):
                row_cells = []
                for c in range(sheet.ncols):
                    cell = sheet.cell(r, c)
                    val = cell.value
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
        self.root.title("EXCEL提取工具")
        self.root.geometry("610x785")
        self.root.resizable(False, False)

        # 变量初始化
        self.folder_path = tk.StringVar()
        self.file_password = tk.StringVar()
        self.extract_mode = tk.StringVar(value="multi_spot")

        # 模式B变量
        self.sheet_mode = tk.StringVar(value="specific")
        self.sheet_names = tk.StringVar(value="一月,二月")
        self.ignore_hidden = tk.BooleanVar(value=False)

        self.range_mode = tk.StringVar(value="range")
        self.start_cell = tk.StringVar(value="P24")
        self.end_cell = tk.StringVar(value="Y25")
        self.start_row = tk.IntVar(value=1)
        self.end_row = tk.IntVar(value=10)

        # 通用输出选项
        self.extract_type = tk.StringVar(value="values")
        self.direction = tk.StringVar(value="vertical")
        self.add_filename = tk.BooleanVar(value=True)
        self.smart_header = tk.BooleanVar(value=True)

        self.create_widgets()

    def create_widgets(self):
        pad_opts = {'padx': 15, 'pady': 5}

        # --- 第1步：选择文件夹与密码 ---
        frame1 = tk.LabelFrame(self.root, text="第1步：选择表格所在文件夹（支持 .xlsx / .xlsm / .xls / .csv）", font=("微软雅黑", 10, "bold"))
        frame1.pack(fill="x", **pad_opts)

        row1_f = tk.Frame(frame1)
        row1_f.pack(fill="x", padx=10, pady=5)
        tk.Entry(row1_f, textvariable=self.folder_path, width=58).pack(side="left")
        tk.Button(row1_f, text="浏览文件夹", command=self.select_folder, bg="#e1e1e1").pack(side="left", padx=8)

        row2_f = tk.Frame(frame1)
        row2_f.pack(fill="x", padx=10, pady=4)
        tk.Label(row2_f, text="表格打开密码（无密码请留空）：", fg="#005A9E", font=("微软雅黑", 9, "bold")).pack(side="left")
        tk.Entry(row2_f, textvariable=self.file_password, width=25).pack(side="left", padx=5)
        tk.Label(row2_f, text="（加密与未加密文件混放可自动识别）", fg="gray").pack(side="left")

        # --- 第2步：选择提取模式 ---
        frame_mode = tk.LabelFrame(self.root, text="第2步：选择提取方式", font=("微软雅黑", 10, "bold"))
        frame_mode.pack(fill="x", **pad_opts)

        tk.Radiobutton(
            frame_mode,
            text="方式A：跨表多位置精准提取（支持不同子表提取不同单元格/区域，每个文件汇总成一行）",
            variable=self.extract_mode,
            value="multi_spot",
            font=("微软雅黑", 9, "bold"),
            fg="#005A9E"
        ).pack(anchor="w", padx=10, pady=2)

        tk.Radiobutton(
            frame_mode,
            text="方式B：多表统一区域提取（所有选中的工作表按相同区域提取）",
            variable=self.extract_mode,
            value="unified",
            font=("微软雅黑", 9)
        ).pack(anchor="w", padx=10, pady=2)

        # --- 方式A设置区 ---
        frame_a = tk.LabelFrame(self.root, text="【方式A配置】输入多个提取位置（每行一条，格式：工作表名!单元格 或 工作表名!区域）", font=("微软雅黑", 9, "bold"))
        frame_a.pack(fill="x", **pad_opts)

        self.rules_text = tk.Text(frame_a, height=5, width=68, font=("Consolas", 10))
        self.rules_text.pack(padx=10, pady=5)
        self.rules_text.insert("1.0", "一月!A5\n二月!C6\n")
        tk.Label(frame_a, text="示例：一月!A5  或  二月!C6  或  预算表!P24:Y25 （支持英文感叹号 ! 或中文感叹号 ！）", fg="gray").pack(anchor="w", padx=10, pady=2)

        # --- 方式B设置区 ---
        frame_b = tk.LabelFrame(self.root, text="【方式B配置】统一工作表与区域筛选", font=("微软雅黑", 9, "bold"))
        frame_b.pack(fill="x", **pad_opts)

        tk.Radiobutton(frame_b, text="全部工作表", variable=self.sheet_mode, value="all").grid(row=0, column=0, sticky="w", padx=10, pady=2)
        tk.Radiobutton(frame_b, text="指定表名：", variable=self.sheet_mode, value="specific").grid(row=0, column=1, sticky="w", pady=2)
        tk.Entry(frame_b, textvariable=self.sheet_names, width=25).grid(row=0, column=2, columnspan=2, sticky="w", pady=2)
        tk.Checkbutton(frame_b, text="忽略隐藏表", variable=self.ignore_hidden).grid(row=0, column=4, sticky="w", padx=5)

        tk.Radiobutton(frame_b, text="整个有效区域", variable=self.range_mode, value="all").grid(row=1, column=0, sticky="w", padx=10, pady=2)
        tk.Radiobutton(frame_b, text="指定区域：从", variable=self.range_mode, value="range").grid(row=1, column=1, sticky="w", pady=2)
        tk.Entry(frame_b, textvariable=self.start_cell, width=7).grid(row=1, column=2, sticky="w")
        tk.Label(frame_b, text="到").grid(row=1, column=3, sticky="w")
        tk.Entry(frame_b, textvariable=self.end_cell, width=7).grid(row=1, column=4, sticky="w")

        tk.Radiobutton(frame_b, text="指定行：第", variable=self.range_mode, value="rows").grid(row=2, column=1, sticky="w", pady=2)
        tk.Spinbox(frame_b, from_=1, to=99999, textvariable=self.start_row, width=5).grid(row=2, column=2, sticky="w")
        tk.Label(frame_b, text="行 到 第").grid(row=2, column=3, sticky="w")
        tk.Spinbox(frame_b, from_=1, to=99999, textvariable=self.end_row, width=5).grid(row=2, column=4, sticky="w")

        # --- 第3步：通用选项 ---
        frame4 = tk.LabelFrame(self.root, text="第3步：通用输出与表头设置", font=("微软雅黑", 10, "bold"))
        frame4.pack(fill="x", **pad_opts)

        tk.Checkbutton(
            frame4,
            text="在第一列自动添加原文件名",
            variable=self.add_filename,
            font=("微软雅黑", 9, "bold"),
            fg="#005A9E"
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=10, pady=2)

        tk.Checkbutton(
            frame4,
            text="智能表头对齐（多行区域首行为表头，相同合并、不同表头自动插列）",
            variable=self.smart_header,
            font=("微软雅黑", 9),
            fg="#005A9E"
        ).grid(row=1, column=0, columnspan=3, sticky="w", padx=10, pady=2)

        tk.Label(frame4, text="提取内容：").grid(row=2, column=0, sticky="w", padx=10, pady=3)
        tk.Radiobutton(frame4, text="提取全部（含公式及格式）", variable=self.extract_type, value="all").grid(row=2, column=1, sticky="w")
        tk.Radiobutton(frame4, text="仅提取纯数值", variable=self.extract_type, value="values").grid(row=2, column=2, sticky="w")

        tk.Label(frame4, text="方式B方向：").grid(row=3, column=0, sticky="w", padx=10, pady=3)
        tk.Radiobutton(frame4, text="竖向排列（向下追加）", variable=self.direction, value="vertical").grid(row=3, column=1, sticky="w")
        tk.Radiobutton(frame4, text="横向排列（普通模式）", variable=self.direction, value="horizontal").grid(row=3, column=2, sticky="w")

        # --- 执行按钮与状态 ---
        self.status_label = tk.Label(self.root, text="准备就绪，请选择文件夹后点击开始", fg="gray")
        self.status_label.pack(pady=4)

        tk.Button(
            self.root,
            text="开始提取并合并",
            command=self.run_merge,
            bg="#0078D7",
            fg="white",
            font=("微软雅黑", 11, "bold"),
            width=25,
            height=2
        ).pack(pady=4)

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

    def slice_matrix_by_coords(self, matrix, min_r, min_c, max_r, max_c):
        if not matrix:
            return []
        total_rows = len(matrix)
        total_cols = max(len(r) for r in matrix)
        max_r = min(max_r, total_rows)
        max_c = min(max_c, total_cols)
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

    def slice_matrix_unified(self, matrix):
        if not matrix:
            return []
        total_rows = len(matrix)
        total_cols = max(len(r) for r in matrix)

        rmode = self.range_mode.get()
        if rmode == "all":
            min_r, min_c, max_r, max_c = 1, 1, total_rows, total_cols
        elif rmode == "range":
            min_r, min_c, max_r, max_c = parse_range_coords(f"{self.start_cell.get()}:{self.end_cell.get()}")
        elif rmode == "rows":
            min_r = self.start_row.get()
            max_r = min(self.end_row.get(), total_rows)
            min_c, max_c = 1, total_cols

        return self.slice_matrix_by_coords(matrix, min_r, min_c, max_r, max_c)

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

        self.status_label.config(text="正在解密并读取表格，请稍候...", fg="blue")
        self.root.update()

        out_wb = openpyxl.Workbook()
        out_ws = out_wb.active
        out_ws.title = "合并汇总"

        data_only_flag = (self.extract_type.get() == "values")
        include_filename = self.add_filename.get()
        mode = self.extract_mode.get()
        pwd = self.file_password.get()
        failed_files = []

        try:
            # =====================================================================
            # 模式 A：跨表多位置精准提取
            # =====================================================================
            if mode == "multi_spot":
                raw_lines = self.rules_text.get("1.0", tk.END).strip().splitlines()
                rules = []
                for line in raw_lines:
                    line = line.strip().replace("！", "!")
                    if not line:
                        continue
                    if "!" not in line:
                        messagebox.showwarning("格式错误", f"规则【{line}】缺少感叹号！\n正确格式示例：一月!A5")
                        self.status_label.config(text="规则格式有误", fg="red")
                        return
                    s_name, rng_str = line.split("!", 1)
                    min_r, min_c, max_r, max_c = parse_range_coords(rng_str)
                    rules.append((s_name.strip(), rng_str.strip().upper(), min_r, min_c, max_r, max_c))

                if not rules:
                    messagebox.showwarning("提示", "请至少输入一条提取位置规则！")
                    return

                headers = []
                if include_filename:
                    headers.append("来源文件名")

                rule_col_spans = []
                for s_name, rng_str, min_r, min_c, max_r, max_c in rules:
                    col_count = max_c - min_c + 1
                    row_count = max_r - min_r + 1
                    start_col_idx = len(headers) + 1
                    if col_count == 1:
                        headers.append(f"{s_name}!{rng_str}")
                    else:
                        for idx in range(col_count):
                            headers.append(f"{s_name}!{rng_str}_列{idx + 1}")
                    rule_col_spans.append((start_col_idx, row_count, col_count))

                header_font = Font(bold=True, color="000000")
                header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
                for c_i, h_text in enumerate(headers, start=1):
                    c_obj = out_ws.cell(row=1, column=c_i, value=h_text)
                    c_obj.font = header_font
                    c_obj.fill = header_fill

                cur_row = 2
                for file in files:
                    file_path = os.path.join(folder, file)
                    try:
                        sheets_list = load_workbook_sheets(file_path, data_only_flag, ignore_hidden=False, password=pwd)
                    except Exception as file_err:
                        failed_files.append(f"{file} ({str(file_err)})")
                        continue

                    sheets_dict = {name: mat for name, mat in sheets_list}
                    max_data_rows = 1
                    extracted_blocks = []

                    for idx, (s_name, rng_str, min_r, min_c, max_r, max_c) in enumerate(rules):
                        mat = sheets_dict.get(s_name)
                        if mat is None:
                            extracted_blocks.append([])
                            continue
                        block = self.slice_matrix_by_coords(mat, min_r, min_c, max_r, max_c)
                        if len(block) >= 2 and self.smart_header.get():
                            start_col_idx, _, _ = rule_col_spans[idx]
                            for c_offset, h_cell in enumerate(block[0]):
                                if h_cell.value is not None and str(h_cell.value).strip() != "":
                                    hdr_cell = out_ws.cell(row=1, column=start_col_idx + c_offset, value=str(h_cell.value).strip())
                                    hdr_cell.font = header_font
                                    hdr_cell.fill = header_fill
                            block = block[1:]

                        extracted_blocks.append(block)
                        if len(block) > max_data_rows:
                            max_data_rows = len(block)

                    for r_offset in range(max_data_rows):
                        if include_filename:
                            out_ws.cell(row=cur_row + r_offset, column=1, value=file)

                        for idx, block in enumerate(extracted_blocks):
                            if not block:
                                continue
                            start_col_idx, _, _ = rule_col_spans[idx]
                            if r_offset < len(block):
                                for c_offset, u_cell in enumerate(block[r_offset]):
                                    dst_cell = out_ws.cell(
                                        row=cur_row + r_offset,
                                        column=start_col_idx + c_offset,
                                        value=u_cell.value
                                    )
                                    if self.extract_type.get() == "all":
                                        self.copy_cell_style(u_cell, dst_cell)

                    cur_row += max_data_rows

            # =====================================================================
            # 模式 B：多表统一区域提取
            # =====================================================================
            else:
                target_sheets = [s.strip() for s in self.sheet_names.get().split(",") if s.strip()]
                use_smart_header = self.smart_header.get()

                master_headers = []
                header_col_map = {}
                if use_smart_header:
                    if include_filename:
                        master_headers.append("来源文件名")
                        header_col_map["来源文件名"] = 1
                    cur_row_offset = 2
                else:
                    cur_row_offset = 1
                    cur_col_offset = 1

                for file in files:
                    file_path = os.path.join(folder, file)
                    try:
                        sheets_data = load_workbook_sheets(file_path, data_only_flag, self.ignore_hidden.get(), password=pwd)
                    except Exception as file_err:
                        failed_files.append(f"{file} ({str(file_err)})")
                        continue

                    for sheetname, matrix in sheets_data:
                        if self.sheet_mode.get() == "specific" and sheetname not in target_sheets:
                            continue

                        sliced_data = self.slice_matrix_unified(matrix)
                        if not sliced_data:
                            continue

                        if use_smart_header:
                            if len(sliced_data) < 2:
                                header_row_cells = sliced_data[0]
                                data_rows_cells = []
                            else:
                                header_row_cells = sliced_data[0]
                                data_rows_cells = sliced_data[1:]

                            local_to_target_col = {}
                            seen_in_this_sheet = {}

                            for c_idx, h_cell in enumerate(header_row_cells):
                                raw_h = h_cell.value
                                h_name = str(raw_h).strip() if raw_h is not None else ""

                                if h_name == "":
                                    col_has_data = any(
                                        r_cells[c_idx].value is not None and str(r_cells[c_idx].value).strip() != ""
                                        for r_cells in data_rows_cells
                                    )
                                    if not col_has_data:
                                        continue
                                    h_name = f"未命名列_{c_idx + 1}"

                                if h_name in seen_in_this_sheet:
                                    seen_in_this_sheet[h_name] += 1
                                    unique_h_name = f"{h_name}_{seen_in_this_sheet[h_name]}"
                                else:
                                    seen_in_this_sheet[h_name] = 1
                                    unique_h_name = h_name

                                if unique_h_name not in header_col_map:
                                    master_headers.append(unique_h_name)
                                    new_col_idx = len(master_headers)
                                    header_col_map[unique_h_name] = new_col_idx

                                local_to_target_col[c_idx] = header_col_map[unique_h_name]

                            for r_cells in data_rows_cells:
                                if include_filename:
                                    out_ws.cell(row=cur_row_offset, column=1, value=file)

                                for c_idx, target_col in local_to_target_col.items():
                                    u_cell = r_cells[c_idx]
                                    dst_cell = out_ws.cell(row=cur_row_offset, column=target_col, value=u_cell.value)
                                    if self.extract_type.get() == "all":
                                        self.copy_cell_style(u_cell, dst_cell)

                                cur_row_offset += 1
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

            msg = f"处理完成！成功处理 {len(files) - len(failed_files)} 个文件。\n结果已保存至：\n{save_path}"
            if failed_files:
                msg += "\n\n以下文件因密码错误或损坏被跳过：\n" + "\n".join(failed_files[:10])
            messagebox.showinfo("完成", msg)

        except Exception as e:
            self.status_label.config(text="出错啦！", fg="red")
            messagebox.showerror("错误", f"处理过程中发生错误：\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelMergerApp(root)
    root.mainloop()
