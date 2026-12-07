import os
import queue
import re
import threading
import time
import uuid
from calendar import monthrange
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side


REQUIRED_COLUMNS = [
    "专利类型",
    "专利名称",
    "专利权人",
    "申请号",
    "申请日",
    "费用种类",
    "服务费",
    "应缴年费",
]

OUTPUT_COLUMNS = [
    "序号",
    "专利类型",
    "专利名称",
    "专利权人",
    "申请号",
    "申请日",
    "费用种类",
    "应缴年费（含服务费）",
]

INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


class ProcessingCancelled(Exception):
    """用户主动取消批量处理。"""


class ExcelPdfExporter:
    """整批任务只启动一次 Microsoft Excel，避免逐客户重复启动。"""

    def __init__(self):
        self.excel = None
        self.pythoncom = None

    def __enter__(self):
        try:
            import pythoncom
            import win32com.client
        except ImportError as exc:
            raise RuntimeError(
                "缺少PDF转换依赖，请运行：pip install pywin32"
            ) from exc

        # 后台线程使用 COM 前必须单独初始化。
        self.pythoncom = pythoncom
        self.pythoncom.CoInitialize()

        try:
            # DispatchEx 创建独立实例，不影响用户正在操作的 Excel。
            self.excel = win32com.client.DispatchEx("Excel.Application")
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            self.excel.ScreenUpdating = False
            self.excel.EnableEvents = False
            self.excel.AskToUpdateLinks = False
            return self
        except Exception:
            if self.excel is not None:
                try:
                    self.excel.Quit()
                except Exception:
                    pass
                self.excel = None
            self.pythoncom.CoUninitialize()
            self.pythoncom = None
            raise

    def export(self, excel_path, pdf_path):
        """使用已启动的 Excel 实例导出一份 PDF。"""
        if self.excel is None:
            raise RuntimeError("Excel PDF导出器尚未启动")

        workbook = None
        output_path = Path(pdf_path).resolve()
        temp_pdf = output_path.with_name(
            f".{output_path.stem}.{uuid.uuid4().hex}.tmp.pdf"
        )
        try:
            workbook = self.excel.Workbooks.Open(
                os.path.abspath(excel_path),
                UpdateLinks=0,
                ReadOnly=True,
                AddToMru=False,
            )

            workbook.ExportAsFixedFormat(
                Type=0,
                Filename=str(temp_pdf),
                Quality=0,
                IncludeDocProperties=True,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )

            if not temp_pdf.is_file() or temp_pdf.stat().st_size == 0:
                raise RuntimeError("PDF文件未生成或文件为空")

            os.replace(temp_pdf, output_path)
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if temp_pdf.exists():
                try:
                    temp_pdf.unlink()
                except OSError:
                    pass

    def __exit__(self, exc_type, exc_value, traceback):
        try:
            if self.excel is not None:
                try:
                    self.excel.Quit()
                except Exception:
                    pass
        finally:
            self.excel = None
            if self.pythoncom is not None:
                self.pythoncom.CoUninitialize()
                self.pythoncom = None

def insert_pdf_page(original_pdf, insert_pdf, position, output_path):
    """把指定PDF插入通知函前面或后面。"""
    try:
        from pypdf import PdfReader, PdfWriter
    except ImportError as exc:
        try:
            from PyPDF2 import PdfReader, PdfWriter
        except ImportError:
            raise RuntimeError(
                "缺少PDF合并依赖，请运行：pip install pypdf"
            ) from exc

    if position not in {"前面", "后面"}:
        raise ValueError(f"无效的PDF插入位置：{position}")

    output_path = Path(output_path).resolve()
    temp_output = output_path.with_name(
        f".{output_path.stem}.{uuid.uuid4().hex}.tmp.pdf"
    )
    writer = PdfWriter()
    try:
        paths = (
            (insert_pdf, original_pdf)
            if position == "前面"
            else (original_pdf, insert_pdf)
        )
        for path in paths:
            reader = PdfReader(path)
            for page in reader.pages:
                writer.add_page(page)

        with open(temp_output, "wb") as output_file:
            writer.write(output_file)

        if not temp_output.is_file() or temp_output.stat().st_size == 0:
            raise RuntimeError("合并后的PDF文件未生成或文件为空")

        os.replace(temp_output, output_path)
    finally:
        close_writer = getattr(writer, "close", None)
        if close_writer is not None:
            close_writer()
        if temp_output.exists():
            try:
                temp_output.unlink()
            except OSError:
                pass


def clean_application_number(value):
    """尽量按文本保留申请号，并去除Excel数字产生的多余 .0。"""
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_excel_file(file_path):
    """读取Excel，同时尽早把申请号保留为文本。"""
    suffix = Path(file_path).suffix.lower()
    if suffix == ".xls":
        engine = "xlrd"
    elif suffix in {".xlsx", ".xlsm"}:
        engine = "openpyxl"
    else:
        raise ValueError("仅支持 .xlsx、.xlsm 或 .xls 文件")

    return pd.read_excel(
        file_path,
        engine=engine,
        converters={"申请号": clean_application_number},
    )


def clean_money_column(series, column_name):
    """批量清洗金额列，空白按0处理，异常内容给出行号。"""
    original = series.copy()
    cleaned = (
        series.fillna("")
        .astype(str)
        .str.strip()
        .str.replace(",", "", regex=False)
        .str.replace("￥", "", regex=False)
        .str.replace("¥", "", regex=False)
        .str.replace("元", "", regex=False)
    )
    cleaned = cleaned.mask(cleaned.eq(""), "0")
    numeric = pd.to_numeric(cleaned, errors="coerce")

    invalid = numeric.isna()
    if invalid.any():
        rows = (invalid[invalid].index + 2).tolist()[:10]
        values = original[invalid].astype(str).tolist()[:10]
        details = "、".join(
            f"第{row}行={value!r}" for row, value in zip(rows, values)
        )
        raise ValueError(f"{column_name}包含无法识别的金额：{details}")

    return numeric


def prepare_dataframe(df):
    """校验并一次性清洗数据，避免在客户循环中重复处理。"""
    df = df.copy()
    df.columns = [str(column).strip() for column in df.columns]

    duplicated_columns = df.columns[df.columns.duplicated()].tolist()
    if duplicated_columns:
        names = "、".join(dict.fromkeys(duplicated_columns))
        raise ValueError(f"Excel存在重复列名：{names}")

    missing = [column for column in REQUIRED_COLUMNS if column not in df.columns]
    if missing:
        raise ValueError(f"Excel缺少必要列：{', '.join(missing)}")

    df["专利类型"] = df["专利类型"].replace("发明专利", "发明")
    df["申请号"] = df["申请号"].map(clean_application_number)
    df["服务费"] = clean_money_column(df["服务费"], "服务费")
    df["应缴年费"] = clean_money_column(df["应缴年费"], "应缴年费")

    if "对应客户名称" not in df.columns:
        df["对应客户名称"] = df["专利权人"]
    else:
        customer = df["对应客户名称"].fillna("").astype(str).str.strip()
        owner = df["专利权人"].fillna("").astype(str).str.strip()
        df["对应客户名称"] = customer.mask(customer.eq(""), owner)

    empty_customer = df["对应客户名称"].fillna("").astype(str).str.strip().eq("")
    if empty_customer.any():
        rows = (empty_customer[empty_customer].index + 2).tolist()[:10]
        raise ValueError(f"以下行缺少对应客户名称和专利权人：{rows}")

    return df


def generate_request_content(df_to_request):
    """使用itertuples生成数据，比逐行iterrows更快。"""
    selected_columns = [
        "专利类型",
        "专利名称",
        "专利权人",
        "申请号",
        "申请日",
        "费用种类",
        "服务费",
        "应缴年费",
    ]

    request_content = []
    total_amount = Decimal("0")

    for number, values in enumerate(
        df_to_request[selected_columns].itertuples(index=False, name=None),
        start=1,
    ):
        (
            patent_type,
            patent_name,
            owner,
            application_number,
            application_date,
            fee_type,
            service_fee,
            annual_fee,
        ) = values

        try:
            subtotal = Decimal(str(service_fee)) + Decimal(str(annual_fee))
        except InvalidOperation as exc:
            raise ValueError(f"第{number}条专利的金额无法计算") from exc

        total_amount += subtotal
        request_content.append(
            {
                "序号": number,
                "专利类型": "" if pd.isna(patent_type) else patent_type,
                "专利名称": "" if pd.isna(patent_name) else patent_name,
                "专利权人": "" if pd.isna(owner) else owner,
                "申请号": application_number,
                "申请日": "" if pd.isna(application_date) else application_date,
                "费用种类": "" if pd.isna(fee_type) else fee_type,
                "应缴年费（含服务费）": float(subtotal),
            }
        )

    return request_content, float(total_amount)


def get_deadline_date(request_content, deadline_year):
    """忽略年份，按（月，日）整体比较并取最早的申请月日。"""
    dates = pd.to_datetime(
        [item["申请日"] for item in request_content],
        errors="coerce",
    )
    valid_dates = dates[~pd.isna(dates)]
    if len(valid_dates) == 0:
        return f"{deadline_year}年5月28日"

    earliest_month, earliest_day = min(
        (date.month, date.day) for date in valid_dates
    )
    maximum_day = monthrange(deadline_year, earliest_month)[1]
    deadline = datetime(
        deadline_year,
        earliest_month,
        min(earliest_day, maximum_day),
    )
    return f"{deadline.year}年{deadline.month}月{deadline.day}日"


def display_length(value):
    """粗略计算Excel中中英文混排文本的显示宽度。"""
    text = str(value or "")
    return sum(2 if ord(char) > 127 else 1 for char in text)


def adjust_column_widths(ws):
    fixed_widths = {
        "A": 5.75,
        "B": 9.75,
        "E": 15.25,
        "F": 11.88,
        "G": 24,
        "H": 25,
    }
    for column, width in fixed_widths.items():
        ws.column_dimensions[column].width = width

    for column in ("C", "D"):
        max_length = max(display_length(cell.value) for cell in ws[column])
        # 防止单个超长名称把整张表撑成多页。
        ws.column_dimensions[column].width = min(max(max_length + 2, 12), 48)


def build_notice_text(customer_name, deadline):
    return (
        f"To：{customer_name}\n\n"
        "    您好！根据《专利法》第四十三条规定：“专利权人应当自被授予专利权的当年开始缴纳年费。”"
        f"现贵司名下部分专利已进入年费缴纳周期，为保障贵司专利权维持，请贵司于{deadline}前，"
        "将相关费用汇入我司专用账户。\n"
        "    感谢贵司一直以来的支持与配合，期待继续为贵司提供优质的专利服务！\n"
        "    顺祝商祺！\n"
    )


def save_to_excel(request_content, total_amount, output_file, cust_name, deadline_year):
    """直接使用openpyxl创建工作簿，避免先写入再重新打开。"""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "年费通知函"

    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    worksheet.merge_cells("A1:H1")
    title_cell = worksheet["A1"]
    title_cell.value = "专利年费通知函"
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    title_cell.font = Font(size=24, bold=True)
    worksheet.row_dimensions[1].height = 45

    worksheet.merge_cells("A2:H2")
    content_cell = worksheet["A2"]
    deadline = get_deadline_date(request_content, deadline_year)
    content_cell.value = build_notice_text(cust_name, deadline)
    content_cell.alignment = Alignment(vertical="top", wrap_text=True)
    content_cell.font = Font(size=16)
    worksheet.row_dimensions[2].height = 160

    for column_index, heading in enumerate(OUTPUT_COLUMNS, start=1):
        cell = worksheet.cell(row=3, column=column_index, value=heading)
        cell.alignment = center
        cell.border = thin_border

    for row_index, item in enumerate(request_content, start=4):
        values = [item[column] for column in OUTPUT_COLUMNS]
        for column_index, value in enumerate(values, start=1):
            cell = worksheet.cell(row=row_index, column=column_index, value=value)
            cell.alignment = center
            cell.border = thin_border

        worksheet.cell(row=row_index, column=5).number_format = "@"
        worksheet.cell(row=row_index, column=6).number_format = "yyyy-mm-dd"
        worksheet.cell(row=row_index, column=8).number_format = "0"

    total_row = 4 + len(request_content)
    worksheet.merge_cells(
        start_row=total_row,
        start_column=1,
        end_row=total_row,
        end_column=7,
    )
    total_cell = worksheet.cell(row=total_row, column=1, value="总计  ")
    total_cell.alignment = Alignment(horizontal="right", vertical="center")
    total_cell.font = Font(bold=True)

    amount_cell = worksheet.cell(row=total_row, column=8, value=total_amount)
    amount_cell.alignment = center
    amount_cell.font = Font(bold=True)
    amount_cell.number_format = "0"

    for column_index in range(1, 9):
        worksheet.cell(row=total_row, column=column_index).border = thin_border

    adjust_column_widths(worksheet)
    for row_index in range(3, total_row + 1):
        worksheet.row_dimensions[row_index].height = 24

    worksheet.freeze_panes = "A4"
    worksheet.page_setup.orientation = worksheet.ORIENTATION_LANDSCAPE
    worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A3
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.print_options.horizontalCentered = True
    worksheet.print_title_rows = "3:3"
    worksheet.print_area = f"A1:H{total_row}"

    output_path = Path(output_file).resolve()
    temp_xlsx = output_path.with_name(
        f".{output_path.stem}.{uuid.uuid4().hex}.tmp.xlsx"
    )
    try:
        workbook.save(temp_xlsx)
        workbook.close()
        if not temp_xlsx.is_file() or temp_xlsx.stat().st_size == 0:
            raise RuntimeError("Excel文件未生成或文件为空")
        os.replace(temp_xlsx, output_path)
    finally:
        workbook.close()
        if temp_xlsx.exists():
            try:
                temp_xlsx.unlink()
            except OSError:
                pass


def sanitize_filename(name):
    text = INVALID_FILENAME_CHARS.sub("_", str(name)).strip().rstrip(".")
    return text[:80] or "未命名客户"


def unique_output_path(output_dir, date_text, customer_name, used_names):
    base_name = f"{date_text}_专利年费通知函_{sanitize_filename(customer_name)}"
    candidate = base_name
    number = 2
    output_path = os.path.join(output_dir, f"{candidate}.xlsx")
    while candidate.lower() in used_names or os.path.exists(output_path):
        candidate = f"{base_name}_{number}"
        output_path = os.path.join(output_dir, f"{candidate}.xlsx")
        number += 1
    used_names.add(candidate.lower())
    return output_path


def emit(event_queue, event_type, *values):
    event_queue.put((event_type, *values))


def ensure_not_cancelled(cancel_event):
    if cancel_event.is_set():
        raise ProcessingCancelled


def process_workbook_worker(
    file_path,
    insert_pdf,
    insert_pdf_path,
    position,
    deadline_year,
    event_queue,
    cancel_event,
):
    """后台执行耗时任务，不阻塞Tkinter界面。"""
    started_at = time.perf_counter()
    errors = []
    pdf_success_count = 0
    output_dir = os.path.dirname(file_path) or os.getcwd()

    try:
        ensure_not_cancelled(cancel_event)
        emit(event_queue, "log", f"正在读取：{file_path}\n")
        dataframe = prepare_dataframe(read_excel_file(file_path))
        ensure_not_cancelled(cancel_event)
        grouped = dataframe.groupby("对应客户名称", sort=False)
        customer_count = grouped.ngroups

        if customer_count == 0:
            raise ValueError("Excel中没有可处理的数据")

        date_text = datetime.now().strftime("%Y-%m-%d")
        used_names = set()
        generated_files = []
        total_steps = customer_count * 2
        completed_steps = 0

        emit(event_queue, "log", f"共发现 {customer_count} 个客户。\n")

        # 第一阶段：快速生成全部Excel。
        for customer_name, customer_data in grouped:
            ensure_not_cancelled(cancel_event)
            customer_name = str(customer_name).strip()
            try:
                content, total_amount = generate_request_content(customer_data)
                output_xlsx = unique_output_path(
                    output_dir,
                    date_text,
                    customer_name,
                    used_names,
                )
                save_to_excel(
                    content,
                    total_amount,
                    output_xlsx,
                    customer_name,
                    deadline_year,
                )
                generated_files.append((customer_name, output_xlsx))
                emit(
                    event_queue,
                    "log",
                    f"✅ Excel：{os.path.basename(output_xlsx)}\n",
                )
            except Exception as exc:
                errors.append(f"{customer_name}：Excel生成失败 - {exc}")
                emit(event_queue, "log", f"❌ {errors[-1]}\n")

            completed_steps += 1
            emit(event_queue, "progress", completed_steps, total_steps)

        # 第二阶段：一个Excel进程连续转换全部PDF。
        if generated_files:
            ensure_not_cancelled(cancel_event)
            try:
                with ExcelPdfExporter() as exporter:
                    emit(event_queue, "log", "Microsoft Excel已启动，开始批量转换PDF。\n")

                    for customer_name, output_xlsx in generated_files:
                        ensure_not_cancelled(cancel_event)
                        output_pdf = os.path.splitext(output_xlsx)[0] + ".pdf"
                        try:
                            exporter.export(output_xlsx, output_pdf)
                            ensure_not_cancelled(cancel_event)

                            if insert_pdf and insert_pdf_path:
                                pdf_path = Path(output_pdf).resolve()
                                merged_pdf = pdf_path.with_name(
                                    f".{pdf_path.stem}.{uuid.uuid4().hex}.merged.pdf"
                                )
                                try:
                                    insert_pdf_page(
                                        output_pdf,
                                        insert_pdf_path,
                                        position,
                                        merged_pdf,
                                    )
                                    if (
                                        not merged_pdf.is_file()
                                        or merged_pdf.stat().st_size == 0
                                    ):
                                        raise RuntimeError(
                                            "合并后的PDF文件未生成或文件为空"
                                        )
                                    os.replace(merged_pdf, pdf_path)
                                finally:
                                    if merged_pdf.exists():
                                        try:
                                            merged_pdf.unlink()
                                        except OSError:
                                            pass

                            emit(
                                event_queue,
                                "log",
                                f"✅ PDF：{os.path.basename(output_pdf)}\n",
                            )
                            pdf_success_count += 1
                        except ProcessingCancelled:
                            raise
                        except Exception as exc:
                            errors.append(f"{customer_name}：PDF生成失败 - {exc}")
                            emit(event_queue, "log", f"❌ {errors[-1]}\n")

                        completed_steps += 1
                        emit(event_queue, "progress", completed_steps, total_steps)

            except ProcessingCancelled:
                raise
            except Exception as exc:
                errors.append(f"无法启动Microsoft Excel进行PDF转换：{exc}")
                emit(event_queue, "log", f"❌ {errors[-1]}\n")
                # 补齐未完成的PDF阶段进度。
                completed_steps = total_steps
                emit(event_queue, "progress", completed_steps, total_steps)

        ensure_not_cancelled(cancel_event)
        elapsed = time.perf_counter() - started_at
        emit(event_queue, "progress", total_steps, total_steps)
        summary = (
            f"处理完成：Excel {len(generated_files)} 份，"
            f"PDF {pdf_success_count} 份，错误 {len(errors)} 项，"
            f"用时 {elapsed:.1f} 秒。"
        )
        emit(event_queue, "done", summary, output_dir, errors)

    except ProcessingCancelled:
        elapsed = time.perf_counter() - started_at
        emit(
            event_queue,
            "cancelled",
            f"处理已安全停止，用时 {elapsed:.1f} 秒。",
            output_dir,
        )
    except Exception as exc:
        emit(event_queue, "fatal", f"处理失败：{exc}")


def select_pdf_file(pdf_var, log_widget):
    selected = filedialog.askopenfilename(
        title="选择要插入的PDF文件",
        filetypes=[("PDF files", "*.pdf")],
    )
    if selected:
        pdf_var.set(selected)
        log_widget.insert(tk.END, f"已选择插入PDF：{selected}\n")
        log_widget.see(tk.END)


def create_gui():
    root = tk.Tk()
    root.title("专利年费请款生成工具（最终版）")
    root.geometry("900x620")
    root.minsize(760, 520)

    event_queue = queue.Queue()
    cancel_event = threading.Event()
    run_state = {"worker": None, "closing": False}

    main_frame = ttk.Frame(root, padding=16)
    main_frame.pack(fill=tk.BOTH, expand=True)

    pdf_frame = ttk.LabelFrame(main_frame, text="PDF插入设置（可选）", padding=10)
    pdf_frame.pack(fill=tk.X)

    insert_var = tk.BooleanVar(value=False)
    pdf_var = tk.StringVar()
    position_var = tk.StringVar(value="前面")

    pdf_button = ttk.Button(
        pdf_frame,
        text="选择PDF文件",
        state=tk.DISABLED,
        command=lambda: select_pdf_file(pdf_var, log_widget),
    )

    insert_checkbox = ttk.Checkbutton(
        pdf_frame,
        text="插入PDF页面",
        variable=insert_var,
        command=lambda: pdf_button.config(
            state=tk.NORMAL if insert_var.get() else tk.DISABLED
        ),
    )
    insert_checkbox.pack(side=tk.LEFT, padx=(0, 8))
    pdf_button.pack(side=tk.LEFT, padx=4)
    ttk.Combobox(
        pdf_frame,
        textvariable=position_var,
        values=("前面", "后面"),
        width=7,
        state="readonly",
    ).pack(side=tk.LEFT, padx=8)
    ttk.Label(pdf_frame, textvariable=pdf_var).pack(side=tk.LEFT, padx=8)

    option_frame = ttk.Frame(main_frame, padding=(0, 12))
    option_frame.pack(fill=tk.X)

    ttk.Label(option_frame, text="年费截止年份：").pack(side=tk.LEFT)
    year_var = tk.IntVar(value=datetime.now().year + 1)
    tk.Spinbox(
        option_frame,
        from_=datetime.now().year,
        to=datetime.now().year + 10,
        textvariable=year_var,
        width=7,
    ).pack(side=tk.LEFT, padx=5)

    status_var = tk.StringVar(value="准备就绪")
    ttk.Label(option_frame, textvariable=status_var).pack(side=tk.RIGHT)

    progress = ttk.Progressbar(main_frame, mode="determinate", maximum=100)
    progress.pack(fill=tk.X, pady=(0, 10))

    log_frame = ttk.LabelFrame(main_frame, text="处理日志", padding=6)
    log_frame.pack(fill=tk.BOTH, expand=True)

    log_widget = tk.Text(log_frame, height=18, wrap=tk.WORD)
    log_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scrollbar = ttk.Scrollbar(log_frame, command=log_widget.yview)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    log_widget.configure(yscrollcommand=scrollbar.set)

    def append_log(text):
        log_widget.insert(tk.END, text)
        log_widget.see(tk.END)

    def destroy_after_worker_stops():
        worker = run_state["worker"]
        if worker is not None and worker.is_alive():
            root.after(100, destroy_after_worker_stops)
        else:
            root.destroy()

    def finish_run():
        start_button.config(state=tk.NORMAL)
        cancel_button.config(state=tk.DISABLED)
        if run_state["closing"]:
            root.after(100, destroy_after_worker_stops)

    def request_cancel():
        worker = run_state["worker"]
        if worker is not None and worker.is_alive() and not cancel_event.is_set():
            cancel_event.set()
            cancel_button.config(state=tk.DISABLED)
            status_var.set("正在安全停止，请稍候")
            append_log("正在等待当前步骤完成并安全关闭Microsoft Excel……\n")

    def poll_events():
        try:
            while True:
                event = event_queue.get_nowait()
                event_type = event[0]

                if event_type == "log":
                    append_log(event[1])
                elif event_type == "progress":
                    current, total = event[1], event[2]
                    progress["value"] = current / total * 100 if total else 0
                    status_var.set(f"处理中：{current}/{total}")
                elif event_type == "done":
                    summary, output_dir, errors = event[1], event[2], event[3]
                    append_log(f"\n{summary}\n输出目录：{output_dir}\n")
                    status_var.set("处理完成")
                    if errors:
                        append_log("错误详情：\n" + "\n".join(f"- {item}" for item in errors) + "\n")
                    finish_run()
                    if not run_state["closing"]:
                        messagebox.showinfo("完成", summary)
                elif event_type == "cancelled":
                    summary, output_dir = event[1], event[2]
                    append_log(f"\n{summary}\n已生成文件保留在：{output_dir}\n")
                    status_var.set("处理已取消")
                    finish_run()
                elif event_type == "fatal":
                    message = event[1]
                    append_log(f"❌ {message}\n")
                    status_var.set("处理失败")
                    finish_run()
                    if not run_state["closing"]:
                        messagebox.showerror("错误", message)
        except queue.Empty:
            pass

        root.after(100, poll_events)

    def start_processing():
        active_worker = run_state["worker"]
        if active_worker is not None and active_worker.is_alive():
            return

        file_path = filedialog.askopenfilename(
            title="选择表格文件",
            filetypes=[
                ("Excel files", "*.xlsx *.xlsm *.xls"),
                ("All files", "*.*"),
            ],
        )
        if not file_path:
            return

        if insert_var.get() and not pdf_var.get():
            messagebox.showwarning("提示", "已启用PDF插入，请先选择PDF文件。")
            return
        if insert_var.get() and not os.path.isfile(pdf_var.get()):
            messagebox.showwarning("提示", "选择的PDF文件不存在。")
            return

        try:
            deadline_year = year_var.get()
        except tk.TclError:
            messagebox.showwarning("提示", "请输入有效的截止年份。")
            return

        start_button.config(state=tk.DISABLED)
        cancel_button.config(state=tk.NORMAL)
        progress["value"] = 0
        status_var.set("正在处理")
        append_log("\n" + "=" * 60 + "\n")
        cancel_event.clear()
        run_state["closing"] = False

        worker = threading.Thread(
            target=process_workbook_worker,
            args=(
                file_path,
                insert_var.get(),
                pdf_var.get(),
                position_var.get(),
                deadline_year,
                event_queue,
                cancel_event,
            ),
            daemon=False,
        )
        run_state["worker"] = worker
        worker.start()

    button_frame = ttk.Frame(main_frame)
    button_frame.pack(pady=(12, 0))

    start_button = ttk.Button(
        button_frame,
        text="选择表格文件并开始处理",
        command=start_processing,
    )
    start_button.pack(side=tk.LEFT, padx=5)

    cancel_button = ttk.Button(
        button_frame,
        text="取消处理",
        state=tk.DISABLED,
        command=request_cancel,
    )
    cancel_button.pack(side=tk.LEFT, padx=5)

    def on_close():
        worker = run_state["worker"]
        if worker is not None and worker.is_alive():
            should_close = messagebox.askyesno(
                "确认退出",
                "任务仍在处理中。是否等待当前步骤结束、关闭Excel后再退出？",
            )
            if not should_close:
                return
            run_state["closing"] = True
            request_cancel()
            return
        root.destroy()

    append_log(
        "最终版：整批任务只启动一次Microsoft Excel。\n"
        "截止日规则：忽略申请年份，按申请月日整体比较并取最早值。\n"
        "需要：Windows、Microsoft Excel、pandas、openpyxl、pywin32。\n"
        "如需PDF插入，还需要：pypdf（也兼容PyPDF2）。\n"
    )

    root.after(100, poll_events)
    root.protocol("WM_DELETE_WINDOW", on_close)
    root.mainloop()


if __name__ == "__main__":
    create_gui()
