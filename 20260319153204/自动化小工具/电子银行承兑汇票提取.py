from __future__ import annotations

import re
import traceback
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path


from tempfile import TemporaryDirectory
from typing import Any
import tkinter as tk

from tkinter import filedialog, messagebox

import pandas as pd

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

try:
    from paddleocr import PaddleOCR
except ImportError:
    PaddleOCR = None


OUTPUT_COLUMNS = [
    "票据号码",
    "出票人全称",
    "收款人全称",
    "承兑人全称",
    "票据金额",
    "提示付款人名称",
    "付款或拒付日期",
    "背书序号",
    "背书人",
    "被背书人",
    "背书日期",
    "来源文件",
    "处理状态",
    "备注",
]

FIELD_ALIASES = {
    "票据号码": ["票据号码", "票据号"],
    "出票人全称": ["出票人全称", "出票人"],
    "收款人全称": ["收款人全称", "收款人"],
    "承兑人全称": ["承兑人全称", "承兑人"],
    "票据金额": ["票据金额", "票面金额", "票据金额（大写）", "票据金额(大写)", "票据金额（小写）", "票据金额(小写)"],
    "提示付款人名称": ["提示付款人名称", "提示付款人", "付款人名称"],
    "付款或拒付日期": ["付款或拒付日期", "付款日期", "拒付日期"],
}

TABLE_PRIORITY_FIELDS = [
    "出票人全称",
    "收款人全称",
    "承兑人全称",
    "提示付款人名称",
    "付款或拒付日期",
]

ENDORSEMENT_LABELS = {
    "背书人": ["背书人"],
    "被背书人": ["被背书人"],
    "背书日期": ["背书日期"],
}

OTHER_STOP_LABELS = [
    "出票日期",
    "票据到期日",
    "票据金额",
    "票面金额",
    "出票地",
    "保证人",
    "质押登记",
    "转让背书",
    "不得转让",
    "提示付款",
    "提示付款人名称",
    "付款或拒付日期",
    "票据行为人详细信息",
    "票据行为人信息",
    "票据行为人",
    "行为人详细信息",
]

ALL_LABELS = [
    alias
    for values in list(FIELD_ALIASES.values()) + list(ENDORSEMENT_LABELS.values())
    for alias in values
] + OTHER_STOP_LABELS

TABLE_TITLE_KEYWORDS = ["票据行为人详细信息", "票据行为人信息", "行为人详细信息"]
PARTY_NAME_FIELDS = ["出票人全称", "收款人全称", "承兑人全称"]
PARTY_INFO_LABEL_ALIASES = {
    "出票人全称": ["出票人信息"],
    "收款人全称": ["收款人信息"],
    "承兑人全称": ["承兑人信息"],
}
FULL_NAME_LABEL_ALIASES = ["全称", "名称"]
PARTY_NAME_LOCK_KEY = "__party_names_locked__"

PARTY_NAME_STOP_ALIASES = [



    "账号",
    "开户行",
    "开户银行",
    "行号",
    "地址",
    "电话",
    "邮编",
    "组织机构代码",
    "统一社会信用代码",
    "提示付款人名称",
    "付款或拒付日期",
    "出票人信息",
    "收款人信息",
    "承兑人信息",
]

INVALID_COMPANY_NAME_VALUES = {
    "信息",
    "出票人",
    "收款人",
    "承兑人",
    "出票人信息",
    "收款人信息",
    "承兑人信息",
    "全称",
    "名称",
}

TABLE_ROW_FIELD_RULES = {
    "出票人全称": {
        "row_keywords": ["出票人信息", "出票人"],
        "value_aliases": FULL_NAME_LABEL_ALIASES,
        "stop_aliases": PARTY_NAME_STOP_ALIASES,
    },
    "收款人全称": {
        "row_keywords": ["收款人信息", "收款人"],
        "value_aliases": FULL_NAME_LABEL_ALIASES,
        "stop_aliases": PARTY_NAME_STOP_ALIASES,
    },
    "承兑人全称": {
        "row_keywords": ["承兑人信息", "承兑人"],
        "value_aliases": FULL_NAME_LABEL_ALIASES,
        "stop_aliases": PARTY_NAME_STOP_ALIASES,
    },
    "提示付款人名称": {
        "row_keywords": ["提示付款人名称", "提示付款人"],
        "value_aliases": ["提示付款人名称", "提示付款人"],
        "stop_aliases": ["付款或拒付日期", "拒付理由", "付款或拒付理由"],
    },
    "付款或拒付日期": {
        "row_keywords": ["付款或拒付日期", "付款日期", "拒付日期"],
        "value_aliases": ["付款或拒付日期", "付款日期", "拒付日期"],
        "stop_aliases": ["拒付理由", "付款或拒付理由", "备注"],
    },
}



_ocr_engine = None




@dataclass

class TextBox:
    page_no: int
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    score: float = 0.0

    @property
    def center_x(self) -> float:
        return (self.x0 + self.x1) / 2

    @property
    def center_y(self) -> float:
        return (self.y0 + self.y1) / 2

    @property
    def width(self) -> float:
        return self.x1 - self.x0

    @property
    def height(self) -> float:
        return self.y1 - self.y0


@dataclass
class TextLine:
    page_no: int
    text: str
    x0: float
    y0: float
    x1: float
    y1: float


@dataclass
class EndorsementRecord:
    endorser: str = ""
    endorsee: str = ""
    endorse_date: str = ""
    page_no: int = 0
    sort_y: float = 0.0
    sort_x: float = 0.0


class UserCancelled(Exception):
    """用户取消选择。"""


def create_hidden_root() -> tk.Tk:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    return root


def center_window(window: tk.Tk, width: int, height: int) -> None:
    window.update_idletasks()
    screen_w = window.winfo_screenwidth()
    screen_h = window.winfo_screenheight()
    left = (screen_w - width) // 2
    top = (screen_h - height) // 2
    window.geometry(f"{width}x{height}+{left}+{top}")


def show_info(title: str, message: str) -> None:
    root = create_hidden_root()
    try:
        messagebox.showinfo(title, message, parent=root)
    finally:
        root.destroy()


def show_error(title: str, message: str) -> None:
    root = create_hidden_root()
    try:
        messagebox.showerror(title, message, parent=root)
    finally:
        root.destroy()


def choose_input_mode() -> str | None:
    choice: dict[str, str | None] = {"value": None}


    def set_choice(value: str | None) -> None:
        choice["value"] = value
        dialog.destroy()

    dialog = tk.Tk()
    dialog.title("选择处理方式")
    dialog.attributes("-topmost", True)
    dialog.resizable(False, False)

    tk.Label(
        dialog,
        text="请选择电子银行承兑汇票 PDF 的处理方式",
        padx=20,
        pady=15,
        font=("微软雅黑", 10, "bold"),
    ).pack()

    btn_frame = tk.Frame(dialog, padx=20, pady=10)
    btn_frame.pack()

    tk.Button(
        btn_frame,
        text="选择 PDF 文件\n(可多选)",
        width=18,
        height=3,
        command=lambda: set_choice("files"),
    ).grid(row=0, column=0, padx=8, pady=5)

    tk.Button(
        btn_frame,
        text="选择文件夹\n(批量处理)",
        width=18,
        height=3,
        command=lambda: set_choice("folder"),
    ).grid(row=0, column=1, padx=8, pady=5)

    tk.Button(dialog, text="取消", width=12, command=lambda: set_choice(None)).pack(pady=(0, 12))

    center_window(dialog, 420, 180)
    dialog.mainloop()
    return choice["value"]


def choose_pdf_paths() -> list[Path]:
    mode = choose_input_mode()
    if not mode:
        raise UserCancelled("未选择处理方式")

    root = create_hidden_root()
    try:
        if mode == "files":
            file_paths = filedialog.askopenfilenames(
                title="请选择电子银行承兑汇票 PDF 文件（可多选）",
                filetypes=[("PDF 文件", "*.pdf")],
            )
            pdf_paths = [Path(path) for path in file_paths if path]
        else:
            folder = filedialog.askdirectory(title="请选择包含 PDF 的文件夹")
            if not folder:
                raise UserCancelled("未选择文件夹")
            pdf_paths = sorted(Path(folder).rglob("*.pdf"))
    finally:
        root.destroy()

    pdf_paths = sorted({path.resolve() for path in pdf_paths if path.exists()})
    if not pdf_paths:
        raise UserCancelled("未找到可处理的 PDF 文件")
    return pdf_paths


def choose_save_path() -> Path:
    default_name = f"电子银行承兑汇票提取结果_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    root = create_hidden_root()
    try:
        save_path = filedialog.asksaveasfilename(
            title="请选择导出 Excel 保存位置",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel 文件", "*.xlsx")],
        )
    finally:
        root.destroy()

    if not save_path:
        raise UserCancelled("未选择导出路径")
    return Path(save_path)


def normalize_text(text: str) -> str:
    text = text or ""
    return re.sub(r"[\s\u3000]+", "", text)


def label_pattern(alias: str) -> str:
    normalized_alias = normalize_text(alias)
    if normalized_alias == "背书人":
        return r"(?<!被)背书人"
    return re.escape(normalized_alias)


def contains_alias(text: str, alias: str) -> bool:
    normalized = normalize_text(text)
    return bool(re.search(label_pattern(alias), normalized))


def find_alias_span(text: str, alias: str) -> tuple[int, int] | None:
    normalized = normalize_text(text)
    match = re.search(label_pattern(alias), normalized)
    if not match:
        return None
    return match.start(), match.end()


def contains_any_label(text: str) -> bool:
    return any(contains_alias(text, label) for label in ALL_LABELS)


def clean_value(text: str) -> str:
    text = text or ""
    text = text.replace("\n", "").replace("\r", "")
    text = re.sub(r"^[：:;；,，._\-\s]+", "", text)
    text = re.sub(r"[：:;；,，._\-\s]+$", "", text)
    text = text.replace("（盖章）", "")
    text = text.replace("盖章", "")
    return text.strip()


def normalize_bill_no(text: str) -> str:
    value = clean_value(text).upper().replace("O", "0")
    match = re.search(r"[A-Z0-9]{6,40}", value)
    return match.group(0) if match else value


def normalize_company_name(text: str) -> str:
    value = clean_value(text)
    value = re.sub(r"^(全称|名称)", "", value)
    value = re.sub(r"(电子商业汇票系统|转让背书栏|不得转让|票据行为人详细信息)$", "", value)
    if value.startswith("司") and not value.startswith("公司"):
        if value.endswith("公"):
            value = value[1:] + "司"
        elif "公司" in value[1:] or "有限公" in value:
            value = value[1:]
    return clean_value(value)



def looks_like_company_name(value: str) -> bool:
    normalized = normalize_text(value)
    if not normalized or normalized in INVALID_COMPANY_NAME_VALUES:
        return False
    if "请予以承兑" in normalized or "到期无条件付款" in normalized:
        return False
    if normalized.startswith("承诺") and "汇票" in normalized:
        return False
    return True


def normalize_date(text: str) -> str:

    value = clean_value(text)
    if not value:
        return ""

    match = re.search(r"(20\d{2})[年\-./](\d{1,2})[月\-./](\d{1,2})日?", value)
    if match:
        year, month, day = match.groups()
        return f"{int(year):04d}-{int(month):02d}-{int(day):02d}"

    match = re.search(r"(20\d{2})(\d{2})(\d{2})", re.sub(r"\D", "", value))
    if match:
        year, month, day = match.groups()
        return f"{int(year):04d}-{int(month):02d}-{int(day):02d}"

    return value


CHINESE_AMOUNT_DIGITS = {
    "零": 0,
    "〇": 0,
    "壹": 1,
    "贰": 2,
    "貳": 2,
    "叁": 3,
    "參": 3,
    "肆": 4,
    "伍": 5,
    "陆": 6,
    "陸": 6,
    "柒": 7,
    "捌": 8,
    "玖": 9,
}
CHINESE_AMOUNT_UNITS = {"拾": 10, "佰": 100, "仟": 1000}
CHINESE_AMOUNT_SECTION_UNITS = {"万": 10000, "萬": 10000, "亿": 100000000, "億": 100000000}


def parse_chinese_integer_amount(text: str) -> int:
    total = 0
    section = 0
    number = 0
    has_number = False

    for char in text:
        if char in CHINESE_AMOUNT_DIGITS:
            number = CHINESE_AMOUNT_DIGITS[char]
            has_number = True
        elif char in CHINESE_AMOUNT_UNITS:
            if not has_number:
                number = 1
            section += number * CHINESE_AMOUNT_UNITS[char]
            number = 0
            has_number = False
        elif char in CHINESE_AMOUNT_SECTION_UNITS:
            section += number
            total += section * CHINESE_AMOUNT_SECTION_UNITS[char]
            section = 0
            number = 0
            has_number = False

    return total + section + number


def parse_chinese_amount(text: str) -> float | None:
    value = normalize_text(clean_value(text))
    if not value:
        return None

    value = value.replace("人民币", "").replace("圆", "元").replace("圓", "元")
    value = value.replace("整", "").replace("正", "")
    value = re.sub(r"[^零〇壹贰貳叁參肆伍陆陸柒捌玖拾佰仟万萬亿億元角分]", "", value)
    if not value or not re.search(r"[零〇壹贰貳叁參肆伍陆陸柒捌玖]", value):
        return None

    if "元" in value:
        integer_text, _, fraction_text = value.partition("元")
    elif "角" in value or "分" in value:
        integer_text, fraction_text = "", value
    else:
        integer_text, fraction_text = value, ""

    integer_value = parse_chinese_integer_amount(integer_text) if integer_text else 0
    fraction_value = 0.0

    jiao_match = re.search(r"([零〇壹贰貳叁參肆伍陆陸柒捌玖])角", fraction_text)
    if jiao_match:
        fraction_value += CHINESE_AMOUNT_DIGITS[jiao_match.group(1)] / 10

    fen_match = re.search(r"([零〇壹贰貳叁參肆伍陆陸柒捌玖])分", fraction_text)
    if fen_match:
        fraction_value += CHINESE_AMOUNT_DIGITS[fen_match.group(1)] / 100

    return round(integer_value + fraction_value, 2)


def parse_amount_number(text: str) -> float | None:
    value = clean_value(text)
    if not value:
        return None

    # 优先：¥/￥符号后面紧跟的数字（OCR可能在¥前混入杂字符）
    currency_match = re.search(r"[¥￥]\s*([0-9,，]+(?:\.\d{1,2})?)", value)
    if currency_match:
        num_str = currency_match.group(1).replace(",", "").replace("，", "")
        try:
            return round(float(num_str), 2)
        except ValueError:
            pass

    compact = value.replace("人民币", "").replace("¥", "").replace("￥", "")
    compact = compact.replace(",", "").replace("，", "").replace("元", "")
    # 找最长的合理金额数字（带小数）
    all_matches = re.findall(r"\d+(?:\.\d{1,2})?", compact)
    if all_matches:
        # 优先取带小数点的，其次取最大的（避免取到前缀杂字符产生的数字）
        with_decimal = [m for m in all_matches if "." in m]
        if with_decimal:
            return round(float(with_decimal[0]), 2)
        # 没有小数，取最大数字（跳过1位数的杂字符）
        candidates = [float(m) for m in all_matches if len(m) >= 2]
        if candidates:
            return round(max(candidates), 2)

    return parse_chinese_amount(value)


def format_amount_number(amount: float) -> str:
    return f"{amount:,.2f}"


def normalize_amount(text: str) -> str:
    amount = parse_amount_number(text)
    if amount is not None:
        return format_amount_number(amount)
    return clean_value(text)



def normalize_field_value(field_name: str, text: str) -> str:
    if field_name == "票据号码":
        return normalize_bill_no(text)
    if field_name in {"出票人全称", "收款人全称", "承兑人全称", "提示付款人名称", "背书人", "被背书人"}:
        return normalize_company_name(text)
    if field_name in {"背书日期", "付款或拒付日期"}:
        return normalize_date(text)
    if field_name == "票据金额":
        return normalize_amount(text)
    return clean_value(text)


def is_meaningful_value(value: str) -> bool:
    if not value:
        return False
    normalized = normalize_text(value)
    if normalized in {"", "识别失败", "未识别"}:
        return False
    return normalized not in {normalize_text(label) for label in ALL_LABELS}


def is_label_text(text: str) -> bool:
    normalized = normalize_text(text)
    if not normalized:
        return False
    for label in ALL_LABELS:
        span = find_alias_span(normalized, label)
        if not span:
            continue
        start, end = span
        if start == 0 and end == len(normalized):
            return True
        if start == 0 and normalized[end:end + 1] in {"", "：", ":"}:
            return True
    return False


def line_center_x(line: TextLine) -> float:
    return (line.x0 + line.x1) / 2


def line_center_y(line: TextLine) -> float:
    return (line.y0 + line.y1) / 2



def build_lines(boxes: list[TextBox], y_tolerance: float = 18) -> list[TextLine]:
    lines: list[TextLine] = []
    pages = sorted({box.page_no for box in boxes})

    for page_no in pages:
        page_boxes = [box for box in boxes if box.page_no == page_no]
        page_boxes.sort(key=lambda item: (item.center_y, item.x0))
        current: list[TextBox] = []
        baseline = 0.0

        for box in page_boxes:
            if not current:
                current = [box]
                baseline = box.center_y
                continue

            tolerance = max(y_tolerance, min(box.height, current[0].height) * 0.7)
            if abs(box.center_y - baseline) <= tolerance:
                current.append(box)
                baseline = sum(item.center_y for item in current) / len(current)
            else:
                current.sort(key=lambda item: item.x0)
                lines.append(
                    TextLine(
                        page_no=page_no,
                        text=" ".join(item.text for item in current),
                        x0=min(item.x0 for item in current),
                        y0=min(item.y0 for item in current),
                        x1=max(item.x1 for item in current),
                        y1=max(item.y1 for item in current),
                    )
                )
                current = [box]
                baseline = box.center_y

        if current:
            current.sort(key=lambda item: item.x0)
            lines.append(
                TextLine(
                    page_no=page_no,
                    text=" ".join(item.text for item in current),
                    x0=min(item.x0 for item in current),
                    y0=min(item.y0 for item in current),
                    x1=max(item.x1 for item in current),
                    y1=max(item.y1 for item in current),
                )
            )

    return lines


def lines_to_text(lines: list[TextLine]) -> str:
    return "\n".join(line.text for line in lines)


def find_label_boxes(boxes: list[TextBox], aliases: list[str]) -> list[TextBox]:
    matches = []
    for box in boxes:
        if any(contains_alias(box.text, alias) for alias in aliases):
            matches.append(box)
    return sorted(matches, key=lambda item: (item.page_no, item.y0, item.x0))


def extract_inline_value(text: str, aliases: list[str], stop_labels: list[str]) -> str:
    normalized = normalize_text(text)
    for alias in aliases:
        span = find_alias_span(normalized, alias)
        if not span:
            continue
        _, end = span
        remainder = normalized[end:]
        remainder = re.sub(r"^[：:：]+", "", remainder)
        stop_positions = []
        for label in stop_labels:
            stop_span = find_alias_span(remainder, label)
            if stop_span:
                stop_positions.append(stop_span[0])
        if stop_positions:
            remainder = remainder[: min(stop_positions)]
        cleaned = clean_value(remainder)
        if cleaned:
            return cleaned
    return ""


def extract_region_text(
    boxes: list[TextBox],
    page_no: int,
    x0: float,
    y0: float,
    x1: float,
    y1: float,
) -> str:
    region_boxes = [
        box
        for box in boxes
        if box.page_no == page_no
        and box.x0 >= x0
        and box.x1 <= x1
        and box.y0 >= y0
        and box.y1 <= y1
        and not is_label_text(box.text)
    ]
    region_boxes.sort(key=lambda item: (item.center_y, item.x0))
    return clean_value("".join(item.text for item in region_boxes))


def sort_lines(lines: list[TextLine]) -> list[TextLine]:
    return sorted(lines, key=lambda item: (item.page_no, item.y0, item.x0))


def sort_boxes(boxes: list[TextBox]) -> list[TextBox]:
    return sorted(boxes, key=lambda item: (item.page_no, item.y0, item.x0))


def boxes_to_text(boxes: list[TextBox]) -> str:
    return "".join(box.text for box in sorted(boxes, key=lambda item: item.x0))


def get_first_page_table_top(page_lines: list[TextLine]) -> float:
    table_top = max(line.y1 for line in page_lines) * 0.45
    for line in page_lines:
        normalized = normalize_text(line.text)
        if any(keyword in normalized for keyword in TABLE_TITLE_KEYWORDS):
            table_top = min(table_top, line.y0)
            break
    return table_top


def extract_text_from_box_row_range(row: list[TextBox], left: float, right: float) -> str:
    pieces: list[str] = []
    for box in sorted(row, key=lambda item: item.x0):
        overlap_left = max(box.x0, left)
        overlap_right = min(box.x1, right)
        if overlap_right <= overlap_left:
            continue
        if is_label_text(box.text):
            continue
        pieces.append(box.text)
    return clean_value("".join(pieces))


def group_lines_by_rows(lines: list[TextLine], y_tolerance: float = 22) -> list[list[TextLine]]:

    rows: list[list[TextLine]] = []
    for line in sort_lines(lines):
        if not rows:
            rows.append([line])
            continue
        last_row = rows[-1]
        last_y = sum(item.y0 for item in last_row) / len(last_row)
        if line.page_no == last_row[0].page_no and abs(line.y0 - last_y) <= y_tolerance:
            last_row.append(line)
        else:
            rows.append([line])
    return rows


def group_boxes_by_rows(boxes: list[TextBox], y_tolerance: float = 24) -> list[list[TextBox]]:
    rows: list[list[TextBox]] = []
    for box in sort_boxes(boxes):
        if not rows:
            rows.append([box])
            continue
        last_row = rows[-1]
        last_center = sum(item.center_y for item in last_row) / len(last_row)
        tolerance = max(y_tolerance, min(box.height, last_row[0].height) * 0.6)
        if box.page_no == last_row[0].page_no and abs(box.center_y - last_center) <= tolerance:
            last_row.append(box)
        else:
            rows.append([box])
    return rows


def build_first_page_table_box_rows(page_boxes: list[TextBox], page_lines: list[TextLine]) -> list[list[TextBox]]:
    if not page_boxes or not page_lines:
        return []

    table_top = get_first_page_table_top(page_lines)
    region_boxes = [box for box in page_boxes if box.y0 >= table_top]
    rows: list[list[TextBox]] = []
    for row in group_boxes_by_rows(region_boxes):
        row = sorted(row, key=lambda item: item.x0)
        row_text = normalize_text(boxes_to_text(row))
        if not row_text:
            continue
        if any(keyword in row_text for keyword in TABLE_TITLE_KEYWORDS):
            continue
        rows.append(row)
    return rows


def get_first_page_table_title_bottom(page_lines: list[TextLine]) -> float:
    title_matches = [line.y1 for line in page_lines if any(keyword in normalize_text(line.text) for keyword in TABLE_TITLE_KEYWORDS)]
    if title_matches:
        return max(title_matches)
    return get_first_page_table_top(page_lines)


def extract_value_between_box_labels(
    row: list[TextBox],
    label_box: TextBox,
    next_label: TextBox | None,
    label_aliases: list[str],
    stop_aliases: list[str],
) -> str:
    inline = extract_inline_value(label_box.text, label_aliases, stop_aliases)
    if inline:
        return inline

    ordered = sorted(row, key=lambda item: item.x0)
    right_limit = next_label.x0 - 4 if next_label else float("inf")
    pieces: list[str] = []
    for box in ordered:
        if box is label_box:
            continue
        if box.x0 < label_box.x1 - 4:
            continue
        if box.x0 >= right_limit:
            break
        text = clean_value(box.text)
        if not text:
            continue
        if any(contains_alias(text, alias) for alias in stop_aliases):
            break
        if is_label_text(text) and not any(contains_alias(text, alias) for alias in label_aliases):
            break
        pieces.append(text)
    return clean_value("".join(pieces))


FULLNAME_LABEL_CHARS = {"全", "称", "名"}   # OCR可能把"全称"/"名称"拆成单字


def row_merged_text(row: list[TextBox]) -> str:
    """把行内所有box文字按x顺序拼接。"""
    return "".join(b.text for b in sorted(row, key=lambda b: b.x0))


def is_fullname_label_box(box: TextBox) -> bool:
    """判断一个box是否是全称/名称标签（含OCR拆字情况）。"""
    t = normalize_text(box.text)
    # 完整词
    if any(contains_alias(t, alias) for alias in FULL_NAME_LABEL_ALIASES):
        return True
    # OCR单字碎片
    if t in FULLNAME_LABEL_CHARS:
        return True
    return False


def find_fullname_label_columns(row: list[TextBox]) -> list[float]:
    """
    在一行里找出所有"全称"标签的右边缘x坐标，作为每列值区间的左起点。
    支持OCR把"全称"拆成"全"+"称"两个box的情况——取最后一个碎片的x1。
    """
    ordered = sorted(row, key=lambda b: b.x0)
    col_starts: list[float] = []
    i = 0
    while i < len(ordered):
        box = ordered[i]
        t = normalize_text(box.text)
        # 完整 全称/名称
        if any(contains_alias(t, alias) for alias in FULL_NAME_LABEL_ALIASES):
            col_starts.append(box.x1)
            i += 1
            continue
        # 单字碎片：连续的 全/称/名 合并
        if t in FULLNAME_LABEL_CHARS:
            j = i
            while j < len(ordered) and normalize_text(ordered[j].text) in FULLNAME_LABEL_CHARS:
                j += 1
            col_starts.append(ordered[j - 1].x1)
            i = j
            continue
        i += 1
    return col_starts


def extract_party_names_from_fullname_row(page_boxes: list[TextBox], page_lines: list[TextLine]) -> tuple[dict[str, str], bool]:
    """
    定位逻辑（按你描述的版式）：
    1. 找第1页"票据行为人详细信息"标题
    2. 标题下方第一行含有"出票人信息"/"收款人信息"/"承兑人信息"的行
       ——该行同时含有这三个词和三列"全称"标签
    3. 按三列"全称"标签的x位置划分列区间，每列区间内非标签文字即为对应全称
    4. 如果步骤2找不到（出票人信息等在不同行），则退而求其次：
       找标题下方第一个含有≥2个"全称"特征box的行，同样按列区间取值
    """
    title_bottom = get_first_page_table_title_bottom(page_lines)
    table_rows = build_first_page_table_box_rows(page_boxes, page_lines)

    # --- 找标题下方第一个有≥2个全称特征box的行（直接找最可靠的全称标签行）---
    target_row: list[TextBox] | None = None
    for row in table_rows:
        row_top = min(b.y0 for b in row)
        if row_top < title_bottom - 8:
            continue
        fullname_like = [b for b in row if is_fullname_label_box(b)]
        if len(fullname_like) >= 2:
            target_row = row
            break

    if target_row is None:
        return {}, False

    # --- 找三列全称标签的右边缘，作为值区间的左起点 ---
    col_starts = find_fullname_label_columns(target_row)
    if len(col_starts) < 1:
        return {}, False

    # 补全不足3列：用页面右侧作为结束
    page_right = max(b.x1 for b in page_boxes) + 10.0
    col_ends: list[float] = col_starts[1:] + [page_right]

    results: dict[str, str] = {field_name: "" for field_name in PARTY_NAME_FIELDS}

    # 全称值只在 target_row 本身（y_tolerance=24 已把同行box合并进来）
    # 对承兑人列额外往上找一行（承兑人公司名可能比全称标签稍高）
    target_top = min(b.y0 for b in target_row)
    target_bottom = max(b.y1 for b in target_row)
    row_h = max(target_bottom - target_top, 12.0)

    for col_idx, field_name in enumerate(PARTY_NAME_FIELDS):
        if col_idx >= len(col_starts):
            break
        x_left = col_starts[col_idx]
        x_right = col_ends[col_idx] - 2.0

        # 确定该列的搜索行集合：
        # 出票人/收款人只用 target_row；承兑人（最后一列）额外加上方一行
        if col_idx == len(PARTY_NAME_FIELDS) - 1:
            search_rows: list[list[TextBox]] = []
            for row in table_rows:
                rt = min(b.y0 for b in row)
                if rt < target_top - row_h * 1.5:
                    continue
                if rt > target_bottom + 4:
                    break
                search_rows.append(row)
        else:
            search_rows = [target_row]

        pieces: list[str] = []
        for row in search_rows:
            for box in sorted(row, key=lambda b: b.x0):
                if box.center_x < x_left or box.center_x > x_right:
                    continue
                text = clean_value(box.text)
                if not text:
                    continue
                if is_fullname_label_box(box):
                    continue
                if any(contains_alias(text, alias) for alias in PARTY_NAME_STOP_ALIASES):
                    continue
                if is_label_text(text):
                    continue
                pieces.append(text)

        value = clean_value("".join(pieces))
        picked = pick_best_field_value(field_name, [value]) if value else ""
        if picked:
            results[field_name] = picked

    return results, True





def row_contains_keywords(row: list[TextBox], keywords: list[str]) -> bool:
    row_text = normalize_text(boxes_to_text(row))
    return any(normalize_text(keyword) in row_text for keyword in keywords)


def extract_value_to_right_in_box_row(row: list[TextBox], label_aliases: list[str], stop_aliases: list[str]) -> str:

    ordered = sorted(row, key=lambda item: item.x0)
    combined_stop_aliases = list(dict.fromkeys(stop_aliases + ALL_LABELS))

    for index, box in enumerate(ordered):
        if not any(contains_alias(box.text, alias) for alias in label_aliases):
            continue

        inline = extract_inline_value(box.text, label_aliases, combined_stop_aliases)
        if inline:
            return inline

        pieces: list[str] = []
        for other in ordered[index + 1:]:
            text = clean_value(other.text)
            if not text:
                continue
            if any(contains_alias(text, alias) for alias in stop_aliases):
                break
            if is_label_text(text):
                break
            pieces.append(text)

        cleaned = clean_value("".join(pieces))
        if cleaned:
            return cleaned

    return ""


def row_has_any_field_alias(row: list[TextLine], field_names: list[str]) -> bool:


    return any(
        any(contains_alias(line.text, alias) for alias in FIELD_ALIASES[field_name])
        for line in row
        for field_name in field_names
    )


def extract_column_text_from_rows(
    rows: list[list[TextLine]],
    left: float,
    right: float,
    max_rows: int = 2,
) -> str:
    pieces: list[str] = []
    used_rows = 0
    for row in rows:
        row_pieces = []
        for line in sorted(row, key=lambda item: item.x0):
            center_x = line_center_x(line)
            if left <= center_x < right and not contains_any_label(line.text):
                row_pieces.append(line.text)
        if row_pieces:
            pieces.append("".join(row_pieces))
            used_rows += 1
        if used_rows >= max_rows:
            break
    return clean_value("".join(pieces))


def is_numeric_amount_value(value: str) -> bool:
    cleaned = clean_value(value)
    return bool(re.fullmatch(r"\d{1,3}(?:,\d{3})*\.\d{2}", cleaned) or re.fullmatch(r"\d+\.\d{2}", cleaned))


def is_date_like_value(value: str) -> bool:

    cleaned = clean_value(value)
    return bool(re.search(r"20\d{2}[年\-./]?\d{1,2}[月\-./]?\d{1,2}日?", cleaned) or re.search(r"20\d{6}", re.sub(r"\D", "", cleaned)))


def pick_best_field_value(field_name: str, candidates: list[str]) -> str:
    valid_candidates: list[str] = []
    for candidate in candidates:
        normalized = normalize_field_value(field_name, candidate)
        if not is_meaningful_value(normalized):
            continue
        if field_name == "票据号码" and len(normalized) < 6:
            continue
        if field_name in {"出票人全称", "收款人全称", "承兑人全称", "提示付款人名称", "背书人", "被背书人"} and len(normalized) < 2:
            continue
        if field_name in {"付款或拒付日期", "背书日期"} and not is_date_like_value(normalized):
            continue
        valid_candidates.append(normalized)

    if field_name == "票据金额":
        for candidate in valid_candidates:
            if is_numeric_amount_value(candidate):
                return candidate

    return valid_candidates[0] if valid_candidates else ""





def extract_field_from_layout(boxes: list[TextBox], field_name: str, aliases: list[str], stop_labels: list[str]) -> str:
    label_boxes = find_label_boxes(boxes, aliases)
    candidates: list[str] = []

    for label_box in label_boxes:
        inline = extract_inline_value(label_box.text, aliases, stop_labels)
        if inline:
            candidates.append(inline)

        same_line = extract_region_text(
            boxes,
            page_no=label_box.page_no,
            x0=label_box.x1 + 4,
            y0=label_box.y0 - 10,
            x1=label_box.x1 + max(220, label_box.width * 6),
            y1=label_box.y1 + 18,
        )
        if same_line:
            candidates.append(same_line)

        below = extract_region_text(
            boxes,
            page_no=label_box.page_no,
            x0=label_box.x0 - 20,
            y0=label_box.y1,
            x1=label_box.x1 + max(180, label_box.width * 4),
            y1=label_box.y1 + max(90, label_box.height * 5),
        )
        if below:
            candidates.append(below)

    return pick_best_field_value(field_name, candidates)


def extract_field_from_lines(lines: list[TextLine], field_name: str, aliases: list[str], stop_labels: list[str]) -> str:
    candidates: list[str] = []
    ordered_lines = sort_lines(lines)

    for index, line in enumerate(ordered_lines):
        if not any(contains_alias(line.text, alias) for alias in aliases):
            continue

        inline = extract_inline_value(line.text, aliases, stop_labels)
        if inline:
            candidates.append(inline)

        same_row_texts = []
        for other in ordered_lines:
            if other.page_no != line.page_no:
                continue
            if abs(line_center_y(other) - line_center_y(line)) > 16:
                continue
            if other.x0 < line.x1 - 8:
                continue
            if contains_any_label(other.text):
                continue
            same_row_texts.append(other.text)
        if same_row_texts:
            candidates.append(clean_value("".join(same_row_texts)))

        below_texts = []
        for other in ordered_lines[index + 1:index + 4]:
            if other.page_no != line.page_no:
                break
            if other.y0 - line.y0 > 120:
                break
            if contains_any_label(other.text):
                break
            below_texts.append(other.text)
        if below_texts:
            candidates.append(clean_value("".join(below_texts)))

    return pick_best_field_value(field_name, candidates)


def extract_field_from_text(full_text: str, field_name: str, aliases: list[str], stop_labels: list[str]) -> str:
    normalized = normalize_text(full_text)
    if not normalized:
        return ""

    alias_pattern = "|".join(label_pattern(alias) for alias in aliases)
    stop_pattern = "|".join(re.escape(normalize_text(label)) for label in stop_labels)
    pattern = rf"(?:{alias_pattern})[：:：]*([\s\S]{{1,80}}?)(?=(?:{stop_pattern})|$)"
    match = re.search(pattern, normalized)
    if not match:
        return ""

    return pick_best_field_value(field_name, [match.group(1)])


def extract_first_page_table_fields(boxes: list[TextBox], lines: list[TextLine]) -> dict[str, str]:
    page_lines = [line for line in sort_lines(lines) if line.page_no == 1]
    page_boxes = [box for box in sort_boxes(boxes) if box.page_no == 1]
    if not page_lines or not page_boxes:
        return {}

    results: dict[str, str] = {}
    party_name_values, party_name_locked = extract_party_names_from_fullname_row(page_boxes, page_lines)
    if party_name_locked:
        results.update(party_name_values)
        results[PARTY_NAME_LOCK_KEY] = "1"

    box_rows = build_first_page_table_box_rows(page_boxes, page_lines)
    if box_rows:
        for field_name, rule in TABLE_ROW_FIELD_RULES.items():
            if party_name_locked and field_name in PARTY_NAME_FIELDS:
                continue
            row_keywords = rule["row_keywords"]
            value_aliases = rule["value_aliases"]
            stop_aliases = rule["stop_aliases"]
            for row in box_rows:
                if not row_contains_keywords(row, row_keywords):
                    continue
                row_value = extract_value_to_right_in_box_row(row, value_aliases, stop_aliases)
                value = pick_best_field_value(field_name, [row_value])
                if value:
                    results[field_name] = value
                    break

    lower_half_y = get_first_page_table_top(page_lines)


    region_lines = [line for line in page_lines if line.y0 >= lower_half_y]
    rows = group_lines_by_rows(region_lines)
    field_names = TABLE_PRIORITY_FIELDS
    stop_labels = list(dict.fromkeys(ALL_LABELS))

    for row_index, row in enumerate(rows):
        row = sorted(row, key=lambda item: item.x0)
        row_text = normalize_text("".join(item.text for item in row))
        if any(keyword in row_text for keyword in TABLE_TITLE_KEYWORDS):
            continue
        if not row_has_any_field_alias(row, field_names):
            continue

        label_entries: list[tuple[str, TextLine]] = []
        for line in row:
            for field_name in field_names:
                if any(contains_alias(line.text, alias) for alias in FIELD_ALIASES[field_name]):
                    inline = extract_inline_value(line.text, FIELD_ALIASES[field_name], stop_labels)
                    if inline and not results.get(field_name):
                        results[field_name] = pick_best_field_value(field_name, [inline])
                    label_entries.append((field_name, line))
                    break

        if not label_entries:
            continue

        deduped_entries: list[tuple[str, TextLine]] = []
        seen_fields: set[str] = set()
        for field_name, line in label_entries:
            if field_name in seen_fields:
                continue
            seen_fields.add(field_name)
            deduped_entries.append((field_name, line))
        label_entries = sorted(deduped_entries, key=lambda item: line_center_x(item[1]))

        candidate_rows: list[list[TextLine]] = []
        base_y = min(item.y0 for item in row)
        for next_row in rows[row_index + 1:]:
            next_y = min(item.y0 for item in next_row)
            if next_y - base_y > 120:
                break
            next_row_text = normalize_text("".join(item.text for item in next_row))
            if any(keyword in next_row_text for keyword in TABLE_TITLE_KEYWORDS):
                continue
            if row_has_any_field_alias(next_row, field_names):
                break
            candidate_rows.append(next_row)
            if len(candidate_rows) >= 2:
                break

        row_left = min(item.x0 for item in row) - 20
        row_right = max(item.x1 for item in row) + 80

        for idx, (field_name, line) in enumerate(label_entries):
            if results.get(field_name):
                continue
            current_center = line_center_x(line)
            left = row_left if idx == 0 else (current_center + line_center_x(label_entries[idx - 1][1])) / 2
            right = row_right if idx == len(label_entries) - 1 else (current_center + line_center_x(label_entries[idx + 1][1])) / 2

            same_row_value = extract_column_text_from_rows([[item for item in row if item is not line]], left, right, max_rows=1)
            column_value = extract_column_text_from_rows(candidate_rows, left, right, max_rows=2)
            value = pick_best_field_value(field_name, [same_row_value, column_value])
            if value:
                results[field_name] = value

    return {name: value for name, value in results.items() if value}



def extract_amount_fallback(full_text: str) -> str:
    normalized = normalize_text(full_text)
    patterns = [
        r"票据金额(?:（大写）|\(大写\)|大写)[：:：]*([零壹贰叁肆伍陆柒捌玖拾佰仟万亿元角分整正]+)",
        r"大写[：:：]*([零壹贰叁肆伍陆柒捌玖拾佰仟万亿元角分整正]+)",
        r"票据金额(?:（大写）|\(大写\)|（小写）|\(小写\))?[：:：]*([人民币¥￥0-9,，.零壹贰叁肆伍陆柒捌玖拾佰仟万亿元角分整正]+)",
        r"(?:人民币|¥|￥)([0-9,，.]+元?)",
    ]
    for pattern in patterns:
        match = re.search(pattern, normalized)
        if match:
            return normalize_amount(match.group(1))
    return ""




def extract_date_after_keywords(full_text: str, keywords: list[str]) -> str:
    normalized = normalize_text(full_text)
    for keyword in keywords:
        if keyword not in normalized:
            continue
        tail = normalized.split(keyword, 1)[1][:40]
        match = re.search(r"20\d{2}[年\-./]?\d{1,2}[月\-./]?\d{1,2}日?", tail)
        if match:
            return normalize_date(match.group(0))
    return ""


def extract_basic_fields(boxes: list[TextBox], lines: list[TextLine]) -> dict[str, str]:
    full_text = lines_to_text(lines)
    results: dict[str, str] = {}
    stop_labels = list(dict.fromkeys(ALL_LABELS))
    table_fields = extract_first_page_table_fields(boxes, lines)
    locked_party_names = table_fields.get(PARTY_NAME_LOCK_KEY) == "1"

    for field_name, aliases in FIELD_ALIASES.items():
        if locked_party_names and field_name in PARTY_NAME_FIELDS:
            results[field_name] = table_fields.get(field_name, "")
            continue

        candidates: list[str] = []
        if table_fields.get(field_name):
            candidates.append(table_fields[field_name])


        layout_value = extract_field_from_layout(boxes, field_name, aliases, stop_labels)
        if layout_value:
            candidates.append(layout_value)

        line_value = extract_field_from_lines(lines, field_name, aliases, stop_labels)
        if line_value:
            candidates.append(line_value)

        text_value = extract_field_from_text(full_text, field_name, aliases, stop_labels)
        if text_value:
            candidates.append(text_value)

        if field_name == "票据金额":
            amount_value = extract_amount_fallback(full_text)
            if amount_value:
                candidates.append(amount_value)

        if field_name == "付款或拒付日期":
            prompt_date = extract_date_after_keywords(full_text, ["付款或拒付日期", "付款日期"])
            if prompt_date:
                candidates.append(prompt_date)


        results[field_name] = pick_best_field_value(field_name, candidates)

    return results



def nearest_label(
    current_label: TextBox,
    candidates: list[TextBox],
    max_dx: float,
    max_dy: float,
) -> TextBox | None:
    filtered = []
    for item in candidates:
        if item.page_no != current_label.page_no:
            continue
        dx = abs(item.center_x - current_label.center_x)
        dy = item.center_y - current_label.center_y
        if dy < -15 or dy > max_dy or dx > max_dx:
            continue
        score = dy + dx * 0.35
        filtered.append((score, item))

    if not filtered:
        return None
    return sorted(filtered, key=lambda pair: pair[0])[0][1]


def extract_label_value(boxes: list[TextBox], label_box: TextBox, aliases: list[str], stop_labels: list[str]) -> str:
    inline = extract_inline_value(label_box.text, aliases, stop_labels)
    if inline:
        return inline

    same_line = extract_region_text(
        boxes,
        page_no=label_box.page_no,
        x0=label_box.x1 + 4,
        y0=label_box.y0 - 10,
        x1=label_box.x1 + max(260, label_box.width * 8),
        y1=label_box.y1 + 15,
    )
    if same_line:
        return same_line

    below = extract_region_text(
        boxes,
        page_no=label_box.page_no,
        x0=label_box.x0 - 10,
        y0=label_box.y1,
        x1=label_box.x1 + max(320, label_box.width * 9),
        y1=label_box.y1 + max(120, label_box.height * 6),
    )
    return below


def unique_endorsements(records: list[EndorsementRecord]) -> list[EndorsementRecord]:
    unique: list[EndorsementRecord] = []
    seen: set[tuple[str, str, str]] = set()

    for record in sorted(records, key=lambda item: (item.page_no, item.sort_y, item.sort_x)):
        endorser = normalize_company_name(record.endorser)
        endorsee = normalize_company_name(record.endorsee)
        endorse_date = normalize_date(record.endorse_date)

        if not endorser and not endorsee:
            continue

        key = (endorser, endorsee, endorse_date)
        if key in seen:
            continue
        seen.add(key)
        unique.append(
            EndorsementRecord(
                endorser=endorser,
                endorsee=endorsee,
                endorse_date=endorse_date,
                page_no=record.page_no,
                sort_y=record.sort_y,
                sort_x=record.sort_x,
            )
        )

    return unique


def extract_endorsements_from_layout(boxes: list[TextBox]) -> list[EndorsementRecord]:
    records: list[EndorsementRecord] = []
    stop_labels = list(dict.fromkeys(ALL_LABELS))
    labels_by_type = {
        name: find_label_boxes(boxes, aliases)
        for name, aliases in ENDORSEMENT_LABELS.items()
    }
    page_numbers = sorted(
        {
            label.page_no
            for labels in labels_by_type.values()
            for label in labels
        }
    )

    for page_no in page_numbers:
        page_labels = {
            name: [label for label in labels if label.page_no == page_no]
            for name, labels in labels_by_type.items()
        }
        record_count = max((len(labels) for labels in page_labels.values()), default=0)
        for index in range(record_count):
            endorser_label = page_labels["背书人"][index] if index < len(page_labels["背书人"]) else None
            endorsee_label = page_labels["被背书人"][index] if index < len(page_labels["被背书人"]) else None
            date_label = page_labels["背书日期"][index] if index < len(page_labels["背书日期"]) else None
            anchor_label = next((item for item in [endorser_label, endorsee_label, date_label] if item), None)
            if anchor_label is None:
                continue

            used_labels = [item for item in [endorser_label, endorsee_label, date_label] if item is not None]
            record = EndorsementRecord(
                endorser=extract_label_value(boxes, endorser_label, ENDORSEMENT_LABELS["背书人"], stop_labels) if endorser_label else "",
                endorsee=extract_label_value(boxes, endorsee_label, ENDORSEMENT_LABELS["被背书人"], stop_labels) if endorsee_label else "",
                endorse_date=extract_label_value(boxes, date_label, ENDORSEMENT_LABELS["背书日期"], stop_labels) if date_label else "",
                page_no=page_no,
                sort_y=min(item.y0 for item in used_labels),
                sort_x=min(item.x0 for item in used_labels),
            )
            records.append(record)

    return unique_endorsements(records)



def next_non_label_value(lines: list[TextLine], start_index: int) -> str:
    pieces: list[str] = []
    start_line = lines[start_index]
    for idx in range(start_index + 1, min(start_index + 4, len(lines))):
        line = lines[idx]
        if line.page_no != start_line.page_no:
            break
        if line.y0 - start_line.y0 > 120:
            break
        normalized = normalize_text(line.text)
        if not normalized:
            continue
        if contains_any_label(normalized):
            break
        pieces.append(normalized)
        if len("".join(pieces)) >= 40:
            break
    return clean_value("".join(pieces))


def extract_endorsements_from_lines(lines: list[TextLine]) -> list[EndorsementRecord]:
    records: list[EndorsementRecord] = []
    current = EndorsementRecord()
    stop_labels = list(dict.fromkeys(ALL_LABELS))

    def flush_current() -> None:
        nonlocal current
        if current.endorser or current.endorsee:
            records.append(current)
        current = EndorsementRecord()

    for idx, line in enumerate(lines):
        normalized = normalize_text(line.text)
        if not normalized:
            continue

        has_endorser = contains_alias(normalized, "背书人")
        has_endorsee = contains_alias(normalized, "被背书人")
        has_date = contains_alias(normalized, "背书日期")

        if not any([has_endorser, has_endorsee, has_date]):
            continue

        if has_endorser and current.endorser and (current.endorsee or current.endorse_date):
            flush_current()

        if has_endorser:
            value = extract_inline_value(line.text, ENDORSEMENT_LABELS["背书人"], stop_labels) or next_non_label_value(lines, idx)
            current.endorser = current.endorser or value
            current.page_no = line.page_no
            current.sort_y = line.y0
            current.sort_x = line.x0

        if has_endorsee:
            value = extract_inline_value(line.text, ENDORSEMENT_LABELS["被背书人"], stop_labels) or next_non_label_value(lines, idx)
            current.endorsee = current.endorsee or value
            current.page_no = line.page_no
            current.sort_y = current.sort_y or line.y0
            current.sort_x = current.sort_x or line.x0

        if has_date:
            value = extract_inline_value(line.text, ENDORSEMENT_LABELS["背书日期"], stop_labels) or next_non_label_value(lines, idx)
            current.endorse_date = current.endorse_date or value
            current.page_no = line.page_no
            current.sort_y = current.sort_y or line.y0
            current.sort_x = current.sort_x or line.x0
            flush_current()

    flush_current()
    return unique_endorsements(records)



def extract_endorsements(boxes: list[TextBox], lines: list[TextLine]) -> list[EndorsementRecord]:
    layout_records = extract_endorsements_from_layout(boxes)
    line_records = extract_endorsements_from_lines(lines)
    return unique_endorsements(layout_records + line_records)


def parse_ocr_result(raw_result: object, page_no: int) -> list[TextBox]:
    if not raw_result:
        return []

    if isinstance(raw_result, list) and raw_result and isinstance(raw_result[0], list):
        first = raw_result[0]
        if first and isinstance(first[0], list) and len(first[0]) == 2:
            raw_lines = first
        else:
            raw_lines = raw_result
    else:
        raw_lines = []

    parsed: list[TextBox] = []
    for item in raw_lines:
        if not isinstance(item, list) or len(item) < 2:
            continue
        box_points, text_info = item[0], item[1]
        if not isinstance(box_points, list) or not text_info:
            continue
        text = text_info[0] if isinstance(text_info, (list, tuple)) else ""
        score = float(text_info[1]) if isinstance(text_info, (list, tuple)) and len(text_info) > 1 else 0.0
        if not text:
            continue
        xs = [point[0] for point in box_points if isinstance(point, (list, tuple)) and len(point) >= 2]
        ys = [point[1] for point in box_points if isinstance(point, (list, tuple)) and len(point) >= 2]
        if not xs or not ys:
            continue
        parsed.append(
            TextBox(
                page_no=page_no,
                text=str(text),
                x0=min(xs),
                y0=min(ys),
                x1=max(xs),
                y1=max(ys),
                score=score,
            )
        )
    return parsed


def get_ocr_engine() -> Any:
    global _ocr_engine
    if PaddleOCR is None:
        raise RuntimeError("缺少 paddleocr，请先安装 requirements 文件中的依赖。")
    if _ocr_engine is None:
        print("⏳ 正在初始化 PaddleOCR，首次启动会加载模型，请稍等...")
        _ocr_engine = PaddleOCR(use_angle_cls=True, lang="ch", show_log=False)
    return _ocr_engine



def ocr_pdf(pdf_path: Path) -> tuple[list[TextBox], list[TextLine]]:
    if fitz is None:
        raise RuntimeError("缺少 PyMuPDF（fitz），请先安装 requirements 文件中的依赖。")

    ocr_engine = get_ocr_engine()
    all_boxes: list[TextBox] = []

    with TemporaryDirectory(prefix="bill_ocr_") as tmp_dir:
        temp_dir = Path(tmp_dir)
        with fitz.open(pdf_path) as document:
            for page_index in range(document.page_count):
                page = document.load_page(page_index)
                matrix = fitz.Matrix(2.4, 2.4)
                pixmap = page.get_pixmap(matrix=matrix, alpha=False)
                image_path = temp_dir / f"page_{page_index + 1}.png"
                pixmap.save(str(image_path))
                raw_result = ocr_engine.ocr(str(image_path), cls=True)
                all_boxes.extend(parse_ocr_result(raw_result, page_index + 1))

    lines = build_lines(all_boxes)
    return all_boxes, lines


def process_pdf(pdf_path: Path) -> list[dict[str, Any]]:

    boxes, lines = ocr_pdf(pdf_path)
    if not boxes:
        return [
            {
                "票据号码": "",
                "出票人全称": "",
                "收款人全称": "",
                "承兑人全称": "",
                "背书序号": 0,
                "背书人": "",
                "被背书人": "",
                "背书日期": "",
                "来源文件": pdf_path.name,
                "处理状态": "失败",
                "备注": "OCR 未识别到有效文字",
            }
        ]

    basic_fields = extract_basic_fields(boxes, lines)
    endorsements = extract_endorsements(boxes, lines)

    missing_fields = [name for name, value in basic_fields.items() if not value]
    note = "；".join(f"{field}未识别" for field in missing_fields)
    status = "成功" if not missing_fields else "部分识别"

    rows: list[dict[str, Any]] = []

    if endorsements:
        for index, record in enumerate(endorsements, start=1):
            rows.append(
                {
                    "票据号码": basic_fields["票据号码"],
                    "出票人全称": basic_fields["出票人全称"],
                    "收款人全称": basic_fields["收款人全称"],
                    "承兑人全称": basic_fields["承兑人全称"],
                    "票据金额": basic_fields["票据金额"],
                    "提示付款人名称": basic_fields["提示付款人名称"],
                    "付款或拒付日期": basic_fields["付款或拒付日期"],
                    "背书序号": index,
                    "背书人": record.endorser,
                    "被背书人": record.endorsee,
                    "背书日期": normalize_date(record.endorse_date),
                    "来源文件": pdf_path.name,
                    "处理状态": status,
                    "备注": note,
                }

            )
    else:
        rows.append(
            {
                "票据号码": basic_fields["票据号码"],
                "出票人全称": basic_fields["出票人全称"],
                "收款人全称": basic_fields["收款人全称"],
                "承兑人全称": basic_fields["承兑人全称"],
                "票据金额": basic_fields["票据金额"],
                "提示付款人名称": basic_fields["提示付款人名称"],
                "付款或拒付日期": basic_fields["付款或拒付日期"],
                "背书序号": 0,
                "背书人": "",
                "被背书人": "",
                "背书日期": "",
                "来源文件": pdf_path.name,
                "处理状态": status,
                "备注": note or "未识别到转让背书记录",
            }
        )


    return rows


def export_to_excel(rows: list[dict[str, Any]], save_path: Path) -> None:
    dataframe = pd.DataFrame.from_records(rows)
    dataframe = dataframe.reindex(columns=OUTPUT_COLUMNS)

    with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
        dataframe.to_excel(writer, sheet_name="提取结果", index=False)
        worksheet = writer.sheets["提取结果"]
        worksheet.freeze_panes = "A2"

        amount_column_index = OUTPUT_COLUMNS.index("票据金额") + 1
        for row_index in range(2, worksheet.max_row + 1):
            cell = worksheet.cell(row=row_index, column=amount_column_index)
            if cell.value in {None, ""}:
                continue
            amount = parse_amount_number(str(cell.value))
            if amount is None:
                continue
            cell.value = amount
            cell.number_format = "#,##0.00"

        for column_index, column_cells in enumerate(worksheet.columns, start=1):
            values = []
            for cell in column_cells:
                if column_index == amount_column_index and isinstance(cell.value, (int, float)):
                    values.append(f"{cell.value:,.2f}")
                else:
                    values.append("" if cell.value is None else str(cell.value))
            width = min(max(len(value) for value in values) + 2, 40)
            worksheet.column_dimensions[column_cells[0].column_letter].width = width



def check_runtime_dependencies() -> None:
    missing = []
    if fitz is None:
        missing.append("PyMuPDF")
    if PaddleOCR is None:
        missing.append("paddleocr")
    if missing:
        raise RuntimeError(
            "缺少运行依赖："
            + "、".join(missing)
            + "。\n请先执行 requirements 文件中的安装命令，再重新运行脚本。"
        )


def main() -> None:
    print("🚀 电子银行承兑汇票提取工具启动...\n")

    try:
        check_runtime_dependencies()
        pdf_paths = choose_pdf_paths()
        save_path = choose_save_path()
    except UserCancelled as exc:
        print(f"⚠️ 已取消：{exc}")
        return
    except Exception as exc:
        show_error("启动失败", str(exc))
        print(f"❌ 启动失败：{exc}")
        return

    print(f"📂 本次共选择 {len(pdf_paths)} 个 PDF 文件。")
    print(f"💾 导出路径：{save_path}\n")

    all_rows: list[dict[str, Any]] = []

    success_count = 0
    partial_count = 0
    fail_count = 0

    for index, pdf_path in enumerate(pdf_paths, start=1):
        print(f"[{index}/{len(pdf_paths)}] 正在处理：{pdf_path.name}")
        try:
            rows = process_pdf(pdf_path)
            all_rows.extend(rows)
            row_status = rows[0]["处理状态"] if rows else "失败"
            if row_status == "成功":
                success_count += 1
            elif row_status == "部分识别":
                partial_count += 1
            else:
                fail_count += 1
            print(f"    ✅ 完成：{row_status}")
        except Exception as exc:
            fail_count += 1
            print(f"    ❌ 失败：{exc}")
            traceback.print_exc()
            all_rows.append(
                {
                    "票据号码": "",
                    "出票人全称": "",
                    "收款人全称": "",
                    "承兑人全称": "",
                    "票据金额": "",
                    "提示付款人名称": "",
                    "付款或拒付日期": "",
                    "背书序号": 0,
                    "背书人": "",
                    "被背书人": "",
                    "背书日期": "",
                    "来源文件": pdf_path.name,
                    "处理状态": "失败",
                    "备注": str(exc),
                }

            )

    if not all_rows:
        show_error("没有结果", "没有生成任何可导出的提取结果。")
        return

    try:
        export_to_excel(all_rows, save_path)
    except Exception as exc:
        show_error("导出失败", f"Excel 导出失败：{exc}")
        print(f"❌ Excel 导出失败：{exc}")
        return

    summary = (
        f"处理完成！\n\n"
        f"PDF 总数：{len(pdf_paths)}\n"
        f"完全成功：{success_count}\n"
        f"部分识别：{partial_count}\n"
        f"处理失败：{fail_count}\n\n"
        f"结果文件：{save_path}"
    )
    print("\n🎉 处理完成！")
    print(summary)
    show_info("处理完成", summary)


if __name__ == "__main__":
    main()
