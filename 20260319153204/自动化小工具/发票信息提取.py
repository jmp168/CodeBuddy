"""
发票信息提取工具 V2.4
支持：数电发票（普通/专用）、铁路电子客票、通行费财政电子票据（各省财政厅格式）、
      通行费增值税电子发票、手撕通行费收据图片（从文件名提取关键字段）、
      机动车销售统一发票图片（从文件名提取关键字段）
PDF 发票提取文字层（无需 OCR）
输出：Excel 文件
"""
from __future__ import annotations

import re
import sys
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any

import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

# ─────────────────────────────────────────────────────────
# 输出列定义
# ─────────────────────────────────────────────────────────
OUTPUT_COLUMNS = [
    "文件名",
    "报销日期",
    "报销人",
    "发票类型",
    "发票代码",
    "发票号码",
    "开票日期",
    "购买方名称",
    "购买方统一社会信用代码",
    "销售方名称",
    "销售方统一社会信用代码",
    "项目名称",
    "金额",
    "税额",
    "价税合计",
    "开票人",
    "处理状态",
    "备注",
]


# ─────────────────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────────────────

def normalize_text(text: str) -> str:
    """全角转半角，统一空白"""
    text = text or ""
    result = []
    for ch in text:
        code = ord(ch)
        if 0xFF01 <= code <= 0xFF5E:
            result.append(chr(code - 0xFEE0))
        else:
            result.append(ch)
    return "".join(result)


def clean_amount(val: str) -> str:
    """清理金额，返回两位小数字符串"""
    if not val:
        return ""
    val = val.replace(",", "").replace("，", "").replace(" ", "").replace("￥", "").replace("¥", "")
    try:
        return f"{float(val):,.2f}"
    except ValueError:
        return val.strip()


def normalize_date(text: str) -> str:
    """统一日期格式为 YYYY-MM-DD"""
    if not text:
        return ""
    m = re.search(r"(20\d{2})[年\-/.](\d{1,2})[月\-/.](\d{1,2})日?", text)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return text.strip()


def extract_pdf_text(pdf_path: Path) -> str:
    """提取 PDF 所有页文本，保留换行"""
    if fitz is None:
        raise RuntimeError("缺少 PyMuPDF，请安装：pip install pymupdf")
    parts: list[str] = []
    with fitz.open(str(pdf_path)) as doc:
        for page in doc:
            parts.append(page.get_text("text"))
    return "\n".join(parts)


def is_image_only_pdf(pdf_path: Path) -> bool:
    """检查 PDF 是否只有图片（无文字层）"""
    if fitz is None:
        return False
    with fitz.open(str(pdf_path)) as doc:
        for page in doc:
            if page.get_text("text").strip():
                return False
    return True


def ocr_image_to_text(image_path: Path) -> str:
    """使用 PaddleOCR 识别图片文字"""
    try:
        from paddleocr import PaddleOCR
        ocr = PaddleOCR(use_angle_cls=True, lang='ch', show_log=False)
        result = ocr.ocr(str(image_path), cls=True)
        texts = []
        if result and result[0]:
            for line in result[0]:
                if line:
                    texts.append(line[1][0])
        return "\n".join(texts)
    except ImportError:
        raise ImportError("未安装 PaddleOCR，请运行：pip install paddlepaddle paddleocr")
    except Exception as e:
        raise RuntimeError(f"OCR 识别失败：{e}")


# ─────────────────────────────────────────────────────────
# 发票类型识别
# ─────────────────────────────────────────────────────────

def detect_invoice_type(text: str) -> str:
    """根据文本内容识别发票类型"""
    t = normalize_text(text)
    # 铁路客票优先
    if "铁路电子客票" in t:
        return "铁路电子客票"
    if "机动车销售统一发票" in t:
        return "机动车销售统一发票"
    if "二手车销售统一发票" in t:
        return "二手车销售统一发票"
    # 财政电子票据（过路费/收费公路，有"票据代码"/"票据号码"字样）
    if "票据代码" in t and "票据号码" in t:
        return "通行费财政电子票据"
    # 通行费增值税电子发票（有"通行费"+"发票号码"）
    if "通行费" in t and ("电子发票" in t or "发票号码" in t):
        return "通行费电子发票"
    # 增值税专用/普通发票（含"电子发票（专用发票）"等写法）
    if re.search(r"增值税专用发票|电子发票.{0,4}专用发票|全电发票.{0,4}专用", t):
        return "增值税专用发票"
    if re.search(r"增值税普通发票|电子发票.{0,4}普通发票|全电发票.{0,4}普通", t):
        return "增值税普通发票"
    if "全电发票" in t:
        return "全电发票"
    if "数字化电子发票" in t or "数电发票" in t:
        return "数电发票"
    if "发票号码" in t or "开票日期" in t:
        return "其他电子发票"
    return "其他发票"


# ─────────────────────────────────────────────────────────
# 核心提取：普通电子发票（数电发票/增值税普通/专用）
# ─────────────────────────────────────────────────────────
# 真实文本样例（已验证）：
# '电子发票（普通发票）\n发票号码：\n开票日期：\n购\n买\n方\n信\n息\n统一社会信用代码/纳税人识别号：\n
#  销\n售\n方\n信\n息\n统一社会信用代码/纳税人识别号：\n名称：\n名称：\n项目名称\n...
#  26362000000279343801\n2026年02月16日\n贺州市望宝山石材有限公司\n91451100MA5KCGNA1J\n
#  分宜县汽运实业有限责任公司环城加油站\n91360521MA35FW8W9Y\n¥359.82\n¥46.78\n
#  肆佰零陆圆陆角整\n¥406.60\n丁杏花\n*汽油*汽油\n'
#
# 特点：字段标签行（"发票号码："）和值行是分开的独立行

def extract_normal_invoice(lines: list[str], raw: str) -> dict[str, str]:
    """提取普通电子发票字段（数电普票/专票/增值税普票/专票）
    
    真实文本结构（已用样本验证）：
    - 字段标签行（"发票号码："）与值行分离，各占独立行
    - 购买方/销售方名称和信用代码按顺序出现：购方名称→购方代码→销方名称→销方代码
    - 合计：¥金额（独立行）→ ¥税额（独立行）
    - 价税合计：大写汉字金额（独立行）→ ¥小写数字（独立行）
    - 开票人：在"开票人："标签后同行或下行
    """
    result: dict[str, str] = {k: "" for k in [
        "发票代码", "发票号码", "开票日期", "购买方名称", "购买方统一社会信用代码",
        "销售方名称", "销售方统一社会信用代码", "项目名称", "金额", "税额", "价税合计", "开票人"
    ]}

    # ── 发票号码
    # 同行格式："发票号码：26362000000279343801"
    m = re.search(r"发票号码[：:]\s*(\d{8,20})", raw)
    if m:
        result["发票号码"] = m.group(1).strip()
    else:
        # 标签与值分行：找"发票号码："标签后第一个纯数字行
        for i, line in enumerate(lines):
            if re.search(r"发票号码[：:]\s*$", line.strip()):
                for j in range(i + 1, min(i + 8, len(lines))):
                    s = lines[j].strip()
                    if re.fullmatch(r"\d{8,20}", s):
                        result["发票号码"] = s
                        break
                break
        # 兜底：全文第一个20位纯数字独立行
        if not result["发票号码"]:
            for line in lines:
                if re.fullmatch(r"\d{20}", line.strip()):
                    result["发票号码"] = line.strip()
                    break

    # ── 开票日期
    m = re.search(r"开票日期[：:]\s*(20\d{2}年\d{1,2}月\d{1,2}日)", raw)
    if m:
        result["开票日期"] = normalize_date(m.group(1))
    else:
        for i, line in enumerate(lines):
            if re.search(r"开票日期[：:]\s*$", line.strip()):
                for j in range(i + 1, min(i + 8, len(lines))):
                    s = lines[j].strip()
                    if re.search(r"20\d{2}年\d{1,2}月\d{1,2}日", s):
                        result["开票日期"] = normalize_date(s)
                        break
                break
        if not result["开票日期"]:
            m2 = re.search(r"(20\d{2}年\d{1,2}月\d{1,2}日)", raw)
            if m2:
                result["开票日期"] = normalize_date(m2.group(1))

    # ── 购买方名称、购买方信用代码、销售方名称、销售方信用代码
    #
    # 数电发票存在两种格式：
    # 格式A（标签:值 同行）：
    #   名称:贺州市望宝山石材有限公司
    #   统一社会信用代码/纳税人识别号:91451100MA5KCGNA1J
    #   （购方信息区）
    #   名称:广州昊超电子商务有限公司
    #   统一社会信用代码/纳税人识别号:91440101MA59KMAM7T
    # 格式B（值单独成行）：
    #   购\n买\n方\n信\n息\n...
    #   贺州市望宝山石材有限公司
    #   91451100MA5KCGNA1J
    #   销\n售\n方\n信\n息\n...
    #   分宜县汽运实业有限责任公司
    #   91360521MA35FW8W9Y
    #
    # 策略：优先用正则直接从"名称:"/"统一社会信用代码:"标签同行提取（格式A）
    #       若不够，再用"信用代码独立行+前一有效行为名称"兜底（格式B）

    is_credit_code = lambda s: bool(re.fullmatch(r"[0-9A-Z]{15,20}", s)) and not s.isdigit()

    # ── 格式A：直接从标签行提取所有名称和信用代码（按出现顺序）
    names_a: list[str] = []
    codes_a: list[str] = []
    for line in lines:
        s = line.strip()
        # 名称:xxx（标签同行）
        m_n = re.match(r"名\s*称[：:]\s*(.+)", s)
        if m_n:
            val = m_n.group(1).strip()
            if len(val) >= 3:
                names_a.append(val)
        # 统一社会信用代码/纳税人识别号:xxx（标签同行）
        m_c = re.match(r"(?:统一社会信用代码|纳税人识别号)[/／纳税人识别号]*[：:]\s*([0-9A-Z]{15,20})", s)
        if m_c:
            codes_a.append(m_c.group(1).strip())

    # ── 格式B：信用代码单独成行，前一行为名称
    non_empty = [(i, line.strip()) for i, line in enumerate(lines) if line.strip()]
    _non_name = re.compile(
        r"^(名\s*称|统一社会信用代码|纳税人识别号|购|买|方|信|息|销|售|项目|规格|单位|数量|单价|金额|税率|税额|合计|价税合计|备注|开票|收款|复核|成品油|[¥￥\d\s]+)$"
    )
    code_entries_b: list[tuple[int, str]] = []
    for idx, (_, s) in enumerate(non_empty):
        if is_credit_code(s):
            code_entries_b.append((idx, s))

    names_b: list[str] = []
    codes_b: list[str] = []
    for ne_idx, code_val in code_entries_b:
        codes_b.append(code_val)
        for k in range(ne_idx - 1, max(ne_idx - 5, -1), -1):
            candidate = non_empty[k][1]
            if candidate and not _non_name.match(candidate) and len(candidate) >= 3:
                names_b.append(candidate)
                break

    # ── 合并：优先用格式A，不足时用格式B补充
    names = names_a if names_a else names_b
    codes = codes_a if codes_a else codes_b

    if len(names) >= 1:
        result["购买方名称"] = names[0]
    if len(names) >= 2:
        result["销售方名称"] = names[1]
    if len(codes) >= 1:
        result["购买方统一社会信用代码"] = codes[0]
    if len(codes) >= 2:
        result["销售方统一社会信用代码"] = codes[1]

    # ── 项目名称：*类别*品名 格式（数电发票标准格式）
    m = re.search(r"\*([^*\n\r]+)\*([^*\n\r]+)", raw)
    if m:
        result["项目名称"] = f"{m.group(1).strip()}*{m.group(2).strip()}"
    else:
        m2 = re.search(r"货物或应税[劳务服务]*名称[：:]\s*([^\n\r]{1,50})", raw)
        if m2:
            result["项目名称"] = m2.group(1).strip()

    # ── 价税合计（小写）
    # 数电发票格式：大写汉字行 \n ¥小写数字行
    # 例：肆佰零陆圆陆角整\n¥406.60
    m_pricetax = re.search(
        r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿元角分整圆]{3,}\n\s*[¥￥]\s*([\d,]+\.\d{2})",
        raw
    )
    if not m_pricetax:
        m_pricetax = re.search(r"[（(]小写[）)]\s*[¥￥]\s*([\d,]+\.\d{2})", raw)
    if not m_pricetax:
        m_pricetax = re.search(r"价税合计[^\n¥￥]{0,20}[¥￥]\s*([\d,]+\.\d{2})", raw)
    if m_pricetax:
        result["价税合计"] = clean_amount(m_pricetax.group(1))

    # ── 金额 & 税额
    # 数电发票格式：合计区有两个独立 ¥数字行，依次为金额、税额，之后是价税合计行
    # 策略：收集所有独立 ¥数字行，排除最后一个（价税合计），剩余最后两个即金额/税额
    # 免税发票：金额=价税合计（值相同），不能用"值不等于价税合计"来过滤，否则金额丢失
    all_amt_lines: list[str] = []
    for line in lines:
        s = line.strip()
        m_a = re.match(r"^[¥￥]\s*([\d,]+\.\d{2})$", s)
        if m_a:
            all_amt_lines.append(clean_amount(m_a.group(1)))

    # 去掉最后一个（价税合计），剩余的就是合计区的金额/税额
    candidates = all_amt_lines[:-1] if len(all_amt_lines) >= 2 else all_amt_lines
    if len(candidates) >= 2:
        result["金额"] = candidates[-2]
        result["税额"] = candidates[-1]
    elif len(candidates) == 1:
        result["金额"] = candidates[0]

    # 兜底：同行两个¥数字
    if not result["金额"]:
        m_a2 = re.search(r"[¥￥]\s*([\d,]+\.\d{2})\s+[¥￥]\s*([\d,]+\.\d{2})", raw)
        if m_a2:
            result["金额"] = clean_amount(m_a2.group(1))
            result["税额"] = clean_amount(m_a2.group(2))

    # ── 开票人
    # 数电发票：人名在"开票人："标签之后，有时中间隔着货物类别行
    # 真实结构：开票人：\n成品油\n...\n¥406.60\n丁杏花\n*汽油*汽油
    # 策略1：直接在价税合计值之后找第一个2~5汉字行
    # 策略2：找"开票人："标签后向后最多15行内的2~5汉字行
    person_re = re.compile(r"^[\u4e00-\u9fff]{2,5}$")
    _skip_words = re.compile(
        r"^(合计|价税合计|备注|项目|名称|规格|单位|数量|单价|税率|税额|金额|购买方|销售方|开票日期|发票)$"
    )

    # 先用策略1：价税合计小写值所在行之后的第一个人名行
    if result["价税合计"]:
        pt_val = result["价税合计"].replace(",", "")
        for i, line in enumerate(lines):
            s = line.strip()
            if re.search(re.escape(pt_val), s.replace(",", "")):
                for j in range(i + 1, min(i + 8, len(lines))):
                    ns = lines[j].strip()
                    if person_re.match(ns) and not _skip_words.match(ns):
                        result["开票人"] = ns
                        break
                break

    # 策略2：找"开票人："标签后向后扫
    if not result["开票人"]:
        for i, line in enumerate(lines):
            stripped = line.strip()
            m_il = re.match(r"开票人[：:]\s*(.+)", stripped)
            if m_il:
                val = m_il.group(1).strip()
                if person_re.match(val) and not _skip_words.match(val):
                    result["开票人"] = val
                    break
                for j in range(i + 1, min(i + 15, len(lines))):
                    ns = lines[j].strip()
                    if person_re.match(ns) and not _skip_words.match(ns):
                        result["开票人"] = ns
                        break
                break
            if re.fullmatch(r"开票人[：:]", stripped):
                for j in range(i + 1, min(i + 15, len(lines))):
                    ns = lines[j].strip()
                    if person_re.match(ns) and not _skip_words.match(ns):
                        result["开票人"] = ns
                        break
                break

    return result


# ─────────────────────────────────────────────────────────
# 核心提取：机动车销售统一发票（图片 OCR）
# ─────────────────────────────────────────────────────────
# 机动车发票关键字段布局（纸质连打）：
#   购买方名称、购买方纳税人识别号
#   销售方名称、销售方纳税人识别号
#   不含税价（= 金额）、增值税额（= 税额）、价税合计
#   开票日期

def extract_motor_vehicle_invoice(lines: list[str], raw: str) -> dict[str, str]:
    """从 OCR 文本中提取机动车销售统一发票字段"""
    result: dict[str, str] = {k: "" for k in [
        "发票代码", "发票号码", "开票日期", "购买方名称", "购买方统一社会信用代码",
        "销售方名称", "销售方统一社会信用代码", "项目名称", "金额", "税额", "价税合计", "开票人"
    ]}

    # ── 发票代码 / 发票号码
    m = re.search(r"发票代码[：:﹕]\s*(\d{10,12})", raw)
    if m:
        result["发票代码"] = m.group(1).strip()
    m = re.search(r"发票号码[：:﹕]\s*(\d{6,8})", raw)
    if m:
        result["发票号码"] = m.group(1).strip()

    # ── 开票日期
    m = re.search(r"开票日期[：:﹕]\s*(20\d{2}年\d{1,2}月\d{1,2}日)", raw)
    if m:
        result["开票日期"] = normalize_date(m.group(1))
    else:
        m2 = re.search(r"(20\d{2}年\d{1,2}月\d{1,2}日)", raw)
        if m2:
            result["开票日期"] = normalize_date(m2.group(1))

    # ── 购买方、销售方名称 & 纳税人识别号
    # 机动车发票多栏格局，OCR扫描时"值"在"标签"行的上方（值列先扫到）
    # 查找策略：先在标签上方若干行找，再往下找
    def find_near_line(label_pattern: str, match_func, search_range: int = 8) -> str:
        """在匹配 label_pattern 的行附近（上方优先）查找满足 match_func 的行内容"""
        for i, line in enumerate(lines):
            if re.search(label_pattern, line):
                # 先向上找
                for j in range(i - 1, max(i - search_range, -1), -1):
                    s = lines[j].strip()
                    result_val = match_func(s)
                    if result_val:
                        return result_val
                # 再向下找
                for j in range(i + 1, min(i + search_range, len(lines))):
                    s = lines[j].strip()
                    result_val = match_func(s)
                    if result_val:
                        return result_val
        return ""

    def is_company(s: str) -> str:
        """如果是公司名则返回，否则返回空"""
        if re.search(r"公司|集团|厂|商行|门市|企业|合作社", s) and len(s) >= 4:
            return s
        return ""

    def is_tax_id(s: str) -> str:
        """如果是纳税人识别号（15~20位字母数字，含至少一个字母）则返回，否则返回空"""
        if re.fullmatch(r"[0-9A-Z]{15,20}", s) and not s.isdigit():
            return s
        return ""

    def is_amount(s: str) -> str:
        """匹配独立的 ￥数字行"""
        m2 = re.match(r"^[¥￥]\s*([\d,]+\.\d{2})$", s)
        if m2:
            return m2.group(1)
        return ""

    # 购买方名称（在"购买方名称"标签上方）
    buyer_name = find_near_line(r"购买方名称", is_company)
    if buyer_name:
        result["购买方名称"] = buyer_name

    # 购买方统一社会信用代码（在"纳税人识别号／"标签下方，或购买方名称上方）
    m_bc = re.search(r"纳税人识别号[／/]\s*\n([0-9A-Z]{15,20})", raw)
    if not m_bc:
        # 找第一个 纳税人识别号 标签，向下找税号
        for i, line in enumerate(lines):
            if re.search(r"纳税人识别号", line):
                for j in range(i + 1, min(i + 4, len(lines))):
                    s = lines[j].strip()
                    if is_tax_id(s):
                        result["购买方统一社会信用代码"] = s
                        break
                break
    if m_bc and not result["购买方统一社会信用代码"]:
        result["购买方统一社会信用代码"] = m_bc.group(1).strip()

    # 销售方名称（在"销货单位名称"标签上方）
    seller_name = find_near_line(r"销货单位名称|销售方名称|销售单位", is_company)
    if seller_name:
        result["销售方名称"] = seller_name

    # 销售方统一社会信用代码：找第二个"纳税人识别号"标签附近的税号
    buyer_code = result.get("购买方统一社会信用代码", "")
    nsr_indices = [i for i, line in enumerate(lines) if re.search(r"纳税人识别号", line)]
    if len(nsr_indices) >= 2:
        i2 = nsr_indices[1]
        for j in range(i2 + 1, min(i2 + 4, len(lines))):
            s = lines[j].strip()
            if is_tax_id(s) and s != buyer_code:
                result["销售方统一社会信用代码"] = s
                break
        if not result["销售方统一社会信用代码"]:
            for j in range(i2 - 1, max(i2 - 4, -1), -1):
                s = lines[j].strip()
                if is_tax_id(s) and s != buyer_code:
                    result["销售方统一社会信用代码"] = s
                    break

    # ── 不含税价（金额）：在"不含税价"标签上方的独立￥行
    amt_str = find_near_line(r"不含税价", is_amount, search_range=6)
    if amt_str:
        result["金额"] = clean_amount(amt_str)

    # ── 增值税额（税额）：在"税额"或"增值税"标签上方/下方的独立￥行
    tax_str = find_near_line(r"税\s*额", is_amount, search_range=8)
    if not tax_str:
        tax_str = find_near_line(r"增值税", is_amount, search_range=8)
    if tax_str:
        result["税额"] = clean_amount(tax_str)

    # ── 价税合计：在"价税合计"标签上方的独立￥行
    total_str = find_near_line(r"价税合计", is_amount, search_range=6)
    if total_str:
        result["价税合计"] = clean_amount(total_str)
    # 兜底：全文所有独立￥行取最大值（机动车发票价税合计最大）
    if not result["价税合计"]:
        all_vals = []
        for line in lines:
            s = line.strip()
            m3 = re.match(r"^[¥￥]\s*([\d,]+\.\d{2})$", s)
            if m3:
                try:
                    all_vals.append(float(m3.group(1).replace(",", "")))
                except ValueError:
                    pass
        if all_vals:
            result["价税合计"] = f"{max(all_vals):,.2f}"
    # 如果金额和税额都有，相加得价税合计
    if not result["价税合计"] and result["金额"] and result["税额"]:
        try:
            total = float(result["金额"].replace(",", "")) + float(result["税额"].replace(",", ""))
            result["价税合计"] = f"{total:,.2f}"
        except ValueError:
            pass

    # ── 项目名称（车型/品名）
    m = re.search(r"(?:厂牌型号|品名|车辆类型)[：:﹕]\s*([^\n\r]{2,40})", raw)
    if m:
        result["项目名称"] = m.group(1).strip()

    return result


# ─────────────────────────────────────────────────────────
# 核心提取：铁路电子客票
# ─────────────────────────────────────────────────────────
# 真实文本样例（已验证）：
# '...发票号码:26449123693000180406\nGuangzhou\nG1128\n2026年02月28日\n
#  电子发票（铁路电子客票）\n18:06开\n03车02F号\n票价:￥314.00\n二等座\n
#  3605211973****3611\n钟仁根\n电子客票号:2369365086030199811982026\n
#  贺州市望宝山石材有限公司\n统一社会信用代码:91451100MA5KCGNA1J\n
#  开票日期:2026年03月01日\nChangshanan\n长沙南站\n广州站\n购买方名称:\n'

def extract_railway_ticket(lines: list[str], raw: str) -> dict[str, str]:
    """提取铁路电子客票字段"""
    result: dict[str, str] = {k: "" for k in [
        "发票代码", "发票号码", "开票日期", "购买方名称", "购买方统一社会信用代码",
        "销售方名称", "销售方统一社会信用代码", "项目名称", "金额", "税额", "价税合计", "开票人"
    ]}

    # ── 发票号码
    m = re.search(r"发票号码[：:]\s*(\d{15,25})", raw)
    if m:
        result["发票号码"] = m.group(1).strip()

    # ── 开票日期（铁路票有两个日期：出发日期和开票日期，取开票日期）
    m = re.search(r"开票日期[：:]\s*(20\d{2}年\d{1,2}月\d{1,2}日)", raw)
    if m:
        result["开票日期"] = normalize_date(m.group(1))
    else:
        # 兜底取首个年月日
        m2 = re.search(r"(20\d{2}年\d{1,2}月\d{1,2}日)", raw)
        if m2:
            result["开票日期"] = normalize_date(m2.group(1))

    # ── 购买方名称（单位名称，不是旅客姓名）
    m = re.search(r"购买方名称[：:]\s*([^\n\r]{2,50})", raw)
    if m and m.group(1).strip():
        result["购买方名称"] = m.group(1).strip()
    else:
        # 购买方名称标签后值为空时，往前找单位名（出现在统一社会信用代码前的行）
        for i, line in enumerate(lines):
            if "统一社会信用代码" in line and ":" in line:
                # 统一社会信用代码所在行，往前找单位名
                for j in range(i - 1, max(i - 4, -1), -1):
                    candidate = lines[j].strip()
                    if candidate and len(candidate) >= 4 and not re.search(
                        r"[0-9A-Z]{10,}|开票日期|电子客票|票价|座|车|号|开", candidate
                    ):
                        result["购买方名称"] = candidate
                        break
                break

    # ── 购买方统一社会信用代码
    m = re.search(r"统一社会信用代码[：:]\s*([0-9A-Z]{15,20})", raw)
    if m:
        result["购买方统一社会信用代码"] = m.group(1).strip()

    # ── 销售方名称：铁路承运人
    result["销售方名称"] = "中国国家铁路集团有限公司"
    # 若文本中有更具体的
    m = re.search(r"(?:承运人|铁路局|铁路公司)[：:]\s*([^\n\r]{2,30})", raw)
    if m:
        result["销售方名称"] = m.group(1).strip()

    # ── 项目名称：始发站-终点站 + 车次
    # 文本中车次如 G1128，站名如 长沙南站 广州站
    train_no = ""
    m_train = re.search(r"\b([GDCZTKSgtdcztks]\d{1,4})\b", raw)
    if m_train:
        train_no = m_train.group(1).upper()

    # 站名：汉字+"站"
    stations = re.findall(r"([\u4e00-\u9fff]{2,8}站)", raw)
    # 过滤掉"购买方"等非站名词
    stations = [s for s in stations if s not in {"购买方", "销售方", "开票方"}]
    if len(stations) >= 2:
        result["项目名称"] = f"{stations[0]}-{stations[1]}" + (f"({train_no})" if train_no else "")
    elif train_no:
        result["项目名称"] = f"铁路客票({train_no})"

    # ── 票价（价税合计）
    # 格式A（同行）：票价:￥314.00
    # 格式B（分行）：票价:\n...\n￥76.00（票价标签与金额不同行，金额为最后一个独立￥行）
    m = re.search(r"票价[：:]\s*[¥￥]\s*([\d,]+\.?\d*)", raw)
    if m:
        result["价税合计"] = clean_amount(m.group(1))
    else:
        # 格式B：找"票价:"标签，然后在后续若干行内找第一个 ￥数字 独立行
        for i, line in enumerate(lines):
            if re.search(r"票价[：:]\s*$", line.strip()):
                for j in range(i + 1, min(i + 15, len(lines))):
                    s = lines[j].strip()
                    m2 = re.match(r"^[¥￥]\s*([\d,]+\.?\d*)$", s)
                    if m2:
                        result["价税合计"] = clean_amount(m2.group(1))
                        break
                break
        # 兜底：全文最后一个独立 ￥数字行（铁路客票末尾通常就是票价）
        if not result["价税合计"]:
            last_amt = None
            for line in lines:
                s = line.strip()
                m3 = re.match(r"^[¥￥]\s*([\d,]+\.?\d*)$", s)
                if m3:
                    last_amt = clean_amount(m3.group(1))
            if last_amt:
                result["价税合计"] = last_amt
    if result["价税合计"]:
        # 铁路客票：金额字段直接填票价（含税价）
        result["金额"] = result["价税合计"]

    # ── 旅客姓名（填入开票人字段，便于核对）
    m = re.search(r"([\u4e00-\u9fff]{2,4})\n电子客票号", raw)
    if m:
        result["开票人"] = m.group(1)  # 实为旅客姓名

    return result


# ─────────────────────────────────────────────────────────
# 核心提取：通行费发票
# ─────────────────────────────────────────────────────────

def extract_toll_invoice(lines: list[str], raw: str) -> dict[str, str]:
    """提取通行费电子发票字段"""
    result: dict[str, str] = {k: "" for k in [
        "发票代码", "发票号码", "开票日期", "购买方名称", "购买方统一社会信用代码",
        "销售方名称", "销售方统一社会信用代码", "项目名称", "金额", "税额", "价税合计", "开票人"
    ]}

    # 复用普通发票提取逻辑（通行费电子发票结构类似数电发票）
    base = extract_normal_invoice(lines, raw)
    result.update(base)

    # 项目名称兜底
    if not result["项目名称"]:
        result["项目名称"] = "通行费"

    return result


# ─────────────────────────────────────────────────────────
# 核心提取：通行费财政电子票据（各省财政厅电子票据）
# ─────────────────────────────────────────────────────────
# 真实文本样例（江西省，已验证）：
# '江西省收费公路羊辆通有费票据(电子)\n票据代码：36500026\n票据号码：0328516263\n
#  交款人统一社会信用代码：\n校验码：felb97\n交款人：桂JOJ055\n开票日期：2026-02-10\n
#  ...8010301\n客车车辆通行费\n次\n1\n328.00\n328.00\n...
#  金额合计(大写)叁佰贰拾捌元整\n(小写)328.00\n...
#  复核人：陈韬\n开票人(收款人):贺滢\n'

def extract_toll_financial_ticket(lines: list[str], raw: str) -> dict[str, str]:
    """提取通行费财政电子票据字段（各省财政厅格式，票据代码/票据号码）"""
    result: dict[str, str] = {k: "" for k in [
        "发票代码", "发票号码", "开票日期", "购买方名称", "购买方统一社会信用代码",
        "销售方名称", "销售方统一社会信用代码", "项目名称", "金额", "税额", "价税合计", "开票人"
    ]}

    # ── 发票代码（票据代码）
    m = re.search(r"票据代码[：:]\s*(\S+)", raw)
    if m:
        result["发票代码"] = m.group(1).strip()

    # ── 发票号码（票据号码）
    m = re.search(r"票据号码[：:]\s*(\S+)", raw)
    if m:
        result["发票号码"] = m.group(1).strip()

    # ── 开票日期：支持 YYYY-MM-DD 和 YYYY年MM月DD日 两种格式
    m = re.search(r"开票日期[：:]\s*(20\d{2}[-年/]\d{1,2}[-月/]\d{1,2}日?)", raw)
    if m:
        result["开票日期"] = normalize_date(m.group(1))
    else:
        m2 = re.search(r"(20\d{2}[-年/]\d{1,2}[-月/]\d{1,2}日?)", raw)
        if m2:
            result["开票日期"] = normalize_date(m2.group(1))

    # ── 购买方名称（交款人，可能是车牌号或单位名）
    m = re.search(r"交款人[：:]\s*([^\n\r]{1,50})", raw)
    if m:
        result["购买方名称"] = m.group(1).strip()

    # ── 购买方统一社会信用代码（交款人统一社会信用代码，可能为空）
    m = re.search(r"交款人统一社会信用代码[：:]\s*([0-9A-Z]{15,20})", raw)
    if m:
        result["购买方统一社会信用代码"] = m.group(1).strip()

    # ── 销售方名称：优先取标题行中省份+收费公路部分（去掉"票据(电子)"等后缀）
    # 原始标题例："江西省收费公路羊辆通有费票据(电子)"
    m = re.search(r"([\u4e00-\u9fff]{2,6}(?:省|自治区|市)[^\n\r]{0,20}(?:收费公路|路桥|高速)[^\n\r]{0,15})", raw)
    if m:
        title = m.group(1)
        # 去掉"票据"之后的内容
        title = re.sub(r"票据.*$", "", title).strip()
        if len(title) >= 4:
            result["销售方名称"] = title
    # 若标题提取失败，兜底用执收单位代码所在行前文
    if not result["销售方名称"]:
        m2 = re.search(r"执收单位[：:]\s*([^\n\r]{2,40})", raw)
        if m2:
            result["销售方名称"] = m2.group(1).strip()

    # ── 项目名称：在项目编码（纯数字行）后面的描述行
    # 原始文本：...8010301\n客车车辆通行费\n次\n...
    m = re.search(r"\n(\d{5,10})\n([\u4e00-\u9fff]{2,20})\n", raw)
    if m:
        result["项目名称"] = m.group(2).strip()
    else:
        # 兜底：扫全文中的通行费描述行
        m2 = re.search(r"([\u4e00-\u9fff]{1,6}车辆通行费|车辆通行费|通行费)", raw)
        if m2:
            result["项目名称"] = m2.group(1).strip()

    # ── 价税合计（小写金额）
    # 格式：(小写)328.00 或 (小写)￥328.00
    m = re.search(r"[（(]小写[）)]\s*[¥￥]?\s*([\d,]+\.\d{2})", raw)
    if m:
        result["价税合计"] = clean_amount(m.group(1))
        result["金额"] = result["价税合计"]  # 财政票据无税额，金额=价税合计
    else:
        # 兜底：金额合计行中的数字
        m2 = re.search(r"金额合计[^\d]*([\d,]+\.\d{2})", raw)
        if m2:
            result["价税合计"] = clean_amount(m2.group(1))
            result["金额"] = result["价税合计"]

    # ── 开票人（开票人(收款人)格式）
    m = re.search(r"开票人[（(]?收款人[）)]?[：:]\s*([^\n\r]{1,10})", raw)
    if m:
        result["开票人"] = m.group(1).strip()
    else:
        m2 = re.search(r"开票人[：:]\s*([^\n\r]{1,10})", raw)
        if m2:
            result["开票人"] = m2.group(1).strip()

    return result


# ─────────────────────────────────────────────────────────
# 统一入口
# ─────────────────────────────────────────────────────────

def extract_fields(text: str, invoice_type: str) -> dict[str, str]:
    """根据发票类型分派提取函数"""
    norm = normalize_text(text)
    lines = [ln for ln in norm.splitlines()]  # 保留空行用于定位，但去全角

    if "铁路" in invoice_type or "客票" in invoice_type:
        return extract_railway_ticket(lines, norm)
    elif "财政电子票据" in invoice_type:
        return extract_toll_financial_ticket(lines, norm)
    elif "通行费" in invoice_type:
        return extract_toll_invoice(lines, norm)
    else:
        return extract_normal_invoice(lines, norm)


# ─────────────────────────────────────────────────────────
# 处理单个文件
# ─────────────────────────────────────────────────────────

def process_file(file_path: Path) -> dict[str, Any]:
    """处理单个 PDF/图片文件，返回提取结果字典"""
    row: dict[str, Any] = {col: "" for col in OUTPUT_COLUMNS}
    stem = file_path.stem
    row["文件名"] = file_path.name

    # ── 报销日期：文件名前8字符，格式化为 YYYY-MM-DD
    raw_date = stem[:8]
    try:
        row["报销日期"] = datetime.strptime(raw_date, "%Y%m%d").strftime("%Y-%m-%d")
    except ValueError:
        row["报销日期"] = raw_date

    # ── 报销人：文件名最后一个"-"后面的3个汉字
    last_dash = stem.rfind("-")
    if last_dash != -1:
        cn_chars = re.findall(r"[\u4e00-\u9fff]", stem[last_dash + 1:])
        row["报销人"] = "".join(cn_chars[:3])

    suffix = file_path.suffix.lower()
    if suffix in {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"}:
        parts = stem.split("-")
        # ── 机动车销售统一发票图片
        # 文件名格式：YYYYMMDD-发票代码(10~12位数字)-发票号码(6~8位数字).jpg
        # 例：20260209-145002421206-00830020.jpg
        if (len(parts) >= 3
                and re.fullmatch(r"\d{10,12}", parts[1])
                and re.fullmatch(r"\d{6,8}", parts[2])):
            row["发票类型"] = "机动车销售统一发票"
            row["发票代码"] = parts[1]
            row["发票号码"] = parts[2]
            # 先从文件名记录，再尝试 OCR 补全其余字段
            try:
                ocr_text = ocr_image_to_text(file_path)
                ocr_lines = ocr_text.splitlines()
                ocr_result = extract_motor_vehicle_invoice(ocr_lines, ocr_text)
                # 用 OCR 结果填充（文件名已提取的代码/号码优先保留）
                for k, v in ocr_result.items():
                    if v and not row.get(k):
                        row[k] = v
                # 发票代码/号码以文件名为准（更可靠）
                row["发票代码"] = parts[1]
                row["发票号码"] = parts[2]
                missing = [k for k in ["购买方名称", "销售方名称", "金额", "价税合计"] if not row.get(k)]
                if missing:
                    row["处理状态"] = "部分识别"
                    row["备注"] = f"机动车发票OCR识别，以下字段未识别到需手动补充：{'、'.join(missing)}"
                else:
                    row["处理状态"] = "成功"
                    row["备注"] = "机动车发票图片，OCR识别"
            except ImportError:
                row["处理状态"] = "部分识别"
                row["备注"] = "机动车发票图片，未安装PaddleOCR（pip install paddlepaddle paddleocr），发票代码/号码已从文件名提取，其余字段需手动补充"
            except Exception as e:
                row["处理状态"] = "部分识别"
                row["备注"] = f"机动车发票图片，OCR识别失败({e})，发票代码/号码已从文件名提取，其余字段需手动补充"
        # ── 手撕通行费收据图片
        # 文件名格式：YYYYMMDD-发票号(纯数字)-金额(纯数字或小数)-报销人.jpg
        # 例：20260413-009622160-341-钟仁根.jpg
        elif len(parts) >= 3 and re.fullmatch(r"\d+", parts[1]):
            row["发票号码"] = parts[1]
            amt_candidate = parts[2]
            if re.fullmatch(r"\d+(\.\d+)?", amt_candidate):
                amount_val = clean_amount(float(amt_candidate).__format__(".2f"))
                row["金额"] = amount_val
                row["价税合计"] = amount_val
            row["发票类型"] = "通行费收据（图片）"
            row["项目名称"] = "车辆通行费"
            row["处理状态"] = "部分识别"
            row["备注"] = "图片收据，发票号/金额已从文件名提取，其余字段需手动补充"
        else:
            row["处理状态"] = "跳过"
            row["备注"] = "图片格式，文件名不符合规则，请手动处理"
        return row

    if suffix != ".pdf":
        row["处理状态"] = "跳过"
        row["备注"] = f"不支持的文件格式：{suffix}"
        return row

    if is_image_only_pdf(file_path):
        row["处理状态"] = "跳过"
        row["备注"] = "扫描件/图片 PDF，无文字层，需 OCR 才能识别"
        return row

    try:
        text = extract_pdf_text(file_path)
    except Exception as exc:
        row["处理状态"] = "失败"
        row["备注"] = f"PDF 读取失败：{exc}"
        return row

    if not text.strip():
        row["处理状态"] = "失败"
        row["备注"] = "PDF 无可提取文字"
        return row

    invoice_type = detect_invoice_type(text)
    row["发票类型"] = invoice_type

    fields = extract_fields(text, invoice_type)
    for field_name, value in fields.items():
        if field_name in row:
            row[field_name] = value

    # 统计未识别关键字段
    key_fields = ["发票号码", "开票日期", "购买方名称", "价税合计"]
    missing = [f for f in key_fields if not row.get(f)]
    if missing:
        row["处理状态"] = "部分识别"
        row["备注"] = "未识别：" + "、".join(missing)
    else:
        row["处理状态"] = "成功"

    return row


# ─────────────────────────────────────────────────────────
# GUI
# ─────────────────────────────────────────────────────────

class UserCancelled(Exception):
    pass


def create_hidden_root() -> tk.Tk:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    return root


def center_window(win: tk.Tk, width: int, height: int) -> None:
    win.update_idletasks()
    sw = win.winfo_screenwidth()
    sh = win.winfo_screenheight()
    win.geometry(f"{width}x{height}+{(sw-width)//2}+{(sh-height)//2}")


def show_info(title: str, msg: str) -> None:
    root = create_hidden_root()
    try:
        messagebox.showinfo(title, msg, parent=root)
    finally:
        root.destroy()


def show_error(title: str, msg: str) -> None:
    root = create_hidden_root()
    try:
        messagebox.showerror(title, msg, parent=root)
    finally:
        root.destroy()


def choose_input_mode() -> str | None:
    choice: dict[str, str | None] = {"value": None}

    def set_choice(v: str | None) -> None:
        choice["value"] = v
        dialog.destroy()

    dialog = tk.Tk()
    dialog.title("发票信息提取")
    dialog.attributes("-topmost", True)
    dialog.resizable(False, False)

    tk.Label(
        dialog,
        text="请选择发票文件的处理方式",
        padx=20, pady=15,
        font=("微软雅黑", 10, "bold"),
    ).pack()

    frame = tk.Frame(dialog, padx=20, pady=10)
    frame.pack()

    tk.Button(
        frame, text="选择单张/多张文件\n(PDF 或图片)", width=18, height=3,
        command=lambda: set_choice("files"),
    ).grid(row=0, column=0, padx=8, pady=5)

    tk.Button(
        frame, text="选择文件夹\n(批量处理)", width=18, height=3,
        command=lambda: set_choice("folder"),
    ).grid(row=0, column=1, padx=8, pady=5)

    tk.Button(dialog, text="取消", width=12, command=lambda: set_choice(None)).pack(pady=(0, 12))

    center_window(dialog, 420, 180)
    dialog.mainloop()
    return choice["value"]


def choose_file_paths() -> list[Path]:
    mode = choose_input_mode()
    if not mode:
        raise UserCancelled("未选择处理方式")

    root = create_hidden_root()
    try:
        if mode == "files":
            paths = filedialog.askopenfilenames(
                title="请选择发票文件（可多选）",
                filetypes=[
                    ("支持的文件", "*.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff"),
                    ("PDF 文件", "*.pdf"),
                    ("图片文件", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff"),
                    ("所有文件", "*.*"),
                ],
            )
            file_paths = [Path(p) for p in paths if p]
        else:
            folder = filedialog.askdirectory(title="请选择包含发票的文件夹")
            if not folder:
                raise UserCancelled("未选择文件夹")
            folder_path = Path(folder)
            file_paths = []
            for ext in ["*.pdf", "*.PDF", "*.jpg", "*.jpeg", "*.png", "*.bmp", "*.tif", "*.tiff"]:
                file_paths.extend(folder_path.rglob(ext))
    finally:
        root.destroy()

    file_paths = sorted({p.resolve() for p in file_paths if p.exists()})
    if not file_paths:
        raise UserCancelled("未找到可处理的文件")
    return file_paths


def choose_save_path() -> Path:
    default_name = f"发票提取结果_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    root = create_hidden_root()
    try:
        save_path = filedialog.asksaveasfilename(
            title="请选择结果 Excel 保存位置",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel 文件", "*.xlsx")],
        )
    finally:
        root.destroy()
    if not save_path:
        raise UserCancelled("未选择保存路径")
    return Path(save_path)


# ─────────────────────────────────────────────────────────
# 导出 Excel
# ─────────────────────────────────────────────────────────

def export_to_excel(rows: list[dict[str, Any]], save_path: Path) -> None:
    # 按报销日期升序，再按报销人升序排序
    sorted_rows = sorted(rows, key=lambda x: (x.get("报销日期", ""), x.get("报销人", "")))
    df = pd.DataFrame(sorted_rows, columns=OUTPUT_COLUMNS)

    with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="发票提取结果", index=False)
        ws = writer.sheets["发票提取结果"]
        ws.freeze_panes = "A2"

        # 金额列设置数字格式
        amount_cols = {"金额", "税额", "价税合计"}
        for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
            if col_name in amount_cols:
                for row_idx in range(2, ws.max_row + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    if cell.value:
                        try:
                            cell.value = float(str(cell.value).replace(",", ""))
                            cell.number_format = "#,##0.00"
                        except (ValueError, TypeError):
                            pass

        # 自动列宽
        for col_cells in ws.columns:
            max_len = max(
                (len(str(cell.value)) if cell.value is not None else 0)
                for cell in col_cells
            )
            ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 2, 45)


# ─────────────────────────────────────────────────────────
# 主程序
# ─────────────────────────────────────────────────────────

def main() -> None:
    print("=" * 50)
    print("  发票信息提取工具 V2.0")
    print("=" * 50)

    if fitz is None:
        show_error("缺少依赖", "缺少 PyMuPDF，请先安装：\npip install pymupdf openpyxl pandas")
        print("缺少 PyMuPDF，请安装后重试。")
        return

    try:
        file_paths = choose_file_paths()
        save_path = choose_save_path()
    except UserCancelled as exc:
        print(f"已取消：{exc}")
        return
    except Exception as exc:
        show_error("启动失败", str(exc))
        return

    print(f"\n共选择 {len(file_paths)} 个文件")
    print(f"导出路径：{save_path}\n")

    all_rows: list[dict[str, Any]] = []
    success_count = partial_count = skip_count = fail_count = 0

    for idx, file_path in enumerate(file_paths, start=1):
        print(f"[{idx}/{len(file_paths)}] {file_path.name}", end=" ... ")
        try:
            row = process_file(file_path)
            all_rows.append(row)
            status = row["处理状态"]
            print(f"[{status}]  发票类型：{row.get('发票类型') or '-'}")
            if status == "成功":
                success_count += 1
            elif status == "部分识别":
                partial_count += 1
            elif status == "跳过":
                skip_count += 1
            else:
                fail_count += 1
        except Exception as exc:
            fail_count += 1
            print(f"[失败] {exc}")
            traceback.print_exc()
            row = {col: "" for col in OUTPUT_COLUMNS}
            stem = file_path.stem
            row["文件名"] = file_path.name
            raw_date = stem[:8]
            try:
                row["报销日期"] = datetime.strptime(raw_date, "%Y%m%d").strftime("%Y-%m-%d")
            except ValueError:
                row["报销日期"] = raw_date
            last_dash = stem.rfind("-")
            if last_dash != -1:
                cn_chars = re.findall(r"[\u4e00-\u9fff]", stem[last_dash + 1:])
                row["报销人"] = "".join(cn_chars[:3])
            row["处理状态"] = "失败"
            row["备注"] = str(exc)
            all_rows.append(row)

    if not all_rows:
        show_error("无结果", "没有任何提取结果可导出。")
        return

    try:
        export_to_excel(all_rows, save_path)
    except Exception as exc:
        show_error("导出失败", f"Excel 导出失败：{exc}")
        print(f"导出失败：{exc}")
        return

    summary = (
        f"处理完成！\n\n"
        f"文件总数：{len(file_paths)}\n"
        f"完全成功：{success_count}\n"
        f"部分识别：{partial_count}\n"
        f"已跳过（图片）：{skip_count}\n"
        f"处理失败：{fail_count}\n\n"
        f"结果文件：{save_path}"
    )
    print("\n" + "=" * 50)
    print(summary)
    show_info("处理完成", summary)


if __name__ == "__main__":
    main()
