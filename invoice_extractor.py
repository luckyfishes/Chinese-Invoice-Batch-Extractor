#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
发票信息批量提取工具
====================
从 PDF 发票中批量提取关键信息，并导出为 Excel 表格。

功能：
  1. 图形化界面（tkinter），支持选择多个 PDF 文件或整个文件夹
  2. 命令行模式（argparse），直接传入文件夹路径批量处理
  3. 使用 pdfplumber 提取 PDF 文本和表格
  4. 用正则表达式精准抓取发票代码、号码、日期、购买方/销售方、
     货物明细（名称/规格/单位/数量/单价）、金额、税率、税额、
     价税合计、开票人、统一社会信用代码、备注等
  5. 结果导出为格式美观的 Excel（openpyxl）

用法：
  GUI 模式:  python invoice_extractor.py
  命令行:    python invoice_extractor.py -d /path/to/invoices
             python invoice_extractor.py -d /path/to/invoices -o result.xlsx
"""

import argparse
import os
import re
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

# ---------------------------------------------------------------------------
# 可选依赖检查
# ---------------------------------------------------------------------------
_missing = []
try:
    import pdfplumber
except ImportError:
    _missing.append("pdfplumber")

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    _missing.append("openpyxl")


def _check_deps():
    """检查必需依赖是否安装，未安装则提示并退出。"""
    if _missing:
        print("缺少以下依赖库：" + "、".join(_missing))
        print("请先安装：  pip install " + " ".join(_missing))
        sys.exit(1)


# ===========================================================================
#  发票信息提取器
# ===========================================================================
class InvoiceExtractor:
    """从 PDF 发票中提取结构化信息，核心依赖正则表达式。"""

    # 明细行的表头关键字（出现这些词的行不是明细数据行）
    _HEADER_KEYWORDS = (
        "货物或应税劳务", "项目名称", "货物名称", "货物或应税",
        "应税劳务", "服务名称",
    )
    # 出现这些词的行不是明细数据行
    _SKIP_KEYWORDS = (
        "合计", "价税合计", "小写", "大写", "备注",
        "购买方", "销售方", "开票人", "收款人", "复核",
        "发票代码", "发票号码", "开票日期", "校验码",
        "纳税人识别号", "地址", "开户行", "账号",
    )

    def __init__(self):
        pass

    # -- 对外接口 -----------------------------------------------------------
    def extract_from_pdf(self, pdf_path):
        """提取单张发票信息，返回 (info_dict, tables)。"""
        info = self._empty_result(pdf_path)
        tables = []
        try:
            text, tables = self._read_pdf(pdf_path)
            if not text.strip():
                info["提取状态"] = "警告"
                info["错误信息"] = "PDF 未提取到文本内容（可能是扫描件/图片）"
            self._parse_invoice(text, tables, info)
        except Exception as exc:  # noqa: BLE001
            info["提取状态"] = "失败"
            info["错误信息"] = str(exc)
        return info, tables

    # -- PDF 读取 -----------------------------------------------------------
    def _read_pdf(self, pdf_path):
        """用 pdfplumber 打开 PDF，提取全部文本和表格。"""
        text_parts = []
        tables = []
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text() or ""
                text_parts.append(page_text)
                page_tables = page.extract_tables() or []
                tables.extend(page_tables)
        return "\n".join(text_parts), tables

    # -- 结果模板 -----------------------------------------------------------
    def _empty_result(self, pdf_path):
        return {
            "文件名": os.path.basename(pdf_path),
            "发票类型": "",
            "发票代码": "",
            "发票号码": "",
            "开票日期": "",
            "校验码": "",
            "对方单位名称": "",          # 购买方名称
            "统一社会信用代码": "",       # 购买方纳税人识别号
            "销售方名称": "",
            "销售方纳税人识别号": "",
            "项目名称": "",              # 货物明细（多项用换行分隔）
            "规格型号": "",
            "单位": "",
            "数量": "",
            "单价": "",
            "减优惠": "",
            "金额": "",                  # 金额合计（不含税）
            "税率/征收率": "",
            "税额": "",                  # 税额合计
            "价税合计": "",              # 价税合计（小写）
            "价税合计(大写)": "",
            "开票人": "",
            "日期": "",                  # 处理日期
            "备注": "",
            "提取状态": "成功",
            "错误信息": "",
        }

    # -- 主解析逻辑 ---------------------------------------------------------
    def _parse_invoice(self, text, tables, info):
        """对提取到的文本逐一应用正则表达式，将结果写入 info。"""
        text_c = re.sub(r"[ \t]+", " ", text)

        # ---- 处理日期（当前日期）----
        info["日期"] = datetime.now().strftime("%Y-%m-%d")

        # ---- 发票类型 ----
        if "增值税电子专用发票" in text_c:
            info["发票类型"] = "增值税电子专用发票"
        elif "增值税专用发票" in text_c:
            info["发票类型"] = "增值税专用发票"
        elif "电子普通发票" in text_c or "增值税电子普通发票" in text_c:
            info["发票类型"] = "增值税电子普通发票"
        elif "增值税普通发票" in text_c:
            info["发票类型"] = "增值税普通发票"
        elif "机动车销售统一发票" in text_c:
            info["发票类型"] = "机动车销售统一发票"
        elif "货物运输业增值税专用发票" in text_c:
            info["发票类型"] = "货物运输业增值税专用发票"
        else:
            info["发票类型"] = "未知"

        # ---- 发票代码（10~12 位数字）----
        m = re.search(r"发票代码[：:\s]*([0-9]{10,12})", text_c)
        if m:
            info["发票代码"] = m.group(1)

        # ---- 发票号码（8~20 位数字）----
        m = re.search(r"发票号码[：:\s]*([0-9]{8,20})", text_c)
        if m:
            info["发票号码"] = m.group(1)

        # ---- 开票日期 ----
        m = re.search(r"开票日期[：:\s]*(\d{4}年\d{1,2}月\d{1,2}日)", text_c)
        if not m:
            m = re.search(r"开票日期[：:\s]*(\d{4}[-/]\d{1,2}[-/]\d{1,2})", text_c)
        if m:
            info["开票日期"] = m.group(1)

        # ---- 校验码 ----
        m = re.search(r"校验码[：:\s]*([0-9 ]{6,30})", text_c)
        if m:
            info["校验码"] = m.group(1).replace(" ", "")

        # ---- 购买方 / 销售方 ----
        self._extract_party(text_c, "购买方", info, "对方单位名称", "统一社会信用代码")
        self._extract_party(text_c, "销售方", info, "销售方名称", "销售方纳税人识别号")

        # ---- 货物明细（项目名称、规格、单位、数量、单价、减优惠）----
        self._extract_items(text_c, tables, info)

        # ---- 价税合计 ----
        self._extract_total(text_c, info)

        # ---- 金额合计 / 税率 / 税额合计 ----
        self._extract_amount_tax(text_c, tables, info)

        # ---- 开票人 ----
        m = re.search(r"开票人[：:\s]*([^\s]{2,10})", text_c)
        if m:
            info["开票人"] = m.group(1)

        # ---- 备注 ----
        m = re.search(r"备注[：:\s]*(.+?)(?:销售方|开票人|收款人|复核|$)", text_c, re.DOTALL)
        if m:
            remark = m.group(1).strip()
            remark = re.sub(r"\s+", " ", remark)
            if remark:
                info["备注"] = remark[:200]

    # -- 购买方/销售方提取 --------------------------------------------------
    def _extract_party(self, text, party_keyword, info, name_key, tax_key):
        """定位 '购买方'/'销售方' 关键字，在其后文本段中提取名称和纳税人识别号。"""
        idx = text.find(party_keyword)
        if idx == -1:
            return

        segment = text[idx: idx + 600]
        segment_flat = re.sub(r"\s+", " ", segment)

        # 名称：匹配 "名称" 到 "纳税人识别号"/"地址"/"开户行"/"电话" 之间的内容
        m = re.search(
            r"名称[：:\s]*(.+?)(?:纳税人识别号|地址|开户行|电话|账号|统一社会信用)",
            segment_flat,
        )
        if m:
            name = m.group(1).strip().rstrip("：: *").strip()
            name = name.strip("：:* ")
            if name and len(name) <= 100:
                info[name_key] = name

        # 纳税人识别号 / 统一社会信用代码：15~20 位字母数字
        m = re.search(r"纳税人识别号[：:\s]*([A-Za-z0-9]{15,20})", segment_flat)
        if not m:
            m = re.search(r"统一社会信用代码[：:\s]*([A-Za-z0-9]{15,20})", segment_flat)
        if m:
            info[tax_key] = m.group(1)

    # -- 货物明细提取 -------------------------------------------------------
    def _extract_items(self, text, tables, info):
        """从表格（优先）和文本（兜底）中提取货物明细行。

        一张发票可能有多项明细，各字段用换行符 \\n 分隔多项。
        """
        names, models, units, quantities, unit_prices = [], [], [], [], []
        discount = ""

        # ---- 方法 1：从表格提取 ----
        for table in tables:
            for row in table:
                if not row:
                    continue
                first_cell = str(row[0] or "").strip()
                if not self._is_item_row(first_cell):
                    continue

                row_str = " ".join(str(c) for c in row if c)
                if not re.search(r"\d", row_str):
                    continue

                n = len(row)
                names.append(first_cell)
                models.append(str(row[1] or "").strip() if n > 1 else "")
                units.append(str(row[2] or "").strip() if n > 2 else "")
                quantities.append(str(row[3] or "").strip() if n > 3 else "")
                unit_prices.append(str(row[4] or "").strip() if n > 4 else "")

                # 优惠 / 折扣检测
                if "优惠" in first_cell or "折扣" in first_cell:
                    for cell in row:
                        if cell:
                            val = str(cell).strip()
                            if re.match(r"^[\d,.]+$", val):
                                discount = val
                                break

        # ---- 方法 2：从文本兜底 ----
        if not names:
            parsed = self._extract_items_from_text(text)
            for item in parsed:
                names.append(item["name"])
                models.append(item.get("model", ""))
                units.append(item.get("unit", ""))
                quantities.append(item.get("quantity", ""))
                unit_prices.append(item.get("unit_price", ""))
                if item.get("discount"):
                    discount = item["discount"]

        # 写入 info
        if names:
            info["项目名称"] = "\n".join(names)
            info["规格型号"] = "\n".join(m for m in models if m) if any(models) else ""
            info["单位"] = "\n".join(u for u in units if u) if any(units) else ""
            info["数量"] = "\n".join(q for q in quantities if q) if any(quantities) else ""
            info["单价"] = "\n".join(p for p in unit_prices if p) if any(unit_prices) else ""
        if discount:
            info["减优惠"] = discount

    def _is_item_row(self, first_cell):
        """判断表格行是否为明细数据行（而非表头/合计/无关行）。"""
        if not first_cell:
            return False
        for kw in self._HEADER_KEYWORDS:
            if kw in first_cell:
                return False
        for kw in self._SKIP_KEYWORDS:
            if kw in first_cell:
                return False
        return True

    def _extract_items_from_text(self, text):
        """从纯文本中按行提取明细项（表格提取失败时的兜底方案）。

        策略：找到表头行（含"货物或应税劳务"/"项目名称"）到"合计"行之间的文本行，
        对每行用正则分离名称部分和数字部分。
        """
        results = []
        lines = text.split("\n")
        in_items = False
        for line in lines:
            line_s = line.strip()
            if not line_s:
                continue

            # 检测表头行，进入明细区
            if not in_items:
                if any(kw in line_s for kw in self._HEADER_KEYWORDS):
                    in_items = True
                continue

            # 遇到"合计"行，退出明细区
            if "合计" in line_s and "价税合计" not in line_s:
                break
            if "价税合计" in line_s:
                break
            # 遇到其他非明细区域关键字也退出
            if any(kw in line_s for kw in ("购买方", "销售方", "备注", "开票人")):
                break

            # 尝试解析明细行
            item = self._parse_item_line(line_s)
            if item:
                results.append(item)

        return results

    def _parse_item_line(self, line):
        """解析单行明细文本，分离名称与数值字段。

        支持两种文本格式：
        - 多空格列对齐（推荐）: "咨询服务费    V1.0    项    1    1000.00    1000.00    6%    60.00"
        - 单空格紧凑:           "咨询服务费 1000.00 6% 60.00"

        返回: {"name", "model", "unit", "quantity", "unit_price",
               "amount", "tax_rate", "tax", "discount"(可选)}
        """
        line = line.strip()
        if not line:
            return None

        # 尝试用 2+ 空格分割（适用于列对齐格式）
        parts = [p.strip() for p in re.split(r"\s{2,}", line) if p.strip()]
        if len(parts) >= 3:
            return self._parse_item_parts(parts)

        # 退化：单空格分割，按 token 类型分类
        return self._parse_item_tokens(line)

    def _parse_item_parts(self, parts):
        """按多空格分割后的部分分配字段（列对齐格式）。"""
        remaining = list(parts)

        tax_rate = tax = amount = unit_price = quantity = ""

        # 从后往前识别数字字段
        if remaining and re.match(r"^[\d,.]+$", remaining[-1]):
            tax = remaining.pop()
        if remaining and re.match(r"^\d{1,2}[%％]$", remaining[-1]):
            tax_rate = remaining.pop()
        if remaining and re.match(r"^[\d,.]+$", remaining[-1]):
            amount = remaining.pop()
        if remaining and re.match(r"^[\d,.]+$", remaining[-1]):
            unit_price = remaining.pop()
        if remaining and re.match(r"^[\d,.]+$", remaining[-1]):
            quantity = remaining.pop()

        if not remaining:
            return None

        # 剩余部分：名称 + 规格 + 单位
        model = ""
        unit = ""

        # 最后一个剩余部分如果是 1~2 字符，可能是单位（个/项/次/批/台…）
        if len(remaining) >= 2 and len(remaining[-1]) <= 2:
            unit = remaining.pop()

        # 倒数第二个剩余部分如果较短且含字母/数字，可能是规格（V1.0/X100…）
        if len(remaining) >= 2 and len(remaining[-1]) <= 12 and re.search(r"[A-Za-z0-9]", remaining[-1]):
            model = remaining.pop()

        name = " ".join(remaining).strip()
        if not name and not tax and not amount:
            return None

        item = {
            "name": name, "model": model, "unit": unit,
            "quantity": quantity, "unit_price": unit_price,
            "amount": amount, "tax_rate": tax_rate, "tax": tax,
        }
        if "优惠" in name or "折扣" in name:
            item["discount"] = amount or tax
        return item

    def _parse_item_tokens(self, line):
        """单空格紧凑格式兜底：按 token 类型分类，并尝试拆分名称/规格/单位。"""
        tokens = line.split()
        if not tokens:
            return None

        percents, numbers, texts = [], [], []
        for t in tokens:
            if re.match(r"^\d{1,2}[%％]$", t):
                percents.append(t)
            elif re.match(r"^[\d,.]+$", t):
                numbers.append(t)
            else:
                texts.append(t)

        if not numbers and not percents:
            return None

        # 从右往左分配数字
        quantity = unit_price = amount = tax = ""
        if len(numbers) >= 1:
            tax = numbers[-1]
        if len(numbers) >= 2:
            amount = numbers[-2]
        if len(numbers) >= 3:
            unit_price = numbers[-3]
        if len(numbers) >= 4:
            quantity = numbers[-4]

        # 从 texts 中智能拆分：单位（单字符）→ 规格（含字母数字的短串）→ 名称
        model = ""
        unit = ""
        remaining = list(texts)

        if remaining and len(remaining[-1]) == 1:
            unit = remaining.pop()
        if remaining and len(remaining[-1]) <= 12 and re.search(r"[A-Za-z0-9]", remaining[-1]):
            model = remaining.pop()

        name = " ".join(remaining).strip()
        if not name and not tax and not amount:
            return None

        item = {
            "name": name, "model": model, "unit": unit,
            "quantity": quantity, "unit_price": unit_price,
            "amount": amount, "tax_rate": percents[0] if percents else "",
            "tax": tax,
        }
        if "优惠" in name or "折扣" in name:
            item["discount"] = amount or tax
        return item

    # -- 价税合计提取 -------------------------------------------------------
    def _extract_total(self, text, info):
        """提取 '价税合计(大写) xxx (小写) ￥xxx'。"""
        m = re.search(
            r"价税合计[（(]大写[)）]\s*(.+?)[（(]小写[)）]\s*[￥¥]?\s*([\d,.]+)",
            text,
        )
        if not m:
            m = re.search(
                r"[（(]大写[)）]\s*(.+?)[（(]小写[)）]\s*[￥¥]?\s*([\d,.]+)",
                text,
            )
        if m:
            info["价税合计(大写)"] = m.group(1).strip()
            info["价税合计"] = m.group(2).strip()

    # -- 金额/税率/税额提取 -------------------------------------------------
    def _extract_amount_tax(self, text, tables, info):
        """优先从表格中提取 '合计' 行的金额和税额，再从文本中兜底。"""

        # 方法1：遍历表格，找包含"合计"的行
        for table in tables:
            for row in table:
                if not row:
                    continue
                row_text = " ".join(str(c) for c in row if c)
                if "合计" in row_text and "价税合计" not in row_text:
                    numbers = []
                    for cell in row:
                        if cell:
                            val = str(cell).strip()
                            if re.match(r"^[\d,]+\.\d{1,2}$", val):
                                numbers.append(val)
                    if len(numbers) >= 2:
                        if not info["金额"]:
                            info["金额"] = numbers[0]
                        if not info["税额"]:
                            info["税额"] = numbers[-1]
                    for cell in row:
                        if cell:
                            val = str(cell).strip()
                            if re.match(r"^\d{1,2}%$", val):
                                info["税率/征收率"] = val
                    break

        # 方法2：从文本兜底 —— 找"合计"行，提取金额和税额两个数字
        if not info["金额"] or not info["税额"]:
            m = re.search(r"合\s*计\s+(.+)", text)
            if m:
                nums_in_line = re.findall(r"[\d,]+\.\d{1,2}", m.group(1))
                if nums_in_line:
                    if not info["金额"]:
                        info["金额"] = nums_in_line[0]
                    if not info["税额"] and len(nums_in_line) >= 2:
                        info["税额"] = nums_in_line[-1]

        # 方法2b：如果合计行没找到税额，尝试找"税额"关键字
        if not info["税额"]:
            m = re.search(r"税\s*额\s*[￥¥]?\s*([\d,]+\.\d{1,2})", text)
            if m:
                info["税额"] = m.group(1)

        if not info["税率/征收率"]:
            m = re.search(r"(\d{1,2})%\s*[\d,]+\.\d{1,2}", text)
            if m:
                info["税率/征收率"] = m.group(1) + "%"


# ===========================================================================
#  Excel 导出器
# ===========================================================================
class ExcelExporter:
    """将提取结果列表导出为格式化的 Excel 文件。"""

    # 列顺序（用户要求字段在前，补充字段在后）
    COLUMNS = [
        "序号", "文件名",
        "发票号码", "对方单位名称", "开票日期",
        "项目名称", "规格型号", "单位", "数量", "单价", "减优惠",
        "金额", "税率/征收率", "税额",
        "价税合计", "价税合计(大写)",
        "开票人", "统一社会信用代码", "日期", "备注",
        "发票类型", "发票代码", "校验码",
        "销售方名称", "销售方纳税人识别号",
        "提取状态", "错误信息",
    ]

    # 居中显示的列
    CENTER_COLS = {
        "序号", "开票日期", "单位", "数量", "税率/征收率",
        "价税合计", "开票人", "日期", "提取状态", "发票号码",
    }

    # 需要存储为数值（float）的列 —— 写入后可直接用 SUM 等公式统计
    NUMERIC_COLS = {"金额", "税额", "价税合计", "单价", "减优惠"}
    # 数量列：整数存 int，小数存 float
    QUANTITY_COLS = {"数量"}

    @staticmethod
    def _to_number(val):
        """将字符串转为数值。含换行（多项明细）或无法解析时返回原值。"""
        if not isinstance(val, str) or not val.strip() or "\n" in val:
            return val
        cleaned = val.replace(",", "").replace("￥", "").replace("¥", "").strip()
        try:
            return float(cleaned)
        except ValueError:
            return val

    def export(self, results, output_path):
        """results: list[dict]，每项为 InvoiceExtractor.extract_from_pdf 返回的 info。"""
        wb = Workbook()
        ws = wb.active
        ws.title = "发票信息汇总"

        # ---- 样式定义 ----
        header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        cell_font = Font(name="微软雅黑", size=10)
        cell_align = Alignment(horizontal="left", vertical="top", wrap_text=True)
        center_align = Alignment(horizontal="center", vertical="top", wrap_text=True)

        thin = Side(border_style="thin", color="BFBFBF")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        warn_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        fail_fill = PatternFill(start_color="FCE4E4", end_color="FCE4E4", fill_type="solid")

        # ---- 标题行 ----
        ws.append(self.COLUMNS)
        for col_idx in range(1, len(self.COLUMNS) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
            cell.border = border

        # ---- 数据行 ----
        for i, info in enumerate(results, start=1):
            row_data = {"序号": i}
            row_data.update(info)
            row = [row_data.get(col, "") for col in self.COLUMNS]
            ws.append(row)

            row_num = ws.max_row
            for col_idx in range(1, len(self.COLUMNS) + 1):
                cell = ws.cell(row=row_num, column=col_idx)
                cell.font = cell_font
                cell.border = border
                col_name = self.COLUMNS[col_idx - 1]
                if col_name in self.CENTER_COLS:
                    cell.alignment = center_align
                else:
                    cell.alignment = cell_align
                status = row_data.get("提取状态", "")
                if status == "失败":
                    cell.fill = fail_fill
                elif status == "警告":
                    cell.fill = warn_fill

                # 将数字列从文本转为真正的数值，使 SUM 等公式可用
                if col_name in self.NUMERIC_COLS or col_name in self.QUANTITY_COLS:
                    num = self._to_number(cell.value)
                    if isinstance(num, float):
                        if col_name in self.QUANTITY_COLS and num == int(num):
                            cell.value = int(num)
                        else:
                            cell.value = num
                            cell.number_format = "#,##0.00"

        # ---- 列宽 ----
        col_widths = {
            "序号": 6, "文件名": 28,
            "发票号码": 16, "对方单位名称": 26, "开票日期": 14,
            "项目名称": 22, "规格型号": 14, "单位": 8, "数量": 10,
            "单价": 12, "减优惠": 12,
            "金额": 14, "税率/征收率": 12, "税额": 14,
            "价税合计": 16, "价税合计(大写)": 24,
            "开票人": 10, "统一社会信用代码": 22, "日期": 12, "备注": 28,
            "发票类型": 18, "发票代码": 14, "校验码": 22,
            "销售方名称": 24, "销售方纳税人识别号": 22,
            "提取状态": 10, "错误信息": 30,
        }
        for col_idx, col_name in enumerate(self.COLUMNS, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_name, 15)

        # 冻结首行
        ws.freeze_panes = "A2"

        # ---- 汇总 sheet ----
        ws2 = wb.create_sheet("统计摘要")
        total = len(results)
        success = sum(1 for r in results if r.get("提取状态") == "成功")
        warn = sum(1 for r in results if r.get("提取状态") == "警告")
        fail = sum(1 for r in results if r.get("提取状态") == "失败")

        def _sum_field(field):
            """安全汇总某数值字段。"""
            vals = []
            for r in results:
                num = self._to_number(r.get(field, ""))
                if isinstance(num, float):
                    vals.append(num)
            return sum(vals)

        total_amount = _sum_field("价税合计")
        total_jine = _sum_field("金额")
        total_shuie = _sum_field("税额")

        summary = [
            ["项目", "数值"],
            ["发票总数", total],
            ["提取成功", success],
            ["提取警告", warn],
            ["提取失败", fail],
            ["金额汇总", total_jine],
            ["税额汇总", total_shuie],
            ["价税合计汇总", total_amount],
            ["导出时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ]
        for row in summary:
            ws2.append(row)
        ws2.cell(row=1, column=1).font = header_font
        ws2.cell(row=1, column=2).font = header_font
        ws2.cell(row=1, column=1).fill = header_fill
        ws2.cell(row=1, column=2).fill = header_fill

        # 金额汇总、税额汇总、价税合计汇总 —— 设为数值格式
        for r in (6, 7, 8):
            c = ws2.cell(row=r, column=2)
            c.number_format = "￥#,##0.00"

        ws2.column_dimensions["A"].width = 22
        ws2.column_dimensions["B"].width = 30

        wb.save(output_path)
        return output_path


# ===========================================================================
#  批量处理函数（命令行模式复用）
# ===========================================================================
def collect_pdfs(folder):
    """收集文件夹中所有 PDF 文件路径（递归）。"""
    pdf_files = []
    for root, _dirs, files in os.walk(folder):
        for f in files:
            if f.lower().endswith(".pdf"):
                pdf_files.append(os.path.join(root, f))
    return sorted(pdf_files)


def process_pdfs(pdf_paths, on_progress=None):
    """批量提取，返回结果列表。on_progress(done, total, current_file) 回调。"""
    extractor = InvoiceExtractor()
    results = []
    total = len(pdf_paths)
    for i, path in enumerate(pdf_paths, start=1):
        info, _tables = extractor.extract_from_pdf(path)
        results.append(info)
        if on_progress:
            on_progress(i, total, os.path.basename(path))
    return results


# ===========================================================================
#  图形界面（tkinter）
# ===========================================================================
class InvoiceGUI:
    """发票批量提取图形界面。"""

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("发票信息批量提取工具")
        self.root.geometry("880x580")
        self.root.minsize(740, 500)

        self.pdf_paths = []
        self.results = []
        self.output_path = tk.StringVar(value="发票提取结果.xlsx")

        self._build_ui()

    # -- 界面构建 -----------------------------------------------------------
    def _build_ui(self):
        title_frame = tk.Frame(self.root, bg="#2F5496", height=50)
        title_frame.pack(fill=tk.X)
        tk.Label(
            title_frame, text="发票信息批量提取工具",
            font=("微软雅黑", 15, "bold"), fg="white", bg="#2F5496",
        ).pack(side=tk.LEFT, padx=16, pady=10)

        btn_frame = tk.Frame(self.root, padx=12, pady=10)
        btn_frame.pack(fill=tk.X)

        tk.Button(btn_frame, text="选择 PDF 文件", width=14, command=self._choose_files).pack(side=tk.LEFT, padx=(0, 8))
        tk.Button(btn_frame, text="选择文件夹", width=14, command=self._choose_folder).pack(side=tk.LEFT, padx=(0, 8))
        tk.Button(btn_frame, text="清空列表", width=10, command=self._clear_list).pack(side=tk.LEFT, padx=(0, 8))
        tk.Button(btn_frame, text="开始提取", width=12, bg="#2F5496", fg="white",
                  font=("微软雅黑", 10, "bold"), command=self._start_extract).pack(side=tk.LEFT, padx=(0, 8))
        tk.Button(btn_frame, text="导出 Excel", width=12, command=self._export_excel).pack(side=tk.LEFT)

        list_frame = tk.LabelFrame(self.root, text="已选发票文件", padx=8, pady=8)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 8))

        self.listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar = tk.Scrollbar(list_frame, command=self.listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox.config(yscrollcommand=scrollbar.set)

        prog_frame = tk.Frame(self.root, padx=12, pady=4)
        prog_frame.pack(fill=tk.X)
        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.pack(fill=tk.X)
        self.status_label = tk.Label(prog_frame, text="就绪", anchor="w", font=("微软雅黑", 9))
        self.status_label.pack(fill=tk.X, pady=(2, 0))

        out_frame = tk.Frame(self.root, padx=12, pady=8)
        out_frame.pack(fill=tk.X)
        tk.Label(out_frame, text="输出文件：", font=("微软雅黑", 9)).pack(side=tk.LEFT)
        tk.Entry(out_frame, textvariable=self.output_path, width=40).pack(side=tk.LEFT, padx=4)
        tk.Button(out_frame, text="浏览…", command=self._choose_output).pack(side=tk.LEFT)

    # -- 事件处理 -----------------------------------------------------------
    def _choose_files(self):
        paths = filedialog.askopenfilenames(
            title="选择发票 PDF 文件",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        )
        if paths:
            self._add_files(paths)
            # 自动将输出路径设为第一个文件所在目录下的发票提取结果.xlsx
            first_dir = os.path.dirname(paths[0])
            self.output_path.set(os.path.join(first_dir, "发票提取结果.xlsx"))

    def _choose_folder(self):
        folder = filedialog.askdirectory(title="选择包含发票 PDF 的文件夹")
        if folder:
            pdfs = collect_pdfs(folder)
            if pdfs:
                self._add_files(pdfs)
                # 自动将输出路径设为该文件夹下的发票提取结果.xlsx
                self.output_path.set(os.path.join(folder, "发票提取结果.xlsx"))
            else:
                messagebox.showinfo("提示", "该文件夹中未找到 PDF 文件。")

    def _add_files(self, paths):
        existing = set(self.pdf_paths)
        for p in paths:
            if p not in existing:
                self.pdf_paths.append(p)
                existing.add(p)
                self.listbox.insert(tk.END, os.path.basename(p))
        self.status_label.config(text=f"已加载 {len(self.pdf_paths)} 个文件")

    def _clear_list(self):
        self.pdf_paths.clear()
        self.results.clear()
        self.listbox.delete(0, tk.END)
        self.progress["value"] = 0
        self.status_label.config(text="已清空")

    def _choose_output(self):
        path = filedialog.asksaveasfilename(
            title="保存 Excel", defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
        )
        if path:
            self.output_path.set(path)

    def _start_extract(self):
        if not self.pdf_paths:
            messagebox.showwarning("提示", "请先选择发票 PDF 文件。")
            return

        self.results.clear()
        self.progress["value"] = 0
        self.progress["maximum"] = len(self.pdf_paths)

        def worker():
            def on_progress(done, total, name):
                self.progress["value"] = done
                self.status_label.config(text=f"正在处理 ({done}/{total})：{name}")

            self.results = process_pdfs(self.pdf_paths, on_progress)
            ok = sum(1 for r in self.results if r["提取状态"] == "成功")
            self.status_label.config(text=f"提取完成：共 {len(self.results)} 张，成功 {ok} 张")
            messagebox.showinfo("完成", f"共处理 {len(self.results)} 张发票，成功 {ok} 张。\n可点击「导出 Excel」保存结果。")

        threading.Thread(target=worker, daemon=True).start()

    def _export_excel(self):
        if not self.results:
            messagebox.showwarning("提示", "请先执行提取操作。")
            return
        path = self.output_path.get().strip()
        if not path:
            messagebox.showwarning("提示", "请填写输出文件路径。")
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            ExcelExporter().export(self.results, path)
            messagebox.showinfo("成功", f"已导出到：\n{path}")
            self.status_label.config(text=f"已导出：{path}")
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("导出失败", str(exc))

    def run(self):
        self.root.mainloop()


# ===========================================================================
#  命令行模式
# ===========================================================================
def run_cli(args):
    """命令行模式：扫描文件夹中的 PDF，提取后导出 Excel。"""
    folder = args.directory
    if not os.path.isdir(folder):
        print(f"错误：文件夹不存在 → {folder}")
        sys.exit(1)

    output = args.output
    pdf_files = collect_pdfs(folder)
    if not pdf_files:
        print(f"文件夹中未找到 PDF 文件：{folder}")
        sys.exit(0)

    print(f"共发现 {len(pdf_files)} 个 PDF 文件，开始提取...\n")

    def on_progress(done, total, name):
        pct = done * 100 // total
        print(f"  [{done}/{total}] {pct:3d}%  {name}")

    results = process_pdfs(pdf_files, on_progress)

    if not output:
        output = os.path.join(folder, f"发票提取结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")

    ExcelExporter().export(results, output)

    success = sum(1 for r in results if r["提取状态"] == "成功")
    print(f"\n提取完成：共 {len(results)} 张，成功 {success} 张")
    print(f"结果已导出 → {output}")


# ===========================================================================
#  入口
# ===========================================================================
def main():
    parser = argparse.ArgumentParser(
        description="发票信息批量提取工具 — 从 PDF 发票中提取关键信息并导出 Excel",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  启动图形界面：  python invoice_extractor.py\n"
            "  命令行处理：    python invoice_extractor.py -d ./invoices\n"
            "  指定输出：      python invoice_extractor.py -d ./invoices -o result.xlsx\n"
        ),
    )
    parser.add_argument("-d", "--directory", help="包含发票 PDF 的文件夹路径（不指定则启动图形界面）")
    parser.add_argument("-o", "--output", help="输出 Excel 文件路径（仅命令行模式）")
    args = parser.parse_args()

    _check_deps()

    if args.directory:
        run_cli(args)
    else:
        app = InvoiceGUI()
        app.run()


if __name__ == "__main__":
    main()
