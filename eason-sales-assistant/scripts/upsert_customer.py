#!/usr/bin/env python3
"""客户台账登记/更新助手（eason-sales-assistant skill 配套脚本）。

职责单一：把对话里出现的「具体客户」登记进《客户销售表格》的
「客户清单」表。工作簿不存在则自动创建（含 20 列表头 + 筛选/冻结/表头样式）。

用法：
  python3 upsert_customer.py --workbook <xlsx 绝对路径> \
      --json '{"客户/公司":"郭栢熙","客户类型":"民企","当前阶段":"跟进中", ...}'

行为：
  1. 工作簿不存在 → 创建，并新建「客户清单」sheet + 20 列表头。
  2. 存在但缺该 sheet → 补建。
  3. 按「客户/公司」列精确匹配（去首尾空白）：
     - 未命中 → 末尾追加新行（序号自增，只填 --json 里出现的字段）。
     - 命中 → 只更新 --json 里出现的字段，其余字段保持原值。
  4. 改前把文件备份到 <工作簿目录>/.workbuddy/backup/（文件不存在则跳过）。
  5. 只写、不删、不动表头/公式/下拉/看板。

输出：一行人类可读的结果（供 agent 转述），例如
  - 已新建台账并登记新客户：郭栢熙
  - 已更新客户：郭栢熙（字段：客户类型、当前阶段）
"""

import argparse
import json
import os
import shutil
import sys
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADERS = [
    "序号",
    "客户/公司",
    "客户类型",
    "分级",
    "资源来源",
    "客户人格",
    "行业/案由",
    "决策人/对接人",
    "钩子（共同点）",
    "核心痛点/目标",
    "付费能力",
    "预算/案值（元）",
    "决策链",
    "付款链",
    "福利布局（限时/限量/限你）",
    "当前阶段",
    "下一步动作",
    "下次跟进日期",
    "跟进档位",
    "待收款（元）",
]

NAME_HEADER = "客户/公司"
NUMERIC_HEADERS = {"预算/案值（元）", "待收款（元）"}
DATE_HEADER = "下次跟进日期"
SHEET_NAME = "客户清单"


def _parse_value(header, value):
    """按列类型做最小转换：数值列转 float，日期列转 datetime。"""
    if value is None:
        return value
    if header in NUMERIC_HEADERS:
        try:
            return float(value)
        except (TypeError, ValueError):
            return value
    if header == DATE_HEADER:
        if isinstance(value, datetime):
            return value
        s = str(value).strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M"):
            try:
                return datetime.strptime(s, fmt)
            except ValueError:
                continue
        return value
    return value


def _ensure_sheet(ws):
    if ws.max_row == 1 and (ws.max_column == 1 and ws.cell(1, 1).value is None):
        # 空 sheet：写表头
        for i, h in enumerate(HEADERS, start=1):
            c = ws.cell(1, i, h)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4472C4")
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}1"
        return

    # 已有内容：核对表头是否一致，不一致则补齐（只补到 20 列，不覆盖已有表头文字）
    first_row = [ws.cell(1, i).value for i in range(1, len(HEADERS) + 1)]
    for i, (h, cur) in enumerate(zip(HEADERS, first_row), start=1):
        if cur is None or str(cur).strip() == "":
            ws.cell(1, i, h).font = Font(bold=True, color="FFFFFF")
            ws.cell(1, i, h).fill = PatternFill("solid", fgColor="4472C4")
            ws.cell(1, i, h).alignment = Alignment(horizontal="center", vertical="center")


def _header_index(ws):
    """返回 {表头文字: 列号(1-based)}。"""
    idx = {}
    for i in range(1, len(HEADERS) + 1):
        v = ws.cell(1, i).value
        if v is not None:
            idx[str(v).strip()] = i
    return idx


def _find_row(ws, name):
    """在「客户/公司」列精确匹配 name，返回行号；未命中返回 None。"""
    hidx = _header_index(ws).get(NAME_HEADER)
    if hidx is None:
        return None
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, hidx).value
        if v is not None and str(v).strip() == name:
            return r
    return None


def main():
    ap = argparse.ArgumentParser(description="客户台账登记/更新")
    ap.add_argument("--workbook", required=True, help="工作簿绝对路径（.xlsx）")
    ap.add_argument("--json", required=True, help="JSON 对象：字段名=表头，值为内容；必须含「客户/公司」")
    args = ap.parse_args()

    try:
        data = json.loads(args.json)
    except json.JSONDecodeError as e:
        print(f"错误：--json 不是合法 JSON：{e}", file=sys.stderr)
        sys.exit(2)

    if not isinstance(data, dict):
        print("错误：--json 必须是对象（字典）", file=sys.stderr)
        sys.exit(2)

    name = str(data.pop(NAME_HEADER, "")).strip()
    if not name:
        print("错误：--json 里缺少「客户/公司」字段", file=sys.stderr)
        sys.exit(2)

    # 校验字段名都在表头内
    unknown = [k for k in data if k not in HEADERS]
    if unknown:
        print(f"错误：未知字段 {unknown}，合法字段见 HEADERS", file=sys.stderr)
        sys.exit(2)

    wb_path = os.path.abspath(args.workbook)
    existed = os.path.exists(wb_path)

    # 备份（仅当文件已存在）
    if existed:
        backup_dir = os.path.join(os.path.dirname(wb_path), ".workbuddy", "backup")
        os.makedirs(backup_dir, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(backup_dir, f"{os.path.splitext(os.path.basename(wb_path))[0]}_{ts}.xlsx")
        shutil.copy2(wb_path, backup_path)

    if existed:
        wb = openpyxl.load_workbook(wb_path)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        wb.save(wb_path)
        wb = openpyxl.load_workbook(wb_path)  # 重载，保证结构干净

    if SHEET_NAME not in wb.sheetnames:
        ws = wb.create_sheet(SHEET_NAME)
    else:
        ws = wb[SHEET_NAME]

    _ensure_sheet(ws)
    hidx = _header_index(ws)
    name_col = hidx.get(NAME_HEADER)
    if name_col is None:
        print(f"错误：表里找不到「{NAME_HEADER}」列", file=sys.stderr)
        sys.exit(2)

    row = _find_row(ws, name)

    if row is None:
        # 追加：序号 = 当前最大序号 + 1
        seq_col = hidx.get("序号")
        max_seq = 0
        if seq_col:
            for r in range(2, ws.max_row + 1):
                v = ws.cell(r, seq_col).value
                if isinstance(v, (int, float)):
                    max_seq = max(max_seq, int(v))
        row = ws.max_row + 1
        ws.cell(row, name_col, name)
        if seq_col:
            ws.cell(row, seq_col, max_seq + 1)
        for header, value in data.items():
            col = hidx.get(header)
            if col:
                ws.cell(row, col, _parse_value(header, value))
        if existed:
            action = f"已登记新客户：{name}"
        else:
            action = f"已新建台账并登记新客户：{name}"
        created = "新建"
    else:
        updated_fields = []
        for header, value in data.items():
            col = hidx.get(header)
            if col:
                ws.cell(row, col, _parse_value(header, value))
                updated_fields.append(header)
        action = f"已更新客户：{name}"
        if updated_fields:
            action += "（字段：" + "、".join(updated_fields) + "）"
        created = "更新"

    wb.save(wb_path)

    status = "工作簿已存在" if existed else "工作簿已创建"
    print(f"{action}｜{status}｜{wb_path}")


if __name__ == "__main__":
    main()
