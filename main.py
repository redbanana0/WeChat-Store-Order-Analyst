# -*- coding: utf-8 -*-
"""
微信小店退款统计脚本（可复用版）
口径：最终确认版
- 剔除支付时间为空的订单
- 售前：商品发货=未发货 且 商品售后=退款完成
- 售后：商品发货=已发货 且 商品售后 in {退款完成, 退货退款完成, 待商家收货, 售后协商中}
  * 待商家收货 / 售后协商中 按订单实际收款金额预估计入
- 金额：收款取「订单实际收款金额」；退款取「商品已退款金额」，不扣技术服务费
- 商品维度：商品名称 + 商品编码(平台) 分组，不合并同名不同编码
- 地区维度：省份｜城市 分组
"""

import os
import re
import sys
import glob
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# =========================
# 可配置参数
# =========================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# 输入文件：脚本同级目录下所有 .xlsx，自动排除输出文件
INPUT_GLOB = os.path.join(SCRIPT_DIR, "*.xlsx")
OUTPUT_PREFIX = "微信小店退款统计_"
OUTPUT_DIR = SCRIPT_DIR

# 剔除下单日期等于剔除日的订单（保留脚本逻辑，默认关闭）
EXCLUDE_ORDER_DATE_EQUALS_RUN_DATE = False

# 列名常量（与微信小店导出表头一致）
COL_ORDER_ID = "订单号"
COL_PAY_TIME = "支付时间"
COL_RECEIPT = "订单实际收款金额"
COL_REFUND = "商品已退款金额"
COL_SHIP = "商品发货"
COL_AFTER_SALE = "商品售后"
COL_PROVINCE = "省"
COL_CITY = "市"
COL_PRODUCT_NAME = "商品名称"
COL_PRODUCT_CODE = "商品编码(平台)"
COL_ORDER_DATE = "订单下单时间"

# 售后状态集合
AFTER_SALE_STATUSES = {"退款完成", "退货退款完成", "待商家收货", "售后协商中"}
ESTIMATE_STATUSES = {"待商家收货", "售后协商中"}

# 数值清洗正则：保留数字、负号、小数点
NUM_RE = re.compile(r"[^0-9.\-]")


def to_number(value):
    """把金额类字段清洗为 float；空值/'-'/'--' 返回 0.0"""
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        try:
            if pd.isna(value):
                return 0.0
        except Exception:
            pass
        return float(value)
    s = str(value).strip()
    if s in {"", "-", "--", "nan", "None", "NaN"}:
        return 0.0
    s = NUM_RE.sub("", s)
    if s in {"", "-", ".", "-."}:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def is_blank(value):
    if value is None:
        return True
    if isinstance(value, float) and pd.isna(value):
        return True
    s = str(value).strip()
    return s in {"", "-", "--", "nan", "None", "NaN"}


def find_input_file():
    """自动识别输入文件：同级目录下 .xlsx，排除输出文件"""
    candidates = []
    for path in glob.glob(INPUT_GLOB):
        base = os.path.basename(path)
        if base.startswith("~$"):
            continue
        if base.startswith(OUTPUT_PREFIX):
            continue
        if base.endswith(".xlsx"):
            candidates.append(path)
    if not candidates:
        print("[ERROR] 未找到可用的 .xlsx 输入文件，请把微信小店订单导出文件放到脚本同级目录。")
        sys.exit(1)
    if len(candidates) > 1:
        candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        print(f"[WARN] 发现 {len(candidates)} 个候选文件，使用最新修改的：{os.path.basename(candidates[0])}")
    return candidates[0]


def read_orders(path):
    """读取订单 Excel。自动选择包含目标列的工作表。"""
    xls = pd.ExcelFile(path, engine="openpyxl")
    target_sheet = None
    for sheet in xls.sheet_names:
        df_tmp = xls.parse(sheet, nrows=3)
        cols = {str(c).strip() for c in df_tmp.columns}
        if COL_ORDER_ID in cols and COL_RECEIPT in cols:
            target_sheet = sheet
            break
    if target_sheet is None:
        target_sheet = xls.sheet_names[0]
    df = xls.parse(target_sheet, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    print(f"[INFO] 读取文件：{os.path.basename(path)}，工作表：{target_sheet}，原始行数：{len(df)}")
    return df


def clean_and_mark(df):
    """清洗、剔除未付款订单、打退款类型标记"""
    required = [COL_ORDER_ID, COL_PAY_TIME, COL_RECEIPT, COL_REFUND,
                COL_SHIP, COL_AFTER_SALE, COL_PROVINCE, COL_CITY,
                COL_PRODUCT_NAME, COL_PRODUCT_CODE]
    missing = [c for c in required if c not in df.columns]
    if missing:
        print(f"[ERROR] 缺少必需列：{missing}")
        sys.exit(1)

    df[COL_RECEIPT] = df[COL_RECEIPT].apply(to_number)
    df[COL_REFUND] = df[COL_REFUND].apply(to_number)

    for c in [COL_SHIP, COL_AFTER_SALE, COL_PROVINCE, COL_CITY, COL_PRODUCT_NAME, COL_PRODUCT_CODE]:
        df[c] = df[c].fillna("").astype(str).str.strip()

    # 剔除未付款：支付时间为空
    df["_pay_blank"] = df[COL_PAY_TIME].apply(is_blank)
    valid = df[~df["_pay_blank"]].copy()
    print(f"[INFO] 剔除未付款订单 {len(df) - len(valid)} 行，有效订单 {len(valid)} 行")

    if EXCLUDE_ORDER_DATE_EQUALS_RUN_DATE and COL_ORDER_DATE in valid.columns:
        today = datetime.now().strftime("%Y-%m-%d")
        order_date = pd.to_datetime(valid[COL_ORDER_DATE], errors="coerce").dt.strftime("%Y-%m-%d")
        before = len(valid)
        valid = valid[order_date != today].copy()
        print(f"[INFO] 剔除下单日期={today} 的订单 {before - len(valid)} 行")

    def mark_refund_type(row):
        ship = row[COL_SHIP]
        status = row[COL_AFTER_SALE]
        if ship == "未发货" and status == "退款完成":
            return "售前退款"
        if ship == "已发货" and status in AFTER_SALE_STATUSES:
            return "售后退款"
        return "无退款"

    valid["退款类型"] = valid.apply(mark_refund_type, axis=1)

    valid["是否预估"] = valid.apply(
        lambda r: "是" if r["退款类型"] == "售后退款" and r[COL_AFTER_SALE] in ESTIMATE_STATUSES else "否",
        axis=1,
    )

    def refund_amount(row):
        if row["退款类型"] == "售前退款":
            return row[COL_REFUND]
        if row["退款类型"] == "售后退款":
            if row[COL_AFTER_SALE] in ESTIMATE_STATUSES:
                return row[COL_RECEIPT]
            return row[COL_REFUND]
        return 0.0

    valid["计入退款金额"] = valid.apply(refund_amount, axis=1)
    return valid


def build_summary(valid):
    total_receipt = valid[COL_RECEIPT].sum()
    pre_amount = valid.loc[valid["退款类型"] == "售前退款", "计入退款金额"].sum()
    post_amount = valid.loc[valid["退款类型"] == "售后退款", "计入退款金额"].sum()
    total_refund = pre_amount + post_amount

    pre_count = int((valid["退款类型"] == "售前退款").sum())
    post_count = int((valid["退款类型"] == "售后退款").sum())

    def rate(numerator):
        return numerator / total_receipt if total_receipt else 0.0

    return {
        "统计文件": os.path.basename(INPUT_FILE),
        "统计时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "有效订单笔数": len(valid),
        "全部有效订单实际收款总金额": round(total_receipt, 2),
        "售前退款笔数": pre_count,
        "售前退款总金额": round(pre_amount, 2),
        "售前退款率": rate(pre_amount),
        "售后退款笔数": post_count,
        "售后退款总金额": round(post_amount, 2),
        "售后退款率": rate(post_amount),
        "整体退款总金额": round(total_refund, 2),
        "整体总退款率": rate(total_refund),
    }


def build_product_table(valid):
    grp_cols = [COL_PRODUCT_NAME, COL_PRODUCT_CODE]
    rows = []
    for (name, code), g in valid.groupby(grp_cols, dropna=False):
        receipt = g[COL_RECEIPT].sum()
        pre = g.loc[g["退款类型"] == "售前退款", "计入退款金额"].sum()
        post = g.loc[g["退款类型"] == "售后退款", "计入退款金额"].sum()
        total = pre + post
        rows.append({
            "商品名称": name,
            "商品编码(平台)": code,
            "有效订单笔数": len(g),
            "实际收款总金额": round(receipt, 2),
            "售前退款笔数": int((g["退款类型"] == "售前退款").sum()),
            "售前退款金额": round(pre, 2),
            "售前退款率": pre / receipt if receipt else 0.0,
            "售后退款笔数": int((g["退款类型"] == "售后退款").sum()),
            "售后退款金额": round(post, 2),
            "售后退款率": post / receipt if receipt else 0.0,
            "整体退款金额": round(total, 2),
            "整体总退款率": total / receipt if receipt else 0.0,
        })
    df = pd.DataFrame(rows)
    df = df.sort_values(["整体退款金额", "实际收款总金额"], ascending=False).reset_index(drop=True)
    return df


def build_region_table(valid):
    valid = valid.copy()
    valid["省份｜城市"] = valid[COL_PROVINCE].fillna("").astype(str).str.strip() + "｜" + \
                          valid[COL_CITY].fillna("").astype(str).str.strip()
    rows = []
    for region, g in valid.groupby("省份｜城市", dropna=False):
        receipt = g[COL_RECEIPT].sum()
        pre = g.loc[g["退款类型"] == "售前退款", "计入退款金额"].sum()
        post = g.loc[g["退款类型"] == "售后退款", "计入退款金额"].sum()
        total = pre + post
        rows.append({
            "省份｜城市": region,
            "有效订单笔数": len(g),
            "实际收款总金额": round(receipt, 2),
            "售前退款笔数": int((g["退款类型"] == "售前退款").sum()),
            "售前退款金额": round(pre, 2),
            "售前退款率": pre / receipt if receipt else 0.0,
            "售后退款笔数": int((g["退款类型"] == "售后退款").sum()),
            "售后退款金额": round(post, 2),
            "售后退款率": post / receipt if receipt else 0.0,
            "整体退款金额": round(total, 2),
            "整体总退款率": total / receipt if receipt else 0.0,
        })
    df = pd.DataFrame(rows)
    df = df.sort_values(["整体退款金额", "实际收款总金额"], ascending=False).reset_index(drop=True)
    return df


def build_detail_table(valid):
    cols = [COL_ORDER_ID, COL_ORDER_DATE, COL_PAY_TIME, COL_PROVINCE, COL_CITY,
            COL_PRODUCT_NAME, COL_PRODUCT_CODE, COL_SHIP, COL_AFTER_SALE,
            COL_RECEIPT, COL_REFUND, "退款类型", "是否预估", "计入退款金额"]
    cols = [c for c in cols if c in valid.columns]
    return valid[cols].copy()


# =========================
# Excel 输出
# =========================
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
TITLE_FONT = Font(bold=True, size=14, color="1F4E78")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER


def write_table(ws, df, start_row=1, pct_cols=None, bold_cols=None):
    """
    写入表格
    - pct_cols: 百分比格式列
    - bold_cols: 整列加粗（表头 + 数据行）
    """
    pct_cols = pct_cols or set()
    bold_cols = bold_cols or set()

    for j, col in enumerate(df.columns, start=1):
        ws.cell(row=start_row, column=j, value=col)
    style_header(ws, start_row, len(df.columns))

    for i, (_, row) in enumerate(df.iterrows(), start=start_row + 1):
        for j, col in enumerate(df.columns, start=1):
            val = row[col]
            cell = ws.cell(row=i, column=j, value=val)
            cell.border = BORDER

            # 整列加粗：表头和数据行都加粗
            if col in bold_cols:
                cell.font = Font(bold=True)

            if col in pct_cols:
                cell.number_format = "0.00%"
                cell.alignment = CENTER
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = LEFT if j in (1, 2) else CENTER

    # 表头中 bold_cols 列已经通过 style_header 加粗；这里再确保一下
    for j, col in enumerate(df.columns, start=1):
        if col in bold_cols:
            ws.cell(row=start_row, column=j).font = Font(color="FFFFFF", bold=True, size=11)

    for j, col in enumerate(df.columns, start=1):
        width = max(10, min(50, len(str(col)) * 2 + 4))
        if col in {"商品名称", "省份｜城市"}:
            width = 45
        ws.column_dimensions[get_column_letter(j)].width = width
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)


def write_summary_sheet(ws, summary):
    ws["A1"] = "微信小店退款统计 · 口径说明与汇总"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:D1")

    r = 3
    ws.cell(row=r, column=1, value="一、统计口径").font = Font(bold=True, size=12)
    r += 1
    notes = [
        ("数据来源", "微信小店后台导出订单 Excel，以订单行为统计单元"),
        ("剔除规则", "支付时间为空的订单不纳入分子、分母"),
        ("金额口径", "收款取「订单实际收款金额」；退款取「商品已退款金额」，不扣技术服务费"),
        ("售前退款", "商品发货=未发货 且 商品售后=退款完成"),
        ("售后退款", "商品发货=已发货 且 商品售后∈{退款完成,退货退款完成,待商家收货,售后协商中}；待商家收货/售后协商中按收款金额预估"),
        ("分母", "全部有效订单实际收款总金额，售前/售后共用同一分母，可直接相加"),
        ("商品维度", "商品名称 + 商品编码(平台) 分组，同名不同编码不合并"),
        ("地区维度", "省份｜城市 分组"),
    ]
    for k, v in notes:
        ws.cell(row=r, column=1, value=k).font = Font(bold=True)
        ws.cell(row=r, column=2, value=v)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws.cell(row=r, column=2).alignment = LEFT
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="二、本次汇总").font = Font(bold=True, size=12)
    r += 1
    ws.cell(row=r, column=1, value="指标")
    ws.cell(row=r, column=2, value="数值")
    style_header(ws, r, 2)
    r += 1
    pct_keys = {"售前退款率", "售后退款率", "整体总退款率"}
    for k, v in summary.items():
        ws.cell(row=r, column=1, value=k).border = BORDER
        cell = ws.cell(row=r, column=2, value=v)
        cell.border = BORDER
        if k in pct_keys:
            cell.number_format = "0.00%"
        elif isinstance(v, (int, float)):
            cell.number_format = "#,##0.00"
        r += 1

    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 30


def export_excel(summary, product_df, region_df, detail_df, output_path):
    wb = Workbook()

    ws1 = wb.active
    ws1.title = "口径说明"
    write_summary_sheet(ws1, summary)

    # 2. 退款率汇总：售前退款率、售后退款率两列加粗
    ws2 = wb.create_sheet("退款率汇总")
    write_table(
        ws2, product_df,
        pct_cols={"售前退款率", "售后退款率", "整体总退款率"},
        bold_cols={"售前退款率", "售后退款率"},
    )

    ws3 = wb.create_sheet("地区退款分析")
    write_table(ws3, region_df, pct_cols={"售前退款率", "售后退款率", "整体总退款率"})

    ws4 = wb.create_sheet("订单明细标注")
    write_table(ws4, detail_df)

    wb.save(output_path)
    print(f"[OK] 已输出：{output_path}")


def main():
    global INPUT_FILE
    INPUT_FILE = find_input_file()
    df = read_orders(INPUT_FILE)
    valid = clean_and_mark(df)

    summary = build_summary(valid)
    product_df = build_product_table(valid)
    region_df = build_region_table(valid)
    detail_df = build_detail_table(valid)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}{ts}.xlsx")
    export_excel(summary, product_df, region_df, detail_df, output_path)

    print("\n===== 汇总 =====")
    for k, v in summary.items():
        if k in {"售前退款率", "售后退款率", "整体总退款率"}:
            print(f"{k}: {v:.2%}")
        else:
            print(f"{k}: {v}")


if __name__ == "__main__":
    main()