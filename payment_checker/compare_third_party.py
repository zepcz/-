# -*- coding: utf-8 -*-
"""
第三方费用对比模块
- 读取第三方提供的Excel（支付清单）
- 与我方根据材料核算的费用逐行对比
- 输出差异报告：多付/少付/无对应记录/无法核对
"""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path
import re
from typing import Optional


# ─────────────────────────────────────────────────────────
#  读取第三方Excel
# ─────────────────────────────────────────────────────────

def load_third_party_excel(excel_path: str) -> list:
    """
    读取第三方支付清单Excel，自动识别表头，提取关键列：
    医生姓名、患者姓名、访视阶段（V0~V8或入组/随访）、日期、医生费用、患者费用、总费用

    返回列表，每项为字典：
    {
        "doctor_name": str,
        "patient_name": str,
        "visit_type": str,   # V0~V8
        "visit_date": str,   # YYYY-MM-DD
        "doctor_fee": float,
        "patient_fee": float,
        "total_fee": float,
        "raw_row": int       # 原始行号，便于定位
    }
    """
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
    except Exception as e:
        print(f"  [错误] 无法打开第三方Excel: {e}")
        return []

    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    # 自动识别表头行（第一行含有"医生"或"患者"等关键词的行）
    header_row_idx = 0
    col_map = {}
    FIELD_KEYWORDS = {
        "doctor_name": ["医生", "研究者", "doctor", "研究医生"],
        "patient_name": ["患者", "受试者", "patient"],
        "visit_type":   ["访视", "节点", "visit", "入组", "随访", "阶段", "V0", "V1"],
        "visit_date":   ["日期", "时间", "date", "完成"],
        "doctor_fee":   ["医生费", "医生金额", "研究费", "doctor_fee"],
        "patient_fee":  ["患者费", "受试者费", "patient_fee"],
        "total_fee":    ["合计", "总计", "total", "金额", "费用"],
    }

    for ri, row in enumerate(rows[:10]):  # 前10行找表头
        row_str = " ".join(str(c or "") for c in row).lower()
        if any(kw in row_str for kw in ["医生", "患者", "访视", "费用", "金额"]):
            header_row_idx = ri
            # 建立列映射
            for ci, cell in enumerate(row):
                cell_str = str(cell or "").strip()
                for field, keywords in FIELD_KEYWORDS.items():
                    if any(kw in cell_str for kw in keywords) and field not in col_map:
                        col_map[field] = ci
            break

    records = []
    for ri, row in enumerate(rows[header_row_idx + 1:], start=header_row_idx + 2):
        if all(c is None or str(c).strip() == "" for c in row):
            continue  # 跳过空行

        def _get(field):
            ci = col_map.get(field)
            if ci is None or ci >= len(row):
                return None
            return row[ci]

        doctor_name  = _clean_str(_get("doctor_name"))
        patient_name = _clean_str(_get("patient_name"))
        visit_type   = _parse_visit_type(_get("visit_type"))
        visit_date   = _parse_date(_get("visit_date"))
        doctor_fee   = _parse_num(_get("doctor_fee"))
        patient_fee  = _parse_num(_get("patient_fee"))
        total_fee    = _parse_num(_get("total_fee"))

        # 如果 total_fee 没有独立列，从第一行含数字的列推测
        if total_fee is None and doctor_fee is not None and patient_fee is not None:
            total_fee = doctor_fee + patient_fee

        if not patient_name and not doctor_name:
            continue  # 跳过无效行

        records.append({
            "doctor_name":  doctor_name,
            "patient_name": patient_name,
            "visit_type":   visit_type,
            "visit_date":   visit_date,
            "doctor_fee":   doctor_fee or 0.0,
            "patient_fee":  patient_fee or 0.0,
            "total_fee":    total_fee or 0.0,
            "raw_row":      ri,
        })

    return records


def _clean_str(v) -> Optional[str]:
    if v is None:
        return None
    s = str(v).strip()
    return s if s else None


def _parse_visit_type(v) -> Optional[str]:
    if v is None:
        return None
    s = str(v).strip()
    # 直接V0~V8
    m = re.search(r'V(\d)', s, re.IGNORECASE)
    if m:
        return f"V{m.group(1)}"
    # 中文：入组->V0，第N次随访->Vn
    if "入组" in s:
        return "V0"
    m2 = re.search(r'第\s*(\d+)\s*次', s)
    if m2:
        return f"V{m2.group(1)}"
    if "随访" in s:
        return "V?"  # 未知随访期
    return s if s else None


def _parse_date(v) -> Optional[str]:
    if v is None:
        return None
    from datetime import datetime, date as dt_date
    if isinstance(v, (datetime,)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dt_date):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    m = re.search(r'(\d{4})[-年/](\d{1,2})[-月/](\d{1,2})', s)
    if m:
        try:
            return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
        except Exception:
            pass
    return s if s else None


def _parse_num(v) -> Optional[float]:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r'[^\d.-]', '', str(v))
    try:
        return float(s)
    except Exception:
        return None


# ─────────────────────────────────────────────────────────
#  费用对比逻辑
# ─────────────────────────────────────────────────────────

def _match_key(rec: dict) -> tuple:
    """生成用于匹配的key: (患者姓名, 访视阶段)"""
    return (
        (rec.get("patient_name") or "").strip(),
        (rec.get("visit_type") or "").upper().strip()
    )


def compare_fees(our_records: list, third_party_records: list) -> list:
    """
    逐条对比我方计算结果 vs 第三方清单

    our_records: calculate_payment 输出的记录列表
    third_party_records: load_third_party_excel 输出的记录列表

    返回差异列表，每项：
    {
        "patient_name": str,
        "visit_type": str,
        "visit_date": str,
        "our_doctor_fee": float,
        "our_patient_fee": float,
        "our_total": float,
        "tp_doctor_fee": float,
        "tp_patient_fee": float,
        "tp_total": float,
        "diff": float,           # our_total - tp_total（正=我方少算，负=我方多算）
        "status": str,           # OK / 多付 / 少付 / 我方无记录 / 第三方无记录
        "note": str
    }
    """
    # 构建双方的索引（按(患者,V阶段)）
    our_map = {}
    for r in our_records:
        k = _match_key(r)
        our_map[k] = r

    tp_map = {}
    for r in third_party_records:
        k = _match_key(r)
        tp_map[k] = r

    all_keys = set(our_map.keys()) | set(tp_map.keys())
    results = []

    for key in sorted(all_keys, key=lambda x: (x[0], x[1])):
        our = our_map.get(key)
        tp  = tp_map.get(key)

        patient_name = key[0] or (our or tp or {}).get("patient_name", "?")
        visit_type   = key[1] or (our or tp or {}).get("visit_type", "?")
        visit_date   = (our or tp or {}).get("visit_date", "")

        if our and tp:
            our_d = our.get("doctor_fee", 0) or 0
            our_p = our.get("patient_fee", 0) or 0
            our_t = our_d + our_p
            tp_d  = tp.get("doctor_fee", 0) or 0
            tp_p  = tp.get("patient_fee", 0) or 0
            tp_t  = tp.get("total_fee") or (tp_d + tp_p)

            diff = tp_t - our_t  # 正=第三方要多，负=第三方要少
            if abs(diff) < 0.01:
                status = "一致"
                note   = "金额相符"
            elif diff > 0:
                status = "第三方多收"
                note   = f"第三方比我方多 {diff:.0f} 元，请核查"
            else:
                status = "第三方少收"
                note   = f"第三方比我方少 {abs(diff):.0f} 元，或我方计算有误"

            results.append({
                "patient_name":  patient_name,
                "visit_type":    visit_type,
                "visit_date":    visit_date,
                "our_doctor_fee": our_d,
                "our_patient_fee": our_p,
                "our_total":     our_t,
                "tp_doctor_fee": tp_d,
                "tp_patient_fee": tp_p,
                "tp_total":      tp_t,
                "diff":          diff,
                "status":        status,
                "note":          note,
            })

        elif our and not tp:
            our_d = our.get("doctor_fee", 0) or 0
            our_p = our.get("patient_fee", 0) or 0
            results.append({
                "patient_name":  patient_name,
                "visit_type":    visit_type,
                "visit_date":    visit_date,
                "our_doctor_fee": our_d,
                "our_patient_fee": our_p,
                "our_total":     our_d + our_p,
                "tp_doctor_fee": 0,
                "tp_patient_fee": 0,
                "tp_total":      0,
                "diff":          -(our_d + our_p),
                "status":        "第三方无此记录",
                "note":          "我方有此访视记录，第三方清单未包含",
            })

        else:  # tp only
            tp_d = tp.get("doctor_fee", 0) or 0
            tp_p = tp.get("patient_fee", 0) or 0
            tp_t = tp.get("total_fee") or (tp_d + tp_p)
            results.append({
                "patient_name":  patient_name,
                "visit_type":    visit_type,
                "visit_date":    visit_date,
                "our_doctor_fee": 0,
                "our_patient_fee": 0,
                "our_total":     0,
                "tp_doctor_fee": tp_d,
                "tp_patient_fee": tp_p,
                "tp_total":      tp_t,
                "diff":          tp_t,
                "status":        "我方无此记录",
                "note":          "第三方清单有此条目，但我方材料中未找到对应记录",
            })

    return results


# ─────────────────────────────────────────────────────────
#  将对比结果写入Excel（追加到现有工作簿的新Sheet）
# ─────────────────────────────────────────────────────────

_BLUE_H = "1F4E79"
_BLUE_S = "2E75B6"
_LIGHT  = "D9E8F5"
_RED_BG = "FFD7D7"
_GREEN  = "E2EFDA"
_YELLOW = "FFF2CC"
_GRAY   = "F2F2F2"

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _font(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, size=size)

_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_THIN   = Side(style="thin", color="CCCCCC")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def append_compare_sheet(excel_path: str, compare_results: list,
                          third_party_excel_name: str = ""):
    """
    将对比结果追加到已有Excel文件中，创建「费用对比」Sheet
    如果文件不存在则新建
    """
    try:
        wb = openpyxl.load_workbook(excel_path)
    except Exception:
        wb = openpyxl.Workbook()
        wb.active.title = "空白"

    # 删除已有的对比Sheet
    if "费用对比" in wb.sheetnames:
        del wb["费用对比"]

    ws = wb.create_sheet("费用对比")

    # 标题
    ws.merge_cells("A1:K1")
    ws["A1"].value = f"费用对比分析  |  第三方文件：{third_party_excel_name or '未知'}"
    ws["A1"].fill = _fill(_BLUE_H)
    ws["A1"].font = _font(bold=True, color="FFFFFF", size=13)
    ws["A1"].alignment = _CENTER
    ws.row_dimensions[1].height = 28

    # 说明
    ws.merge_cells("A2:K2")
    ws["A2"].value = "「diff」= 第三方金额 - 我方金额。正数→第三方多收，负数→第三方少收，0→一致"
    ws["A2"].font = _font(color="666666", size=9)
    ws["A2"].alignment = _LEFT

    # 表头
    headers = ["患者姓名", "访视阶段", "访视日期",
               "我方-医生费", "我方-患者费", "我方合计",
               "第三方-医生费", "第三方-患者费", "第三方合计",
               "差额(第三方-我方)", "核查状态", "备注"]
    widths   = [12, 10, 12, 12, 12, 12, 12, 12, 12, 16, 14, 38]
    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=3, column=ci, value=h)
        c.fill = _fill(_BLUE_S)
        c.font = _font(bold=True, color="FFFFFF")
        c.alignment = _CENTER
        c.border = _BORDER
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 22

    STATUS_COLOR = {
        "一致":        _GREEN,
        "第三方多收":   _RED_BG,
        "第三方少收":   _YELLOW,
        "第三方无此记录": _YELLOW,
        "我方无此记录":  _RED_BG,
    }

    for ri, r in enumerate(compare_results, 4):
        status = r.get("status", "")
        fhex = STATUS_COLOR.get(status, None)

        def _c(col, val, bold=False, fc="000000"):
            cell = ws.cell(row=ri, column=col, value=val)
            if fhex:
                cell.fill = _fill(fhex)
            cell.font = _font(bold=bold, color=fc)
            cell.alignment = _CENTER
            cell.border = _BORDER

        _c(1,  r.get("patient_name", ""))
        _c(2,  r.get("visit_type", ""))
        _c(3,  r.get("visit_date", ""))
        _c(4,  r.get("our_doctor_fee", 0))
        _c(5,  r.get("our_patient_fee", 0))
        _c(6,  r.get("our_total", 0), bold=True)
        _c(7,  r.get("tp_doctor_fee", 0))
        _c(8,  r.get("tp_patient_fee", 0))
        _c(9,  r.get("tp_total", 0), bold=True)
        diff = r.get("diff", 0)
        diff_color = "CC0000" if diff > 0.01 else ("0070C0" if diff < -0.01 else "006600")
        _c(10, diff, bold=(abs(diff) > 0.01), fc=diff_color)
        _c(11, status, bold=True,
           fc="CC0000" if status in ("第三方多收", "我方无此记录") else
              ("FF8800" if status in ("第三方少收", "第三方无此记录") else "006600"))
        note_cell = ws.cell(row=ri, column=12, value=r.get("note", ""))
        if fhex:
            note_cell.fill = _fill(fhex)
        note_cell.font = _font()
        note_cell.alignment = _LEFT
        note_cell.border = _BORDER
        ws.row_dimensions[ri].height = 20

    # 汇总行
    summary_row = len(compare_results) + 4 + 1
    ws.row_dimensions[summary_row].height = 24
    n_ok    = sum(1 for r in compare_results if r["status"] == "一致")
    n_over  = sum(1 for r in compare_results if r["status"] == "第三方多收")
    n_under = sum(1 for r in compare_results if r["status"] == "第三方少收")
    n_tp_only = sum(1 for r in compare_results if r["status"] == "我方无此记录")
    n_our_only = sum(1 for r in compare_results if r["status"] == "第三方无此记录")
    total_diff = sum(r.get("diff", 0) for r in compare_results)

    ws.merge_cells(f"A{summary_row}:I{summary_row}")
    ws.cell(summary_row, 1).value = (
        f"汇总：一致 {n_ok} 条  |  第三方多收 {n_over} 条  |  "
        f"第三方少收 {n_under} 条  |  我方无记录 {n_tp_only} 条  |  "
        f"第三方无记录 {n_our_only} 条"
    )
    ws.cell(summary_row, 1).font = _font(bold=True, size=10)
    ws.cell(summary_row, 1).fill = _fill(_LIGHT)
    ws.cell(summary_row, 1).alignment = _LEFT

    ws.cell(summary_row, 10).value = round(total_diff, 2)
    ws.cell(summary_row, 10).font = _font(bold=True, size=11,
                                           color="CC0000" if total_diff > 0.01 else
                                                 "0070C0" if total_diff < -0.01 else "006600")
    ws.cell(summary_row, 10).fill = _fill(_LIGHT)
    ws.cell(summary_row, 10).alignment = _CENTER

    ws.cell(summary_row, 11).value = "累计差额"
    ws.cell(summary_row, 11).font = _font(bold=True)
    ws.cell(summary_row, 11).fill = _fill(_LIGHT)
    ws.cell(summary_row, 11).alignment = _CENTER

    wb.save(excel_path)
    print(f"  [OK] 费用对比Sheet已写入: {excel_path}")
    return excel_path
