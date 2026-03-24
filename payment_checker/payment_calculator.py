# -*- coding: utf-8 -*-
"""
支付计算与Excel生成模块 v2
- 以医生为汇总单位
- 准确区分 V0(入组) / V1~V8(随访)，间隔严格 > 3个月
- Excel嵌入签名图片
"""
from datetime import datetime, date
from dateutil.relativedelta import relativedelta
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from pathlib import Path
from typing import Optional, List
import os

# ── 费用规则 ──────────────────────────────────────────────
DOCTOR_ENROLL_FEE  = 500    # 医生带入组（V0）费
DOCTOR_VISIT_FEE   = 200    # 医生随访（V1~V8）费
PATIENT_FEE        = 70     # 患者每次（V0/V1~V8）费
MIN_INTERVAL_MONTHS = 3     # 最小间隔月数（严格大于）


# ── 日期工具 ──────────────────────────────────────────────

def parse_date(s: Optional[str]) -> Optional[date]:
    if not s:
        return None
    s = s.strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%Y.%m.%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def months_between(d1: date, d2: date) -> float:
    """d2 - d1 的月数（含小数）"""
    diff = relativedelta(d2, d1)
    return diff.years * 12 + diff.months + diff.days / 30.0


def visit_order(vtype: str) -> int:
    """V0->0, V1->1, ... V8->8; 未知->99"""
    m = __import__("re").match(r"V(\d)", (vtype or "").upper())
    return int(m.group(1)) if m else 99


# ── 访视间隔校验 ─────────────────────────────────────────

def check_interval(current_date_str: str, prev_date_str: str) -> dict:
    """
    严格校验：间隔必须 > 3个月（不含等于）
    返回 {"ok": bool, "months": float, "msg": str}
    """
    d1 = parse_date(prev_date_str)
    d2 = parse_date(current_date_str)
    if not d1 or not d2:
        return {"ok": True, "months": None, "msg": "日期缺失，跳过校验"}
    months = months_between(d1, d2)
    if months <= MIN_INTERVAL_MONTHS:
        return {"ok": False, "months": round(months, 1),
                "msg": f"间隔仅 {months:.1f} 个月，须严格大于 {MIN_INTERVAL_MONTHS} 个月"}
    return {"ok": True, "months": round(months, 1),
            "msg": f"间隔 {months:.1f} 个月，符合要求"}


# ── 费用计算 ─────────────────────────────────────────────

def calculate_payment(patient_records: list, history_records: list = None) -> list:
    """
    计算应付金额。
    - V0 入组：医生500，患者70（无需校验间隔）
    - V1~V8 随访：医生200，患者70；需与该患者上一次记录间隔 > 3个月
    - 每位患者的记录按 V 序号排序后，依次与前一条比对

    patient_records: [{patient_name, visit_type, visit_date, doctor_name}, ...]
    history_records: 历史已付记录（同格式）
    """
    # 合并历史+本次，按患者分组
    all_records = list(history_records or []) + list(patient_records)

    # 按患者分组，每患者内按V序号+日期排序
    from collections import defaultdict
    patient_map = defaultdict(list)
    for r in all_records:
        pname = r.get("patient_name", "")
        patient_map[pname].append(r)

    for pname in patient_map:
        patient_map[pname].sort(key=lambda x: (visit_order(x.get("visit_type", "")),
                                                x.get("visit_date", "")))

    # 只计算本次新增的记录
    new_set = {id(r) for r in patient_records}

    result = []
    for rec in patient_records:
        row = dict(rec)
        vtype = (rec.get("visit_type") or "").upper()
        pname = rec.get("patient_name", "")
        vdate = rec.get("visit_date", "")

        # 基础费用
        if vtype == "V0":
            row["doctor_fee"] = DOCTOR_ENROLL_FEE
            row["patient_fee"] = PATIENT_FEE
        elif vtype.startswith("V"):
            row["doctor_fee"] = DOCTOR_VISIT_FEE
            row["patient_fee"] = PATIENT_FEE
        else:
            row["doctor_fee"] = 0
            row["patient_fee"] = 0

        row["interval_ok"] = True
        row["interval_months"] = None
        row["warning"] = ""

        # 间隔校验规则：
        #   V0：无需校验（入组，无时间限制）
        #   V1：与 V0 之间无时间限制（V0→V1 可以紧随其后）
        #   V2~V8：须与上一次访视间隔 > 3个月
        if vtype != "V0" and vtype.startswith("V"):
            v_num = visit_order(vtype)  # V1=1, V2=2, ...

            # 找该患者在此条之前的最近一条记录
            sorted_list = patient_map[pname]
            prev_rec  = None
            prev_date = None
            for r in sorted_list:
                if id(r) == id(rec):
                    break
                if r.get("visit_date"):
                    prev_rec  = r
                    prev_date = r["visit_date"]

            if prev_date:
                # V1 对 V0 无间隔要求
                prev_vtype = (prev_rec.get("visit_type") or "").upper() if prev_rec else ""
                skip_interval = (v_num == 1 and prev_vtype == "V0")

                if skip_interval:
                    # V0→V1 无间隔要求，直接计算月数作为参考但不校验
                    try:
                        d1v = parse_date(prev_date)
                        d2v = parse_date(vdate)
                        if d1v and d2v:
                            row["interval_months"] = round(months_between(d1v, d2v), 1)
                    except Exception:
                        pass
                    row["warning"] = f"V0→V1 无间隔要求，间隔 {row['interval_months'] or '?'} 个月"
                else:
                    chk = check_interval(vdate, prev_date)
                    row["interval_months"] = chk["months"]
                    if not chk["ok"]:
                        row["interval_ok"] = False
                        row["warning"] = f"[不合规] {chk['msg']}"
                        row["doctor_fee"] = 0
                        row["patient_fee"] = 0
                    else:
                        row["warning"] = chk["msg"]
            else:
                row["warning"] = "无上次记录可比对"

        result.append(row)

    return result


# ── Excel 生成 ────────────────────────────────────────────

# 样式常量
_BLUE_H  = "1F4E79"
_BLUE_S  = "2E75B6"
_LIGHT   = "D9E8F5"
_RED_BG  = "FFD7D7"
_GREEN   = "E2EFDA"
_YELLOW  = "FFF2CC"
_GRAY    = "F2F2F2"

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _font(bold=False, color="000000", size=10, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic)

_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_THIN   = Side(style="thin", color="CCCCCC")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _hdr(ws, row, col, value, fill_hex=_BLUE_S, font_color="FFFFFF"):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = _fill(fill_hex)
    c.font = _font(bold=True, color=font_color)
    c.alignment = _CENTER
    c.border = _BORDER
    return c


def _cell(ws, row, col, value, fill_hex=None, bold=False, align=_CENTER,
          font_color="000000"):
    c = ws.cell(row=row, column=col, value=value)
    if fill_hex:
        c.fill = _fill(fill_hex)
    c.font = _font(bold=bold, color=font_color)
    c.alignment = align
    c.border = _BORDER
    return c


def generate_excel(
    doctor_name: str,          # 保留参数兼容旧调用，多医生时可传 "本期全体医生（X人）"
    records: list,
    output_path: str,
    check_issues: list = None,
    signature_info: dict = None,  # 保留参数但不再生成签名Sheet
    manual_confirm: str = None    # "通过" / "不通过" / None
):
    """
    生成支付明细Excel，包含：
    Sheet1: 支付汇总 — 按医生分区块，每个区块内列出该医生名下的患者
    Sheet2: 患者访视明细（含医生姓名列）
    """
    from collections import defaultdict

    STAGE_DESC = {"V0": "入组", "V1": "第1次随访", "V2": "第2次随访",
                  "V3": "第3次随访", "V4": "第4次随访", "V5": "第5次随访",
                  "V6": "第6次随访", "V7": "第7次随访", "V8": "第8次随访"}

    # 按医生分组，再按患者分组
    doctor_groups = defaultdict(lambda: defaultdict(list))
    for rec in records:
        dname = rec.get("doctor_name") or doctor_name
        pname = rec.get("patient_name") or "（姓名待填）"
        # 同步写回记录，保证后续写 Excel 时不为空
        if not rec.get("patient_name"):
            rec = dict(rec)
            rec["patient_name"] = pname
        doctor_groups[dname][pname].append(rec)

    # 医生顺序
    doctor_list = list(doctor_groups.keys())

    wb = openpyxl.Workbook()

    # ══════════════════════════════════════════════════
    #  Sheet 1: 支付汇总 — 按医生分区块
    # ══════════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "支付汇总"

    # 设置列宽（加了医生姓名列，共9列）
    col_widths = [14, 14, 12, 16, 12, 10, 16, 14, 30]
    col_names  = ["医生姓名", "患者姓名", "访视阶段", "访视日期",
                  "间隔(月)", "间隔合规", "医生费用(元)", "患者费用(元)", "备注"]

    # ── 大标题行 ──
    N_COL = len(col_names)
    last_col_letter = get_column_letter(N_COL)
    ws1.merge_cells(f"A1:{last_col_letter}1")
    c = ws1["A1"]
    c.value = "支付材料审核报告"
    c.fill = _fill(_BLUE_H)
    c.font = _font(bold=True, color="FFFFFF", size=15)
    c.alignment = _CENTER
    ws1.row_dimensions[1].height = 36

    ws1.merge_cells(f"A2:{last_col_letter}2")
    ws1["A2"].value = (f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
                       f"   |   本期医生：{'、'.join(doctor_list)}")
    ws1["A2"].font = _font(color="888888", size=9)
    ws1["A2"].alignment = _LEFT
    ws1.row_dimensions[2].height = 16

    r = 3

    # ── 人工审核结论行（若有）──
    if manual_confirm:
        ws1.merge_cells(f"A{r}:{last_col_letter}{r}")
        confirm_color = _GREEN if manual_confirm == "通过" else _RED_BG
        confirm_font_color = "006600" if manual_confirm == "通过" else "CC0000"
        ws1[f"A{r}"].value = f"【人工审核结论】{manual_confirm}"
        ws1[f"A{r}"].fill = _fill(confirm_color)
        ws1[f"A{r}"].font = _font(bold=True, color=confirm_font_color, size=11)
        ws1[f"A{r}"].alignment = _CENTER
        ws1.row_dimensions[r].height = 24
        r += 1

    r += 1  # 空行

    # ── 总费用汇总行 ──
    total_doctor_all  = sum(rec.get("doctor_fee", 0) for rec in records)
    total_patient_all = sum(rec.get("patient_fee", 0) for rec in records)
    total_all = total_doctor_all + total_patient_all

    ws1.merge_cells(f"A{r}:F{r}")
    ws1.cell(r, 1).value = (f"  本次支付总计 — 医生：{total_doctor_all} 元   患者：{total_patient_all} 元   "
                             f"合计：{total_all} 元")
    ws1.cell(r, 1).fill = _fill(_BLUE_H)
    ws1.cell(r, 1).font = _font(bold=True, color="FFFFFF", size=11)
    ws1.cell(r, 1).alignment = _LEFT
    _cell(ws1, r, 7, "医生合计", _BLUE_H, bold=True, font_color="FFFFFF")
    _cell(ws1, r, 8, total_doctor_all, _BLUE_H, bold=True, font_color="FFFFFF")
    _cell(ws1, r, 9, f"患者合计 {total_patient_all} 元", _BLUE_H, bold=True, font_color="FFFFFF")
    ws1.row_dimensions[r].height = 28
    r += 2

    # ── 按医生分区块 ──
    for dname in doctor_list:
        patient_groups_for_doc = doctor_groups[dname]
        doc_records = [rec for plist in patient_groups_for_doc.values() for rec in plist]

        doc_total_d = sum(rec.get("doctor_fee", 0) for rec in doc_records)
        doc_total_p = sum(rec.get("patient_fee", 0) for rec in doc_records)
        enroll_cnt  = sum(1 for rec in doc_records
                         if (rec.get("visit_type") or "").upper() == "V0"
                         and rec.get("interval_ok", True))
        visit_cnt   = sum(1 for rec in doc_records
                         if (rec.get("visit_type") or "").upper() not in ("", "V0")
                         and (rec.get("visit_type") or "").upper().startswith("V")
                         and rec.get("interval_ok", True))

        # 医生区块标题
        ws1.merge_cells(f"A{r}:{last_col_letter}{r}")
        ws1.cell(r, 1).value = (f"▌ 医生：{dname}    "
                                 f"入组 {enroll_cnt} 人×500元 + 随访 {visit_cnt} 次×200元    "
                                 f"医生应付：{doc_total_d} 元")
        ws1.cell(r, 1).fill = _fill(_BLUE_S)
        ws1.cell(r, 1).font = _font(bold=True, color="FFFFFF", size=12)
        ws1.cell(r, 1).alignment = _LEFT
        ws1.row_dimensions[r].height = 26
        r += 1

        # 列头
        for ci, (h, w) in enumerate(zip(col_names, col_widths), 1):
            _hdr(ws1, r, ci, h)
            ws1.column_dimensions[get_column_letter(ci)].width = max(
                ws1.column_dimensions[get_column_letter(ci)].width or 0, w)
        ws1.row_dimensions[r].height = 22
        r += 1

        for pname, precs in patient_groups_for_doc.items():
            p_doc_total = 0
            p_pat_total = 0

            for rec in sorted(precs, key=lambda x: visit_order(x.get("visit_type", ""))):
                vtype  = (rec.get("visit_type") or "").upper()
                ok     = rec.get("interval_ok", True)
                dfee   = rec.get("doctor_fee", 0)
                pfee   = rec.get("patient_fee", 0)
                p_doc_total += dfee
                p_pat_total += pfee
                months_str = str(rec.get("interval_months", "")) if rec.get("interval_months") else "—"

                is_problem = (not ok) or (manual_confirm == "不通过")
                fill_hex   = _RED_BG if is_problem else (None if r % 2 else _LIGHT)
                fee_fill   = _RED_BG if is_problem else fill_hex

                _cell(ws1, r, 1, dname,  fill_hex)   # 医生姓名
                _cell(ws1, r, 2, pname,  fill_hex)   # 患者姓名
                _cell(ws1, r, 3, f"{vtype} {STAGE_DESC.get(vtype, '')}", fill_hex)
                _cell(ws1, r, 4, rec.get("visit_date", "-"), fill_hex)
                _cell(ws1, r, 5, months_str, fill_hex)
                _cell(ws1, r, 6, "不合规" if not ok else "合规", fill_hex,
                      font_color="CC0000" if not ok else "006600", bold=not ok)
                _cell(ws1, r, 7, dfee, fee_fill, bold=True,
                      font_color="CC0000" if is_problem else "000000")
                _cell(ws1, r, 8, pfee, fee_fill, bold=True,
                      font_color="CC0000" if is_problem else "000000")
                warn_text = rec.get("warning", "正常")
                if is_problem and manual_confirm == "不通过" and ok:
                    warn_text = "【人工标注：不通过】"
                _cell(ws1, r, 9, warn_text, fill_hex, align=_LEFT)
                ws1.row_dimensions[r].height = 20
                r += 1

        # 医生合计行
        ws1.merge_cells(f"A{r}:F{r}")
        ws1.cell(r, 1).value = f"  {dname}  医生费用合计"
        ws1.cell(r, 1).fill = _fill(_BLUE_S)
        ws1.cell(r, 1).font = _font(bold=True, color="FFFFFF", size=11)
        ws1.cell(r, 1).alignment = _LEFT
        ws1.cell(r, 1).border = _BORDER
        _cell(ws1, r, 7, doc_total_d, _BLUE_S, bold=True, font_color="FFFFFF")
        _cell(ws1, r, 8, doc_total_p, _BLUE_S, bold=True, font_color="FFFFFF")
        c9 = ws1.cell(r, 9, value=f"患者合计 {doc_total_p} 元")
        c9.fill = _fill(_BLUE_S); c9.font = _font(bold=True, color="FFFFFF")
        c9.alignment = _LEFT; c9.border = _BORDER
        ws1.row_dimensions[r].height = 24
        r += 2   # 医生间空一行

    # ── 审核问题区 ──
    if check_issues:
        ws1.merge_cells(f"A{r}:{last_col_letter}{r}")
        ws1.cell(r, 1).value = "【审核发现的问题（需处理后方可支付）】"
        ws1.cell(r, 1).font = _font(bold=True, color="CC0000", size=11)
        ws1.cell(r, 1).alignment = _LEFT
        ws1.row_dimensions[r].height = 22
        r += 1
        for issue in check_issues:
            ws1.merge_cells(f"A{r}:{last_col_letter}{r}")
            ws1.cell(r, 1).value = f"  · {issue}"
            ws1.cell(r, 1).fill = _fill(_RED_BG)
            ws1.cell(r, 1).font = _font(color="880000")
            ws1.cell(r, 1).alignment = _LEFT
            ws1.cell(r, 1).border = _BORDER
            ws1.row_dimensions[r].height = 18
            r += 1
        r += 1

    # ── 费用规则说明 ──
    ws1.merge_cells(f"A{r}:{last_col_letter}{r}")
    ws1.cell(r, 1).value = "【费用规则说明】"
    ws1.cell(r, 1).font = _font(bold=True, color="444444")
    ws1.cell(r, 1).alignment = _LEFT
    r += 1
    for rule in [
        f"医生带患者入组（V0）：{DOCTOR_ENROLL_FEE} 元/人",
        f"医生患者随访（V1~V8）：{DOCTOR_VISIT_FEE} 元/次",
        f"患者入组/随访（每次）：{PATIENT_FEE} 元",
        "V0→V1 之间无时间限制；V1→V2 及以后相邻访视间隔须严格大于 3 个月，否则本次不予支付",
    ]:
        ws1.merge_cells(f"A{r}:{last_col_letter}{r}")
        ws1.cell(r, 1).value = f"  · {rule}"
        ws1.cell(r, 1).font = _font(color="666666", size=9)
        ws1.cell(r, 1).alignment = _LEFT
        r += 1

    # ══════════════════════════════════════════════════
    #  Sheet 2: 患者访视明细（含医生姓名列）
    # ══════════════════════════════════════════════════
    ws2 = wb.create_sheet("患者访视明细")
    ws2.merge_cells("A1:I1")
    ws2["A1"].value = "患者访视明细"
    ws2["A1"].fill = _fill(_BLUE_H)
    ws2["A1"].font = _font(bold=True, color="FFFFFF", size=13)
    ws2["A1"].alignment = _CENTER
    ws2.row_dimensions[1].height = 28

    h2_cols = ["医生姓名", "患者姓名", "访视阶段", "阶段说明", "访视日期",
               "与上次间隔(月)", "是否合规", "医生费用", "患者费用"]
    h2_w    = [12, 12, 10, 14, 14, 14, 10, 12, 12]
    for ci, (h, w) in enumerate(zip(h2_cols, h2_w), 1):
        _hdr(ws2, 2, ci, h)
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.row_dimensions[2].height = 22

    for ri, rec in enumerate(records, 3):
        vtype = (rec.get("visit_type") or "").upper()
        ok    = rec.get("interval_ok", True)
        is_problem = (not ok) or (manual_confirm == "不通过")
        fhex  = _RED_BG if is_problem else (None if ri % 2 else _LIGHT)
        months_str = str(rec.get("interval_months", "")) if rec.get("interval_months") else "—"

        _cell(ws2, ri, 1, rec.get("doctor_name", "-"), fhex)
        _cell(ws2, ri, 2, rec.get("patient_name", "-"), fhex)
        _cell(ws2, ri, 3, vtype or "-", fhex, bold=True)
        _cell(ws2, ri, 4, STAGE_DESC.get(vtype, ""), fhex)
        _cell(ws2, ri, 5, rec.get("visit_date", "-"), fhex)
        _cell(ws2, ri, 6, months_str, fhex)
        _cell(ws2, ri, 7, "不合规" if not ok else "合规", fhex,
              font_color="CC0000" if not ok else "006600", bold=not ok)
        dfee_cell = _cell(ws2, ri, 8, rec.get("doctor_fee", 0), fhex)
        pfee_cell = _cell(ws2, ri, 9, rec.get("patient_fee", 0), fhex)
        if manual_confirm == "不通过":
            dfee_cell.font = _font(bold=True, color="CC0000")
            pfee_cell.font = _font(bold=True, color="CC0000")
        ws2.row_dimensions[ri].height = 20

    wb.save(output_path)
    print(f"  [Excel] 已生成: {output_path}")
    return output_path


def _update_excel_manual_confirm(excel_path: str, confirm_result: str,
                                  failed_issues: list = None):
    """
    在已生成的 Excel 文件中追加人工确认结论。
    - confirm_result: "通过" / "不通过"
    - failed_issues:  不通过的具体条目文字列表（若为空列表且confirm_result=="不通过"，
                      则整体标红；否则只标注相关条目）
    """
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

    wb = openpyxl.load_workbook(excel_path)

    # ── 1. 在"支付汇总" Sheet 顶部插入人工确认行 ──
    ws1 = wb["支付汇总"] if "支付汇总" in wb.sheetnames else wb.active
    ws1.insert_rows(3)
    max_col = ws1.max_column or 8
    ws1.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_col)
    c = ws1.cell(3, 1)
    confirm_color = "E2EFDA" if confirm_result == "通过" else "FFD7D7"
    confirm_font_color = "006600" if confirm_result == "通过" else "CC0000"

    failed_count = len(failed_issues) if failed_issues else 0
    if confirm_result == "不通过" and failed_count:
        suffix = f"（{failed_count}条不通过）"
    elif confirm_result == "通过":
        suffix = "（全部通过）"
    else:
        suffix = ""

    c.value = (f"【人工审核确认结论】{confirm_result}{suffix}"
               f"  —  确认时间：{__import__('datetime').datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    c.fill = PatternFill("solid", fgColor=confirm_color)
    c.font = Font(bold=True, color=confirm_font_color, size=11)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[3].height = 26

    # ── 2. 插入不通过条目明细行 ──
    if confirm_result == "不通过" and failed_issues:
        insert_at = 4
        for issue_text in failed_issues:
            ws1.insert_rows(insert_at)
            ws1.merge_cells(start_row=insert_at, start_column=1,
                            end_row=insert_at, end_column=max_col)
            ci = ws1.cell(insert_at, 1)
            ci.value = f"  ✘ 不通过：{issue_text}"
            ci.fill = PatternFill("solid", fgColor="FFD7D7")
            ci.font = Font(color="880000", size=9)
            ci.alignment = Alignment(horizontal="left", vertical="center")
            ws1.row_dimensions[insert_at].height = 18
            insert_at += 1

    # ── 3. 如果不通过，标红费用列 ──
    if confirm_result == "不通过":
        thin = Side(style="thin", color="CCCCCC")
        red_fill = PatternFill("solid", fgColor="FFD7D7")
        red_font = Font(bold=True, color="CC0000", size=10)
        red_border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # 确定标红范围：
        # - 若 failed_issues 为空（整体不通过）→ 全部费用列标红
        # - 若有具体条目 → 只标红备注列含相关文字的行
        mark_all = not failed_issues  # 空列表 = 整体不通过

        data_start = 4 + (len(failed_issues) if failed_issues else 0)

        for row in ws1.iter_rows(min_row=data_start, max_row=ws1.max_row):
            # 检查该行备注（第8列）是否涉及不通过条目
            note_cell = row[7] if len(row) > 7 else None
            note_val  = str(note_cell.value or "") if note_cell else ""

            should_mark = mark_all or any(
                iss[:15] in note_val for iss in (failed_issues or [])
            )

            if should_mark:
                for cell in row:
                    # Sheet1: 医生费用=第7列, 患者费用=第8列（新增医生姓名列后列号+1）
                    if cell.column in (7, 8) and isinstance(cell.value, (int, float)) and cell.value > 0:
                        cell.fill = red_fill
                        cell.font = red_font
                        cell.border = red_border

        # 患者访视明细 Sheet 同样标红
        if "患者访视明细" in wb.sheetnames:
            ws2 = wb["患者访视明细"]
            for row in ws2.iter_rows(min_row=3, max_row=ws2.max_row):
                for cell in row:
                    # Sheet2: 医生费用=第8列, 患者费用=第9列
                    if cell.column in (8, 9) and isinstance(cell.value, (int, float)) and cell.value > 0:
                        cell.fill = red_fill
                        cell.font = red_font
                        cell.border = red_border

    wb.save(excel_path)
    return excel_path

