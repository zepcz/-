# -*- coding: utf-8 -*-
"""
Word 报告生成模块 v3
生成两份独立Word文档：

1. 留痕Word（generate_trace_report）
   - 医生信息留痕：执业证原图、胸牌原图、协作协议签字页、操作手册签字页
   - 患者签字留痕：每位患者的知情同意书签字页截图
   每个医生/患者独立分节，带图片截图作为原始凭证。

2. 审核报告Word（generate_audit_summary）
   - 本次审核情况汇总，纯文字，无图
   - 包含：审核结论、各医生核查详情、患者访视记录、费用汇总、问题清单
"""
from pathlib import Path
from datetime import datetime
from typing import Optional, List

def _ensure(pkg, mod=None):
    import importlib, sys, subprocess
    try:
        importlib.import_module(mod or pkg)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "-q"])

_ensure("python-docx", "docx")

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ─────────────────────────────────────────────────────────
#  样式工具（内部）
# ─────────────────────────────────────────────────────────

def _set_cell_bg(cell, hex_color: str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)


def _set_cell_border(cell, color="CCCCCC"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        bd = OxmlElement(f'w:{edge}')
        bd.set(qn('w:val'), 'single')
        bd.set(qn('w:sz'), '4')
        bd.set(qn('w:color'), color)
        tcBorders.append(bd)
    tcPr.append(tcBorders)


def _para(doc, text, bold=False, size=10, color=None,
          align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return p


def _heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(4)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '24' if level == 1 else '12')
    left.set(qn('w:color'), '1F4E79' if level == 1 else '2E75B6')
    left.set(qn('w:space'), '6')
    pBdr.append(left)
    pPr.append(pBdr)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(13 if level == 1 else 11)
    run.font.color.rgb = RGBColor.from_string('1F4E79' if level == 1 else '2E75B6')
    return p


def _status_run(para, text, ok=True, warn=False):
    run = para.add_run(f"  [{text}]")
    run.bold = True
    if warn:
        run.font.color.rgb = RGBColor(180, 100, 0)   # 橙黄色：提醒人工复核
    elif ok:
        run.font.color.rgb = RGBColor(0, 128, 0)     # 绿色：通过
    else:
        run.font.color.rgb = RGBColor(200, 0, 0)     # 红色：问题
    run.font.size = Pt(9)


def _add_table_row(table, cells_data, header=False, bg=None):
    row = table.add_row()
    for ci, val in enumerate(cells_data):
        if ci >= len(row.cells):
            break
        cell = row.cells[ci]
        cell.text = str(val)
        for run in cell.paragraphs[0].runs:
            run.bold = header
            run.font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if bg:
            _set_cell_bg(cell, bg)
        _set_cell_border(cell)
    return row


def _get_voucher_thumb(pdf_path: str, doc_unused=None) -> str:
    """
    将终审凭证PDF的第一页渲染为临时PNG，返回图片路径。
    失败时返回空串（_insert_image会显示"未生成截图"）。
    """
    if not pdf_path or not Path(pdf_path).exists():
        return ""
    try:
        import fitz  # PyMuPDF
        import tempfile
        tmp_dir = Path(tempfile.gettempdir()) / "payment_voucher_thumbs"
        tmp_dir.mkdir(parents=True, exist_ok=True)
        # 用文件名hash作为缓存key，避免重复渲染
        import hashlib
        key = hashlib.md5(pdf_path.encode()).hexdigest()[:8]
        out_path = tmp_dir / f"voucher_{key}_p1.png"
        if not out_path.exists():
            doc = fitz.open(pdf_path)
            page = doc[0]
            mat = fitz.Matrix(1.5, 1.5)   # 1.5x缩放，清晰度够用又不太大
            pix = page.get_pixmap(matrix=mat, alpha=False)
            pix.save(str(out_path))
            doc.close()
        return str(out_path)
    except Exception:
        return ""


def _insert_image(doc, img_path, width_cm=12, caption="", images_dir=None):
    """
    安全插入图片,失败时显示提示文字

    Args:
        doc: Word文档对象
        img_path: 图片路径(可能需要查找)
        width_cm: 图片宽度(厘米)
        caption: 图片说明
        images_dir: 图片输出目录(如果提供,会尝试从这里查找图片)
    """
    if not img_path:
        _para(doc, "  (图片路径为空)", size=9, color="AAAAAA")
        return

    # 尝试查找图片文件
    actual_path = img_path
    if images_dir and not Path(img_path).exists():
        # 尝试从图片输出目录查找
        file_name = Path(img_path).name
        alt_path = Path(images_dir) / file_name
        if alt_path.exists():
            actual_path = str(alt_path)

    if Path(actual_path).exists():
        try:
            doc.add_picture(actual_path, width=Cm(width_cm))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.LEFT
            if caption:
                _para(doc, f"  ↑ {caption}", size=8, color="888888")
        except Exception as e:
            _para(doc, f"  [图片嵌入失败: {e}]", size=9, color="888888")
    else:
        _para(doc, f"  (未找到图片: {Path(img_path).name})", size=9, color="AAAAAA")


def _page_setup(doc):
    sec = doc.sections[0]
    sec.page_width    = Cm(21)
    sec.page_height   = Cm(29.7)
    sec.top_margin    = Cm(2)
    sec.bottom_margin = Cm(2)
    sec.left_margin   = Cm(2.5)
    sec.right_margin  = Cm(2.5)


# ─────────────────────────────────────────────────────────
#  留痕Word（含图片截图）
# ─────────────────────────────────────────────────────────

def generate_trace_report(
    archive_name: str,
    audit_time: str,
    all_doctor_results: list,   # check_one_doctor 返回值列表
    output_path: str,
    images_output_dir: str = None,  # 可选:图片输出目录
) -> str:
    """
    生成留痕Word，包含所有图片截图：
    结构：
      封面
      一、医生信息留痕（每位医生）
          1.1 执业证（原图）
          1.2 胸牌（原图）
          1.3 协作协议签字页截图
          1.4 操作手册签字页截图
      二、患者签字留痕（每位医生名下的每位患者）
          2.x 患者姓名 - 知情同意书签字页截图
    """
    doc = Document()
    _page_setup(doc)

    # ── 封面 ──────────────────────────────────────────────
    doc.add_paragraph()
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(40)
    r = title_p.add_run("支付材料审核留痕凭证")
    r.bold = True
    r.font.size = Pt(22)
    r.font.color.rgb = RGBColor.from_string("1F4E79")

    doc.add_paragraph()
    info_tbl = doc.add_table(rows=0, cols=2)
    info_tbl.style = 'Table Grid'
    for label, value in [
        ("材料批次", archive_name),
        ("审核时间", audit_time),
        ("医生数量", str(len(all_doctor_results))),
        ("说明", "本文档为原始凭证留痕，包含执业证、胸牌、协议签字页及患者知情同意书签字页截图"),
    ]:
        row = info_tbl.add_row()
        row.cells[0].text = label
        row.cells[1].text = value
        for run in row.cells[0].paragraphs[0].runs:
            run.bold = True; run.font.size = Pt(10)
        for run in row.cells[1].paragraphs[0].runs:
            run.font.size = Pt(10)
        _set_cell_bg(row.cells[0], "D9E8F5")
        _set_cell_border(row.cells[0])
        _set_cell_border(row.cells[1])

    doc.add_page_break()

    # ── 一、医生信息留痕 ──────────────────────────────────
    _heading(doc, "一、医生资质及协议签字留痕")
    _para(doc, "以下为每位医生的执业证、胸牌原图及协作协议、操作手册签字页截图。",
          size=9, color="666666")

    for idx, res in enumerate(all_doctor_results, 1):
        doctor_name = res["doctor_name"]
        sig_info    = res.get("sig_info", {})

        _heading(doc, f"1.{idx}  {doctor_name}", level=2)

        # 执业证
        _para(doc, "【执业证】", bold=True, size=10)
        cred = sig_info.get("执业证", {})
        if cred:
            p = doc.add_paragraph()
            p.add_run(f"识别姓名：{cred.get('found_name') or '未识别'}  |  "
                      f"置信度：{cred.get('confidence', '-')}  |  "
                      f"AI说明：{cred.get('detail', '')}").font.size = Pt(9)
            ok = cred.get("match", False)
            _status_run(p, "姓名匹配" if ok else "请人工确认", ok=ok)
        else:
            _para(doc, "  未提供执业证", size=10, color="CC0000")
        _insert_image(doc, (cred or {}).get("image_path", ""), width_cm=8,
                      caption=f"{doctor_name} 执业证原图", images_dir=images_output_dir)

        # 胸牌
        _para(doc, "【胸牌】", bold=True, size=10)
        badge = sig_info.get("胸牌", {})
        if badge:
            p = doc.add_paragraph()
            p.add_run(f"识别姓名：{badge.get('found_name') or '未识别'}  |  "
                      f"置信度：{badge.get('confidence', '-')}  |  "
                      f"AI说明：{badge.get('detail', '')}").font.size = Pt(9)
            ok = badge.get("match", False)
            _status_run(p, "姓名匹配" if ok else "请人工确认", ok=ok)
        else:
            _para(doc, "  未提供胸牌", size=10, color="CC0000")
        _insert_image(doc, (badge or {}).get("image_path", ""), width_cm=8,
                      caption=f"{doctor_name} 胸牌原图", images_dir=images_output_dir)

        # 协作协议签字页
        _para(doc, "【协作协议签字页】", bold=True, size=10)
        agr = sig_info.get("协作协议", {})
        if agr:
            has = agr.get("has_signature", False)
            signer = agr.get("signer_name", "")
            p = doc.add_paragraph()
            p.add_run(f"手写签名：{'有' if has else '未检测到'}  "
                      f"{'| 签字人：' + signer if signer else ''}  "
                      f"AI说明：{agr.get('detail', '')}").font.size = Pt(9)
            _status_run(p, "有签名" if has else "请人工确认", ok=has)
        else:
            _para(doc, "  未提供协作协议", size=10, color="CC0000")
        imgs = (agr or {}).get("signature_images", [])
        _insert_image(doc, imgs[0] if imgs else "", width_cm=14,
                      caption=f"{doctor_name} 协作协议签字页", images_dir=images_output_dir)

        # 操作手册签字页
        _para(doc, "【操作手册签字页】", bold=True, size=10)
        manual = sig_info.get("操作手册", {})
        if manual:
            has = manual.get("has_signature", False)
            signer = manual.get("signer_name", "")
            p = doc.add_paragraph()
            p.add_run(f"手写签名：{'有' if has else '未检测到'}  "
                      f"{'| 签字人：' + signer if signer else ''}  "
                      f"AI说明：{manual.get('detail', '')}").font.size = Pt(9)
            _status_run(p, "有签名" if has else "请人工确认", ok=has)
        else:
            _para(doc, "  未提供操作手册", size=10, color="CC0000")
        imgs = (manual or {}).get("signature_images", [])
        _insert_image(doc, imgs[0] if imgs else "", width_cm=14,
                      caption=f"{doctor_name} 操作手册签字页", images_dir=images_output_dir)

        if idx < len(all_doctor_results):
            doc.add_page_break()

    # ── 二、患者签字及终审凭证留痕 ────────────────────────
    doc.add_page_break()
    _heading(doc, "二、患者知情同意书及终审凭证留痕")
    _para(doc, "以下按医生分组，展示每位患者的知情同意书签字页截图及对应终审凭证。",
          size=9, color="666666")

    STAGE_MAP = {"V0":"入组","V1":"第1次随访","V2":"第2次随访","V3":"第3次随访",
                 "V4":"第4次随访","V5":"第5次随访","V6":"第6次随访",
                 "V7":"第7次随访","V8":"第8次随访"}

    patient_sec_idx = 1
    for res in all_doctor_results:
        doctor_name  = res["doctor_name"]
        sig_info     = res.get("sig_info", {})
        consents     = sig_info.get("知情同意书", [])
        vouchers     = sig_info.get("终审凭证", [])

        # 建立患者→终审凭证的映射（一个患者可能有多次访视）
        patient_voucher_map = {}   # {patient_name: [v_entry, ...]}
        for v in vouchers:
            pname = v.get("patient_name", "")
            if pname:
                patient_voucher_map.setdefault(pname, []).append(v)

        if not consents and not vouchers:
            _heading(doc, f"2.{patient_sec_idx}  {doctor_name} — 无患者材料", level=2)
            _para(doc, "  该医生名下未找到患者知情同意书或终审凭证。", size=10, color="CC0000")
            patient_sec_idx += 1
            continue

        # 以知情同意书为主线，每个患者一节
        shown_patients = set()
        for item in consents:
            patient_name = item.get("patient_name") or \
                           Path(item.get("file", "")).stem or "未知患者"
            shown_patients.add(patient_name)

            _heading(doc, f"2.{patient_sec_idx}  {doctor_name} — 患者【{patient_name}】", level=2)
            patient_sec_idx += 1

            # 知情同意书签字
            _para(doc, "【知情同意书】", bold=True, size=10)
            p_ok  = item.get("patient_signed", False)
            conf  = item.get("confidence", "low")
            p = doc.add_paragraph()
            if p_ok:
                sig_text, status_text, is_warn, is_ok = "已签", "合规", False, True
            elif conf == "low":
                sig_text, status_text, is_warn, is_ok = "未能识别（请人工复核）", "请人工复核", True, False
            else:
                sig_text, status_text, is_warn, is_ok = "未签", "签名缺失", False, False
            p.add_run(f"患者签字：{sig_text}  |  "
                      f"AI说明：{item.get('detail', '')}").font.size = Pt(9)
            _status_run(p, status_text, ok=is_ok, warn=is_warn)
            imgs = item.get("signature_images", [])
            _insert_image(doc, imgs[0] if imgs else "", width_cm=14,
                          caption=f"患者【{patient_name}】知情同意书签字页", images_dir=images_output_dir)

            # 该患者的终审凭证（可能有多次访视）
            p_vouchers = patient_voucher_map.get(patient_name, [])
            if p_vouchers:
                _para(doc, "【终审凭证】", bold=True, size=10)
                for v in p_vouchers:
                    vtype = (v.get("visit_type") or "").upper()
                    vdate = v.get("visit_date", "") or "（日期未识别）"
                    stage = STAGE_MAP.get(vtype, vtype or "未知阶段")
                    fname = v.get("file_name", "")
                    info_p = doc.add_paragraph()
                    info_p.add_run(
                        f"  访视阶段：{vtype}（{stage}）  |  访视日期：{vdate}  |  文件：{fname}"
                    ).font.size = Pt(9)
                    # 使用预先生成的终审凭证截图
                    voucher_img = v.get("image_path", "")
                    if voucher_img and Path(voucher_img).exists():
                        _insert_image(doc, voucher_img, width_cm=14,
                                      caption=f"患者【{patient_name}】{stage}终审凭证", images_dir=images_output_dir)
                    else:
                        # 降级:动态渲染PDF
                        _insert_image(doc, _get_voucher_thumb(v.get("file", ""), doc),
                                      width_cm=14,
                                      caption=f"患者【{patient_name}】{stage}终审凭证", images_dir=images_output_dir)
            else:
                _para(doc, "【终审凭证】暂无匹配的终审凭证文件", size=10, color="888888")

        # 处理只有终审凭证、没有知情同意书的患者（补充展示）
        for pname, p_vouchers in patient_voucher_map.items():
            if pname in shown_patients:
                continue
            _heading(doc, f"2.{patient_sec_idx}  {doctor_name} — 患者【{pname}】（仅终审凭证）", level=2)
            patient_sec_idx += 1
            _para(doc, "【知情同意书】未找到对应知情同意书文件", size=10, color="CC0000")
            _para(doc, "【终审凭证】", bold=True, size=10)
            for v in p_vouchers:
                vtype = (v.get("visit_type") or "").upper()
                vdate = v.get("visit_date", "") or "（日期未识别）"
                stage = STAGE_MAP.get(vtype, vtype or "未知阶段")
                fname = v.get("file_name", "")
                info_p = doc.add_paragraph()
                info_p.add_run(
                    f"  访视阶段：{vtype}（{stage}）  |  访视日期：{vdate}  |  文件：{fname}"
                ).font.size = Pt(9)
                # 使用预先生成的终审凭证截图
                voucher_img = v.get("image_path", "")
                if voucher_img and Path(voucher_img).exists():
                    _insert_image(doc, voucher_img, width_cm=14,
                                  caption=f"患者【{pname}】{stage}终审凭证", images_dir=images_output_dir)
                else:
                    # 降级:动态渲染PDF
                    _insert_image(doc, _get_voucher_thumb(v.get("file", ""), doc),
                                  width_cm=14,
                                  caption=f"患者【{pname}】{stage}终审凭证", images_dir=images_output_dir)

    # 尾注
    doc.add_paragraph()
    _para(doc, "本留痕凭证由系统自动生成，所有截图均来自原始PDF文件，未经人工修改。",
          size=9, color="888888", align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.save(output_path)
    return output_path


# ─────────────────────────────────────────────────────────
#  审核报告Word（纯文字，无图）
# ─────────────────────────────────────────────────────────

def generate_audit_summary(
    archive_name: str,
    audit_time: str,
    all_doctor_results: list,
    all_payment_records: list,
    all_issues: list,
    all_warnings: list,
    overall_ok: bool,
    output_path: str,
    compare_results: list = None,
    third_party_excel: str = "",
) -> str:
    """
    生成审核情况报告Word（纯文字，无图片）
    结构：
      封面（审核结论）
      一、核查概览（各医生材料完整性汇总表）
      二、医生资质核查结果
      三、患者知情同意书核查结果
      四、终审凭证 & 患者访视记录
      五、访视间隔校验 & 费用计算
      六、第三方费用对比（如有）
      七、问题清单 & 审核结论
    """
    doc = Document()
    _page_setup(doc)

    status_color = "006600" if overall_ok else "CC0000"
    status_text  = "审核通过" if overall_ok else "审核未通过"

    # ── 封面 ──────────────────────────────────────────────
    doc.add_paragraph()
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(40)
    r = title_p.add_run("支付材料审核报告")
    r.bold = True; r.font.size = Pt(22)
    r.font.color.rgb = RGBColor.from_string("1F4E79")

    doc.add_paragraph()
    info_tbl = doc.add_table(rows=0, cols=2)
    info_tbl.style = 'Table Grid'
    doctors_str = "、".join(res["doctor_name"] for res in all_doctor_results)
    for label, value in [
        ("材料批次", archive_name),
        ("审核时间", audit_time),
        ("参与医生", doctors_str),
        ("审核状态", status_text),
        ("生成系统", "支付材料审核系统 v3.0"),
    ]:
        row = info_tbl.add_row()
        row.cells[0].text = label
        row.cells[1].text = value
        for run in row.cells[0].paragraphs[0].runs:
            run.bold = True; run.font.size = Pt(10)
        for run in row.cells[1].paragraphs[0].runs:
            run.font.size = Pt(10)
            if label == "审核状态":
                run.font.color.rgb = RGBColor.from_string(status_color)
                run.bold = True
        _set_cell_bg(row.cells[0], "D9E8F5")
        _set_cell_border(row.cells[0])
        _set_cell_border(row.cells[1])

    doc.add_page_break()

    # ── 一、核查概览 ──────────────────────────────────────
    _heading(doc, "一、核查概览")
    _para(doc, "各医生材料完整性汇总（✓=齐全  ✗=缺失  △=警告）：",
          size=9, color="666666")

    overview_tbl = doc.add_table(rows=0, cols=7)
    overview_tbl.style = 'Table Grid'
    _add_table_row(overview_tbl,
                   ["医生", "执业证", "胸牌", "协作协议", "操作手册",
                    "知情同意书", "终审凭证"],
                   header=True, bg="2E75B6")

    for res in all_doctor_results:
        dn   = res["doctor_name"]
        si   = res.get("sig_info", {})
        iss  = res.get("issues", [])
        warn = res.get("warnings", [])

        def _mark(cat):
            if any(cat in i for i in iss):  return "✗"
            if any(cat in w for w in warn): return "△"
            return "✓"

        row = _add_table_row(overview_tbl, [
            dn,
            _mark("执业证"), _mark("胸牌"),
            _mark("协作协议"), _mark("操作手册"),
            _mark("知情同意书"), _mark("终审凭证"),
        ])
        # 标色
        for ci, cell in enumerate(row.cells):
            txt = cell.text
            if txt == "✗":
                _set_cell_bg(cell, "FFD7D7")
                for run in cell.paragraphs[0].runs:
                    run.font.color.rgb = RGBColor(180, 0, 0)
            elif txt == "△":
                _set_cell_bg(cell, "FFF2CC")

    # ── 二、医生资质核查 ──────────────────────────────────
    _heading(doc, "二、医生资质核查结果")
    _para(doc, "执业证和胸牌上的医生姓名须与材料文件名前缀一致（支持少数民族缩写宽松匹配）。",
          size=9, color="666666")

    for res in all_doctor_results:
        dn  = res["doctor_name"]
        si  = res.get("sig_info", {})
        _heading(doc, f"  {dn}", level=2)

        for cred_type in ["执业证", "胸牌"]:
            cred = si.get(cred_type, {})
            p = doc.add_paragraph(f"  {cred_type}：")
            p.runs[0].font.size = Pt(10)
            if not cred:
                p.add_run("未提供").font.color.rgb = RGBColor(200, 0, 0)
            else:
                found = cred.get("found_name") or "未识别"
                conf  = cred.get("confidence", "-")
                ok    = cred.get("match", False)
                p.add_run(f"识别姓名「{found}」，置信度 {conf}，"
                          f"AI说明：{cred.get('detail', '')}").font.size = Pt(10)
                _status_run(p, "匹配" if ok else "请人工确认", ok=ok)

        # 协议/手册签字
        for doc_type in ["协作协议", "操作手册"]:
            agr = si.get(doc_type, {})
            p = doc.add_paragraph(f"  {doc_type}签字：")
            p.runs[0].font.size = Pt(10)
            if not agr:
                p.add_run("未提供").font.color.rgb = RGBColor(200, 0, 0)
            else:
                has    = agr.get("has_signature", False)
                signer = agr.get("signer_name", "")
                detail = agr.get("detail", "")
                p.add_run(
                    f"{'有手写签名' if has else '未检测到手写签名'}"
                    f"{'，签字人：' + signer if signer else ''}，AI说明：{detail}"
                ).font.size = Pt(10)
                _status_run(p, "有签名" if has else "请人工确认", ok=has)

    # ── 三、患者知情同意书核查 ────────────────────────────
    _heading(doc, "三、患者知情同意书核查结果")
    _para(doc, "知情同意书须有患者（或法定代理人）手写签名。", size=9, color="666666")

    for res in all_doctor_results:
        dn      = res["doctor_name"]
        si      = res.get("sig_info", {})
        consents= si.get("知情同意书", [])
        _heading(doc, f"  {dn}", level=2)

        if not consents:
            _para(doc, "  该医生名下无患者知情同意书", size=10, color="CC0000")
            continue

        tbl = doc.add_table(rows=0, cols=4)
        tbl.style = 'Table Grid'
        _add_table_row(tbl, ["患者姓名", "文件名", "患者签字", "AI说明"],
                       header=True, bg="2E75B6")
        for item in consents:
            p_name = item.get("patient_name") or \
                     Path(item.get("file", "")).stem or "-"
            fname  = Path(item.get("file", "")).name or "-"
            p_ok   = item.get("patient_signed", False)
            conf   = item.get("confidence", "low")
            detail = item.get("detail", "")

            # 三色逻辑：
            #   绿色 = 已签
            #   黄色 = 签字存在但AI置信度低 / 名字对不上（人工复核）
            #   红色 = 确认无签字
            if p_ok:
                status_text = "已签"
                bg, rgb = "E2EFDA", None
            elif conf == "low":
                status_text = "请人工复核"
                bg, rgb = "FFF2CC", RGBColor(180, 100, 0)   # 黄底橙字
            else:
                status_text = "签名缺失"
                bg, rgb = "FFD7D7", RGBColor(180, 0, 0)     # 红底红字

            row = _add_table_row(tbl, [p_name, fname, status_text, detail[:60]])
            _set_cell_bg(row.cells[2], bg)
            if rgb:
                for run in row.cells[2].paragraphs[0].runs:
                    run.font.color.rgb = rgb

    # ── 四、患者访视记录 ──────────────────────────────────
    _heading(doc, "四、终审凭证 — 患者访视记录")
    _para(doc, "从终审凭证文件名及内容中提取的原始访视数据。", size=9, color="666666")

    STAGE_MAP = {"V0":"入组","V1":"第1次随访","V2":"第2次随访","V3":"第3次随访",
                 "V4":"第4次随访","V5":"第5次随访","V6":"第6次随访",
                 "V7":"第7次随访","V8":"第8次随访"}

    all_raw_records = [r for res in all_doctor_results for r in res.get("all_records", [])]
    if all_raw_records:
        raw_tbl = doc.add_table(rows=0, cols=5)
        raw_tbl.style = 'Table Grid'
        _add_table_row(raw_tbl, ["患者姓名", "医生姓名", "访视阶段", "阶段说明", "访视日期"],
                       header=True, bg="2E75B6")
        for ri, rec in enumerate(all_raw_records):
            vtype = (rec.get("visit_type") or "").upper()
            _add_table_row(raw_tbl, [
                rec.get("patient_name", "-"),
                rec.get("doctor_name", "-"),
                vtype or "-",
                STAGE_MAP.get(vtype, vtype),
                rec.get("visit_date", "-"),
            ], bg="F2F2F2" if ri % 2 == 0 else None)
    else:
        _para(doc, "  未提取到患者访视记录", size=10, color="CC0000")

    # ── 五、费用计算 ──────────────────────────────────────
    _heading(doc, "五、访视间隔校验 & 费用计算")
    _para(doc, "规则：V0→V1 之间无时间限制；V1→V2 及以后须与上次访视间隔大于3个月，否则不予支付。",
          size=9, color="666666")
    _para(doc, "费用标准：医生带入组500元/人，医生随访200元/次；患者每次70元。",
          size=9, color="666666")

    if all_payment_records:
        pay_tbl = doc.add_table(rows=0, cols=8)
        pay_tbl.style = 'Table Grid'
        _add_table_row(pay_tbl,
                       ["患者", "医生", "阶段", "日期", "间隔(月)",
                        "合规", "医生费(元)", "患者费(元)"],
                       header=True, bg="2E75B6")
        for ri, rec in enumerate(all_payment_records):
            vtype = (rec.get("visit_type") or "").upper()
            ok    = rec.get("interval_ok", True)
            bg    = "FFD7D7" if not ok else ("F2F2F2" if ri % 2 == 0 else None)
            months = str(rec.get("interval_months", "")) if rec.get("interval_months") else "—"
            row = _add_table_row(pay_tbl, [
                rec.get("patient_name", "-"),
                rec.get("doctor_name", "-"),
                vtype,
                rec.get("visit_date", "-"),
                months,
                "合规" if ok else "不合规",
                str(rec.get("doctor_fee", 0)),
                str(rec.get("patient_fee", 0)),
            ], bg=bg)
            if not ok:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        for run in para.runs:
                            run.font.color.rgb = RGBColor(180, 0, 0)

        total_d = sum(r.get("doctor_fee", 0) for r in all_payment_records)
        total_p = sum(r.get("patient_fee", 0) for r in all_payment_records)
        sum_p = doc.add_paragraph()
        sum_p.paragraph_format.space_before = Pt(8)
        sum_p.add_run(
            f"  我方计算：医生合计 {total_d} 元  |  患者合计 {total_p} 元  |  "
        ).font.size = Pt(10)
        r_total = sum_p.add_run(f"总计 {total_d + total_p} 元")
        r_total.bold = True; r_total.font.size = Pt(11)
        r_total.font.color.rgb = RGBColor.from_string("1F4E79")
    else:
        _para(doc, "  无费用记录", size=10, color="888888")

    # ── 六、第三方费用对比 ────────────────────────────────
    _heading(doc, "六、第三方费用对比")
    compare_results = compare_results or []

    if not compare_results:
        _para(doc, "  本次未进行第三方费用对比（无第三方Excel提供）。",
              size=10, color="888888")
    else:
        _para(doc, f"  对比来源：{third_party_excel or '未知'}", size=9, color="666666")
        n_ok    = sum(1 for r in compare_results if r["status"] == "一致")
        n_diff  = len(compare_results) - n_ok
        total_diff = sum(r.get("diff", 0) for r in compare_results)
        _para(doc, f"  对比结果：共 {len(compare_results)} 条，一致 {n_ok} 条，差异 {n_diff} 条，累计差额 {total_diff:+.0f} 元",
              size=10)

        cmp_tbl = doc.add_table(rows=0, cols=6)
        cmp_tbl.style = 'Table Grid'
        _add_table_row(cmp_tbl,
                       ["患者", "阶段", "我方合计", "第三方合计", "差额", "状态"],
                       header=True, bg="2E75B6")
        STATUS_BG = {"一致":"E2EFDA","第三方多收":"FFD7D7",
                     "第三方少收":"FFF2CC","我方无此记录":"FFD7D7","第三方无此记录":"FFF2CC"}
        for ri, r in enumerate(compare_results):
            status = r.get("status", "")
            bg = STATUS_BG.get(status) or ("F2F2F2" if ri % 2 == 0 else None)
            diff = r.get("diff", 0)
            _add_table_row(cmp_tbl, [
                r.get("patient_name", "-"),
                r.get("visit_type", "-"),
                f"{r.get('our_total', 0):.0f}",
                f"{r.get('tp_total', 0):.0f}",
                f"{diff:+.0f}",
                status,
            ], bg=bg)

    # ── 七、问题清单 & 审核结论 ───────────────────────────
    _heading(doc, "七、问题清单 & 审核结论")

    if all_issues:
        _para(doc, "【必须处理的问题（影响合规性）】", bold=True, size=10, color="CC0000")
        for i, iss in enumerate(all_issues, 1):
            p = doc.add_paragraph(f"  {i}. {iss}")
            p.runs[0].font.size = Pt(10)
            p.runs[0].font.color.rgb = RGBColor(180, 0, 0)
    else:
        _para(doc, "【无必要问题】所有核查项均通过，材料完整。",
              bold=True, size=10, color="006600")

    if all_warnings:
        _para(doc, "\n【提示（需人工确认，不影响合规性）】",
              bold=True, size=10, color="FF8800")
        for w in all_warnings:
            p = doc.add_paragraph(f"  · {w}")
            p.runs[0].font.size = Pt(10)
            p.runs[0].font.color.rgb = RGBColor(180, 100, 0)

    doc.add_paragraph()
    conc_p = doc.add_paragraph()
    conc_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cr = conc_p.add_run(
        f"{'【 审核通过 】' if overall_ok else '【 审核未通过 】'}  {audit_time}"
    )
    cr.bold = True; cr.font.size = Pt(16)
    cr.font.color.rgb = RGBColor.from_string(status_color)

    _para(doc, "\n本报告由系统自动生成，如有疑问请对照原始材料及Excel支付明细核实。",
          size=9, color="888888", align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.save(output_path)
    return output_path


# ─────────────────────────────────────────────────────────
#  向后兼容：旧接口（保留签名，内部调用新函数）
# ─────────────────────────────────────────────────────────

def update_docx_manual_confirm(
    docx_path: str,
    confirm_result: str,
    failed_issues: list = None,
) -> str:
    """
    在已生成的审核报告 Word 文件中追加人工确认结论。
    - confirm_result: "通过" / "不通过"
    - failed_issues:  不通过的具体条目文字列表
    在文档末尾插入一个独立区块：【人工审核确认结论】
    """
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from datetime import datetime

    if not docx_path or not Path(docx_path).exists():
        return ""

    doc = Document(docx_path)

    # ── 分隔线 ──
    sep_p = doc.add_paragraph()
    sep_p.paragraph_format.space_before = Pt(16)
    sep_p.paragraph_format.space_after  = Pt(6)
    pPr = sep_p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    top = OxmlElement('w:top')
    top.set(qn('w:val'), 'single')
    top.set(qn('w:sz'), '12')
    top.set(qn('w:color'), 'CCCCCC')
    pBdr.append(top)
    pPr.append(pBdr)

    # ── 标题行 ──
    ok = (confirm_result == "通过")
    status_color  = "006600" if ok else "CC0000"
    status_bg_hex = "E2EFDA" if ok else "FFD7D7"

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_p.paragraph_format.space_before = Pt(4)
    title_p.paragraph_format.space_after  = Pt(4)
    r_title = title_p.add_run("八、人工审核确认结论")
    r_title.bold = True
    r_title.font.size = Pt(13)
    r_title.font.color.rgb = RGBColor.from_string("1F4E79")

    # ── 结论行（带背景色） ──
    result_p = doc.add_paragraph()
    result_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    result_p.paragraph_format.space_before = Pt(4)
    result_p.paragraph_format.space_after  = Pt(4)
    confirm_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    failed_count = len(failed_issues) if failed_issues else 0
    suffix = f"（{failed_count}条不通过）" if (not ok and failed_count) else ("（全部通过）" if ok else "")
    r_result = result_p.add_run(
        f"{'【 审核通过 】' if ok else '【 审核不通过 】'}{suffix}    确认时间：{confirm_time}"
    )
    r_result.bold = True
    r_result.font.size = Pt(14)
    r_result.font.color.rgb = RGBColor.from_string(status_color)

    # 给结论段落加底纹（段落底色）
    pPr2 = result_p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), status_bg_hex)
    pPr2.append(shd)

    # ── 不通过明细 ──
    if not ok and failed_issues:
        detail_title_p = doc.add_paragraph()
        detail_title_p.paragraph_format.space_before = Pt(8)
        detail_title_p.paragraph_format.space_after  = Pt(2)
        r_dt = detail_title_p.add_run("不通过条目明细：")
        r_dt.bold = True
        r_dt.font.size = Pt(10)
        r_dt.font.color.rgb = RGBColor(180, 0, 0)

        for i, issue_text in enumerate(failed_issues, 1):
            item_p = doc.add_paragraph()
            item_p.paragraph_format.space_before = Pt(1)
            item_p.paragraph_format.space_after  = Pt(1)
            item_p.paragraph_format.left_indent  = Pt(20)
            r_item = item_p.add_run(f"  ✘  {i}. {issue_text}")
            r_item.font.size = Pt(10)
            r_item.font.color.rgb = RGBColor(150, 0, 0)

    # ── 脚注 ──
    foot_p = doc.add_paragraph()
    foot_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    foot_p.paragraph_format.space_before = Pt(8)
    r_foot = foot_p.add_run(
        "本结论由人工在 GUI 审核界面逐条确认后提交，具有最终效力。"
    )
    r_foot.font.size = Pt(9)
    r_foot.font.color.rgb = RGBColor(136, 136, 136)

    doc.save(docx_path)
    return docx_path


def generate_audit_report(
    doctor_name: str,
    archive_name: str,
    audit_time: str,
    credential_results,
    agreement_results,
    consent_results,
    patient_records,
    payment_records,
    check_issues,
    check_warnings,
    compare_results,
    third_party_excel,
    output_path,
    signature_info=None,
):
    """旧接口兼容包装，直接调用新版审核报告生成。"""
    fake_result = [{
        "doctor_name": doctor_name,
        "sig_info": signature_info or {},
        "issues": check_issues or [],
        "warnings": check_warnings or [],
        "all_records": patient_records or [],
        "payment_records": payment_records or [],
        "interval_issues": [],
        "history_issues": [],
    }]
    return generate_audit_summary(
        archive_name        = archive_name,
        audit_time          = audit_time,
        all_doctor_results  = fake_result,
        all_payment_records = payment_records or [],
        all_issues          = check_issues or [],
        all_warnings        = check_warnings or [],
        overall_ok          = not check_issues,
        output_path         = output_path,
        compare_results     = compare_results or [],
        third_party_excel   = third_party_excel or "",
    )
