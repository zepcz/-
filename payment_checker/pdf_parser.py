"""
PDF 解析模块 v2
- 提取文本内容
- 从文件名解析医生、患者、访视阶段（V0~V8）
- 从文件内容提取具体日期
- 检测末尾是否有图片（签字）
"""
import re
import fitz  # PyMuPDF
from pathlib import Path
from typing import Optional


def extract_text(pdf_path: str) -> str:
    """提取 PDF 全文"""
    try:
        doc = fitz.open(pdf_path)
        text = ""
        for page in doc:
            text += page.get_text()
        doc.close()
        return text.strip()
    except Exception as e:
        return f"[PDF读取失败: {e}]"


# ─────────────────────────────────────────────────────────
#  从文件名解析医生/患者/V阶段
#  常见命名规律：
#    张三_李四_V0.pdf
#    张医生-王五-入组-V0.pdf
#    李四V2随访凭证.pdf
#    医生陈某_患者赵六_第三次随访_V3.pdf
# ─────────────────────────────────────────────────────────

def parse_filename_info(filename: str, known_patients: set = None) -> dict:
    """
    从终审凭证文件名中提取：doctor_name / patient_name / visit_type。
    直接复用 payment_checker 的统一逻辑（只看汉字，忽略符号）。
    known_patients: 已知患者名（纯汉字）集合，传入时能精确定位患者名。
    """
    # 动态导入避免循环依赖；payment_checker 已在调用栈中 import 过，直接复用
    try:
        import importlib, sys
        pc = sys.modules.get("payment_checker") or importlib.import_module("payment_checker")
        result = pc.parse_voucher_filename(filename, known_patients=known_patients)
        return {
            "doctor_name":  result.get("doctor") or None,
            "patient_name": result.get("patient") or None,
            "visit_type":   result.get("visit_type") or None,
        }
    except Exception:
        # 兜底：只提取访视阶段
        stem = Path(filename).stem
        info = {"doctor_name": None, "patient_name": None, "visit_type": None}
        v_match = re.search(r'[Vv](\d)', stem)
        if v_match:
            info["visit_type"] = f"V{v_match.group(1)}"
        elif "入组" in stem:
            info["visit_type"] = "V0"
        return info


def extract_date_from_text(text: str) -> Optional[str]:
    """
    从文本中提取最相关的日期（访视日期/完成日期/入组日期），
    返回标准化的 YYYY-MM-DD 字符串，失败返回 None
    """
    # 优先匹配"完成时间/访视日期/入组日期"旁边的日期
    for label in ["完成时间", "访视日期", "入组日期", "访视完成", "日期"]:
        m = re.search(
            rf'{label}[：:\s]*(\d{{4}}[-年/]\d{{1,2}}[-月/]\d{{1,2}})',
            text
        )
        if m:
            return _normalize_date(m.group(1))

    # 次优：任意日期
    m = re.search(r'(\d{4}[-年/]\d{1,2}[-月/]\d{1,2})', text)
    if m:
        return _normalize_date(m.group(1))
    return None


def _normalize_date(raw: str) -> Optional[str]:
    s = re.sub(r'[年/]', '-', raw).replace('月', '-').replace('日', '')
    parts = s.split('-')
    if len(parts) == 3:
        try:
            return f"{int(parts[0]):04d}-{int(parts[1]):02d}-{int(parts[2]):02d}"
        except Exception:
            pass
    return None


def has_signature_image(pdf_path: str, check_last_n_pages: int = 2) -> bool:
    """
    检测 PDF 末尾是否存在图片（手写签字通常以图片形式嵌入）
    检查最后 N 页是否包含图片
    """
    try:
        doc = fitz.open(pdf_path)
        total = len(doc)
        start = max(0, total - check_last_n_pages)
        for i in range(start, total):
            page = doc[i]
            images = page.get_images(full=True)
            if images:
                doc.close()
                return True
        doc.close()
        return False
    except Exception as e:
        print(f"  [WARN] 检测签字图片失败({Path(pdf_path).name}): {e}")
        return False


def extract_signature_images(pdf_path: str, output_dir: str, check_last_n_pages: int = 2) -> list:
    """
    从 PDF 末尾页提取所有图片，保存到 output_dir，返回图片路径列表
    用于后续视觉 AI 签字识别
    """
    import os
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    saved = []

    try:
        doc = fitz.open(pdf_path)
        total = len(doc)
        start = max(0, total - check_last_n_pages)
        pdf_stem = Path(pdf_path).stem

        for page_idx in range(start, total):
            page = doc[page_idx]
            for img_idx, img_info in enumerate(page.get_images(full=True)):
                xref = img_info[0]
                base_image = doc.extract_image(xref)
                img_bytes = base_image["image"]
                ext = base_image["ext"]
                fname = f"{pdf_stem}_page{page_idx+1}_img{img_idx+1}.{ext}"
                fpath = output_dir / fname
                with open(fpath, "wb") as f:
                    f.write(img_bytes)
                saved.append(str(fpath))

        doc.close()
    except Exception as e:
        print(f"  [WARN] 提取签字图片失败: {e}")

    return saved


def extract_doctor_info(text: str) -> dict:
    """
    从执业证/胸牌文字中提取医生姓名
    """
    info = {"name": None}
    # 常见格式：姓名：张三 / 姓名:张三 / 执业医师 张三
    patterns = [
        r"姓\s*名[：:]\s*([^\s\n]{2,5})",
        r"执业医师\s+([^\s\n]{2,5})",
        r"医师姓名[：:]\s*([^\s\n]{2,5})",
    ]
    for p in patterns:
        m = re.search(p, text)
        if m:
            info["name"] = m.group(1).strip()
            break
    return info


def extract_patient_visit_info(text: str, filename: str = "", known_patients: set = None) -> list:
    """
    从数据终审凭证中提取患者入组/访视信息。

    策略（优先级从高到低）：
      1. 从文件名解析医生/患者/V阶段（最可靠，支持少数民族姓名）
      2. 从文件内容提取日期
      3. 从文件内容补充未从文件名识别到的字段

    known_patients: 已知患者名（纯汉字）集合，用于精确从文件名定位患者名

    返回列表，每项: {patient_name, visit_type, visit_date, doctor_name}
    """
    # 先从文件名取基础信息（传入已知患者集合以精确匹配）
    fn_info = parse_filename_info(filename, known_patients=known_patients) if filename else {}

    # 从文本提取日期
    date_from_text = extract_date_from_text(text) if text else None

    # 从文本补充患者/医生/访视阶段
    text_info = _extract_from_text(text)

    # 合并：文件名优先，文本补充
    doctor_name  = fn_info.get("doctor_name")  or text_info.get("doctor_name")
    patient_name = fn_info.get("patient_name") or text_info.get("patient_name")
    visit_type   = fn_info.get("visit_type")   or text_info.get("visit_type")
    visit_date   = date_from_text              or text_info.get("visit_date")

    if patient_name or visit_type:
        entry = {}
        if patient_name: entry["patient_name"] = patient_name
        if doctor_name:  entry["doctor_name"]  = doctor_name
        if visit_type:   entry["visit_type"]   = visit_type
        if visit_date:   entry["visit_date"]   = visit_date
        return [entry]

    return []


def _extract_from_text(text: str) -> dict:
    """从文本中提取单条记录的关键字段，返回字典"""
    entry = {}

    # 患者姓名
    m = re.search(r'患者[姓名：:]*\s*([^\s\n，,]{2,10})', text)
    if m:
        entry["patient_name"] = m.group(1).strip()

    # 医生姓名
    m = re.search(r'(?:研究)?医[生师][姓名：:]*\s*([^\s\n，,]{2,10})', text)
    if m:
        entry["doctor_name"] = m.group(1).strip()

    # 访视节点 V0~V8
    m = re.search(r'(V\d)', text, re.IGNORECASE)
    if m:
        entry["visit_type"] = m.group(1).upper()

    # 日期
    d = extract_date_from_text(text)
    if d:
        entry["visit_date"] = d

    return entry
