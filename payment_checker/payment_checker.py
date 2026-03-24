#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import sys, io
# 强制 UTF-8 输出，兼容 Windows GBK 终端
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
else:
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

"""
支付材料审核系统 v3.0
用法：
    python payment_checker.py <压缩包路径>

核查内容：
    1. 材料识别：从文件名前缀识别医生列表，按医生分组
    2. 资质核查：每份执业证/胸牌只与文件名前缀医生比对
    3. 签字核查：协作协议/操作手册签字只与文件名前缀医生比对
    4. 知情同意书：核查患者签字
    5. 终审凭证：提取患者访视信息
    6. 历史对比：防篡改（按医生维度）
    7. 费用计算：按医生分组统计
    8. 生成Excel：所有医生汇总在一个Excel
"""

import os
import zipfile
import shutil
import tempfile
import re
from pathlib import Path
from datetime import datetime
from collections import defaultdict

# ── 依赖自动安装 ──────────────────────────────────────────
def _ensure(pkg, mod=None):
    import importlib
    try:
        importlib.import_module(mod or pkg)
    except ImportError:
        import subprocess
        subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "-q"])

_ensure("pymupdf", "fitz")
_ensure("openpyxl")
_ensure("python-dateutil", "dateutil")
_ensure("Pillow", "PIL")

try:
    import rarfile
    HAS_RAR = True
except ImportError:
    _ensure("rarfile")
    try:
        import rarfile; HAS_RAR = True
    except Exception:
        HAS_RAR = False

# ── 本地模块 ──────────────────────────────────────────────
SCRIPT_DIR = Path(__file__).parent
sys.path.insert(0, str(SCRIPT_DIR))

from pdf_parser import extract_text, extract_patient_visit_info, extract_doctor_info
from signature_checker import (
    verify_credential_identity,
    verify_agreement_signature,
    verify_consent_signatures,
    verify_signature_in_pdf,
    _name_match as _name_match_import,
)
from history_manager import save_record, load_latest_record, compare_records, compare_file_hashes, _file_hash
from payment_calculator import calculate_payment, generate_excel
from compare_third_party import load_third_party_excel, compare_fees, append_compare_sheet
from report_docx import generate_trace_report, generate_audit_summary, generate_audit_report
from archive_manager import archive_files


# ── 文件分类 ─────────────────────────────────────────────
FILE_CATEGORIES = {
    "执业证":    ["执业证", "执照", "license", "practitioner"],
    "胸牌":      ["胸牌", "工作证", "badge", "id_card", "工牌"],
    "协作协议":  ["协作协议", "合作协议", "cooperation", "协议"],
    "操作手册":  ["操作手册", "手册", "manual", "培训", "回执"],
    "知情同意书":["知情同意书", "知情同意", "consent", "同意书"],
    "终审凭证":  ["终审凭证", "凭证", "数据凭证", "入组", "访视",
                  "v0", "v1", "v2", "v3", "v4", "v5", "v6", "v7", "v8"],
}

# 医生材料类型（文件名前缀 = 医生姓名）
_DOCTOR_CATS = {"执业证", "胸牌", "协作协议", "操作手册"}
# 患者材料类型
_PATIENT_CATS = {"知情同意书", "终审凭证"}

# 文件名前缀分隔符
_PREFIX_SEP = re.compile(r'[-_\s·]')


def categorize_file(filepath: Path) -> str:
    name_lower = filepath.name.lower()
    for cat, kws in FILE_CATEGORIES.items():
        for kw in kws:
            if kw.lower() in name_lower:
                return cat
    if filepath.suffix.lower() == ".pdf":
        text = extract_text(str(filepath))[:500]
        for cat, kws in FILE_CATEGORIES.items():
            for kw in kws:
                if kw in text:
                    return cat
    return "unknown"


def _extract_chinese_only(s: str) -> str:
    """提取字符串中所有汉字，拼成纯汉字串（忽略符号、空格、字母、数字）。"""
    return "".join(re.findall(r'[\u4e00-\u9fa5]', s))


def _strip_category_keywords(stem: str) -> str:
    """
    从文件名stem中提取所有汉字，再去掉已知材料类型中文关键词，
    剩余即为姓名（纯汉字）。
    例：叶力夏提-阿德力别克-执业证 → 叶力夏提阿德力别克
         张丽泰-知情同意书         → 张丽泰
         张三-执业证               → 张三
    """
    cn_kws = sorted(
        [kw for kws in FILE_CATEGORIES.values() for kw in kws
         if re.search(r'[\u4e00-\u9fa5]', kw)],
        key=len, reverse=True
    )
    chinese_chars = _extract_chinese_only(stem)
    for kw in cn_kws:
        chinese_chars = chinese_chars.replace(kw, "")
    return chinese_chars.strip()


def extract_name_prefix(filename: str, cat: str = "") -> str:
    """
    从文件名中提取姓名（纯汉字，忽略所有符号）。
    策略：提取文件名中所有汉字，去掉已知材料类型关键词，剩余即为姓名。
    例：
      叶力夏提-阿德力别克-执业证.jpg → 叶力夏提阿德力别克
      张丽泰-知情同意书.pdf          → 张丽泰
      张三-胸牌.png                  → 张三
    """
    stem = Path(filename).stem
    return _strip_category_keywords(stem)


def extract_doctor_from_filename(filename: str) -> str:
    """兼容旧接口，等同于 extract_name_prefix"""
    return extract_name_prefix(filename)


def parse_voucher_filename(filename: str, known_patients: set = None) -> dict:
    """
    解析终审凭证文件名，提取医生名、患者名、访视类型。

    核心逻辑（只看汉字，忽略所有符号）：
      1. 从文件名提取全部汉字
      2. 去掉访视类型关键词（入组/随访等中文）
      3. 如果提供了 known_patients（已知患者名集合），从中匹配患者名，
         剩余汉字即为医生名
      4. 兜底：按"-"/"_"切段，最后一个含汉字的非访视段=患者，其余汉字=医生名

    例：叶力夏提-阿德力别克-张丽泰-v0.pdf，已知患者={"张丽泰"}
      → doctor="叶力夏提阿德力别克"，patient="张丽泰"，visit_type="V0"

    返回：{"doctor": str, "patient": str, "visit_type": str}
    """
    stem = Path(filename).stem
    result = {"doctor": "", "patient": "", "visit_type": ""}

    # ── 1. 提取访视类型 ──
    v_match = re.search(r'[Vv](\d)', stem)
    if v_match:
        result["visit_type"] = f"V{v_match.group(1)}"
    elif "入组" in stem:
        result["visit_type"] = "V0"
    else:
        for i, cn in enumerate(["一","二","三","四","五","六","七","八"], 1):
            if f"第{i}次" in stem or f"第{cn}次" in stem:
                result["visit_type"] = f"V{i}"
                break

    # ── 2. 提取全部汉字，去掉访视类型中文关键词 ──
    all_cn = _extract_chinese_only(stem)
    for kw in ["入组", "随访"]:
        all_cn = all_cn.replace(kw, "")

    # ── 3. 用已知患者名匹配（最准确路径）──
    if known_patients:
        for patient in known_patients:
            p_cn = _extract_chinese_only(patient)
            if p_cn and p_cn in all_cn:
                result["patient"] = patient          # 保留原始患者名
                result["doctor"]  = all_cn.replace(p_cn, "").strip()
                return result

    # ── 4. 兜底：按"-"/"_"切段，最后含汉字的非访视段=患者，其余=医生 ──
    sep = "-" if "-" in stem else "_"
    parts = stem.split(sep)

    def _is_visit_part(s: str) -> bool:
        return bool(re.match(r'^[Vv]\d$', s.strip())) or "入组" in s or "随访" in s

    name_parts = [p for p in parts
                  if re.search(r'[\u4e00-\u9fa5]', p) and not _is_visit_part(p)]

    if len(name_parts) >= 2:
        result["patient"] = name_parts[-1].strip()
        result["doctor"]  = _extract_chinese_only(sep.join(name_parts[:-1]))
    elif len(name_parts) == 1:
        result["doctor"] = _extract_chinese_only(name_parts[0])

    return result


def scan_and_group_by_doctor(extract_dir: Path) -> dict:
    """
    扫描所有文件，按医生分组。

    分组逻辑（只看汉字，忽略所有符号）：

    第一轮：收集患者名
      - 知情同意书文件名去掉"知情同意书"等关键词，剩余汉字 = 患者名
      - 同时建立 patient_cn → 原始患者名 的映射（cn = 纯汉字）

    第二轮：处理终审凭证
      - 提取文件名中所有汉字，去掉访视类型汉字词
      - 从中找出与已知患者名（纯汉字）匹配的部分 = 患者名
      - 剩余汉字 = 医生名
      - 建立 patient → doctor 映射

    第三轮：处理医生材料（执业证/胸牌/协作协议/操作手册）
      - 文件名去掉材料类型关键词，剩余汉字 = 医生名
      - 归入对应医生分组（与终审凭证中的医生名按纯汉字匹配合并）

    第四轮：将知情同意书归入对应医生

    返回：
    {
        "医生A（纯汉字）": {
            "执业证": [Path, ...], "胸牌": [...], ...,
            "知情同意书": [...], "终审凭证": [...],
            "_files": [...],
            "_patients": {"患者名（纯汉字）": [Path, ...]},
        },
        "_unassigned": { ... }
    }
    """
    doctor_groups = defaultdict(lambda: defaultdict(list))
    doctor_groups["_unassigned"] = defaultdict(list)

    all_files = [f for f in extract_dir.rglob("*")
                 if f.is_file() and not f.name.startswith(".")]

    # ── 第一轮：收集所有患者名（来自知情同意书文件名）──────────────
    # known_patients_cn: 纯汉字患者名 → 原始患者名（用于显示）
    known_patients_cn = {}   # {"张丽泰": "张丽泰"}
    consent_files = []       # [(Path, 纯汉字患者名)]

    for f in all_files:
        cat = categorize_file(f)
        if cat == "知情同意书":
            patient_cn = _strip_category_keywords(Path(f.name).stem)
            if patient_cn:
                known_patients_cn[patient_cn] = patient_cn
            consent_files.append((f, patient_cn))

    # ── 第二轮：处理终审凭证，提取医生名和患者名 ──────────────────────
    # patient_cn → doctor_cn 映射
    patient_to_doctor = {}   # {"张丽泰": "叶力夏提阿德力别克"}
    voucher_files = []       # [(Path, doctor_cn, patient_cn, visit_type)]

    for f in all_files:
        cat = categorize_file(f)
        if cat != "终审凭证":
            continue

        # 将 known_patients_cn 的 key 集合传入，用于精确定位患者名
        info = parse_voucher_filename(f.name, known_patients=set(known_patients_cn.keys()))
        doctor_cn  = info["doctor"]    # 纯汉字医生名
        patient_cn = _extract_chinese_only(info["patient"]) if info["patient"] else ""

        if doctor_cn:
            if patient_cn:
                patient_to_doctor[patient_cn] = doctor_cn
            voucher_files.append((f, doctor_cn, patient_cn, info["visit_type"]))
        else:
            doctor_groups["_unassigned"]["终审凭证"].append(f)
            doctor_groups["_unassigned"]["_files"].append(f)

    # 把终审凭证归入医生分组
    for f, doctor_cn, patient_cn, vt in voucher_files:
        doctor_groups[doctor_cn]["终审凭证"].append(f)
        doctor_groups[doctor_cn]["_files"].append(f)

    # ── 第三轮：处理医生材料（执业证/胸牌/协作协议/操作手册）──────────
    for f in all_files:
        cat = categorize_file(f)
        if cat not in _DOCTOR_CATS:
            continue
        doctor_cn = _strip_category_keywords(Path(f.name).stem)
        if doctor_cn:
            doctor_groups[doctor_cn][cat].append(f)
            doctor_groups[doctor_cn]["_files"].append(f)
        else:
            doctor_groups["_unassigned"][cat].append(f)
            doctor_groups["_unassigned"]["_files"].append(f)

    # ── 第四轮：将知情同意书归入对应医生 ──────────────────────────────
    for f, patient_cn in consent_files:
        doctor_cn = patient_to_doctor.get(patient_cn, "")
        if doctor_cn and doctor_cn in doctor_groups:
            doctor_groups[doctor_cn]["知情同意书"].append(f)
            doctor_groups[doctor_cn]["_files"].append(f)
            if "_patients" not in doctor_groups[doctor_cn]:
                doctor_groups[doctor_cn]["_patients"] = defaultdict(list)
            doctor_groups[doctor_cn]["_patients"][patient_cn].append(f)
        else:
            doctor_groups["_unassigned"]["知情同意书"].append(f)
            doctor_groups["_unassigned"]["_files"].append(f)

    return doctor_groups


def extract_archive(archive_path: str, extract_to: str) -> bool:
    ext = Path(archive_path).suffix.lower()
    if ext == ".zip":
        try:
            with zipfile.ZipFile(archive_path, "r") as z:
                z.extractall(extract_to)
            return True
        except Exception as e:
            print(f"  [错误] ZIP解压失败: {e}"); return False
    elif ext == ".rar":
        if not HAS_RAR:
            print("  [错误] 未安装rarfile，无法解压RAR"); return False
        try:
            with rarfile.RarFile(archive_path, "r") as r:
                r.extractall(extract_to)
            return True
        except Exception as e:
            print(f"  [错误] RAR解压失败: {e}"); return False
    else:
        print(f"  [错误] 不支持的格式: {ext}"); return False


# ── 打印工具 ─────────────────────────────────────────────
def banner():
    print("=" * 62)
    print("   支付材料审核系统 v3.0")
    print("=" * 62)

def section(title):
    print(f"\n{'─' * 50}")
    print(f"  {title}")
    print(f"{'─' * 50}")

def doctor_section(doctor_name: str, idx: int, total: int):
    print(f"\n{'━' * 62}")
    print(f"  ▌ 医生 [{idx}/{total}]：{doctor_name}")
    print(f"{'━' * 62}")


# ── 辅助：sig_info 序列化安全版（去掉bytes，保留路径/文字字段）────
def _safe_sig_info(sig_info: dict) -> dict:
    """
    将 sig_info 中的 bytes 字段全部过滤，只保留可 JSON 序列化的字段。
    用于写入 PENDING_OUTPUT，供后续生成留痕 Word 时使用。
    """
    if not sig_info:
        return {}

    def _safe_val(v, depth=0):
        # 防止循环引用或异常深层嵌套导致无限递归，超过 32 层直接截断
        if depth > 32:
            return None
        if isinstance(v, bytes):
            return None
        if isinstance(v, dict):
            return {k2: _safe_val(v2, depth + 1) for k2, v2 in v.items()}
        if isinstance(v, list):
            return [_safe_val(i, depth + 1) for i in v]
        # 其他基础类型（str/int/float/bool/None）直接保留
        try:
            import json as _j; _j.dumps(v)
            return v
        except (TypeError, ValueError):
            return None

    return {k: _safe_val(v) for k, v in sig_info.items()}


# ── 单医生核查流程 ────────────────────────────────────────
def check_one_doctor(doctor_name: str, files_by_cat: dict,
                     extract_dir: Path, tmp_img_dir: str,
                     ts: str) -> dict:
    """
    对单个医生的材料进行完整核查。
    返回：{
        "doctor_name": str,
        "issues": list,
        "warnings": list,
        "history_issues": list,
        "interval_issues": list,
        "all_records": list,
        "payment_records": list,
        "sig_info": dict,
    }
    """
    issues        = []
    warnings      = []
    history_issues= []
    sig_info      = {}

    # ── 2. 资质核查 ──────────────────────────────────────
    section(f"2. 资质核查 — {doctor_name}")

    for cred_type in ["执业证", "胸牌"]:
        files = files_by_cat.get(cred_type, [])
        if not files:
            print(f"  [缺失] {cred_type}：未提供")
            issues.append(f"{doctor_name} 缺少{cred_type}")
            sig_info[cred_type] = {}
            continue

        # 可能有多个文件（如执业证正反面、正副本），逐一识别
        # match含义：True=匹配, False=识别到姓名但不匹配, None=该页未识别到姓名（如背面/签发人页）
        # 只要有任意一个文件 match=True 即通过；全部为 None 或 False 才报警告
        all_results = []
        matched_result = None
        for f in files:
            print(f"  检查 {cred_type}: {f.name} ...")
            r = verify_credential_identity(str(f), doctor_name, tmp_img_dir, cred_type)
            r["file"] = str(f)
            all_results.append(r)
            if r["match"] is True and matched_result is None:
                matched_result = r

        # 取"已匹配"的那条作为最终结果
        # 若全部未匹配：优先取"识别到名字但不匹配"的（说明材料有问题），
        # 其次取"未识别到姓名"的（正常的背面/附页）
        if matched_result:
            final_result = matched_result
        else:
            _conf_order = {"high": 0, "medium": 1, "low": 2, "": 3}
            # 先找识别到了名字但不匹配的（match=False）
            mismatch = [r for r in all_results if r["match"] is False]
            if mismatch:
                mismatch.sort(key=lambda x: _conf_order.get(x.get("confidence", ""), 3))
                final_result = mismatch[0]
            else:
                # 全部都是 None（所有页都没找到持证人姓名），取置信度最高的
                all_results.sort(key=lambda x: _conf_order.get(x.get("confidence", ""), 3))
                final_result = all_results[0]

        final_result["all_pages"] = all_results   # 保留所有页的结果供报告使用
        sig_info[cred_type] = final_result

        if final_result["match"] is True:
            matched_file = Path(final_result["file"]).name
            print(f"    [OK] {matched_file} 识别姓名「{final_result['found_name']}」"
                  f"与「{doctor_name}」匹配（置信度:{final_result['confidence']}）"
                  + (f"，共 {len(files)} 份材料均已检查" if len(files) > 1 else ""))
        elif final_result["match"] is False:
            # 识别到了名字但不匹配 → 真正的警告
            mismatch_info = "、".join(
                f"「{r['found_name']}」({Path(r['file']).name})"
                for r in all_results if r["match"] is False and r["found_name"]
            )
            msg = f"{doctor_name} {cred_type}识别到姓名与医生不符：{mismatch_info}，请人工确认"
            print(f"    [警告] {msg}")
            warnings.append(msg)
        else:
            # match 全为 None：所有页均未找到持证人姓名栏（可能全是背面/附页）
            print(f"    [提示] {cred_type}共{len(files)}份材料均未识别到持证人姓名，"
                  f"请确认材料是否上传完整（正面页是否包含）")

    # ── 3. 协议/手册签字核查 ─────────────────────────────
    section(f"3. 协议/手册签字核查 — {doctor_name}")

    for doc_type in ["协作协议", "操作手册"]:
        files = files_by_cat.get(doc_type, [])
        if not files:
            issues.append(f"{doctor_name} 缺少{doc_type}")
            print(f"  [缺失] {doc_type}：{doctor_name} 未提供")
            sig_info[doc_type] = {}
            continue

        for f in files:
            if f.suffix.lower() != ".pdf":
                print(f"  [跳过] {f.name} 非PDF")
                continue
            # 从文件名前缀取医生名（支持文件里含的是该医生的签字）
            file_doctor = extract_doctor_from_filename(f.name) or doctor_name
            print(f"  检查 {doc_type}: {f.name}（医生：{file_doctor}）...")
            result = verify_agreement_signature(str(f), tmp_img_dir, doc_type)
            sig_info[doc_type] = result

            if result["has_signature"]:
                signer = result.get("signer_name", "")
                signer_str = f"，签字人：{signer}" if signer else ""
                if signer and not _name_match_import(signer, file_doctor):
                    # 有签字，但识别出的名字对不上 → 黄灯，人工复核
                    msg = (f"{doctor_name} {doc_type}签字人「{signer}」与「{file_doctor}」"
                           f"不一致，请人工复核")
                    print(f"    [提示] {msg}")
                    warnings.append(msg)
                    result["name_match"] = False
                else:
                    # 有签字，名字匹配（或无法识别名字但签字存在）→ 绿灯
                    print(f"    [OK] 发现手写签名{signer_str}"
                          f"（置信度:{result['confidence']}）")
                    result["name_match"] = True
            else:
                # 根本没有签字 → 红灯，影响通过
                msg = f"{doctor_name} {doc_type}末页无手写签名"
                print(f"    [缺失] {msg}")
                issues.append(msg)
                result["name_match"] = False

    # ── 4. 知情同意书 ────────────────────────────────────
    section(f"4. 知情同意书核查 — {doctor_name}")
    consent_files = files_by_cat.get("知情同意书", [])
    consent_sig_list = []

    # 收集本医生名下所有患者名（纯汉字），供终审凭证解析使用
    known_patients_cn: set = set()
    for f in consent_files:
        p = _strip_category_keywords(Path(f.name).stem)
        if p:
            known_patients_cn.add(p)

    if not consent_files:
        print(f"  [缺失] {doctor_name} 名下无患者知情同意书")
        issues.append(f"{doctor_name} 缺少患者知情同意书")
    else:
        for f in consent_files:
            patient = _strip_category_keywords(Path(f.name).stem) or f.stem
            print(f"  检查患者【{patient}】知情同意书: {f.name} ...")
            if f.suffix.lower() != ".pdf":
                print(f"    [跳过] 非PDF")
                continue
            result = verify_consent_signatures(str(f), tmp_img_dir, doctor_name)
            result["file"] = str(f)
            result["patient_name"] = patient
            consent_sig_list.append(result)

            p_ok    = result.get("patient_signed", False)
            conf    = result.get("confidence", "low")
            if p_ok:
                dn = result.get("doctor_name_found", "")
                dn_str = f"，顺带识别到医生签字：「{dn}」" if dn else ""
                print(f"    [OK] 患者【{patient}】签字存在{dn_str}")
            elif conf == "low":
                # AI置信度低：有笔迹但认不清 → 黄灯，人工复核
                msg = f"{f.name} 患者【{patient}】签字手写难以识别，请人工复核"
                print(f"    [提示] {msg}")
                warnings.append(msg)
            else:
                # AI置信度高但判定无签字 → 红灯，影响通过
                msg = f"{f.name} 患者【{patient}】签名缺失"
                print(f"    [缺失] {msg}")
                issues.append(msg)

    sig_info["知情同意书"] = consent_sig_list

    # ── 5. 终审凭证 & 患者信息提取 ──────────────────────
    section(f"5. 终审凭证 & 患者访视信息 — {doctor_name}")
    voucher_files = files_by_cat.get("终审凭证", [])
    all_records   = []
    voucher_sig_list = []   # 供留痕Word使用

    if not voucher_files:
        print(f"  [缺失] {doctor_name} 未发现终审凭证PDF")
        issues.append(f"{doctor_name} 缺少数据终审凭证")
    else:
        for f in voucher_files:
            if f.suffix.lower() != ".pdf": continue

            # 渲染终审凭证第1页为截图(用于留痕)
            from signature_checker import _render_pdf_page_as_image
            voucher_img = _render_pdf_page_as_image(str(f), 1, tmp_img_dir, dpi=150)

            text    = extract_text(str(f))
            records = extract_patient_visit_info(text, filename=f.name,
                                                 known_patients=known_patients_cn)
            # 从文件名解析患者名和访视阶段(作为兜底),传入已知患者集合
            fname_info = parse_voucher_filename(f.name, known_patients=known_patients_cn)
            v_entry = {
                "file":        str(f),
                "file_name":   f.name,
                "patient_name": fname_info.get("patient", ""),
                "visit_type":  fname_info.get("visit_type", ""),
                "visit_date":  "",
                "records":     [],
                "image_path":  voucher_img,  # 添加截图路径
            }
            if records:
                print(f"  [OK] {f.name}: 提取到 {len(records)} 条访视记录")
                for rec in records:
                    rec["doctor_name"] = doctor_name
                    vtype = (rec.get("visit_type") or "").upper()
                    vdate = rec.get("visit_date", "?")
                    pname = rec.get("patient_name", "?")
                    stage = {"V0":"入组","V1":"第1次随访","V2":"第2次随访",
                             "V3":"第3次随访","V4":"第4次随访","V5":"第5次随访",
                             "V6":"第6次随访","V7":"第7次随访","V8":"第8次随访"}.get(vtype, vtype)
                    print(f"    - {pname} | {vtype}({stage}) | {vdate}")
                    all_records.append(rec)
                # 用第一条记录补充 v_entry 信息
                v_entry["patient_name"] = records[0].get("patient_name", "") or v_entry["patient_name"]
                v_entry["visit_type"]   = (records[0].get("visit_type") or v_entry["visit_type"]).upper()
                v_entry["visit_date"]   = records[0].get("visit_date", "")
                v_entry["records"]      = records
            else:
                print(f"  [警告] {f.name}: 未提取到患者信息,请人工核对")
                warnings.append(f"{doctor_name} {f.name} 未自动提取到患者信息")
            voucher_sig_list.append(v_entry)

    sig_info["终审凭证"] = voucher_sig_list

    # ── 6. 历史记录对比 ──────────────────────────────────
    section(f"6. 历史记录对比 — {doctor_name}")
    history = load_latest_record(doctor_name)

    if not history:
        print(f"  [信息] {doctor_name} 无历史记录（首次提交），仅验证本次材料完整性")
    else:
        print(f"  [信息] 找到历史记录（{history.get('saved_at','')}），对比中...")
        cmp = compare_records(all_records, history.get("records", []))
        if cmp["new_patients"]:
            print(f"  [信息] 新增患者/节点: {', '.join(cmp['new_patients'])}")
        for iss in cmp["issues"]:
            print(f"  {iss}")
            history_issues.append(iss)

        # 只对比该医生的文件hash
        new_hashes = {}
        for f in files_by_cat.get("_files", []):
            if f.is_file():
                new_hashes[f.name] = _file_hash(str(f))
        for iss in compare_file_hashes(new_hashes, history.get("file_hashes", {})):
            print(f"  {iss}")
            history_issues.append(iss)

        if not history_issues:
            print(f"  [OK] {doctor_name} 与历史记录一致，无篡改迹象")

    # ── 7. 费用计算 ──────────────────────────────────────
    section(f"7. 访视间隔校验 & 费用计算 — {doctor_name}")
    history_records = history.get("records", []) if history else []
    payment_records = calculate_payment(all_records, history_records)

    interval_issues = []
    for rec in payment_records:
        vtype = (rec.get("visit_type") or "").upper()
        ok    = rec.get("interval_ok", True)
        pname = rec.get("patient_name", "?")
        if not ok:
            msg = f"{doctor_name} 患者{pname} {vtype} {rec.get('warning','')}"
            interval_issues.append(msg)
            print(f"  [不合规] {msg}")
        else:
            months = rec.get("interval_months")
            m_str  = f" | 间隔{months}个月" if months else ""
            print(f"  [OK] {pname} {vtype}{m_str}"
                  f" | 医生:{rec.get('doctor_fee',0)}元 患者:{rec.get('patient_fee',0)}元")

    total_d = sum(r.get("doctor_fee", 0) for r in payment_records)
    total_p = sum(r.get("patient_fee", 0) for r in payment_records)
    print(f"\n  [{doctor_name} 合计] 医生：{total_d} 元 | 患者：{total_p} 元")

    # ── 8. 保存历史（按医生维度）────────────────────────
    # 只保存文件名哈希
    file_hashes_for_save = {f.name: _file_hash(str(f))
                             for f in files_by_cat.get("_files", []) if f.is_file()}
    save_record(ts, doctor_name, payment_records, "", file_hashes_override=file_hashes_for_save)

    return {
        "doctor_name":    doctor_name,
        "issues":         issues,
        "warnings":       warnings,
        "history_issues": history_issues,
        "interval_issues":interval_issues,
        "all_records":    all_records,
        "payment_records":payment_records,
        "sig_info":       sig_info,
    }


# ── 主流程 ────────────────────────────────────────────────
def run_check(archive_path_str: str):
    banner()
    archive_path = Path(archive_path_str)
    if not archive_path.exists():
        print(f"[错误] 文件不存在: {archive_path}"); sys.exit(1)

    print(f"\n[>>] 处理文件: {archive_path.name}")
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    extract_dir = Path(tempfile.mkdtemp(prefix="pay_chk_"))
    # tmp_img_dir 先用临时占位，output_dir 确定后会在下面重新设置
    tmp_img_dir = str(Path(tempfile.gettempdir()) / f"pay_imgs_{ts}")
    Path(tmp_img_dir).mkdir(parents=True, exist_ok=True)
    print(f"  解压目录: {extract_dir}")

    if not extract_archive(str(archive_path), str(extract_dir)):
        sys.exit(1)

    # ── Step 1: 识别材料，按医生分组 ──────────────────
    section("1. 材料识别 & 按医生分组")
    doctor_groups = scan_and_group_by_doctor(extract_dir)

    # 过滤出真正的医生（排除 _unassigned）
    doctors = [k for k in doctor_groups if k != "_unassigned"]
    doctors.sort()

    if not doctors:
        print("  [错误] 未从文件名中识别到任何医生，请确认文件命名格式（如：李静-执业证.jpg）")
        sys.exit(1)

    print(f"  [信息] 识别到 {len(doctors)} 位医生：{', '.join(doctors)}")
    for doc in doctors:
        cats = {k: v for k, v in doctor_groups[doc].items() if k != "_files" and v}
        print(f"  ▌ {doc}：" + "  ".join(f"{cat}×{len(fs)}" for cat, fs in cats.items()))

    unassigned = doctor_groups.get("_unassigned", {})
    unassigned_files = [f for fs in unassigned.values() for f in fs]
    if unassigned_files:
        print(f"\n  [?] 以下文件无法识别医生（将跳过）：")
        for f in unassigned_files:
            print(f"      - {f.name}")

    # ── 逐医生核查 ─────────────────────────────────────
    all_doctor_results = []
    for idx, doctor_name in enumerate(doctors, 1):
        doctor_section(doctor_name, idx, len(doctors))
        result = check_one_doctor(
            doctor_name   = doctor_name,
            files_by_cat  = doctor_groups[doctor_name],
            extract_dir   = extract_dir,
            tmp_img_dir   = tmp_img_dir,
            ts            = ts,
        )
        all_doctor_results.append(result)

    # ── Step 9: 汇总所有医生，生成统一Excel ───────────
    section("8. 生成支付明细Excel（所有医生汇总）")
    # 在压缩包所在目录下，建立以"当天日期"为名的子文件夹存放所有产出材料
    today_str  = datetime.now().strftime("%Y%m%d")
    output_dir = archive_path.parent / today_str
    output_dir.mkdir(parents=True, exist_ok=True)
    print(f"  [信息] 产出材料将保存至: {output_dir}")

    # 图片直接放在输出目录的 images/ 子目录——永久保留，Word 生成时直接引用
    images_dir = output_dir / "images"
    images_dir.mkdir(exist_ok=True)
    # 把审核过程中已渲染到临时目录的图片迁移过来，并建立路径映射
    old_tmp_img = Path(tmp_img_dir)
    path_remap: dict[str, str] = {}
    if old_tmp_img.exists() and old_tmp_img != images_dir:
        for f in old_tmp_img.rglob("*"):
            if f.is_file():
                dest = images_dir / f.name
                try:
                    shutil.copy2(str(f), str(dest))
                    path_remap[str(f)] = str(dest)
                except Exception:
                    pass
        shutil.rmtree(str(old_tmp_img), ignore_errors=True)
    tmp_img_dir = str(images_dir)
    print(f"  [信息] 图片目录: {images_dir}  (迁移 {len(path_remap)} 张)")

    # 把 all_doctor_results 里所有图片路径更新为新路径（image_path / signature_images）
    def _remap_result_paths(obj: object, remap: dict, _depth: int = 0) -> object:
        # 限制递归深度，防止 all_pages 循环引用导致栈溢出
        if _depth > 20:
            return obj
        if isinstance(obj, dict):
            return {
                k: (remap.get(v, v) if k == "image_path" and isinstance(v, str)
                    else ([remap.get(p, p) for p in v] if k == "signature_images" and isinstance(v, list)
                          else _remap_result_paths(v, remap, _depth + 1)))
                for k, v in obj.items()
            }
        if isinstance(obj, list):
            return [_remap_result_paths(i, remap, _depth + 1) for i in obj]
        return obj

    if path_remap:
        all_doctor_results = [_remap_result_paths(r, path_remap) for r in all_doctor_results]

    # 合并所有医生的记录和问题
    all_payment_records = []
    all_issues_for_excel = []
    all_sig_info_list = []

    for res in all_doctor_results:
        all_payment_records.extend(res["payment_records"])
        all_issues_for_excel.extend(
            res["issues"] + res["history_issues"] +
            res["interval_issues"] + res["warnings"]
        )
        all_sig_info_list.append({
            "doctor_name": res["doctor_name"],
            "sig_info":    res["sig_info"],
        })

    # 合并签名信息（多医生版：保留列表）
    merged_sig_info = {"_multi": all_sig_info_list}

    period_str = ""
    m_period = re.search(r'(\d{4})[年_-]?(\d{1,2})月?', archive_path.stem)
    if m_period:
        period_str = f"_{m_period.group(1)}{int(m_period.group(2)):02d}"

    excel_path = str(output_dir / f"支付明细{period_str}_{ts}.xlsx")

    if not all_payment_records:
        print("  [警告] 未提取到任何患者记录，跳过Excel生成")
        excel_path = None

    # 第三方费用对比文件路径收集（不立即执行，由确认后生成时再处理）
    tp_excel = None
    if all_payment_records:
        if len(sys.argv) >= 3:
            tp_excel = sys.argv[2].strip('"').strip("'")
        else:
            for f in output_dir.iterdir():
                fn = f.name.lower()
                if f.suffix.lower() in (".xlsx", ".xls") and any(
                    k in fn for k in ["第三方", "清单", "账单", "费用清单", "汇总"]
                ) and str(f) != excel_path:
                    tp_excel = str(f)
                    break

    # ── Step 10: 审核结论汇总 ─────────────────────────
    section("审核结论")

    all_issues_flat    = []
    all_warnings_flat  = []
    all_interval_flat  = []
    all_history_flat   = []

    for res in all_doctor_results:
        all_issues_flat.extend(res["issues"])
        all_warnings_flat.extend(res["warnings"])
        all_interval_flat.extend(res["interval_issues"])
        all_history_flat.extend(res["history_issues"])

    if all_issues_flat:
        print("  [不合规] 以下问题须处理后方可支付：")
        for i, iss in enumerate(all_issues_flat, 1):
            print(f"     {i}. {iss}")
            print(f"[ISSUE]type=error|{iss}[/ISSUE]")
    else:
        print("  [OK] 必要材料齐全，核查通过")

    if all_warnings_flat:
        print("\n  [警告] 以下内容需人工确认：")
        for w in all_warnings_flat:
            print(f"     - {w}")
            print(f"[ISSUE]type=warn|{w}[/ISSUE]")

    if all_history_flat:
        print("\n  [警告] 历史对比发现异常：")
        for h in all_history_flat:
            print(f"     - {h}")
            print(f"[ISSUE]type=warn|{h}[/ISSUE]")

    if all_interval_flat:
        print("\n  [不合规] 随访时间不合规（本次不予支付）：")
        for ii in all_interval_flat:
            print(f"     - {ii}")
            print(f"[ISSUE]type=error|{ii}[/ISSUE]")

    # 费用总计
    grand_d = sum(r.get("doctor_fee", 0) for r in all_payment_records)
    grand_p = sum(r.get("patient_fee", 0) for r in all_payment_records)
    print(f"\n  [总计] 全体医生：{grand_d} 元 | 全体患者：{grand_p} 元 | 总：{grand_d+grand_p} 元")

    overall_ok = (not all_issues_flat) and (not all_history_flat)
    print(f"\n{'='*62}")
    if overall_ok:
        print("  >>> 审核通过！材料完整，无异常。")
    else:
        print("  >>> 审核未通过，请处理上述问题后重新提交。")
    print(f"{'='*62}\n")

    # ── Step 11: 准备输出文件参数（等待人工确认后再生成）──
    section("10. 等待人工确认后生成输出文件")
    all_records_flat = [r for res in all_doctor_results for r in res["all_records"]]

    trace_path   = str(output_dir / f"留痕凭证{period_str}_{ts}.docx")
    summary_path = str(output_dir / f"审核报告{period_str}_{ts}.docx")

    period_label = ts[:7]
    if m_period:
        period_label = f"{m_period.group(1)}_{int(m_period.group(2)):02d}"
    batch_name = f"本期{len(doctors)}位医生" if len(doctors) > 1 else doctors[0]

    if excel_path:
        import json as _json
        pending_data = {
            "excel_path":          excel_path,
            "trace_path":          trace_path,
            "summary_path":        summary_path,
            "archive_path":        str(archive_path),
            "period_label":        period_label,
            "batch_name":          batch_name,
            "doctors":             doctors,
            "overall_ok":          overall_ok,
            "tp_excel":            tp_excel,
            "tmp_img_dir":         tmp_img_dir,  # 添加临时图片目录,供 Word 报告使用
            "all_payment_records": all_payment_records,
            "all_issues_for_excel":all_issues_for_excel,
            "all_issues_flat":     all_issues_flat,
            "all_warnings_flat":   all_warnings_flat,
            # all_doctor_results 序列化安全版:去掉bytes字段,保留路径/文字字段
            "all_doctor_results_meta": [
                {
                    "doctor_name":    res["doctor_name"],
                    "issues":         res["issues"],
                    "warnings":       res["warnings"],
                    "interval_issues":res["interval_issues"],
                    "history_issues": res.get("history_issues", []),
                    "all_records":    res.get("all_records", []),
                    "sig_info":       _safe_sig_info(res.get("sig_info", {})),
                }
                for res in all_doctor_results
            ],
        }
        pending_json = _json.dumps(pending_data, ensure_ascii=False)
        print(f"[PENDING_OUTPUT]{pending_json}[/PENDING_OUTPUT]")
        print("  [提示] 审核完成,请在界面人工确认后点击「提交确认」,届时将生成Excel/Word并自动归档")
    else:
        summary_path = None

    docx_path = summary_path

    # 清理解压目录（材料文件），图片目录(tmp_img_dir)由 launcher 在生成 Word 后清理
    try:
        shutil.rmtree(str(extract_dir), ignore_errors=True)
    except Exception:
        pass

    # 输出医生列表供 launcher 展示（路径已在 PENDING_OUTPUT 中，无需单独输出）
    if doctors:
        print(f"[DOCTORS]{','.join(doctors)}[/DOCTORS]")

    return overall_ok


# ── 入口 ─────────────────────────────────────────────────
if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python payment_checker.py <压缩包路径> [第三方Excel路径]")
        print("示例: python payment_checker.py D:/支付优化/3月支付材料.zip")
        sys.exit(0)
    archive = sys.argv[1].strip('"').strip("'")
    run_check(archive)
