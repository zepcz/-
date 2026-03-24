"""
历史记录模块
- 保存每次审核结果到 JSON
- 下次提交时与历史对比，检测篡改
"""
import json
import hashlib
from pathlib import Path
from datetime import datetime
from typing import Optional


HISTORY_DIR = Path("D:/支付优化/payment_checker/history")
HISTORY_DIR.mkdir(parents=True, exist_ok=True)


def _file_hash(filepath: str) -> str:
    """计算文件 MD5"""
    h = hashlib.md5()
    try:
        with open(filepath, "rb") as f:
            for chunk in iter(lambda: f.read(8192), b""):
                h.update(chunk)
        return h.hexdigest()
    except Exception:
        return "error"


def save_record(batch_id: str, doctor_name: str, records: list, source_dir: str,
                file_hashes_override: dict = None) -> str:
    """
    保存一次处理结果

    Args:
        batch_id: 批次ID（如医生姓名+日期）
        doctor_name: 医生姓名
        records: 患者记录列表 [{patient_name, visit_type, visit_date, ...}]
        source_dir: 压缩包解压目录（用于计算文件 hash），可为空字符串
        file_hashes_override: 若提供，直接使用此字典作为文件哈希（跳过目录扫描）

    Returns:
        history 文件路径
    """
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    key = f"{doctor_name}_{batch_id}"

    # 计算所有文件 hash（优先使用外部传入的）
    file_hashes = {}
    if file_hashes_override is not None:
        file_hashes = file_hashes_override
    else:
        src = Path(source_dir)
        if src.exists():
            for f in src.rglob("*"):
                if f.is_file():
                    rel = str(f.relative_to(src))
                    file_hashes[rel] = _file_hash(str(f))

    entry = {
        "saved_at": ts,
        "batch_id": batch_id,
        "doctor_name": doctor_name,
        "records": records,
        "file_hashes": file_hashes
    }

    # 找到该医生的历史文件列表
    doctor_dir = HISTORY_DIR / _safe_name(doctor_name)
    doctor_dir.mkdir(parents=True, exist_ok=True)
    history_path = doctor_dir / f"{ts}.json"
    with open(history_path, "w", encoding="utf-8") as f:
        json.dump(entry, f, ensure_ascii=False, indent=2)

    print(f"  [历史] 已保存记录: {history_path}")
    return str(history_path)


def load_latest_record(doctor_name: str) -> Optional[dict]:
    """加载该医生最近一次历史记录"""
    doctor_dir = HISTORY_DIR / _safe_name(doctor_name)
    if not doctor_dir.exists():
        return None

    files = sorted(doctor_dir.glob("*.json"), reverse=True)
    if not files:
        return None

    with open(files[0], "r", encoding="utf-8") as f:
        return json.load(f)


def compare_records(new_records: list, old_records: list) -> dict:
    """
    对比新旧患者记录，检查是否有异常修改

    Returns:
        {
            "ok": bool,
            "issues": [str],   # 发现的问题描述
            "new_patients": [str],   # 新增患者
            "modified_dates": [str], # 日期被改动的条目
        }
    """
    issues = []
    new_patients = []
    modified_dates = []

    # 以患者姓名+访视类型为 key
    old_map = {
        (r.get("patient_name", ""), r.get("visit_type", "")): r
        for r in old_records
    }
    new_map = {
        (r.get("patient_name", ""), r.get("visit_type", "")): r
        for r in new_records
    }

    for key, new_r in new_map.items():
        pname, vtype = key
        if key not in old_map:
            new_patients.append(f"{pname} {vtype}")
        else:
            old_r = old_map[key]
            old_date = old_r.get("visit_date")
            new_date = new_r.get("visit_date")
            if old_date and new_date and old_date != new_date:
                msg = f"患者 {pname} {vtype} 日期变动: {old_date} → {new_date}"
                modified_dates.append(msg)
                issues.append(f"⚠️ {msg}")

    # 检查旧患者是否消失（被删除）
    for key, old_r in old_map.items():
        if key not in new_map:
            pname, vtype = key
            msg = f"历史患者 {pname} {vtype} 在新材料中消失"
            issues.append(f"⚠️ {msg}")

    return {
        "ok": len(issues) == 0,
        "issues": issues,
        "new_patients": new_patients,
        "modified_dates": modified_dates
    }


def compare_file_hashes(new_hashes: dict, old_hashes: dict) -> list:
    """
    对比文件 hash，检测文件是否被替换/篡改
    返回异常描述列表
    """
    issues = []
    for fname, old_hash in old_hashes.items():
        new_hash = new_hashes.get(fname)
        if new_hash is None:
            issues.append(f"⚠️ 文件消失: {fname}")
        elif new_hash != old_hash:
            issues.append(f"⚠️ 文件内容变化（可能被替换）: {fname}")
    return issues


def _safe_name(name: str) -> str:
    """文件系统安全的目录名"""
    import re
    return re.sub(r'[\\/:*?"<>|]', '_', name)
