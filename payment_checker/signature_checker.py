# -*- coding: utf-8 -*-
"""
签字与资质核查模块 v2
- 用通义千问VL识别执业证/胸牌上的医生姓名，与文件名比对
- 协议/手册：核查乙方区域末页是否有手写签名
- 知情同意书：核查受试者签名 + 研究医生签名（双签）
"""
import base64
import requests
import json
import re
import os
from pathlib import Path

QWEN_API_KEY = "sk-fb69970c80eb4e2d9249954088b3dd47"
QWEN_VL_URL  = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
QWEN_VL_MODEL = "qwen-vl-max"


# ─────────────────────────────────────────────────────────
#  姓名宽松匹配（支持少数民族缩写）
#  规则：
#    1. 完全包含 → 匹配
#    2. 任意一方是另一方的子集（应对缩写情形）
#    3. 识别名与期望名相同字符 ≥ 2/3 → 匹配（用于部分缩写）
# ─────────────────────────────────────────────────────────

def _name_match(found: str, expected: str) -> bool:
    if not found or not expected:
        return False
    f, e = found.strip(), expected.strip()
    # 完全相同
    if f == e:
        return True
    # 包含关系
    if e in f or f in e:
        return True
    # 按字符集交集：交集字数 / min(长度) >= 0.6
    set_f, set_e = set(f), set(e)
    inter = set_f & set_e
    ratio = len(inter) / min(len(f), len(e))
    return ratio >= 0.6


# ─────────────────────────────────────────────────────────
#  内部工具
# ─────────────────────────────────────────────────────────

def _img_to_b64(image_path: str) -> str:
    ext = Path(image_path).suffix.lower().lstrip(".")
    mime = {"jpg":"image/jpeg","jpeg":"image/jpeg",
            "png":"image/png","bmp":"image/bmp","tiff":"image/tiff"}.get(ext,"image/jpeg")
    with open(image_path, "rb") as f:
        data = base64.b64encode(f.read()).decode()
    return f"data:{mime};base64,{data}"


def _vl_ask(image_path: str, prompt: str, timeout: int = 40) -> str:
    """调用通义VL，返回模型回复文本；失败返回空串"""
    try:
        b64 = _img_to_b64(image_path)
        headers = {"Authorization": f"Bearer {QWEN_API_KEY}", "Content-Type": "application/json"}
        data = {
            "model": QWEN_VL_MODEL,
            "messages": [{"role": "user", "content": [
                {"type": "image_url", "image_url": {"url": b64}},
                {"type": "text", "text": prompt}
            ]}],
            "max_tokens": 300,
            "temperature": 0.05
        }
        resp = requests.post(QWEN_VL_URL, json=data, headers=headers, timeout=timeout)
        result = resp.json()
        if "choices" in result:
            return result["choices"][0]["message"]["content"].strip()
        return ""
    except Exception as e:
        return f"[API_ERROR:{e}]"


def _extract_images_from_pdf(pdf_path: str, tmp_dir: str,
                              page_range: str = "last2") -> list:
    """
    从PDF提取图片
    page_range: "last2" | "all" | "last1"
    返回 [(page_no, img_path), ...]
    """
    import fitz
    tmp = Path(tmp_dir)
    tmp.mkdir(parents=True, exist_ok=True)
    saved = []
    try:
        doc = fitz.open(pdf_path)
        total = len(doc)
        if page_range == "last1":
            pages = [total - 1]
        elif page_range == "last2":
            pages = list(range(max(0, total - 2), total))
        else:
            pages = list(range(total))

        stem = Path(pdf_path).stem
        for pi in pages:
            page = doc[pi]
            for ii, img_info in enumerate(page.get_images(full=True)):
                xref = img_info[0]
                base_img = doc.extract_image(xref)
                ext = base_img["ext"]
                fname = f"{stem}_p{pi+1}_i{ii+1}.{ext}"
                fpath = tmp / fname
                with open(fpath, "wb") as f:
                    f.write(base_img["image"])
                saved.append((pi + 1, str(fpath)))
        doc.close()
    except Exception as e:
        print(f"    [WARN] 提取PDF图片失败: {e}")
    return saved


def _render_pdf_page_as_image(pdf_path: str, page_no: int, tmp_dir: str,
                               dpi: int = 200) -> str:
    """
    将PDF某一页渲染为PNG图片（用于整页内容分析）
    page_no: 1-indexed
    返回图片路径，失败返回""
    默认DPI提升至200，保证签字清晰可识别。
    """
    import fitz
    tmp = Path(tmp_dir)
    tmp.mkdir(parents=True, exist_ok=True)
    try:
        doc = fitz.open(pdf_path)
        page = doc[page_no - 1]
        mat = fitz.Matrix(dpi / 72, dpi / 72)
        pix = page.get_pixmap(matrix=mat)
        stem = Path(pdf_path).stem
        out = tmp / f"{stem}_render_p{page_no}.png"
        pix.save(str(out))
        doc.close()
        return str(out)
    except Exception as e:
        print(f"    [WARN] 渲染PDF页失败: {e}")
        return ""






# ─────────────────────────────────────────────────────────
#  1. 执业证/胸牌：识别医生姓名，与期望姓名比对
# ─────────────────────────────────────────────────────────

def verify_credential_identity(file_path: str, expected_name: str,
                                tmp_dir: str, file_type: str = "执业证") -> dict:
    """
    用通义VL识别执业证/胸牌上的医生姓名，判断是否与期望姓名一致。

    Returns:
        {
            "match": bool,           # 姓名是否匹配
            "found_name": str,       # 识别到的姓名
            "confidence": str,       # high/medium/low
            "detail": str,
            "image_path": str        # 用于嵌入Excel的图片路径
        }
    """
    tmp = Path(tmp_dir)
    tmp.mkdir(parents=True, exist_ok=True)
    ext = Path(file_path).suffix.lower()
    images = []  # [(page_no, img_path)]

    if ext == ".pdf":
        # 先尝试提取嵌入图片
        images = _extract_images_from_pdf(file_path, tmp_dir, "all")
        # 如果没有嵌入图片，渲染第1页为图
        if not images:
            rendered = _render_pdf_page_as_image(file_path, 1, tmp_dir)
            if rendered:
                images = [(1, rendered)]
    elif ext in (".jpg", ".jpeg", ".png", ".bmp", ".tiff"):
        # 把原始图片复制到 tmp_dir，确保 image_path 不依赖 extract_dir
        import shutil as _shutil
        dest = tmp / (Path(file_path).name)
        try:
            if not dest.exists():
                _shutil.copy2(file_path, dest)
            images = [(1, str(dest))]
        except Exception:
            images = [(1, file_path)]  # 复制失败则回退用原路径

    if not images:
        return {"match": False, "found_name": "", "confidence": "low",
                "detail": f"无法从{file_type}中提取可识别图片", "image_path": ""}

    # 取第一张图识别（通常执业证/胸牌第一张图即正文）
    _, img_path = images[0]

    prompt = (
        f"这是一张医生的{file_type}图片。\n"
        f"请找出持证人本人的【姓名】栏内容（即该证件所属医生的名字）。\n"
        f"注意：\n"
        f"- 只看标注为'姓名'的那一栏，不要看其他栏位\n"
        f"- 【签发人】、【发证机关】、【审批人】、【负责人】等字段不是持证人姓名，请忽略\n"
        f"- 胸牌/工牌上通常直接印有姓名，取印刷的人名即可\n"
        f"请严格按以下JSON格式回复，不要输出其他内容：\n"
        f'{{"name": "持证人本人姓名，若无法识别则为空串", '
        f'"confidence": "high/medium/low", '
        f'"detail": "一句话说明，指出姓名来自哪个字段"}}'
    )
    raw = _vl_ask(img_path, prompt)

    found_name = ""
    confidence = "low"
    detail = raw[:150]

    try:
        m = re.search(r'\{[^{}]+\}', raw, re.DOTALL)
        if m:
            obj = json.loads(m.group())
            found_name = obj.get("name", "").strip()
            confidence = obj.get("confidence", "low")
            detail = obj.get("detail", "")
    except Exception:
        # 降级：从原始回复中提取中文名
        names = re.findall(r'[\u4e00-\u9fa5]{2,4}', raw)
        if names:
            found_name = names[0]

    if found_name:
        match = _name_match(found_name, expected_name)
    else:
        # 这一页没有找到持证人姓名（可能是背面/附页，只有签发人）
        # 用 None 表示"无法判断"，区别于 False（识别到但不匹配）
        match = None

    return {
        "match": match,       # True=匹配, False=识别到但不匹配, None=未识别到姓名
        "found_name": found_name,
        "confidence": confidence,
        "detail": detail,
        "image_path": img_path
    }


# ─────────────────────────────────────────────────────────
#  2. 协议/手册：核查乙方区域末页手写签名
# ─────────────────────────────────────────────────────────

def verify_agreement_signature(pdf_path: str, tmp_dir: str,
                                doc_type: str = "协作协议") -> dict:
    """
    核查协议/操作手册最后一页（签字页）是否有手写签名。
    签字页固定在最后一页，直接整页高清渲染后交给VL判断。

    Returns:
        {
            "has_signature": bool,
            "signer_name": str,
            "confidence": str,
            "detail": str,
            "signature_images": [str]
        }
    """
    import fitz
    tmp = Path(tmp_dir)
    tmp.mkdir(parents=True, exist_ok=True)

    try:
        doc = fitz.open(pdf_path)
        total = len(doc)
        doc.close()
    except Exception as e:
        return {"has_signature": False, "signer_name": "", "confidence": "low",
                "detail": f"PDF打开失败: {e}", "signature_images": []}

    # 只渲染最后一页（签字页）
    img_path = _render_pdf_page_as_image(pdf_path, total, tmp_dir, dpi=250)
    if not img_path:
        return {"has_signature": False, "signer_name": "", "confidence": "low",
                "detail": "无法渲染签字页", "signature_images": []}

    prompt = (
        f"这是一份【{doc_type}】的签字页（最后一页）完整图片。\n"
        "这一页是专门用于签字确认的页面，页面上有签字栏（通常标有'乙方'、'研究者签字'、'受托方签字'等字样）。\n"
        "请仔细查看签字栏：是否存在手写签名（即用笔亲手写下的人名笔迹）？\n"
        "手写签名特征：笔迹有个人书写风格，可能是草书或楷书，通常是2-4个汉字的人名。\n"
        "请注意区分：印章/盖章 ≠ 手写签名；打印文字 ≠ 手写签名；空白栏 = 未签字。\n"
        "请严格按以下JSON格式回复，不要输出其他内容：\n"
        '{"has_handwritten_signature": true或false, '
        '"signer_name": "能识别到的签字人姓名，无法识别则为空串", '
        '"confidence": "high/medium/low", '
        '"detail": "一句话说明，指出签字在页面的哪个位置或为何判断无签字"}'
    )

    raw = _vl_ask(img_path, prompt)
    obj = None
    try:
        m = re.search(r'\{[^{}]+\}', raw, re.DOTALL)
        if m:
            obj = json.loads(m.group())
    except Exception:
        pass

    if obj:
        return {
            "has_signature": bool(obj.get("has_handwritten_signature")),
            "signer_name": obj.get("signer_name", ""),
            "confidence": obj.get("confidence", "low"),
            "detail": obj.get("detail", ""),
            "signature_images": [img_path]
        }

    return {"has_signature": False, "signer_name": "", "confidence": "low",
            "detail": f"AI解析失败，原始回复：{raw[:100]}", "signature_images": [img_path]}


# ─────────────────────────────────────────────────────────
#  3. 知情同意书：只核查患者（受试者）签字
#     说明：知情同意书只要求受试者本人或法定代理人签字即可，
#           研究医生签字不作为必要核查项。
# ─────────────────────────────────────────────────────────

def verify_consent_signatures(pdf_path: str, tmp_dir: str,
                               expected_doctor: str = "") -> dict:
    """
    核查知情同意书患者签字。
    签字页固定在最后一页，直接整页高清渲染后交给VL判断。
    - 只核查受试者（或法定代理人）是否签字
    - 研究医生签字不作为核查项（但如识别到也一并记录）

    Returns:
        {
            "patient_signed": bool,
            "doctor_signed": bool,
            "both_signed": bool,        # 兼容旧字段，等于 patient_signed
            "doctor_name_found": str,
            "detail": str,
            "signature_images": [str]
        }
    """
    import fitz
    tmp = Path(tmp_dir)
    tmp.mkdir(parents=True, exist_ok=True)

    try:
        doc = fitz.open(pdf_path)
        total = len(doc)
        doc.close()
    except Exception as e:
        return {"patient_signed": False, "doctor_signed": False, "both_signed": False,
                "doctor_name_found": "", "detail": f"PDF打开失败: {e}", "signature_images": []}

    # 只渲染最后一页（签字页）
    img_path = _render_pdf_page_as_image(pdf_path, total, tmp_dir, dpi=250)
    if not img_path:
        return {"patient_signed": False, "doctor_signed": False, "both_signed": False,
                "doctor_name_found": "", "detail": "无法渲染签字页", "signature_images": []}

    prompt = (
        "这是一份【临床试验患者知情同意书】的签字页（最后一页）完整图片。\n"
        "这一页是专门用于患者和医生签字确认的页面。\n"
        "请仔细查看页面上的签字栏，判断：\n"
        "1. 受试者（患者本人或法定代理人）签名栏：是否有手写签名？（这是核心核查项）\n"
        "2. 研究医生签名栏：是否有手写签名？（参考项，不影响合规判断）\n"
        "3. 如能识别研究医生的签字姓名，请提供。\n"
        "手写签名特征：用笔亲手写下的人名笔迹，有个人书写风格，可能是草书或楷书。\n"
        "请注意区分：印章/盖章 ≠ 手写签名；打印文字 ≠ 手写签名；空白栏 = 未签字。\n"
        "请严格按以下JSON格式回复，不要输出其他内容：\n"
        '{"patient_signed": true或false, '
        '"doctor_signed": true或false, '
        '"doctor_name": "研究医生签字姓名，无法识别则为空串", '
        '"confidence": "high/medium/low", '
        '"detail": "一句话说明，指出患者签字是否存在及位置"}'
    )

    raw = _vl_ask(img_path, prompt)
    obj = None
    try:
        m = re.search(r'\{[^{}]+\}', raw, re.DOTALL)
        if m:
            obj = json.loads(m.group())
    except Exception:
        pass

    if obj:
        p = bool(obj.get("patient_signed"))
        return {
            "patient_signed": p,
            "doctor_signed": bool(obj.get("doctor_signed")),
            "both_signed": p,
            "doctor_name_found": obj.get("doctor_name", ""),
            "detail": obj.get("detail", ""),
            "signature_images": [img_path]
        }

    return {"patient_signed": False, "doctor_signed": False, "both_signed": False,
            "doctor_name_found": "", "detail": f"AI解析失败，原始回复：{raw[:100]}",
            "signature_images": [img_path]}


# ─────────────────────────────────────────────────────────
#  向后兼容：原 verify_signature_in_pdf 接口
# ─────────────────────────────────────────────────────────

def verify_signature_in_pdf(pdf_path: str, tmp_dir: str = None) -> dict:
    """兼容旧接口，调用协议签字核查"""
    tmp = tmp_dir or str(Path(pdf_path).parent / "_tmp_imgs")
    result = verify_agreement_signature(pdf_path, tmp)
    return {
        "has_signature": result["has_signature"],
        "method": "vision_ai",
        "detail": result["detail"],
        "images_checked": len(result.get("signature_images", []))
    }
