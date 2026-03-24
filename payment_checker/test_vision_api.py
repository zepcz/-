# -*- coding: utf-8 -*-
"""
测试通义千问VL视觉API连通性
"""
import requests
import base64
import json
import sys

QWEN_API_KEY = "sk-fb69970c80eb4e2d9249954088b3dd47"
URL = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"

def test_text_only():
    """先测试纯文本，确认API Key有效"""
    print("[1] 测试API Key有效性（纯文本请求）...")
    headers = {
        "Authorization": f"Bearer {QWEN_API_KEY}",
        "Content-Type": "application/json"
    }
    data = {
        "model": "qwen-vl-max",
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": "请回复：OK"}
                ]
            }
        ],
        "max_tokens": 10
    }
    try:
        resp = requests.post(URL, json=data, headers=headers, timeout=20)
        result = resp.json()
        if "choices" in result:
            content = result["choices"][0]["message"]["content"]
            print(f"    API响应: {content}")
            print("    [OK] API Key 有效，qwen-vl-max 可访问！")
            return True
        elif "error" in result:
            err = result["error"]
            print(f"    [FAIL] API错误: {err.get('code')} - {err.get('message')}")
            return False
        else:
            print(f"    [FAIL] 未知响应: {json.dumps(result, ensure_ascii=False)[:200]}")
            return False
    except Exception as e:
        print(f"    [FAIL] 请求异常: {e}")
        return False


def test_vision_with_sample_image():
    """测试视觉能力：用一张小测试图"""
    print("\n[2] 测试视觉识别能力...")

    # 创建一张极简测试图（1x1 白色像素 PNG）
    # 纯base64编码，不需要文件
    # 这是一张小的白色PNG
    tiny_png_b64 = (
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8"
        "z8BQDwADhQGAWjR9awAAAABJRU5ErkJggg=="
    )
    image_url = f"data:image/png;base64,{tiny_png_b64}"

    headers = {
        "Authorization": f"Bearer {QWEN_API_KEY}",
        "Content-Type": "application/json"
    }
    data = {
        "model": "qwen-vl-max",
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": image_url}},
                    {"type": "text", "text": "这张图片是什么颜色？请简短回答。"}
                ]
            }
        ],
        "max_tokens": 50
    }
    try:
        resp = requests.post(URL, json=data, headers=headers, timeout=30)
        result = resp.json()
        if "choices" in result:
            content = result["choices"][0]["message"]["content"]
            print(f"    模型回答: {content}")
            print("    [OK] 视觉功能正常！签字识别可以使用。")
            return True
        elif "error" in result:
            err = result["error"]
            print(f"    [FAIL] 视觉API错误: {err.get('code')} - {err.get('message')}")
            return False
        else:
            print(f"    [FAIL] 未知响应: {json.dumps(result, ensure_ascii=False)[:200]}")
            return False
    except Exception as e:
        print(f"    [FAIL] 请求异常: {e}")
        return False


def check_available_models():
    """列出可用模型"""
    print("\n[3] 查询账户可用模型（可选）...")
    headers = {"Authorization": f"Bearer {QWEN_API_KEY}"}
    try:
        resp = requests.get(
            "https://dashscope.aliyuncs.com/compatible-mode/v1/models",
            headers=headers, timeout=10
        )
        if resp.status_code == 200:
            models = resp.json().get("data", [])
            vl_models = [m["id"] for m in models if "vl" in m.get("id", "").lower()]
            if vl_models:
                print(f"    可用视觉模型: {', '.join(vl_models)}")
            else:
                print(f"    获取到 {len(models)} 个模型（无VL过滤结果）")
        else:
            print(f"    状态码: {resp.status_code}（查询模型列表失败，不影响使用）")
    except Exception as e:
        print(f"    查询失败: {e}（不影响使用）")


if __name__ == "__main__":
    print("=" * 50)
    print("  通义千问VL API 连通性测试")
    print("=" * 50)

    ok1 = test_text_only()
    if ok1:
        ok2 = test_vision_with_sample_image()
    else:
        ok2 = False
        print("\n  API Key无效，请检查Key是否正确或已过期")

    check_available_models()

    print("\n" + "=" * 50)
    if ok1 and ok2:
        print("  结论: API 完全可用，签字识别功能已就绪！")
    elif ok1:
        print("  结论: 文本API可用，视觉功能有问题，请检查模型权限")
    else:
        print("  结论: API Key无效或网络不通，请检查")
    print("=" * 50)
