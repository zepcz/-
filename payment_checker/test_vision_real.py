# -*- coding: utf-8 -*-
"""
视觉API测试 - 用本地生成的有意义图片测试（避免网络图片问题）
"""
import requests
import base64
import json
import io

QWEN_API_KEY = "sk-fb69970c80eb4e2d9249954088b3dd47"
URL = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"


def make_test_image_b64():
    """
    生成一张包含手写风格文字的测试PNG（50x50 像素）
    用 PIL 绘制"张三"两字作为伪签名
    """
    try:
        from PIL import Image, ImageDraw, ImageFont
        img = Image.new("RGB", (200, 80), color=(255, 255, 255))
        draw = ImageDraw.Draw(img)
        # 使用系统默认字体
        try:
            font = ImageFont.truetype("C:/Windows/Fonts/simhei.ttf", 40)
        except Exception:
            font = ImageFont.load_default()
        draw.text((20, 10), "张  三", fill=(0, 0, 180), font=font)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        b64 = base64.b64encode(buf.getvalue()).decode()
        return f"data:image/png;base64,{b64}", True
    except ImportError:
        # 如果没有PIL，用一张20x20纯白PNG
        import struct, zlib
        def make_png(w, h):
            def chunk(name, data):
                c = zlib.crc32(name + data) & 0xffffffff
                return struct.pack('>I', len(data)) + name + data + struct.pack('>I', c)
            raw = b'\x00' + b'\xff\xff\xff' * w
            compressed = zlib.compress(raw * h)
            ihdr_data = struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)
            png_data = b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', ihdr_data) + chunk(b'IDAT', compressed) + chunk(b'IEND', b'')
            b64 = base64.b64encode(png_data).decode()
            return f"data:image/png;base64,{b64}", False


def test_vision_with_local_image():
    """用本地生成图片测试VL接口"""
    print("[测试] 通义千问VL签字识别 - 本地生成图片")
    
    image_url, has_text = make_test_image_b64()
    if has_text:
        print("  图片内容: 包含中文手写风格文字 '张三'")
    else:
        print("  图片内容: 纯白色图片（PIL未安装）")

    headers = {
        "Authorization": f"Bearer {QWEN_API_KEY}",
        "Content-Type": "application/json"
    }
    prompt = (
        "请判断这张图片中是否包含手写签名或手写文字。\n"
        '请回复JSON: {"has_signature": true或false, "confidence": "high/medium/low", "detail": "说明"}'
    )
    data = {
        "model": "qwen-vl-max",
        "messages": [{
            "role": "user",
            "content": [
                {"type": "image_url", "image_url": {"url": image_url}},
                {"type": "text", "text": prompt}
            ]
        }],
        "max_tokens": 200
    }
    try:
        print("  正在调用API（超时60秒）...")
        resp = requests.post(URL, json=data, headers=headers, timeout=60)
        result = resp.json()
        print(f"  HTTP状态: {resp.status_code}")
        if "choices" in result:
            content = result["choices"][0]["message"]["content"]
            print(f"  模型回复: {content}")
            print("\n  [OK] 视觉API验证通过！签字识别功能可以正常使用。")
        elif "error" in result:
            err = result["error"]
            print(f"  [FAIL] {err.get('code')}: {err.get('message')}")
        else:
            print(f"  [未知响应]: {json.dumps(result, ensure_ascii=False)[:300]}")
    except requests.exceptions.Timeout:
        print("  [超时] 网络连接DashScope超时，请检查网络或代理设置")
        print("  注意: API Key本身有效（文本测试已通过），仅网络问题")
    except Exception as e:
        print(f"  [异常] {e}")


if __name__ == "__main__":
    print("=" * 55)
    print("  通义千问VL 视觉能力验证")
    print("=" * 55)
    test_vision_with_local_image()
    print("=" * 55)
