from __future__ import annotations

import base64
import binascii
import json
import os
import subprocess
from io import BytesIO
from pathlib import Path
from urllib.error import URLError
from urllib.request import Request, urlopen

from PIL import Image, ImageOps


class StudioError(ValueError):
    pass


def json_object(text):
    if not isinstance(text, str):
        raise StudioError("模型没有返回 JSON 文本")
    text = text.strip()
    if text.startswith("```") and text.endswith("```"):
        text = text.partition("\n")[2][:-3].strip()
    try:
        value = json.loads(text)
    except ValueError as error:
        raise StudioError("需要一个有效的 JSON 对象") from error
    if not isinstance(value, dict):
        raise StudioError("顶层必须是 JSON 对象")
    return value


def load_object(path):
    return json_object(Path(path).read_text(encoding="utf-8-sig"))


def json_text(value):
    return json.dumps(value, ensure_ascii=False, indent=2)


def image_bytes(source, *, preview=False):
    try:
        with Image.open(source) as image:
            image = ImageOps.exif_transpose(image)
            if preview:
                image.thumbnail((1600, 1600))
            buffer = BytesIO()
            transparent = "transparency" in image.info or any(band.upper() == "A" for band in image.getbands())
            image.convert("RGBA" if transparent else "RGB").save(buffer, "PNG")
            return buffer.getvalue(), image.size
    except (OSError, Image.DecompressionBombError) as error:
        raise StudioError(f"无法读取图片{f' {source}' if isinstance(source, Path) else ''}") from error


def image_message(path):
    data, _ = image_bytes(path, preview=True)
    encoded = base64.b64encode(data).decode("ascii")
    return {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{encoded}"}}


class CompatibleAPI:
    def __init__(self, base_url, api_key):
        if not base_url.startswith(("https://", "http://")):
            raise StudioError("模型 API 地址必须以 https:// 或 http:// 开头")
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key

    def _post(self, route, data):
        headers = {"Content-Type": "application/json"}
        if self.api_key:
            headers["Authorization"] = f"Bearer {self.api_key}"
        request = Request(self.base_url + route, json.dumps(data).encode(), headers, method="POST")
        try:
            with urlopen(request, timeout=180) as response:
                return json.load(response)
        except (URLError, TimeoutError) as error:
            code = getattr(error, "code", None)
            reason = f"HTTP {code}" if code else "连接失败或超时"
            raise StudioError(f"模型接口 {route} 请求失败（{reason}）") from error
        except ValueError as error:
            raise StudioError(f"模型接口 {route} 返回了无效的 JSON") from error

    def chat(self, model, messages):
        result = self._post("/chat/completions", {"model": model, "messages": messages})
        try:
            message = result["choices"][0]["message"]
            return message["content"]
        except (KeyError, IndexError, TypeError) as error:
            raise StudioError("Chat Completions 响应缺少 choices[0].message.content") from error

    def image(self, model, prompt, ratio):
        size = "1536x1024" if ratio > 1.2 else "1024x1536" if ratio < 0.83 else "1024x1024"
        result = self._post("/images/generations", {"model": model, "prompt": prompt, "size": size})
        try:
            entry = result["data"][0]
            if entry.get("b64_json"):
                data = base64.b64decode(entry["b64_json"], validate=True)
            else:
                url = entry["url"]
                if not url.startswith(("https://", "http://")):
                    raise ValueError("invalid image URL")
                with urlopen(url, timeout=60) as response:
                    data = response.read()
        except (KeyError, IndexError, TypeError, AttributeError, binascii.Error, URLError, ValueError, TimeoutError) as error:
            raise StudioError("图像接口未返回可读取的 b64_json 或 HTTP(S) 图片") from error
        return image_bytes(BytesIO(data))[0]


def command_writer(argv_json):
    try:
        argv = json.loads(argv_json)
    except ValueError as error:
        raise StudioError("--writer-command 需要 JSON 参数数组") from error
    if not isinstance(argv, list) or not argv or not all(isinstance(arg, str) for arg in argv) or not argv[0]:
        raise StudioError("--writer-command 需要非空的 JSON 字符串数组")

    def write(messages):
        try:
            result = subprocess.run(argv, input=json_text({"messages": messages}), capture_output=True,
                                    encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"},
                                    timeout=180, check=False)
        except (OSError, TimeoutError, subprocess.TimeoutExpired, UnicodeError) as error:
            raise StudioError("无法以 UTF-8 运行文案适配器或适配器执行超时") from error
        if result.returncode:
            raise StudioError(f"文案适配器退出码为 {result.returncode}")
        return result.stdout

    return write
