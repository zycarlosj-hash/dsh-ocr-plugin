#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
mimo_ocr.py —— 用小米 MiMo-V2.5 视觉模型做批量文字识别（OCR）

一个独立的 Python 脚本，把图片、扫描件 PDF、含图 Word 文档里的文字提取出来：
图片交给 MiMo-V2.5 多模态模型识别；文档里的"真文字"（PDF 文字层、docx 正文）直接读出，不浪费 OCR。

用法示例：
  python mimo_ocr.py 图.png
  python mimo_ocr.py 扫描件.pdf --output 结果.md --parallel 4
  python mimo_ocr.py 文档.docx --output 结果.md
  python mimo_ocr.py 图.png --proofread   # 两遍识别（初稿+校对，约 2 倍 token）
  python mimo_ocr.py 图.jpg --json-schema # 结构化输出

特性：
  - 图片绝不压缩：PDF 抽嵌入原图（原尺寸），避免降采样丢小字
  - 先查文本层：有文字层的 PDF 直接抽文字，零 OCR 零误差
  - 默认关思考（thinking=disabled），省 token
  - 多页并发、每页独立容错
  - key 自动读：--api-key → 环境变量 XIAOMI_API_KEY → ~/.dsh/.credentials.yaml（可选兜底）

依赖：Python 3（标准库）；PDF 输入需 PyMuPDF（pip install pymupdf）。
"""

import argparse
import base64
import json
import os
import re
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    import urllib.request
    import urllib.error
except ImportError:  # pragma: no cover
    urllib = None

DEFAULT_BASE_URL = "https://api.xiaomimimo.com/v1"
DEFAULT_MODEL = "mimo-v2.5"
DEFAULT_PROMPT = (
    "逐字提取图中所有文字、数字和表格数据，表格按原行列结构逐行列出，"
    "保留原文段落层级。只输出提取到的正文内容本身，不要任何解释性前言或结语。"
)


def build_proofread_prompt(draft):
    """第二遍校对 prompt：对照原图 + 初稿，逐字重校（开思考）。"""
    return (
        "你是文档校对专家。下面是初步识别的文本，请对照图片逐字校对："
        "1) 修正错字/漏字；2) 表格用 markdown 表格还原、对齐行列；"
        "3) 核对数字及递推关系；4) 看不清或不确定处标注[存疑]。"
        "只输出校对后的完整原文，不要解释。\n\n--- 初稿 ---\n" + draft
    )

# 结构化输出的固定 schema（--json-schema 用）
JSON_SCHEMA = {
    "type": "json_schema",
    "json_schema": {
        "name": "ocr_result",
        "strict": True,
        "schema": {
            "type": "object",
            "properties": {
                "summary": {"type": "string"},
                "uncertainty": {"type": "string"},
            },
            "required": ["summary", "uncertainty"],
            "additionalProperties": False,
        },
    },
}


# --------------------------------------------------------------------------- #
# 凭据读取
# --------------------------------------------------------------------------- #
def load_api_key(path="~/.dsh/.credentials.yaml", key_name="XIAOMI_API_KEY"):
    """从 ~/.dsh/.credentials.yaml 读 key（简单 `KEY: value` 逐行解析）。失败返回 None。"""
    p = os.path.expanduser(path)
    if not os.path.exists(p):
        return None
    try:
        with open(p, "r", encoding="utf-8") as f:
            for line in f:
                m = re.match(rf"^\s*{re.escape(key_name)}\s*:\s*(.+?)\s*$", line)
                if m:
                    return m.group(1)
    except Exception:
        return None
    return None


# --------------------------------------------------------------------------- #
# 图片源解析
# --------------------------------------------------------------------------- #
def sniff_bytes(data):
    """按字节文件头判断真实 MIME。"""
    head = data[:12]
    if head[:8] == b"\x89PNG\r\n\x1a\n":
        return "image/png"
    if head[:2] == b"\xff\xd8":
        return "image/jpeg"
    if head[:6] in (b"GIF87a", b"GIF89a"):
        return "image/gif"
    if head[:2] == b"BM":
        return "image/bmp"
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "image/webp"
    return None


def sniff_mime(path):
    """按文件头判断真实 MIME，不信任扩展名。"""
    try:
        with open(path, "rb") as f:
            return sniff_bytes(f.read(12))
    except OSError:
        return None


def image_to_data_uri(path):
    mime = sniff_mime(path)
    if not mime:
        raise ValueError(f"不支持的图片格式：{path}")
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode()
    return f"data:{mime};base64,{b64}"


# --------------------------------------------------------------------------- #
# PDF 原图抽取
# --------------------------------------------------------------------------- #
def pdf_pages_to_items(pdf_path, render_dpi=250):
    """返回 (text_blocks, image_items)。
    有文本层的页直接抽文字（零 OCR、零误差）；纯扫描页抽嵌入原图（原尺寸），
    无嵌入栅格图的页面回退到 render_dpi 渲染。
    """
    try:
        import pymupdf as fitz  # PyMuPDF 新版入口，无 deprecation 警告
    except ImportError:
        import fitz  # 旧版 fallback

    doc = fitz.open(pdf_path)
    text_blocks = []
    image_items = []
    try:
        for i, page in enumerate(doc):
            txt = (page.get_text("text") or "").strip()
            if txt:
                text_blocks.append((f"第{i + 1}页 文字层", txt))
                continue
            imgs = page.get_images(full=True)
            if imgs:
                d = doc.extract_image(imgs[0][0])
                ext = (d.get("ext") or "jpg").lower()
                mime = {
                    "jpeg": "image/jpeg", "jpg": "image/jpeg", "png": "image/png",
                    "bmp": "image/bmp", "gif": "image/gif", "webp": "image/webp",
                }.get(ext, "image/jpeg")
                b64 = base64.b64encode(d["image"]).decode()
                image_items.append((f"第{i + 1}页", f"data:{mime};base64,{b64}"))
            else:
                zoom = render_dpi / 72.0
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
                b64 = base64.b64encode(pix.tobytes("png")).decode()
                image_items.append((f"第{i + 1}页", "data:image/png;base64," + b64))
    finally:
        doc.close()
    return text_blocks, image_items


def docx_extract(docx_path):
    """解析 docx：返回 (text, [(图片名, data_uri), ...])。
    文字直接读 word/document.xml 的 <w:t>（真文字，无需 OCR）；在原图位置插入占位符
    【图片N：识别内容见文末「图片N」】；images 按文档出现顺序返回，序号与占位符一致。
    """
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"

    with zipfile.ZipFile(docx_path) as z:
        # rId -> media 目标（只取图片类关系）
        rid_to_target = {}
        try:
            rel_root = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rel_root:
                if rel.tag == REL + "Relationship" and "image" in rel.get("Type", ""):
                    rid_to_target[rel.get("Id")] = rel.get("Target")
        except KeyError:
            pass

        root = ET.fromstring(z.read("word/document.xml"))

        counter = 0
        seen_rids = []  # 按文档顺序的 (rid, media文件名)
        paras = []
        for p in root.iter(W + "p"):
            parts = []
            for el in p.iter():
                if el.tag == W + "t":
                    if el.text:
                        parts.append(el.text)
                elif el.tag == A + "blip":
                    rid = el.get(R + "embed")
                    if rid and rid in rid_to_target:
                        counter += 1
                        parts.append(f"【图片{counter}：识别内容见文末「图片{counter}」】")
                        seen_rids.append((rid, os.path.basename(rid_to_target[rid])))
            paras.append("".join(parts))
        text = "\n".join(paras)

        # 按文档出现顺序读图片字节
        images = []
        for _rid, filename in seen_rids:
            data = z.read("word/media/" + filename)
            mime = sniff_bytes(data) or "image/png"
            b64 = base64.b64encode(data).decode()
            images.append((filename, f"data:{mime};base64,{b64}"))
    return text, images


def collect_inputs(inputs, render_dpi):
    """把命令行输入展开成 (items, text_blocks)，跳过无法处理的项。
    items = [(label, data_uri), ...]（图片/扫描页/docx 图片，走 OCR）
    text_blocks = [(label, text), ...]（PDF 文字层 / docx 文字，无需 OCR）
    """
    items = []
    text_blocks = []
    for src in inputs:
        if not os.path.exists(src):
            print(f"[warn] 文件不存在，跳过：{src}", file=sys.stderr)
            continue
        lower = src.lower()
        if lower.endswith(".pdf"):
            try:
                ptxt, pimgs = pdf_pages_to_items(src, render_dpi=render_dpi)
                for label, text in ptxt:
                    text_blocks.append((f"{os.path.basename(src)} {label}", text))
                for label, uri in pimgs:
                    items.append((f"{os.path.basename(src)} {label}", uri))
            except Exception as e:
                print(f"[error] PDF 处理失败 {src}: {e}", file=sys.stderr)
        elif lower.endswith(".docx"):
            try:
                text, images = docx_extract(src)
                text_blocks.append((f"{os.path.basename(src)} 文字内容", text))
                for i, (_imgname, uri) in enumerate(images, 1):
                    items.append((f"图片{i}", uri))
            except Exception as e:
                print(f"[error] DOCX 处理失败 {src}: {e}", file=sys.stderr)
        else:
            try:
                uri = image_to_data_uri(src)
                items.append((os.path.basename(src), uri))
            except Exception as e:
                print(f"[error] 图片处理失败 {src}: {e}", file=sys.stderr)
    return items, text_blocks


# --------------------------------------------------------------------------- #
# API 调用
# --------------------------------------------------------------------------- #
def call_mimo(api_key, base_url, model, data_uri, prompt, thinking_off,
              auth, max_tokens, json_schema, timeout):
    body = {
        "model": model,
        "messages": [{
            "role": "user",
            "content": [
                {"type": "image_url", "image_url": {"url": data_uri}},
                {"type": "text", "text": prompt},
            ],
        }],
        "stream": False,
    }
    if thinking_off:
        body["thinking"] = {"type": "disabled"}
    if max_tokens:
        body["max_completion_tokens"] = max_tokens
    if json_schema:
        body["response_format"] = JSON_SCHEMA

    headers = {"Content-Type": "application/json"}
    if auth == "bearer":
        headers["Authorization"] = f"Bearer {api_key}"
    else:
        headers["api-key"] = api_key

    url = base_url.rstrip("/") + "/chat/completions"
    req = urllib.request.Request(
        url, data=json.dumps(body).encode("utf-8"), headers=headers, method="POST"
    )
    resp = urllib.request.urlopen(req, timeout=timeout)
    return json.loads(resp.read().decode("utf-8"))


def ocr_one(api_key, base_url, model, label, data_uri, prompt, thinking_off,
            auth, max_tokens, json_schema, timeout, proofread=False):
    t0 = time.time()
    try:
        usage_sum = {}
        if proofread:
            # 第一遍：初稿，关思考（快、只转录）；第二遍：校对，开思考对照原图重校
            draft_data = call_mimo(api_key, base_url, model, data_uri, prompt,
                                   True, auth, max_tokens, False, timeout)
            draft = draft_data["choices"][0]["message"].get("content") or ""
            data = call_mimo(api_key, base_url, model, data_uri,
                             build_proofread_prompt(draft),
                             False, auth, max_tokens, False, timeout)
            for d in (draft_data, data):
                u = d.get("usage") or {}
                usage_sum["total_tokens"] = usage_sum.get("total_tokens", 0) + (u.get("total_tokens") or 0)
                usage_sum["image_tokens"] = usage_sum.get("image_tokens", 0) + ((u.get("prompt_tokens_details") or {}).get("image_tokens") or 0)
                usage_sum["reasoning_tokens"] = usage_sum.get("reasoning_tokens", 0) + ((u.get("completion_tokens_details") or {}).get("reasoning_tokens") or 0)
        else:
            data = call_mimo(api_key, base_url, model, data_uri, prompt,
                             thinking_off, auth, max_tokens, json_schema, timeout)
            u = data.get("usage") or {}
            usage_sum = {
                "total_tokens": u.get("total_tokens"),
                "image_tokens": (u.get("prompt_tokens_details") or {}).get("image_tokens"),
                "reasoning_tokens": (u.get("completion_tokens_details") or {}).get("reasoning_tokens"),
            }
        content = data["choices"][0]["message"].get("content") or ""
        return {
            "label": label, "ok": True, "content": content,
            "elapsed": round(time.time() - t0, 1),
            "total_tokens": usage_sum.get("total_tokens"),
            "image_tokens": usage_sum.get("image_tokens"),
            "reasoning_tokens": usage_sum.get("reasoning_tokens"),
        }
    except urllib.error.HTTPError as e:
        return {"label": label, "ok": False,
                "error": f"HTTP {e.code}: {e.read().decode('utf-8')[:300]}",
                "elapsed": round(time.time() - t0, 1)}
    except Exception as e:
        return {"label": label, "ok": False, "error": str(e),
                "elapsed": round(time.time() - t0, 1)}


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(description="MiMo-V2.5 批量识图（裸 HTTP）")
    ap.add_argument("inputs", nargs="+", help="图片文件或 PDF 路径，可多个")
    ap.add_argument("--model", default=DEFAULT_MODEL)
    ap.add_argument("--prompt", default=DEFAULT_PROMPT)
    ap.add_argument("--thinking", choices=["on", "off"], default="off",
                    help="思考开关，默认 off（识图不需要推理，省 token）")
    ap.add_argument("--auth", choices=["api-key", "bearer"], default="api-key")
    ap.add_argument("--api-key", default=None, help="默认读 XIAOMI_API_KEY / ~/.dsh/.credentials.yaml")
    ap.add_argument("--base-url", default=DEFAULT_BASE_URL)
    ap.add_argument("--parallel", type=int, default=4, help="并发页数")
    ap.add_argument("--dpi", type=int, default=250, help="PDF 无嵌入图时的回退渲染 DPI")
    ap.add_argument("--max-tokens", type=int, default=None)
    ap.add_argument("--timeout", type=int, default=300)
    ap.add_argument("--output", default=None, help="结果写入文件（markdown），不写则输出到 stdout")
    ap.add_argument("--json-schema", action="store_true", help="结构化输出 summary+uncertainty")
    ap.add_argument("--proofread", action="store_true", help="两遍识别：初稿(关思考) + 校对(开思考对照原图重校)")
    args = ap.parse_args(argv)

    api_key = args.api_key or os.environ.get("XIAOMI_API_KEY") or load_api_key()
    if not api_key:
        print("错误：未找到 API key（--api-key / 环境变量 XIAOMI_API_KEY / ~/.dsh/.credentials.yaml）",
              file=sys.stderr)
        return 2

    items, text_blocks = collect_inputs(args.inputs, args.dpi)
    if not items and not text_blocks:
        print("错误：没有可处理的输入", file=sys.stderr)
        return 2

    thinking_off = args.thinking == "off"
    results = [None] * len(items)
    with ThreadPoolExecutor(max_workers=args.parallel) as ex:
        futs = {
            ex.submit(ocr_one, api_key, args.base_url, args.model,
                      label, uri, args.prompt, thinking_off, args.auth,
                      args.max_tokens, args.json_schema, args.timeout,
                      args.proofread): idx
            for idx, (label, uri) in enumerate(items)
        }
        for fut in as_completed(futs):
            idx = futs[fut]
            try:
                results[idx] = fut.result()
            except Exception as e:  # 线程异常兜底
                results[idx] = {"label": items[idx][0], "ok": False, "error": str(e)}

    # 组装输出（文字层在前，OCR 结果在后）
    out_lines = []
    for label, text in text_blocks:
        out_lines.append(f"## {label}\n\n{text.strip()}\n")
    ok_count = fail_count = 0
    for r in results:
        if r is None:
            continue
        if r["ok"]:
            ok_count += 1
            out_lines.append(f"## {r['label']}\n\n{r['content'].strip()}\n")
        else:
            fail_count += 1
            out_lines.append(f"## {r['label']}（失败）\n\n{r['error']}\n")

    body = "\n".join(out_lines)
    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(body)
        print(f"[info] 已写入 {args.output}（成功 {ok_count} / 失败 {fail_count}）", file=sys.stderr)
    else:
        sys.stdout.write(body)

    # 统计到 stderr，不污染 stdout
    tot = sum(r["total_tokens"] or 0 for r in results if r and r["ok"])
    img = sum(r["image_tokens"] or 0 for r in results if r and r["ok"])
    rea = sum(r["reasoning_tokens"] or 0 for r in results if r and r["ok"])
    wall = max((r["elapsed"] or 0 for r in results if r), default=0)
    print(f"[stats] 成功 {ok_count} 失败 {fail_count} | total_tokens={tot} "
          f"image_tokens={img} reasoning_tokens={rea} | 最长单页 {wall}s", file=sys.stderr)
    return 0 if fail_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
