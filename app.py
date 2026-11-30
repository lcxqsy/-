# -*- coding: utf-8 -*-
"""期末复习助手 —— Flask 后端（无 Streamlit）。

功能：上传 PPT / PDF / 图片课件，调用大模型生成复习总结、练习题、记忆卡片。
前端在 templates/index.html；核心解析/生成逻辑与旧的 script6.py 完全一致。
"""

import base64
import json
import os
import re
import threading
import uuid
from io import BytesIO

import markdown as md_lib
import requests
from docx import Document
from flask import Flask, Response, jsonify, render_template, request
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

app = Flask(__name__)

# ==================== 常量与提示词 ====================

CHUNK_SIZE = 6000  # 单次请求最多送出的字符数
IMG_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

SYSTEM_PROMPT = (
    "你是一名资深大学课程助教，擅长把授课课件整理成期末复习资料。"
    "输出使用中文，内容准确、结构清晰，只依据用户提供的课件原文，不编造内容。"
)

CHUNK_PROMPT = """下面是一份课程课件的部分内容（按页面顺序）。请从中提取知识点，\
输出 Markdown 格式的复习提纲，要求：

1. 用小标题按主题/章节归类；
2. 每个知识点写明「定义 / 核心要点」；
3. 标出你认为的「重点」和「易考点」；
4. 保留重要的公式、术语、定义原文，不要改动含义。

课件内容：
{text}
"""

MERGE_PROMPT = """下面是一份课程课件各部分的复习提纲（可能有重复）。请把它们合并整理成\
一份完整的期末复习总结，输出 Markdown，要求：

1. 按主题/章节分类，结构清晰；
2. 去重、合并相近内容；
3. 每个知识点保留「核心要点」，并标注「重点 / 易考点」；
4. 最后加一节「复习建议与可能的考察方向」。

各部分提纲：
{chunks}
"""

QUIZ_PROMPT = """请根据下面这份复习总结，出 {n} 道单项选择题，考察核心知识点。\
输出严格按 JSON 数组格式（不要任何多余文字、不要 Markdown 代码块），每项字段如下：
[
  {{"question": "题干", "options": ["选项A", "选项B", "选项C", "选项D"], "answer": 0, "explanation": "解析"}}
]

复习总结：
{summary}
"""

CARDS_PROMPT = """请根据下面这份复习总结，生成 {n} 张记忆卡片（问答式：正面是问题或知识点，\
背面是答案或要点），覆盖最核心、最易考的内容。输出严格按 JSON 数组格式（不要任何多余文字），\
每项字段如下：
[
  {{"front": "卡片正面：问题或知识点", "back": "卡片背面：答案或要点"}}
]

复习总结：
{summary}
"""

OCR_PROMPT = (
    "请完整转写图片中的全部文字（包括手写、公式、表格），按阅读顺序原样输出文字，"
    "不要总结、不要解释、不要改写。"
)


# ==================== 1. PPT 文字提取 ====================

def _extract_text_from_shape(shape, lines):
    """递归提取一个 shape 里的所有文字（含文本框、表格、组合图形）。"""
    if shape.has_text_frame:
        for para in shape.text_frame.paragraphs:
            text = "".join(run.text for run in para.runs).strip()
            if text:
                lines.append(text)

    if shape.has_table:
        for row in shape.table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            line = " | ".join(c for c in cells if c)
            if line:
                lines.append(line)

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for sub in shape.shapes:
            _extract_text_from_shape(sub, lines)


def extract_slides_text(path):
    """解析 PPT，返回 [(页码, 整页文字), ...]。仅支持 .pptx。"""
    prs = Presentation(path)
    results = []
    for idx, slide in enumerate(prs.slides, start=1):
        lines = []
        for shape in slide.shapes:
            _extract_text_from_shape(shape, lines)

        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                lines.append(f"【备注】{notes}")

        text = "\n".join(lines).strip()
        if text:
            results.append((idx, text))
    return results


# ==================== 2. 大模型调用 ====================

def _chat(base_url, api_key, model, system, user, timeout=300):
    """调用 OpenAI 格式的 chat/completions 接口。"""
    url = base_url.rstrip("/") + "/chat/completions"
    headers = {"Authorization": f"Bearer {api_key}"}
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
        "temperature": 0.3,
    }
    resp = requests.post(url, headers=headers, json=payload, timeout=timeout)
    resp.raise_for_status()
    data = resp.json()
    return data["choices"][0]["message"]["content"]


def _chat_vision(base_url, api_key, model, prompt, img_b64, timeout=300):
    """调用 OpenAI 兼容的多模态接口，让视觉模型「看图」回答。"""
    url = base_url.rstrip("/") + "/chat/completions"
    headers = {"Authorization": f"Bearer {api_key}"}
    payload = {
        "model": model,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url",
                     "image_url": {"url": f"data:image/png;base64,{img_b64}"}},
                ],
            }
        ],
        "temperature": 0.3,
    }
    resp = requests.post(url, headers=headers, json=payload, timeout=timeout)
    resp.raise_for_status()
    data = resp.json()
    return data["choices"][0]["message"]["content"]


def _vision_ocr(base_url, api_key, model, img_bytes, timeout=300):
    """视觉大模型识别：把图片 base64 后交给多模态模型转写文字。"""
    img_b64 = base64.b64encode(img_bytes).decode("ascii")
    return _chat_vision(base_url, api_key, model, OCR_PROMPT, img_b64, timeout)


def image_to_text(img_bytes, base_url, api_key, model):
    """把一张图片识别成文字（视觉大模型）。"""
    if not api_key:
        raise RuntimeError("视觉识别需要 API Key：请在左侧填写视觉模型配置。")
    return _vision_ocr(base_url, api_key, model, img_bytes)


def extract_pdf_text(file_bytes, base_url, api_key, model, min_chars=20):
    """解析 PDF，返回 [(页码, 文字), ...]。扫描版页面转图片交给视觉模型。"""
    try:
        import fitz  # PyMuPDF
    except ImportError:
        raise RuntimeError("未安装 PyMuPDF。")

    doc = fitz.open(stream=file_bytes, filetype="pdf")
    results = []
    for idx, page in enumerate(doc, start=1):
        text = page.get_text().strip()
        if len(text) >= min_chars:
            results.append((idx, text))
        else:
            pix = page.get_pixmap(dpi=200)
            ocr_text = image_to_text(
                pix.tobytes("png"), base_url, api_key, model
            ).strip()
            if ocr_text:
                results.append((idx, ocr_text))
    doc.close()
    return results


def _chunk_slides(slides, size=CHUNK_SIZE):
    """把多页课件按字符数分块，避免超过上下文长度。"""
    chunks, cur, cur_len = [], [], 0
    for idx, text in slides:
        block = f"\n\n【第 {idx} 页】\n{text}"
        if cur and cur_len + len(block) > size:
            chunks.append("\n".join(cur))
            cur, cur_len = [], 0
        cur.append(block)
        cur_len += len(block)
    if cur:
        chunks.append("\n".join(cur))
    return chunks


def summarize(base_url, api_key, model, slides, progress_cb=None):
    """分块提取知识点，再合并成完整复习总结。

    progress_cb(i, total, msg)：每提取一块前回调（i 从 1 开始）；合并阶段 i == total。
    """
    chunks = _chunk_slides(slides)
    total = len(chunks)

    summaries = []
    for i, chunk in enumerate(chunks, start=1):
        if progress_cb:
            progress_cb(i, total, f"正在提取第 {i}/{total} 部分…")
        summaries.append(
            _chat(base_url, api_key, model, SYSTEM_PROMPT,
                  CHUNK_PROMPT.format(text=chunk))
        )

    if len(summaries) == 1:
        return summaries[0]

    if progress_cb:
        progress_cb(total, total, "正在合并整理成完整复习总结…")
    merged = "\n\n---\n\n".join(summaries)
    return _chat(base_url, api_key, model, SYSTEM_PROMPT,
                 MERGE_PROMPT.format(chunks=merged))


# ==================== 3. 出题 / 卡片 / 导出 ====================

def _parse_json(text):
    """从 LLM 输出里稳健提取 JSON。"""
    if not text:
        return None
    s = text.strip()
    s = re.sub(r"^```(?:json)?\s*", "", s)
    s = re.sub(r"\s*```$", "", s)
    try:
        return json.loads(s)
    except Exception:
        pass

    start = min((i for i in (s.find("["), s.find("{")) if i != -1), default=-1)
    if start == -1:
        return None
    try:
        return json.JSONDecoder().raw_decode(s[start:])[0]
    except Exception:
        return None


def _answer_index(q):
    """把 answer 统一成选项下标（兼容 int / "0" / "A"）。"""
    ans = q.get("answer")
    opts = q.get("options", [])
    if not isinstance(opts, list) or not opts:
        return None
    if isinstance(ans, int) and 0 <= ans < len(opts):
        return ans
    if isinstance(ans, str):
        a = ans.strip()
        if a.isdigit():
            i = int(a)
            if 0 <= i < len(opts):
                return i
        up = a.upper()
        if len(up) == 1 and "A" <= up <= "Z":
            i = ord(up) - ord("A")
            if 0 <= i < len(opts):
                return i
    return None


def generate_quiz(base_url, api_key, model, summary, n=10, progress_cb=None):
    """根据复习总结生成 n 道选择题。"""
    if progress_cb:
        progress_cb("正在根据知识点出题…")
    raw = _chat(base_url, api_key, model, SYSTEM_PROMPT,
                QUIZ_PROMPT.format(n=n, summary=summary))
    quiz = _parse_json(raw)
    if isinstance(quiz, dict):
        for key in ("questions", "quiz", "items", "data"):
            if isinstance(quiz.get(key), list):
                quiz = quiz[key]
                break
    if not isinstance(quiz, list) or not quiz:
        raise ValueError("出题结果解析失败，请重试。")
    return quiz


def generate_cards(base_url, api_key, model, summary, n=20, progress_cb=None):
    """根据复习总结生成 n 张记忆卡片。"""
    if progress_cb:
        progress_cb("正在生成记忆卡片…")
    raw = _chat(base_url, api_key, model, SYSTEM_PROMPT,
                CARDS_PROMPT.format(n=n, summary=summary))
    cards = _parse_json(raw)
    if isinstance(cards, dict):
        for key in ("cards", "items", "data"):
            if isinstance(cards.get(key), list):
                cards = cards[key]
                break
    if not isinstance(cards, list) or not cards:
        raise ValueError("卡片生成结果解析失败，请重试。")
    return cards


def to_docx(text):
    """把 Markdown 文本简单转成 Word 文档。"""
    doc = Document()
    for raw in text.splitlines():
        line = raw.rstrip()
        if not line.strip():
            continue
        if line.startswith("#"):
            level = len(line) - len(line.lstrip("#"))
            doc.add_heading(line.lstrip("#").strip(), level=min(level, 4))
        elif line.lstrip().startswith(("- ", "* ")):
            doc.add_paragraph(line.strip()[2:], style="List Bullet")
        else:
            doc.add_paragraph(line)
    return doc


def build_anki_package(cards, deck_name="期末复习卡片"):
    """把卡片打包成 Anki 的 .apkg 文件，返回二进制内容。"""
    import genanki
    import random

    model = genanki.Model(
        random.randrange(1 << 30, 1 << 31),
        "期末复习卡片模型",
        fields=[{"name": "正面"}, {"name": "背面"}],
        templates=[{
            "name": "基础卡片",
            "qfmt": "{{正面}}",
            "afmt": "{{FrontSide}}<hr id=answer>{{背面}}",
        }],
    )
    deck = genanki.Deck(random.randrange(1 << 30, 1 << 31), deck_name)
    for card in cards:
        front = card.get("front", "")
        back = card.get("back", "")
        if front or back:
            deck.add_note(genanki.Note(model=model, fields=[front, back]))

    buf = BytesIO()
    genanki.Package(deck).write_to_file(buf)
    return buf.getvalue()


# ==================== 4. 任务系统（后台线程 + 轮询） ====================

JOBS = {}
JOBS_LOCK = threading.Lock()

DOWNLOAD_META = {
    "md": ("期末复习总结.md", "text/markdown"),
    "docx": ("期末复习总结.docx",
             "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
    "apkg": ("期末复习卡片.apkg", "application/octet-stream"),
}


def _new_job():
    job_id = uuid.uuid4().hex
    with JOBS_LOCK:
        JOBS[job_id] = {
            "status": "running",
            "progress": 0.0,
            "message": "准备中…",
            "error": None,
            "result": None,
            "files": {},
        }
    return job_id


def _update(job_id, **kw):
    with JOBS_LOCK:
        JOBS[job_id].update(kw)


def _resolve_config(c):
    """服务器环境变量优先，其次用前端传来的值。"""
    c = c or {}
    base_url = c.get("base_url") or os.getenv("LLM_BASE_URL", "https://api.deepseek.com")
    model = c.get("model") or os.getenv("LLM_MODEL", "deepseek-chat")
    api_key = os.getenv("LLM_API_KEY") or c.get("api_key", "")
    v_base_url = c.get("v_base_url") or os.getenv("VISION_BASE_URL") or base_url
    v_model = c.get("v_model") or os.getenv("VISION_MODEL", "qwen3-vl-plus")
    v_api_key = os.getenv("VISION_API_KEY") or c.get("v_api_key", "")
    return {
        "base_url": base_url, "api_key": api_key, "model": model,
        "v_base_url": v_base_url, "v_api_key": v_api_key, "v_model": v_model,
    }


def _job_summary(job_id, files_data, cfg):
    try:
        all_slides = []
        offset = 0
        for name, data in files_data:
            ext = os.path.splitext(name.lower())[1]
            _update(job_id, message=f"正在解析 {name}…")
            if ext == ".pptx":
                slides = extract_slides_text(BytesIO(data))
            elif ext == ".pdf":
                slides = extract_pdf_text(
                    data, cfg["v_base_url"], cfg["v_api_key"], cfg["v_model"]
                )
            elif ext in IMG_EXTS:
                text = image_to_text(
                    data, cfg["v_base_url"], cfg["v_api_key"], cfg["v_model"]
                )
                slides = [(1, text)] if text.strip() else []
            else:
                continue
            slides = [(i + offset, t) for i, t in slides]
            all_slides.extend(slides)
            offset += len(slides)

        if not all_slides:
            raise ValueError("没有从上传文件中解析出任何文字。")

        def cb(i, total, msg):
            _update(job_id, progress=round(i / total, 4), message=msg)

        summary = summarize(
            cfg["base_url"], cfg["api_key"], cfg["model"], all_slides, progress_cb=cb
        )

        docx_buf = BytesIO()
        to_docx(summary).save(docx_buf)

        _update(
            job_id, status="done", progress=1.0, message="完成",
            result={"summary": summary, "summary_html": md_lib.markdown(summary, extensions=["tables"])},
            files={"md": summary.encode("utf-8"), "docx": docx_buf.getvalue()},
        )
    except Exception as e:
        _update(job_id, status="error", error=str(e))


def _job_quiz(job_id, summary, cfg):
    try:
        _update(job_id, progress=0.2, message="正在根据知识点出题…")
        quiz = generate_quiz(
            cfg["base_url"], cfg["api_key"], cfg["model"], summary, n=10,
            progress_cb=lambda msg: _update(job_id, message=msg),
        )
        _update(job_id, status="done", progress=1.0, message="完成", result={"quiz": quiz})
    except Exception as e:
        _update(job_id, status="error", error=str(e))


def _job_cards(job_id, summary, cfg):
    try:
        _update(job_id, progress=0.2, message="正在制作记忆卡片…")
        cards = generate_cards(
            cfg["base_url"], cfg["api_key"], cfg["model"], summary, n=20,
            progress_cb=lambda msg: _update(job_id, message=msg),
        )
        apkg = build_anki_package(cards)
        _update(
            job_id, status="done", progress=1.0, message="完成",
            result={"cards": cards}, files={"apkg": apkg},
        )
    except Exception as e:
        _update(job_id, status="error", error=str(e))


# ==================== 5. 路由 ====================

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/config")
def api_config():
    """告诉前端：服务器是否已配好 Key，以及默认配置。"""
    return jsonify({
        "has_llm_key": bool(os.getenv("LLM_API_KEY")),
        "has_vision_key": bool(os.getenv("VISION_API_KEY")),
        "defaults": {
            "base_url": os.getenv("LLM_BASE_URL", "https://api.deepseek.com"),
            "model": os.getenv("LLM_MODEL", "deepseek-chat"),
            "v_base_url": os.getenv("VISION_BASE_URL", os.getenv("LLM_BASE_URL", "https://api.deepseek.com")),
            "v_model": os.getenv("VISION_MODEL", "qwen3-vl-plus"),
        },
    })


@app.route("/api/generate", methods=["POST"])
def api_generate():
    files = request.files.getlist("files")
    if not files:
        return jsonify({"error": "请先上传课件文件"}), 400
    cfg = _resolve_config(json.loads(request.form.get("config") or "{}"))
    if not cfg["api_key"]:
        return jsonify({"error": "请填写文本模型 API Key"}), 400

    job_id = _new_job()
    files_data = [(f.filename, f.read()) for f in files]
    threading.Thread(target=_job_summary, args=(job_id, files_data, cfg), daemon=True).start()
    return jsonify({"job_id": job_id})


@app.route("/api/quiz", methods=["POST"])
def api_quiz():
    body = request.get_json(silent=True) or {}
    cfg = _resolve_config(body.get("config"))
    summary = body.get("summary", "")
    if not summary:
        return jsonify({"error": "请先生成复习总结"}), 400
    if not cfg["api_key"]:
        return jsonify({"error": "请填写文本模型 API Key"}), 400

    job_id = _new_job()
    threading.Thread(target=_job_quiz, args=(job_id, summary, cfg), daemon=True).start()
    return jsonify({"job_id": job_id})


@app.route("/api/cards", methods=["POST"])
def api_cards():
    body = request.get_json(silent=True) or {}
    cfg = _resolve_config(body.get("config"))
    summary = body.get("summary", "")
    if not summary:
        return jsonify({"error": "请先生成复习总结"}), 400
    if not cfg["api_key"]:
        return jsonify({"error": "请填写文本模型 API Key"}), 400

    job_id = _new_job()
    threading.Thread(target=_job_cards, args=(job_id, summary, cfg), daemon=True).start()
    return jsonify({"job_id": job_id})


@app.route("/api/job/<job_id>")
def api_job(job_id):
    j = JOBS.get(job_id)
    if not j:
        return jsonify({"status": "error", "error": "任务不存在或已过期"}), 404
    return jsonify({
        "status": j["status"],
        "progress": j["progress"],
        "message": j["message"],
        "error": j["error"],
        "result": j["result"],
    })


@app.route("/api/job/<job_id>/download/<kind>")
def api_download(job_id, kind):
    j = JOBS.get(job_id)
    data = j.get("files", {}).get(kind) if j else None
    if data is None or kind not in DOWNLOAD_META:
        return "文件不存在", 404
    filename, mimetype = DOWNLOAD_META[kind]
    return Response(
        data, mimetype=mimetype,
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", 5000)), threaded=True)
