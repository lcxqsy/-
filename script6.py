# -*- coding: utf-8 -*-
"""期末复习助手 —— 上传课件，自动生成知识点总结、练习题和记忆卡片。

单文件版：课件解析（PPT / PDF / 图片拍照）、大模型总结、自动出题、记忆卡片、
导出（Markdown / Word / Anki）、网页界面都写在一个文件里。

运行方式：
    pip install streamlit python-pptx python-docx requests pymupdf genanki
    streamlit run script6.py
"""

import base64
import json
import os
import re
from io import BytesIO

import requests
import streamlit as st
from docx import Document
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def _secret(key, default=""):
    """优先读 Streamlit secrets，其次环境变量，最后用默认值。"""
    try:
        val = st.secrets.get(key)
        if val:
            return val
    except Exception:
        pass
    return os.getenv(key, default)


# ==================== 1. PPT 文字提取 ====================

def _extract_text_from_shape(shape, lines):
    """递归提取一个 shape 里的所有文字（含文本框、表格、组合图形）。"""
    # 文本框 / 占位符
    if shape.has_text_frame:
        for para in shape.text_frame.paragraphs:
            text = "".join(run.text for run in para.runs).strip()
            if text:
                lines.append(text)

    # 表格：拼成 "列1 | 列2" 的形式，方便后续理解
    if shape.has_table:
        for row in shape.table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            line = " | ".join(c for c in cells if c)
            if line:
                lines.append(line)

    # 组合图形：递归处理内部元素
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for sub in shape.shapes:
            _extract_text_from_shape(sub, lines)


def extract_slides_text(path):
    """解析 PPT，返回 [(页码, 整页文字), ...]。

    path 可以是文件路径，也可以是文件对象（如 BytesIO）。
    仅支持 .pptx（旧版 .ppt 请先用 WPS/Office 另存为 .pptx）。
    """
    prs = Presentation(path)
    results = []
    for idx, slide in enumerate(prs.slides, start=1):
        lines = []
        for shape in slide.shapes:
            _extract_text_from_shape(shape, lines)

        # 备注页里的内容（老师常把讲稿/提示写在备注里）
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                lines.append(f"【备注】{notes}")

        text = "\n".join(lines).strip()
        if text:
            results.append((idx, text))
    return results


# ==================== 2. 大模型总结 ====================

CHUNK_SIZE = 6000  # 单次请求最多送出的字符数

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


def _chat(base_url, api_key, model, system, user, timeout=180):
    """调用 OpenAI 格式的 chat/completions 接口（兼容 DeepSeek/通义/Kimi/OpenAI 等）。"""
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


# ==================== 3. 导出 Word ====================

def to_docx(text):
    """把 Markdown 文本简单转成 Word 文档（标题/列表做基础处理）。"""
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


# ==================== 4. 图片 / PDF 文字提取 ====================

IMG_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

OCR_PROMPT = (
    "请完整转写图片中的全部文字（包括手写、公式、表格），按阅读顺序原样输出文字，"
    "不要总结、不要解释、不要改写。"
)


def _chat_vision(base_url, api_key, model, prompt, img_b64, timeout=180):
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


def _vision_ocr(base_url, api_key, model, img_bytes, timeout=180):
    """视觉大模型识别：把图片 base64 后交给多模态模型转写文字。"""
    img_b64 = base64.b64encode(img_bytes).decode("ascii")
    return _chat_vision(base_url, api_key, model, OCR_PROMPT, img_b64, timeout)


def image_to_text(img_bytes, base_url, api_key, model):
    """把一张图片识别成文字（视觉大模型）。"""
    if not api_key:
        raise RuntimeError("视觉识别需要 API Key：请在侧边栏填写视觉模型配置。")
    return _vision_ocr(base_url, api_key, model, img_bytes)


def extract_pdf_text(file_bytes, base_url, api_key, model, min_chars=20):
    """解析 PDF，返回 [(页码, 文字), ...]。

    文字版 PDF 直接抽文字；扫描版（某页文字过短）渲染成图片交给视觉模型识别。
    """
    try:
        import fitz  # PyMuPDF
    except ImportError:
        raise RuntimeError("未安装 PyMuPDF。请先运行 `pip install pymupdf` 后再试。")

    doc = fitz.open(stream=file_bytes, filetype="pdf")
    results = []
    for idx, page in enumerate(doc, start=1):
        text = page.get_text().strip()
        if len(text) >= min_chars:
            results.append((idx, text))
        else:
            # 疑似扫描页：渲染成 PNG 交给视觉模型识别
            pix = page.get_pixmap(dpi=200)
            ocr_text = image_to_text(
                pix.tobytes("png"), base_url, api_key, model
            ).strip()
            if ocr_text:
                results.append((idx, ocr_text))
    doc.close()
    return results


# ==================== 5. 自动出题 ====================

QUIZ_PROMPT = """请根据下面这份复习总结，出 {n} 道单项选择题，考察核心知识点。\
输出严格按 JSON 数组格式（不要任何多余文字、不要 Markdown 代码块），每项字段如下：
[
  {{"question": "题干", "options": ["选项A", "选项B", "选项C", "选项D"], "answer": 0, "explanation": "解析"}}
]

复习总结：
{summary}
"""


def _parse_json(text):
    """从 LLM 输出里稳健提取 JSON（剥 ``` 围栏，截取首个 [ 或 { 到对应结尾）。"""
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
    """把 LLM 返回的 answer 统一成选项下标（兼容 int / "0" / "A" 等形式）。"""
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
    """根据复习总结生成 n 道选择题，返回题目列表。"""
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


# ==================== 6. 记忆卡片 ====================

CARDS_PROMPT = """请根据下面这份复习总结，生成 {n} 张记忆卡片（问答式：正面是问题或知识点，\
背面是答案或要点），覆盖最核心、最易考的内容。输出严格按 JSON 数组格式（不要任何多余文字），\
每项字段如下：
[
  {{"front": "卡片正面：问题或知识点", "back": "卡片背面：答案或要点"}}
]

复习总结：
{summary}
"""


def generate_cards(base_url, api_key, model, summary, n=20, progress_cb=None):
    """根据复习总结生成 n 张记忆卡片，返回 [{"front","back"}, ...]。"""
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


def build_anki_package(cards, deck_name="期末复习卡片"):
    """把卡片打包成 Anki 的 .apkg 文件，返回二进制内容。"""
    try:
        import genanki
    except ImportError:
        raise RuntimeError("未安装 genanki。请先运行 `pip install genanki` 后再试。")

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


# ==================== 7. 网页界面 ====================

st.set_page_config(page_title="期末复习助手", page_icon="📚", layout="wide")

# ==================== 页面样式与装饰 ====================
st.markdown(
    """
    <style>
    /* 页面背景渐变 */
    .stApp { background: linear-gradient(135deg, #f8faff 0%, #fdf2f8 100%); }

    /* 去除 Streamlit 运行时页面变淡（强制保持不透明） */
    [data-testid="stAppViewContainer"], [data-testid="stAppViewContainer"] .block-container,
    .block-container, .stApp {
        opacity: 1 !important;
    }
    html, body, .stApp { font-family: "PingFang SC","Microsoft YaHei","Segoe UI",sans-serif; }

    /* 主标题更醒目 */
    h1 { font-weight: 900 !important; letter-spacing: .5px; }

    /* 主要按钮：渐变 + 悬停上浮 */
    .stButton > button[kind="primary"] {
        background: linear-gradient(90deg,#6366f1,#a855f7) !important; color:#fff !important;
        border:none !important; border-radius:12px !important; font-weight:700 !important;
        box-shadow:0 4px 14px rgba(99,102,241,.25) !important;
        transition:transform .15s ease, box-shadow .15s ease;
    }
    .stButton > button[kind="primary"]:hover { transform:translateY(-2px); box-shadow:0 8px 20px rgba(99,102,241,.35) !important; }
    .stButton > button { border-radius:12px !important; font-weight:600 !important; }

    /* 侧边栏白底 */
    [data-testid="stSidebar"] { background:#ffffff; border-right:1px solid #eef0f5; }

    /* 进度条渐变 */
    .stProgress > div > div > div > div { background:linear-gradient(90deg,#6366f1,#a855f7) !important; }

    /* 状态框圆角 */
    [data-testid="stStatusWidget"] { border-radius:12px !important; }

    /* 上传区虚线框 */
    [data-testid="stFileUploaderDropzone"] { border-radius:14px !important; border:2px dashed #c7b8f0 !important; }

    /* 标签页选中色 */
    .stTabs [aria-selected="true"] { color:#7c3aed !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("📚 期末复习助手")
st.caption("上传课件（PPT / PDF / 图片拍照），一键生成「复习总结 · 练习题 · 记忆卡片」✨")
st.markdown(
    """
    <div style="display:flex; gap:10px; flex-wrap:wrap; margin:4px 0 12px 0;">
        <span style="background:#eef2ff;color:#4f46e5;padding:6px 14px;border-radius:999px;font-size:14px;font-weight:600;">📄 知识点总结</span>
        <span style="background:#fdf2f8;color:#db2777;padding:6px 14px;border-radius:999px;font-size:14px;font-weight:600;">📝 边学边练</span>
        <span style="background:#ecfdf5;color:#059669;padding:6px 14px;border-radius:999px;font-size:14px;font-weight:600;">🃏 记忆卡片</span>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------- 侧边栏：模型配置 ----------
server_base_url = _secret("LLM_BASE_URL", "https://dashscope.aliyuncs.com/compatible-mode/v1")
server_api_key = _secret("LLM_API_KEY", "")
server_model = _secret("LLM_MODEL", "qwen-plus")

with st.sidebar:
    st.header("⚙️ 模型配置")

    if server_api_key:
        # 已配置共享 Key：不显示到页面，避免泄露给访客
        st.success("已使用服务器配置的 API Key")
        base_url, api_key, model = server_base_url, server_api_key, server_model
    else:
        st.caption("兼容 DeepSeek / 通义千问 / Kimi / OpenAI 等 OpenAI 格式接口")
        base_url = st.text_input(
            "API 地址 (base_url)",
            value=server_base_url,
            help="默认是通义千问。其他服务填对应地址即可。",
        )
        api_key = st.text_input(
            "API Key",
            value="",
            type="password",
        )
        model = st.text_input(
            "模型名",
            value=server_model,
        )

    st.divider()
    st.subheader("🖼️ 图片识别（视觉大模型）")
    _v_key = _secret("VISION_API_KEY", "")
    if _v_key:
        st.success("已使用服务器配置的视觉 API Key")
        v_base_url = _secret("VISION_BASE_URL", base_url)
        v_api_key = _v_key
        v_model = _secret("VISION_MODEL", "qwen3-vl-plus")
    else:
        st.caption("DeepSeek 不支持图片，请改用通义千问 VL / GPT-4o / GLM-4V 等")
        v_base_url = st.text_input(
            "视觉 API 地址",
            value=_secret("VISION_BASE_URL", base_url),
        )
        v_api_key = st.text_input("视觉 API Key", value="", type="password")
        v_model = st.text_input(
            "视觉模型名",
            value=_secret("VISION_MODEL", "qwen3-vl-plus"),
        )

# ---------- 主区域：上传 + 生成 ----------
uploaded = st.file_uploader(
    "上传课件（PPT / PDF / 图片）",
    type=["pptx", "pdf", "png", "jpg", "jpeg", "webp", "bmp"],
    accept_multiple_files=True,
    key="uploaded_files",
    help="可一次上传多个文件，会合并处理。旧版 .ppt 请先用 WPS/Office 另存为 .pptx；"
         "图片和扫描版 PDF 会用视觉大模型识别文字。",
)

# 清除按钮：清空已上传课件和所有生成内容，恢复初始界面
if uploaded or "summary" in st.session_state:
    if st.button("🗑️ 清除课件与生成内容", key="clear_all"):
        for k in list(st.session_state.keys()):
            if k.startswith("mcq_"):
                del st.session_state[k]
        for k in (
            "summary", "quiz", "quiz_i", "quiz_score", "quiz_answered",
            "cards", "card_i", "card_flipped", "main_tab", "uploaded_files",
        ):
            st.session_state.pop(k, None)
        st.rerun()

if uploaded:
    st.info(f"已选择 {len(uploaded)} 个文件")

    all_slides = []
    offset = 0
    for f in uploaded:
        name = f.name.lower()
        ext = os.path.splitext(name)[1]
        try:
            if ext == ".pptx":
                slides = extract_slides_text(BytesIO(f.getvalue()))
                verb = "解析出"
            elif ext == ".pdf":
                slides = extract_pdf_text(
                    f.getvalue(), v_base_url, v_api_key, v_model
                )
                verb = "解析出"
            elif ext in IMG_EXTS:
                text = image_to_text(
                    f.getvalue(), v_base_url, v_api_key, v_model
                )
                slides = [(1, text)] if text.strip() else []
                verb = "识别出"
            else:
                st.warning(f"⚠️ {f.name}：不支持的文件类型，已跳过")
                continue

            slides = [(idx + offset, text) for idx, text in slides]
            all_slides.extend(slides)
            offset += len(slides)
            st.success(f"✅ {f.name}：{verb} {len(slides)} 页有文字")
        except Exception as e:
            st.error(f"❌ {f.name} 解析失败：{e}")

    if all_slides:
        total_chars = sum(len(t) for _, t in all_slides)
        st.write(f"共解析出 **{len(all_slides)} 页**文字，约 **{total_chars}** 字。")
        if total_chars > 100000:
            st.warning("内容较多，生成时间会更长，也会消耗更多 API 额度。")

        with st.expander("查看提取到的原文（可核对）"):
            for idx, text in all_slides:
                st.markdown(f"**第 {idx} 页**")
                st.text(text)

        if st.button("🚀 生成复习总结", type="primary"):
            if not api_key:
                st.error("请先在左侧填写 API Key")
            else:
                try:
                    with st.status("📚 正在阅读课件、整理知识点…", expanded=True) as status:
                        progress = st.progress(0.0)

                        def cb(i, total, msg):
                            progress.progress(i / total if total else 1.0)
                            status.write(f"⏳ {msg}")

                        result = summarize(
                            base_url, api_key, model, all_slides, progress_cb=cb,
                        )
                        progress.progress(1.0)
                        status.update(
                            label="✅ 复习总结已生成！", state="complete", expanded=False
                        )
                    st.session_state["summary"] = result
                except Exception as e:
                    st.error(f"生成失败：{e}")


# ---------- 结果区：总结 / 出题 / 卡片 ----------
if "summary" in st.session_state:
    summary = st.session_state["summary"]

    active_tab = st.radio(
        "导航",
        ["📄 复习总结", "📝 边学边练", "🃏 记忆卡片"],
        horizontal=True,
        label_visibility="collapsed",
        key="main_tab",
    )

    if active_tab == "📄 复习总结":
        st.markdown(summary)

        st.download_button(
            "⬇️ 下载 Markdown",
            summary.encode("utf-8"),
            "期末复习总结.md",
            "text/markdown",
        )

        try:
            doc = to_docx(summary)
            buf = BytesIO()
            doc.save(buf)
            st.download_button(
                "⬇️ 下载 Word",
                buf.getvalue(),
                "期末复习总结.docx",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        except Exception as e:
            st.warning(f"生成 Word 失败：{e}")

    elif active_tab == "📝 边学边练":
        st.markdown("根据知识点自动出题，边学边练、以练促记。")

        if st.button("🎲 生成练习题", key="gen_quiz"):
            if not api_key:
                st.error("请先在左侧填写 API Key")
            else:
                try:
                    with st.status("🎲 正在根据知识点出题…", expanded=True) as status:
                        quiz = generate_quiz(
                            base_url, api_key, model, summary, n=3,
                            progress_cb=lambda msg: status.write(f"⏳ {msg}"),
                        )
                        status.update(
                            label="✅ 出题完成！", state="complete", expanded=False
                        )
                    # 清掉旧的答题状态，避免串题
                    for k in list(st.session_state.keys()):
                        if k.startswith("mcq_"):
                            del st.session_state[k]
                    st.session_state["quiz"] = quiz
                    st.session_state["quiz_i"] = 0
                    st.session_state["quiz_score"] = 0
                    st.session_state["quiz_answered"] = False
                except Exception as e:
                    st.error(f"出题失败：{e}")

        quiz = st.session_state.get("quiz")
        if not quiz:
            st.info("点击上方「🎲 生成练习题」按钮，开始自测。")
        else:
            i = st.session_state.get("quiz_i", 0)
            score = st.session_state.get("quiz_score", 0)
            answered = st.session_state.get("quiz_answered", False)

            q = quiz[i]
            opts = q.get("options", [])

            st.progress((i + (1 if answered else 0)) / len(quiz))
            st.markdown(f"**第 {i + 1} / {len(quiz)} 题.** {q.get('question', '')}")

            if isinstance(opts, list) and opts:
                chosen = st.radio(
                    "请选择", opts, key=f"mcq_{i}", index=None, disabled=answered
                )
            else:
                chosen = None
                st.warning("该题缺少选项，已跳过。")

            if not answered:
                if st.button(
                    "✅ 提交答案", type="primary", key="submit_cur",
                    disabled=(chosen is None),
                ):
                    idx = _answer_index(q)
                    correct_str = (
                        opts[idx]
                        if isinstance(opts, list) and idx is not None
                        else None
                    )
                    if correct_str is not None and chosen == correct_str:
                        st.session_state["quiz_score"] = score + 1
                    st.session_state["quiz_answered"] = True
                    st.rerun()
            else:
                idx = _answer_index(q)
                correct_str = (
                    opts[idx]
                    if isinstance(opts, list) and idx is not None
                    else None
                )
                ok = correct_str is not None and chosen == correct_str
                if ok:
                    st.success("✅ 正确！")
                else:
                    st.error(f"❌ 正确答案：{correct_str or '（无）'}")
                if q.get("explanation"):
                    st.info(f"解析：{q['explanation']}")

                if i < len(quiz) - 1:
                    if st.button("➡️ 下一题", type="primary", key="next_q"):
                        st.session_state["quiz_i"] = i + 1
                        st.session_state["quiz_answered"] = False
                        st.rerun()
                else:
                    st.success("🎉 全部完成！")
                    st.metric("得分", f"{score} / {len(quiz)}")
                    if st.button("🔄 重新出题", key="redo_quiz"):
                        for k in ("quiz", "quiz_i", "quiz_score", "quiz_answered"):
                            st.session_state.pop(k, None)
                        st.rerun()

    else:
        st.markdown("Anki 式记忆卡片，碎片时间高效记忆。")

        if st.button("🃏 生成记忆卡片", key="gen_cards"):
            if not api_key:
                st.error("请先在左侧填写 API Key")
            else:
                try:
                    with st.status("🃏 正在制作记忆卡片…", expanded=True) as status:
                        cards = generate_cards(
                            base_url, api_key, model, summary, n=20,
                            progress_cb=lambda msg: status.write(f"⏳ {msg}"),
                        )
                        status.update(
                            label="✅ 卡片已生成！", state="complete", expanded=False
                        )
                    st.session_state["cards"] = cards
                    st.session_state["card_i"] = 0
                    st.session_state["card_flipped"] = False
                except Exception as e:
                    st.error(f"生成卡片失败：{e}")

        cards = st.session_state.get("cards")
        if not cards:
            st.info("点击上方「🃏 生成记忆卡片」按钮，生成卡片。")
        else:
            st.caption(f"共 {len(cards)} 张卡片")

            try:
                apkg = build_anki_package(cards)
                st.download_button(
                    "⬇️ 导出 Anki (.apkg)",
                    apkg,
                    "期末复习卡片.apkg",
                    "application/octet-stream",
                )
            except Exception as e:
                st.warning(f"导出 Anki 失败：{e}")

            i = st.session_state.get("card_i", 0)
            flipped = st.session_state.get("card_flipped", False)
            card = cards[i]

            st.markdown("---")
            st.markdown(f"#### 卡片 {i + 1} / {len(cards)}")
            st.markdown(f"**正面：** {card.get('front', '')}")
            if flipped:
                st.success(f"**背面：** {card.get('back', '')}")
            else:
                st.markdown("**背面：** 🙈 点击下方「显示答案」")

            c1, c2, c3 = st.columns(3)
            with c1:
                if st.button("⬅️ 上一张", disabled=(i == 0), key="prev_card"):
                    st.session_state["card_i"] = i - 1
                    st.session_state["card_flipped"] = False
                    st.rerun()
            with c2:
                label = "🙈 隐藏答案" if flipped else "👁️ 显示答案"
                if st.button(label, key="flip_card"):
                    st.session_state["card_flipped"] = not flipped
                    st.rerun()
            with c3:
                if st.button(
                    "➡️ 下一张", disabled=(i == len(cards) - 1), key="next_card"
                ):
                    st.session_state["card_i"] = i + 1
                    st.session_state["card_flipped"] = False
                    st.rerun()
