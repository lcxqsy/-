# -*- coding: utf-8 -*-
"""期末复习助手 —— 上传老师 PPT，自动生成知识点总结。

单文件版：PPT 解析、大模型总结、导出、网页界面都写在一个文件里。

运行方式：
    pip install streamlit python-pptx python-docx requests
    streamlit run script6.py
"""

import os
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
    "你是一名资深大学课程助教，擅长把授课 PPT 整理成期末复习资料。"
    "输出使用中文，内容准确、结构清晰，只依据用户提供的 PPT 原文，不编造内容。"
)

CHUNK_PROMPT = """下面是一份课程 PPT 的部分内容（按幻灯片顺序）。请从中提取知识点，\
输出 Markdown 格式的复习提纲，要求：

1. 用小标题按主题/章节归类；
2. 每个知识点写明「定义 / 核心要点」；
3. 标出你认为的「重点」和「易考点」；
4. 保留重要的公式、术语、定义原文，不要改动含义。

PPT 内容：
{text}
"""

MERGE_PROMPT = """下面是一份课程 PPT 各部分的复习提纲（可能有重复）。请把它们合并整理成\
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
    """把多页幻灯片按字符数分块，避免超过上下文长度。"""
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
    """分块提取知识点，再合并成完整复习总结。"""
    chunks = _chunk_slides(slides)

    summaries = []
    for i, chunk in enumerate(chunks, start=1):
        if progress_cb:
            progress_cb(f"正在提取第 {i}/{len(chunks)} 部分…")
        summaries.append(
            _chat(base_url, api_key, model, SYSTEM_PROMPT,
                  CHUNK_PROMPT.format(text=chunk))
        )

    if len(summaries) == 1:
        return summaries[0]

    if progress_cb:
        progress_cb("正在合并整理成完整复习总结…")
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


# ==================== 4. 网页界面 ====================

st.set_page_config(page_title="期末复习助手", page_icon="📚", layout="wide")

st.title("📚 期末复习助手")
st.caption("上传老师授课的 PPT，自动提取知识点并生成期末复习总结。")

# ---------- 侧边栏：模型配置 ----------
server_base_url = _secret("LLM_BASE_URL", "https://api.deepseek.com")
server_api_key = _secret("LLM_API_KEY", "")
server_model = _secret("LLM_MODEL", "deepseek-chat")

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
            help="默认是 DeepSeek。其他服务填对应地址即可。",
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

# ---------- 主区域：上传 + 生成 ----------
uploaded = st.file_uploader(
    "上传老师的 PPT（.pptx）",
    type=["pptx"],
    accept_multiple_files=True,
    help="可一次上传多个 PPT，会合并处理。旧版 .ppt 请先用 WPS/Office 另存为 .pptx。",
)

if uploaded:
    st.info(f"已选择 {len(uploaded)} 个文件")

    all_slides = []
    offset = 0
    for f in uploaded:
        try:
            slides = extract_slides_text(BytesIO(f.getvalue()))
            slides = [(idx + offset, text) for idx, text in slides]
            all_slides.extend(slides)
            offset += len(slides)
            st.success(f"✅ {f.name}：解析出 {len(slides)} 页有文字")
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
                status = st.empty()
                try:
                    result = summarize(
                        base_url, api_key, model, all_slides,
                        progress_cb=lambda msg: status.write(f"⏳ {msg}"),
                    )
                    status.empty()
                    st.session_state["summary"] = result
                except Exception as e:
                    status.empty()
                    st.error(f"生成失败：{e}")

# ---------- 展示结果 + 下载 ----------
if "summary" in st.session_state:
    summary = st.session_state["summary"]

    st.subheader("📄 知识点总结")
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
