# 📚 期末复习助手

上传课件（PPT / PDF / 图片拍照），一键生成**知识点总结**、**练习题**和**记忆卡片**。

- 📄 上传 PPT / PDF / 图片（拍照），自动提取文字生成复习总结
- 📝 根据知识点自动出选择题，边学边练、答完即批改
- 🃏 生成 Anki 式记忆卡片，网页翻卡 + 导出 `.apkg` 导入 Anki

## 本地运行

```bash
pip install -r requirements.txt
streamlit run script6.py
```

浏览器打开 http://localhost:8501，左侧填 API Key（默认通义千问）后上传课件即可。

> 图片 / 扫描版 PDF 需要用视觉大模型识别，见下方配置。

## 配置 API Key（可选）

在 `.streamlit/secrets.toml` 里填（模板见 `.streamlit/secrets.toml.example`）：

```toml
# 文本模型（总结 / 出题 / 记忆卡片）
LLM_BASE_URL = "https://dashscope.aliyuncs.com/compatible-mode/v1"
LLM_API_KEY = "sk-你的key"
LLM_MODEL = "qwen-plus"

# 视觉模型（图片 / 扫描 PDF 识别；DeepSeek 不支持图片，需换视觉模型）
VISION_BASE_URL = "https://dashscope.aliyuncs.com/compatible-mode/v1"
VISION_API_KEY = "sk-你的视觉模型key"
VISION_MODEL = "qwen3-vl-plus"
```

配好后访客无需自己填 Key；不配则访客在页面自己填。

## 部署到公网（Streamlit Cloud）

1. 把本项目推到一个 GitHub 仓库（公开或私有均可）
2. 打开 https://share.streamlit.io 用 GitHub 登录
3. 「New app」→ 选择仓库/分支，**Main file path 填 `script6.py`**
4. （可选）Settings → Secrets 里填上面的 key，实现访客免填 Key
5. 点 Deploy，几分钟后得到 `xxx.streamlit.app` 网址

## 兼容的模型服务

| 服务 | base_url | 模型名 |
| ---- | -------- | ------ |
| DeepSeek | https://api.deepseek.com | deepseek-chat |
| 通义千问（文本） | https://dashscope.aliyuncs.com/compatible-mode/v1 | qwen-plus |
| 通义千问（视觉） | https://dashscope.aliyuncs.com/compatible-mode/v1 | qwen3-vl-plus |
| Moonshot Kimi | https://api.moonshot.cn/v1 | moonshot-v1-8k |
| OpenAI | https://api.openai.com/v1 | gpt-4o-mini |

## 说明

- 只支持 `.pptx`（旧版 `.ppt` 请先另存为 `.pptx`）
- 图片识别：用视觉大模型（需支持图片的模型，如通义千问 VL）
