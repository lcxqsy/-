# 📚 期末复习助手

上传课件（PPT / PDF / 图片拍照），一键生成**知识点总结**、**练习题**和**记忆卡片**。

- 📄 上传 PPT / PDF / 图片，自动提取文字生成复习总结（可下载 Markdown / Word）
- 📝 根据知识点自动出选择题，边学边练、答完即批改
- 🃏 生成 Anki 式记忆卡片，网页翻卡 + 导出 `.apkg` 导入 Anki

基于 **Flask + 原生网页**：加载时是动画进度条 + 状态提示，**页面不会变淡**。

## 本地运行

```bash
pip install -r requirements.txt
python app.py
```

浏览器打开 http://localhost:5000

## 配置 API Key（可选）

在环境变量里配置（本地可用 `.env` 或直接 `export`；线上在托管平台设置）：

```bash
export LLM_BASE_URL="https://api.deepseek.com"
export LLM_API_KEY="sk-你的key"
export LLM_MODEL="deepseek-chat"

export VISION_BASE_URL="https://dashscope.aliyuncs.com/compatible-mode/v1"
export VISION_API_KEY="sk-你的视觉key"
export VISION_MODEL="qwen3-vl-plus"
```

配好后访客无需自己填 Key；不配则访客在页面左侧自己填。

## 部署到公网（Render 免费）

1. 把本项目推到一个 GitHub 仓库
2. 打开 https://render.com 用 GitHub 登录
3. **New → Web Service** → 选择本仓库
4. Build command 填 `pip install -r requirements.txt`，Start command 填 `waitress-serve --host=0.0.0.0 --port=$PORT app:app`（或直接用仓库里的 Procfile）
5. 在 **Environment** 里添加上面的 `LLM_*` / `VISION_*` 环境变量（放 API Key）
6. 点 Deploy，几分钟后得到 `https://xxx.onrender.com` 网址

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
- 图片 / 扫描 PDF 用视觉大模型识别（DeepSeek 不支持图片）
- 长任务用「后台线程 + 前端轮询」，免费托管平台的请求超时不影响生成
