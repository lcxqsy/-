# 📚 期末复习助手

上传老师授课的 PPT，自动提取知识点并生成期末复习总结。

## 本地运行

```bash
pip install -r requirements.txt
streamlit run script6.py
```

浏览器打开 http://localhost:8501，左侧填 API Key（默认 DeepSeek）后上传 PPT 即可。

## 配置共享 API Key（可选）

在 `.streamlit/secrets.toml` 里填：

```toml
LLM_BASE_URL = "https://api.deepseek.com"
LLM_API_KEY = "sk-你的key"
LLM_MODEL = "deepseek-chat"
```

配好后，访客无需自己填 Key；不配则访客在页面自己填。

## 部署到公网（Streamlit Cloud）

1. 把本项目推到一个 GitHub 仓库（公开或私有均可）
2. 打开 https://share.streamlit.io 用 GitHub 登录
3. 「New app」→ 选择仓库/分支，**Main file path 填 `script6.py`**
4. （可选）Settings → Secrets 里填上面三个 key，实现访客免填 Key
5. 点 Deploy，几分钟后得到 `xxx.streamlit.app` 网址

## 兼容的模型服务

| 服务 | base_url | 模型名 |
| ---- | -------- | ------ |
| DeepSeek | https://api.deepseek.com | deepseek-chat |
| 通义千问 | https://dashscope.aliyuncs.com/compatible-mode/v1 | qwen-plus |
| Moonshot Kimi | https://api.moonshot.cn/v1 | moonshot-v1-8k |
| OpenAI | https://api.openai.com/v1 | gpt-4o-mini |

## 限制

- 只支持 `.pptx`（旧版 `.ppt` 请先另存为 `.pptx`）
- 图片/扫描版里的文字暂不支持（需 OCR，是后续增强方向）
