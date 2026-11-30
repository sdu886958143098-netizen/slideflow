# 页序 SLIDEFLOW · 可部署发行包

这是一个「前端 + 后端」一体的版本：后端会同时托管网页，部署后得到**一个固定网址**，无需额外配置跨域。

- `public/`：网页（首页、样式、脚本、配置）
- `backend/`：FastAPI 后端（生成/优化 PPTX、GitHub 模板搜索）
- `Dockerfile`：Docker 镜像定义
- `render.yaml`：Render 一键部署配置

## 前置：你需要准备两样东西

1. 一个 **OpenAI 兼容的 AI 密钥**（`AI_API_KEY`）。默认地址是 `https://api.openai.com/v1`，模型 `gpt-4o-mini`；用其他兼容服务时再填 `AI_BASE_URL` 和 `AI_MODEL`。
2. 一个托管账号（任选其一：Render / Railway / Fly.io / 任意支持 Docker 的平台，或用你自己的服务器）。

> 没有 AI 密钥时，网页能打开、能搜模板，但「生成/优化」会明确提示未配置 AI，不会假装成功。

## 方式 A：Render 一键部署（推荐，免费额度）

1. 把整个 `release` 文件夹推到一个 GitHub 仓库（例如仓库名 `slideflow`）。
2. 打开 [render.com](https://render.com) → **New +** → **Blueprint**，连接该仓库，Render 会读取 `render.yaml`。
3. 部署设置里填入环境变量 `AI_API_KEY`（可选 `AI_BASE_URL`、`AI_MODEL`）。
4. 部署完成后得到固定网址，形如 `https://slideflow.onrender.com`，即可联网分享使用。

> Render 免费版空闲约 15 分钟后会休眠，下次访问首次响应约需 30–60 秒（冷启动）。

## 方式 B：任意 Docker 平台 / 自建服务器

```bash
docker build -t slideflow .
docker run -d -p 8000:8000 -e AI_API_KEY="你的密钥" slideflow
# 打开 http://你的服务器IP:8000
```

Railway / Fly.io 等平台直接用这个 `Dockerfile`，把 `AI_API_KEY` 配置到平台的环境变量即可；端口用平台注入的 `$PORT`。

## 本地运行验证

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r backend\requirements.txt
$env:AI_API_KEY = "你的密钥"
uvicorn backend.main:app --host 127.0.0.1 --port 8000
# 打开 http://127.0.0.1:8000
```

## 接口一览

- `GET /health` — 健康检查与 AI 配置状态
- `POST /api/generate` — 生成 PPTX（可选本地模板 / GitHub 模板 / 图片）
- `POST /api/revise` — 优化已有 PPTX 初稿
- `GET /api/templates/search` — 搜索 GitHub 模板仓库
- `GET /api/templates/files` — 列出仓库内的 `.pptx`/`.potx`
- `GET /api/templates/download` — 下载模板文件

AI 密钥只存在后端环境变量里，不会写入网页文件。公开部署时建议在托管平台开启请求频率限制；`ALLOWED_ORIGINS` 是浏览器跨域策略，不是身份验证。
