# 导师推荐工具

一个基于 `LangChain + FastAPI` 的本地导师推荐工具。

它会根据你在 `schools.xlsx` 中配置的学校和院系入口页，抓取学校官网中的教师页面、研究方向和近三年成果信息，再结合用户输入的研究兴趣和个人背景，输出更适合联系的导师推荐结果。

## 功能简介

- 支持命令行使用
- 支持本地网页使用
- 学校和院系配置来自 `schools.xlsx`
- 推荐结果尽量基于学校官网页面证据生成
- 支持补充论文页和 Crossref 检索结果

## 项目结构

```text
my_first_agent/
├─ main.py
├─ web_app.py
├─ start_web.bat
├─ schools.xlsx
├─ .env.example
├─ requirements.txt
└─ web/
   ├─ index.html
   ├─ app.js
   └─ styles.css
```

## 运行环境

- Python 3.10 及以上
- Windows 本地环境

## 安装依赖

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## 环境变量

项目使用 `.env` 或系统环境变量读取模型配置。

先复制一份模板：

```bash
copy .env.example .env
```

然后至少填写下面几项：

```env
OPENAI_API_KEY=你的模型服务密钥
OPENAI_API_BASE=https://api.siliconflow.cn/v1
MODEL_NAME=deepseek-ai/DeepSeek-V3
```

可选项：

```env
WEB_HOST=127.0.0.1
WEB_PORT=8000
CROSSREF_MAILTO=you@example.com
```

## schools.xlsx 配置说明

程序默认读取项目根目录下的 `schools.xlsx`，并要求其中存在一个名为 `Schools` 的工作表。

当前表头格式如下：

1. 学校
2. 院系
3. 教师入口页URL(可多个;分隔)
4. 域名白名单(可多个;分隔)
5. 主入口类型
6. 辅助入口类型
7. 主页URL特征
8. 列表页URL特征
9. 锚文本优先规则
10. 锚文本排除规则
11. 强制一层下钻(Y/N)
12. 名录页是否优先姓名链接(Y/N)
13. 重复href优先保留策略
14. 页面类型判定偏好
15. 成果页关键词
16. 备注
17. 启用(Y/N)

## 启动方式

### 1. 网页版

```bash
start_web.bat
```

启动后在浏览器打开：

```text
http://127.0.0.1:8000
```

### 2. 命令行版

```bash
.venv\Scripts\python.exe main.py
```

## 使用说明

1. 在 `schools.xlsx` 中维护学校和院系配置
2. 启动网页版或命令行版
3. 输入目标学校、目标院系、研究方向和个人背景
4. 等待程序抓取页面并返回推荐结果

## 开源前说明

这个仓库已经尽量避免把敏感信息写死在代码里，但你在上传前仍建议检查以下内容：

- 不要提交 `.env`
- 不要提交 `.venv`
- 不要提交 IDE 配置和缓存目录
- 如果 `schools.xlsx` 中有你不想公开的内容，请自行决定是否上传

`.gitignore` 已经默认忽略常见的本地文件和敏感配置。

## License

本项目采用 MIT License。

## 说明

这个项目更适合本地使用。如果你想让别人直接访问，建议后续再单独做部署或打包，而不是直接暴露本机环境。
