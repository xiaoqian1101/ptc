# Codex PTC 报告工具集合

这个仓库包含 PTC 测试报告生成脚本、网页入口、飞书机器人入口和常用报告模板。

## 下载后初始化

```bash
cd codex
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

如需使用飞书机器人：

```bash
python -m pip install -r feishu-report-bot/requirements-feishu-bot.txt
cp feishu-report-bot/.env.feishu-bot.example .env.feishu-bot
```

然后编辑 `.env.feishu-bot`，填入自己的飞书应用凭据。PTC token 和 Jira cookie 不需要写进代码；运行时可通过环境变量、自动登录缓存或本机浏览器登录态获取。

## 测试报告网页入口

```bash
python3 report-web-server.py
```

默认访问 `http://127.0.0.1:8765`。

## 命令行生成报告

```bash
python3 test-output-result.py auto --instruction "输出 PTC-20260514-TP010 的测试报告"
```

首次需要访问 PTC 时，如果没有可用 token，脚本会尝试拉起 Chrome 登录。

## 飞书机器人

长连接模式：

```bash
./feishu-report-bot/run-feishu-bot-ws.command
```

回调模式：

```bash
./feishu-report-bot/run-feishu-bot.command
```

## 不上传的本地内容

仓库已忽略 `.env*`、PTC token 缓存、Jira cookie、Chrome 用户数据、生成过的 PTC 任务 JSON、报告输出、飞书上传文件、日志、虚拟环境、`node_modules` 和本地 SQLite 数据库。
