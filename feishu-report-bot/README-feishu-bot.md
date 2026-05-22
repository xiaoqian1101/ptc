# 百事通机器人 - PTC 测试报告飞书入口

这个服务用于接收飞书机器人消息，调用本机已有的 `test-output-result.py` 生成 Excel 报告，再把报告文件发回飞书会话。

## 1. 飞书后台配置

应用：百事通机器人

需要确认这些能力：

- 应用能力 -> 机器人：已启用
- 权限管理：开通 `im:message:send_as_bot`
- 权限管理：开通 `im:resource`
- 权限管理：如需私聊机器人，开通“读取用户发给机器人的单聊消息”，权限码通常是 `im:message.p2p_msg:readonly`
- 权限管理：如需群聊 @ 机器人，开通“获取用户在群组中@机器人的消息”，权限码通常是 `im:message.group_at_msg:readonly`
- 事件与回调：订阅 `im.message.receive_v1`
- 事件与回调：请求网址填写你的公网回调地址，例如 `https://你的域名/`
- 事件与回调：先不要开启 Encrypt Key 加密；当前脚本按明文事件体处理

推荐使用长连接模式：不需要公网域名，也不需要内网穿透。

在飞书后台：

```text
事件与回调 → 事件配置 → 订阅方式 → 使用长连接接收事件
```

然后启动：

```text
./feishu-report-bot/run-feishu-bot-ws.command
```

如果你仍然想使用回调 URL 模式，才需要用内网穿透把 `http://127.0.0.1:8787` 暴露成 HTTPS 地址，再填到飞书后台。

本机已准备临时 HTTPS 隧道启动文件：

```text
./feishu-report-bot/run-feishu-tunnel.command
```

隧道地址会写入：

```text
./feishu-cloudflared-tunnel.log
```

## 2. 本机启动

```bash
cd feishu-report-bot
python3 -m pip install -r requirements-feishu-bot.txt
cp .env.feishu-bot.example ../.env.feishu-bot
```

编辑仓库根目录的 `.env.feishu-bot`，填入：

```text
FEISHU_APP_ID
FEISHU_APP_SECRET
FEISHU_VERIFICATION_TOKEN
PTC_TOKEN
```

回调 URL 旧模式启动：

```bash
python3 feishu_report_bot.py
```

也可以双击运行：

```text
./feishu-report-bot/run-feishu-bot.command
```

这个终端窗口需要保持打开；关闭窗口会停止机器人服务。

长连接新模式启动：

```text
./feishu-report-bot/run-feishu-bot-ws.command
```

长连接模式只需要这一个窗口，不需要 `run-feishu-tunnel.command`。

健康检查：

```bash
curl http://127.0.0.1:8787/health
```

## 3. 同事怎么使用

给百事通机器人发：

```text
输出 PTC-20260514-TP010 的测试报告
```

或者：

```text
PTC-20260514-TP010
```

机器人不会立刻生成，会依次确认：

- 真实机型；回复 `默认` 表示使用 PTC 机型
- 审核人；回复 `默认` 表示使用脚本默认值
- 版本图片；回复 `无`，直接发送图片附件，或回复这台电脑上的图片完整路径
- 兼容性源报告、EVT/DVT/MP 用例结果报告；回复 `无`，直接发送 Excel 附件，或回复这台电脑上的文件/目录完整路径

最后机器人会汇总信息。回复：

```text
确认
```

才会开始生成并回发 Excel。

任意阶段回复：

```text
取消
```

会放弃本次生成。

机器人收到的飞书图片/文件会保存到：

```text
./web_uploads/feishu
```

## 4. 每天如何开启

如果长连接窗口还开着，就不用重新开启，直接和百事通机器人对话即可。

如果电脑重启了，或者窗口被关掉了：

1. 双击启动长连接机器人服务：

```text
./feishu-report-bot/run-feishu-bot-ws.command
```

旧回调 URL 模式才需要继续启动：

```text
./feishu-report-bot/run-feishu-bot.command
./feishu-report-bot/run-feishu-tunnel.command
```

旧模式下再看隧道窗口或日志里的 `https://xxxx.trycloudflare.com` 地址：

```text
./feishu-cloudflared-tunnel.log
```

长连接模式没有地址变化问题。旧模式如果地址变了，需要去飞书开放平台的“事件与回调”里更新请求地址并发布版本。

## 5. 注意事项

- 不要把 `.env.feishu-bot` 发给别人，里面有应用密钥和 PTC token。
- 不要把 `chrome_data/`、`.ptc-token-cache.json`、`.jira_cookie_header.txt` 打包外发。
- 飞书事件回调必须是公网可访问的 HTTPS 地址；局域网地址不能直接填给飞书后台。
- 当前版本先支持文本触发生成报告；版本截图、兼容性源报告等复杂附件入口可以后续继续扩展。
