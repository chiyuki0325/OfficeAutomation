# Architecture

## Overview

OfficeAutomation 是一个 MCP 服务器，通过 SSE 传输让 AI 像人类一样操作 Office 撰写文档。

## 项目结构

```
OfficeAutomation/
├── src/
│   ├── index.ts        # 服务器入口，SSE HTTP + MCP 工具注册
│   └── args.ts         # 命令行参数解析模块
├── docs/
│   └── arch.md         # 本文档
├── references/         # 开发参考资料（不参与编译）
├── build/              # 编译输出（gitignore）
├── CLAUDE.md           # 项目指令
├── package.json
└── tsconfig.json
```

## 传输方式

使用 SSE (Server-Sent Events) 传输，基于 Node.js `http.createServer`：

- `GET /sse` — 客户端建立 SSE 连接，服务端返回 `sessionId`
- `POST /messages?sessionId=<id>` — 客户端发送 JSON-RPC 消息

## 命令行参数

```
office-automation [options] <workspace>

<workspace>            工作区目录（必填）
-H, --host <host>      监听地址（默认 127.0.0.1）
-p, --port <port>      监听端口（默认 3000）
```

## 工具

| 名称 | 说明 |
|------|------|
| `ListWorkspace` | 递归列出工作区中的所有文件 |

## 依赖

- `@modelcontextprotocol/sdk` — MCP 协议 SDK
- `winax` — Windows COM 自动化（后续使用）
- `zod` — Schema 验证

## 模块系统

ESM (`"type": "module"`)，TypeScript 编译到 `build/`，import 使用 `.js` 后缀。
