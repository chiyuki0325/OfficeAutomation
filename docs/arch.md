# Architecture

## Overview

OfficeAutomation 是一个 MCP 服务器，通过 SSE 传输让 AI 像人类一样操作 Office 撰写文档。

## 项目结构

```
OfficeAutomation/
├── src/
│   ├── index.ts            # 服务器入口，SSE HTTP + 工具/资源注册
│   ├── args.ts             # 命令行参数解析模块
│   ├── documents.ts        # 文档管理器（维护已打开文档引用）
│   ├── tools/
│   │   ├── index.ts        # 工具注册入口
│   │   ├── list-workspace.ts   # ListWorkspace 工具
│   │   ├── open-document.ts    # OpenDocument 工具
│   │   └── export-xml.ts       # ReadPage 工具
│   └── resources/
│       ├── index.ts        # 资源注册入口
│       └── page-screenshot.ts  # 页面截图资源
├── docs/
│   └── arch.md             # 本文档
├── references/             # 开发参考资料（不参与编译）
├── build/                  # 编译输出（gitignore）
├── CLAUDE.md               # 项目指令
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

## 文档管理器

`DocumentManager` 维护已打开文档的引用，以文档名（不含扩展名）为 key 存储 COM 对象。工具模块通过 `documentManager` 单例访问。

## 工具

每个工具位于 `src/tools/` 下独立文件，导出 `register(server, workspace)` 函数。所有索引从 1 开始。

| 名称 | 文件 | 说明 |
|------|------|------|
| `ListWorkspace` | `list-workspace.ts` | 递归列出工作区中的所有文件 |
| `OpenDocument` | `open-document.ts` | 打开 Word 文档并存入文档管理器 |
| `ReadPage` | `export-xml.ts` | 按页面范围读取文档，输出 XML-like 树（含段落、图片、表格） |

## 资源

每个资源位于 `src/resources/` 下独立文件。

| URI 模板 | 文件 | 说明 |
|----------|------|------|
| `screenshot://{document}/{pages}` | `page-screenshot.ts` | 按页面范围截图，返回 base64 PNG |

流程：Word 导出 PDF → node-poppler 的 pdfToCairo 转 PNG → 返回 base64 blob。

## 依赖

- `@modelcontextprotocol/sdk` — MCP 协议 SDK
- `winax` — Windows COM 自动化
- `zod` — Schema 验证
- `node-poppler` — PDF 转图片

## 模块系统

ESM (`"type": "module"`)，TypeScript 编译到 `build/`，import 使用 `.js` 后缀。
