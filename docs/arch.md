# Architecture

## Overview

OfficeAutomation 是一个 MCP 服务器，通过 SSE 传输让 AI 像人类一样操作 Office 撰写文档。

## 项目结构

```
OfficeAutomation/
├── src/
│   ├── index.ts            # 服务器入口，SSE HTTP + 工具/资源注册
│   ├── args.ts             # 命令行参数解析模块
│   ├── doc-id.ts           # 文档 ID 生成（拼音转换）
│   ├── documents.ts        # 文档管理器（维护已打开文档引用 + ReadWindow）
│   ├── read-window.ts      # 段落读取窗口（有序数组 + 二分查找）
│   ├── tools/
│   │   ├── index.ts        # 工具注册入口
│   │   ├── list-workspace.ts   # ListWorkspace 工具
│   │   ├── open-document.ts    # OpenDocument 工具
│   │   └── export-xml.ts       # ReadPage 工具
│   └── resources/
│       ├── index.ts        # 资源注册入口
│       ├── page-screenshot.ts  # 页面截图资源
│       └── prompts.ts      # Prompts 资源（列出/读取 prompts/ 下的 .md 文件）
├── prompts/                # Prompt 文件目录（.md 文件，通过 MCP 资源暴露）
├── scripts/
│   └── blob-viewer.html    # Base64 图片查看器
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

`DocumentManager` 维护已打开文档的引用，以文档 ID 为 key 存储 COM 对象。工具模块通过 `documentManager` 单例访问。

### 文档 ID 生成规则

由 `generateDocId()` 生成（`src/doc-id.ts`）：
1. 中文转拼音（normal 风格，无声调）
2. 小写
3. 去除非字母数字字符（保留空格）
4. 空格转连字符
5. 合并多个连字符
6. 去除首尾连字符

示例：`"测试文档 2024"` → `"ceshiwendang-2024"`

## 读取窗口

`ReadWindow`（`src/read-window.ts`）追踪每个文档已读取的段落编号。

**数据结构**：有序数组 + 二分查找
- `addBatch()` — 批量插入，自动去重
- `has()` — O(log n) 查找
- `invalidate(fromIndex)` — 移除 >= fromIndex 的所有元素，O(1) 截断
- `list()` — 返回所有已读索引

ReadPage 读取后自动更新窗口。

## 工具

每个工具位于 `src/tools/` 下独立文件，导出 `register(server, workspace)` 函数。所有索引从 1 开始。

| 名称 | 文件 | 说明 |
|------|------|------|
| `ListWorkspace` | `list-workspace.ts` | 递归列出工作区中的所有文件 |
| `OpenDocument` | `open-document.ts` | 打开 Word 文档并存入文档管理器 |
| `ReadPage` | `export-xml.ts` | 按页面范围读取文档，输出 XML-like 树（含段落、图片、表格） |
| `RunScript` | `run-script.ts` | 执行自定义 JS，暴露 `doc`（COM 对象）和 `bench`（per-document 存储） |

### RunScript

`bench` 是每个文档独立的 `{}` 对象，可在多次调用间持久化存储数据。`doc` 是 Word COM 对象，可直接调用 Word API。

示例：
```javascript
// 获取段落数
return doc.Paragraphs.Count;

// 在 bench 中存储数据
bench.pageCount = doc.BuiltInDocumentProperties("Number of Pages").Value;
return bench;
```

## 资源

每个资源位于 `src/resources/` 下独立文件。

| 类型 | URI | 文件 | 说明 |
|------|-----|------|------|
| 资源模板 | `screenshot://{document}/{pages}` | `page-screenshot.ts` | 按页面范围截图，返回 base64 PNG |
| 静态资源 | `prompt://{name}.md` | `prompts.ts` | 每个 `.md` 文件注册为独立资源 |

流程：Word 导出 PDF → node-poppler 的 pdfToCairo 转 PNG → 返回 base64 blob。

### Prompts 资源

`prompts.ts` 在启动时扫描 `prompts/` 目录，将每个 `.md` 文件注册为独立的 MCP 静态资源（URI: `prompt://{name}.md`）。文件增减后需重启服务。

## 依赖

- `@modelcontextprotocol/sdk` — MCP 协议 SDK
- `winax` — Windows COM 自动化
- `zod` — Schema 验证
- `node-poppler` — PDF 转图片
- `pinyin` — 中文转拼音

## 模块系统

ESM (`"type": "module"`)，TypeScript 编译到 `build/`，import 使用 `.js` 后缀。
