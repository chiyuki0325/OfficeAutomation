# Architecture

## Overview

OfficeAutomation 是一个 MCP 服务器，通过 Streamable HTTP 和 SSE 传输让 AI 像人类一样操作 Office 撰写文档。

## 项目结构

```
OfficeAutomation/
├── src/
│   └── office_automation/
│       ├── __init__.py
│       ├── __main__.py            # 服务器入口，argparse + FastMCP Streamable HTTP/SSE
│       ├── doc_id.py              # 文档 ID 生成（pypinyin）
│       ├── documents.py           # 文档管理器（维护已打开文档引用 + ReadWindow）
│       ├── http_upload.py         # HTTP multipart 上传，写入扁平工作区根目录
│       ├── read_window.py         # 段落读取窗口（sorted list + bisect）
│       ├── xml/                    # OpenXML 解析与渲染（纯 Python，平台无关）
│       │   ├── __init__.py         # 公开符号重导出
│       │   ├── constants.py        # 命名空间常量与标签集合
│       │   ├── types.py            # 数据结构：RunInfo, ParagraphInfo, TableInfo 等
│       │   ├── flat_opc.py         # Flat OPC 解析与关系解析
│       │   ├── styles.py           # 样式注册表与标题级别解析
│       │   ├── runs.py             # 运行级解析：属性提取、图片提取、文本渲染
│       │   ├── paragraph.py        # 段落解析
│       │   ├── table.py            # 表格解析
│       │   └── render.py           # 输出渲染（含图片 src 属性生成）
│       ├── tools/
│       │   ├── __init__.py        # 工具注册入口
│       │   ├── _security.py       # 路径穿越防护（内部辅助）
│       │   ├── list_workspace.py  # ListWorkspace 工具
│       │   ├── open_document.py   # OpenDocument 工具
│       │   ├── close_document.py  # CloseDocument 工具
│       │   ├── read_page.py       # ReadPage + ExportOpenXML 工具
│       │   ├── run_script.py      # RunScript 工具
│       │   └── upload_file.py     # UploadFile 工具
│       └── resources/
│           ├── __init__.py        # 资源注册入口
│           ├── page_screenshot.py # 页面截图资源
│           ├── prompts.py         # Prompts 资源
│           └── workspace_file.py  # 工作区文件资源
├── prompts/                       # Prompt 文件目录
├── scripts/
│   └── blob-viewer.html           # Base64 图片查看器
├── docs/
│   └── arch.md                    # 本文档
├── references/                    # 开发参考资料
├── pyproject.toml                 # 项目配置
└── CLAUDE.md                      # 项目指令
```

## 传输方式

默认同时启用 Streamable HTTP 和 SSE 传输，基于 FastMCP 内置支持：

- `/mcp` — MCP Streamable HTTP 端点
- `GET /sse` — 旧 SSE 客户端建立连接
- `POST /messages/` — 旧 SSE 客户端发送 JSON-RPC 消息
- `POST /upload` — multipart 二进制上传，字段名为 `file`，写入工作区根目录

如需单独调试某个传输，可通过 `--transport streamable-http` 或 `--transport sse` 启动。

## 命令行参数

```
office-automation [options] <workspace>

<workspace>            工作区目录（必填）
-H, --host <host>      监听地址（默认 127.0.0.1）
-p, --port <port>      监听端口（默认 3000）
--transport <transport>  MCP 传输协议（默认 all，可选 streamable-http 或 sse）
--late-binding         使用晚绑定（IDispatch），默认早绑定（gencache.EnsureDispatch）
```

## 文档管理器

`DocumentManager` 维护已打开文档的引用，以文档 ID 为 key 存储 COM 对象。工具模块通过 `document_manager` 单例访问。

### 文档 ID 生成规则

由 `generate_doc_id()` 生成（`src/office_automation/doc_id.py`）：
1. 中文转拼音（pypinyin，无声调）
2. 小写
3. 去除非字母数字字符（保留空格）
4. 空格转连字符
5. 合并多个连字符
6. 去除首尾连字符

示例：`"测试文档 2024"` → `"ceshiwendang-2024"`

## 读取窗口

`ReadWindow`（`src/office_automation/read_window.py`）追踪每个文档已读取的段落编号。

**数据结构**：有序数组 + 二分查找（`bisect` 模块）
- `add_batch()` — 批量插入，自动去重
- `has()` — O(log n) 查找
- `invalidate(from_index)` — 移除 >= from_index 的所有元素，O(1) 截断
- `list()` — 返回所有已读索引

ReadPage 读取后自动更新窗口。

## 工具

每个工具位于 `src/office_automation/tools/` 下独立文件，通过 `register(mcp, workspace)` 注册。所有索引从 1 开始。

| 名称 | 文件 | 说明 |
|------|------|------|
| `list_workspace` | `list_workspace.py` | 递归列出工作区中的所有文件 |
| `open_document` | `open_document.py` | 打开 Word 文档并存入文档管理器 |
| `close_document` | `close_document.py` | 关闭 Word 文档并释放 COM 引用 |
| `read_page` | `read_page.py` | 按页面范围读取文档，输出 XML-like 树（含段落、图片、表格）；COM 互操作 + 调用 xml/ 包 |
| `export_open_xml` | `read_page.py` | 导出页面范围的原始 WordOpenXML（Flat OPC 格式），用于格式调试 |
| `run_script` | `run_script.py` | 执行自定义 Python，暴露 `doc`（COM 对象）和 `bench`（per-document 存储） |
| `upload_file` | `upload_file.py` | 兼容小文件上传（base64），只写入工作区根目录 |
| `workspace-file` | `workspace_file.py` | 以资源方式下载工作区文件，二进制内容不入 LLM 上下文 |

### 路径安全

`open_document` 和 `workspace-file` 资源共用 `_security.safe_workspace_path()` 做路径解析，拒绝逃逸工作区目录的相对路径。上传入口不接收路径，只清洗文件名并写入工作区根目录；重名文件自动追加数字后缀。

### RunScript

`bench` 是每个文档独立的 `{}` 对象，可在多次调用间持久化存储数据。`doc` 是 Word COM 对象，可直接调用 Word API。

示例：
```python
# 获取段落数
result = doc.Paragraphs.Count

# 在 bench 中存储数据
bench["page_count"] = doc.BuiltInDocumentProperties("Number of Pages").Value
result = bench
```

## 资源

每个资源位于 `src/office_automation/resources/` 下独立文件。

| 类型 | URI | 文件 | 说明 |
|------|-----|------|------|
| 资源模板 | `screenshot://{document}/{pages}` | `page_screenshot.py` | 按页面范围截图，返回 base64 PNG |
| 静态资源 | `prompt://{name}.md` | `prompts.py` | 每个 `.md` 文件注册为独立资源 |
| 资源模板 | `workspace-file://{path}` | `workspace_file.py` | 读取工作区文件，返回原始字节 |

流程：Word 导出 PDF → pdf2image 转 PNG → 返回 base64 blob。

## 依赖

- `mcp[cli]` — MCP 协议 SDK（FastMCP）
- `pywin32` — Windows COM 自动化（仅 `tools/` 中 COM 相关模块需要）
- `pypinyin` — 中文转拼音
- `pdf2image` — PDF 转图片（依赖 poppler CLI）

`xml/` 包为纯 Python（仅 stdlib），无需 Windows 环境即可独立测试。

## 模块系统

Python 3.10+，源码位于 `src/office_automation/`，通过 `uv run` 执行。
