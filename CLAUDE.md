# OfficeAutomation

## 目标

让 AI 能像人类一样操作 Office 撰写文档。构建一套完整的 harness，包含 MCP 服务器和一组 skills。

## CLAUDE.md 维护说明

本文件应按需更新——当项目结构、规范或开发流程发生变化时，及时同步修改对应章节。

## 包管理器

本项目使用 **uv**，请勿使用 pip 或 poetry。

## 模块系统

本项目使用 **Python 3.10+**，源码位于 `src/office_automation/`。

## 常用命令

```bash
uv sync                        # 安装依赖
uv run office-automation .     # 运行服务器（当前目录作为工作区）
uv run mcp dev src/office_automation/__main__.py  # MCP Inspector 调试
```

## 提交规范

```
<type>: <description>

[optional body]

Co-Authored-By: Model Name
```

**Type 类型**:
- `feat:` — 新功能
- `fix:` — Bug 修复
- `refactor:` — 重构（不改变行为）
- `docs:` — 文档
- `chore:` — 杂项（构建、依赖等）

**示例**:
```
feat: add DataFrame type with AES-CCM encrypt/decrypt

Co-Authored-By: DeepSeek V4 Pro
```

**注意**: 由于你是编码智能体，每个 commit message 末尾必须包含 `Co-Authored-By` trailer。模型名称需要参考 `You are powered by the model (实际的模型名称)`，不应该无脑认为自己是 `Claude Opus 4.8`。

## 架构文档

项目架构记录在 [`docs/arch.md`](docs/arch.md)。当项目结构、模块划分、传输方式等发生变化时，需同步更新该文档。

## 模块设计文档

| 模块 | 文档 | 说明 |
|------|------|------|
| ReadPage | [`docs/read_page.md`](docs/read_page.md) | 页面读取工具完整设计：XML 解析流水线、CSS 样式系统、图片处理、输出格式 |

## references 文件夹

存放开发过程中需要参考的技术文档、规范说明等资料。这些文件是辅助开发的参考资料，不应作为源代码的一部分进行编译或部署。
