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
uv run office-automation .     # 运行服务器（当前目录作为工作区，默认监听 /mcp，并保留 /sse）
uv run mcp dev src/office_automation/__main__.py  # MCP Inspector 调试
```

## 非 Windows 开发验证

本项目的 Office COM 能力依赖 Windows `pywin32`。在 Linux/macOS 上直接 `uv run` 可能因为 `pywin32` 无可用 wheel 而失败；做平台无关代码检查时，可用隔离依赖环境绕开项目依赖解析：

```bash
uv run --no-project \
  --with 'mcp[cli]==1.27.2' \
  --with 'pypinyin>=0.53.0' \
  --with 'pdf2image>=1.17.0' \
  python -m compileall -q src
```

若需要在非 Windows 环境验证 HTTP 路由、参数解析或 ASGI 启动路径，可在临时脚本中向 `sys.modules` 注入空的 `win32com` / `win32com.client` stub；只验证协议与路由，不调用 Word COM。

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

**注意**: 
对于 Claude Code，每个 commit message 末尾必须包含 `Co-Authored-By` trailer。模型名称需要参考运行环境提示中的 `You are powered by the model <实际的模型名称>`，不应该无脑认为自己是 `Claude Opus 4.8`。

对于 Codex，每个 commit message 末尾也必须包含 `Co-Authored-By` trailer，使用当前 Codex 模型身份。例如：Co-Authored-By: GPT-5.5 <codex@openai.com>

## 架构文档

项目架构记录在 [`docs/arch.md`](docs/arch.md)。当项目结构、模块划分、传输方式等发生变化时，需同步更新该文档。

## 模块设计文档

| 模块 | 文档 | 说明 |
|------|------|------|
| ReadPage | [`docs/read_page.md`](docs/read_page.md) | 页面读取工具完整设计：XML 解析流水线、CSS 样式系统、图片处理、输出格式 |

## 提示词撰写原则

`prompts/` 下的提示词是给最终使用 harness 的 AI 模型看的，不是给开发者看的。我们构建的是一套底层基础设施（harness），提示词是基础设施之上的用户手册。

**核心原则：屏蔽设计细节。** 提示词中不应出现任何 harness 实现层面的信息——安全机制、协议细节、性能特征、内部架构。这些对使用者而言全是噪音。

打个比方：体制内的员工不需要明白体制是怎么运转的。他们只需要知道：自己的职责是什么、能做什么、以及做事的最佳实践。至于体制内部的流程、防护、边界，应该在工作流设计里自然约束，而不是写到员工手册里。

**应该写的内容**：
- 工具能完成什么（用户视角）
- 参数是什么、怎么传
- 领域知识（如 Word 排版规则、COM 对象使用技巧）
- 常见陷阱和最佳实践

**不应该写的内容**：
- "含路径穿越防护"——这是 harness 的安全机制，使用者不需要知道
- "使用 MCP 资源方式返回"——这是传输协议，使用者不需要知道
- "内容不会灌入 LLM 上下文"——这是 harness 对使用者的善意，就像不会在菜单上写"本餐厅使用的食材已通过食品安全检测"

这条原则也适用于后续新增的 skills。

## references 文件夹

存放开发过程中需要参考的技术文档、规范说明等资料。这些文件是辅助开发的参考资料，不应作为源代码的一部分进行编译或部署。
