# ReadPage 模块设计文档

## 概述

`read_page` 工具读取 Word 文档页面，输出 XML-like 树结构。模块由两部分组成：

- **`tools/read_page.py`**（~260 行）：COM 互操作 + MCP 注册，Windows 平台必需
- **`xml/` 包**（8 文件，~500 行）：OpenXML 解析与渲染，纯 Python stdlib，跨平台可测试

### 数据流

```
Word COM 对象
  │
  ├─ find_page_boundaries()      ← COM: 遍历段落探测页码
  │   └─ 返回 [(page, charStart, charEnd, startParaIdx), ...]
  │
  ├─ doc.Range(start, end).WordOpenXML  ← COM: 导出 Flat OPC
  │
  ▼
parse_flat_opc()                  ← xml/flat_opc.py
  │
  ├─ xml_parts: {"/word/document.xml": <Element>, ...}
  └─ binary_parts: {"/word/media/image1.png": (type, bytes), ...}
  │
  ▼
resolve_heading_levels()          ← xml/styles.py
resolve_hyperlinks()              ← xml/flat_opc.py
_resolve_media_parts()            ← xml/flat_opc.py
  │
  ▼
parse_paragraph() / parse_table() ← xml/paragraph.py, xml/table.py
  │
  ▼
build_output()                    ← xml/render.py
  │
  └─ 返回 XML-like 字符串
```

## 文件清单

### tools/read_page.py — COM 互操作 + MCP 注册

| 符号 | 说明 |
|------|------|
| `_inline_shapes` | 全局图片缓存：`{doc_id: {rid: (content_type, data)}}` |
| `WD_ACTIVE_END_PAGE_NUMBER` | Word COM 常量 (值为 3)，用于获取段落所在页码 |
| `find_page_boundaries(doc, from_page, to_page)` | COM 互操作：遍历 `doc.Paragraphs`，通过 `Range.Information(WDAEPN)` 探测页码范围 |
| `register(mcp, _workspace)` | 注册 1 个 MCP 资源 + 2 个 MCP 工具（见下方） |

**注册的 MCP 资源/工具：**

| 类型 | URI/名称 | 说明 |
|------|----------|------|
| Resource | `inline-shape://{document}/{rid}` | 通过 rid 返回缓存的图片二进制数据 |
| Tool | `read_page` | 按页码范围读取，返回 XML-like 树 |
| Tool | `export_open_xml` | 导出页面范围的原始 `WordOpenXML`（Flat OPC），用于格式调试 |

### xml/ 包 — 平台无关的 OpenXML 解析渲染

| 文件 | 职责 | 导出符号 |
|------|------|----------|
| `constants.py` | 命名空间 `NS`、rPr 过滤标签集 | `NS`, `_NON_RENDERING_RPR_TAGS`, `_SEMANTIC_RPR_TAGS`, `_NON_RENDERING_RFONTS_ATTRS` |
| `types.py` | 数据结构 | `RunInfo`, `ParagraphInfo`, `CellInfo`, `TableInfo`, `InlineShapeInfo`, `FlatOpc` |
| `flat_opc.py` | Flat OPC 解析、关系解析 | `parse_flat_opc()`, `resolve_hyperlinks()`, `_resolve_media_parts()` |
| `styles.py` | 样式注册表、标题级别解析 | `StyleRegistry`, `resolve_heading_levels()`, `_camel_to_kebab()` |
| `runs.py` | 运行级解析：属性提取、图片提取、文本渲染 | `render_run_text()`, `_extract_image_from_run()`, `_parse_run()`, `_collect_run()` 等 |
| `paragraph.py` | 三段式段落解析 | `parse_paragraph()` |
| `table.py` | 表格解析 | `parse_table()` |
| `render.py` | 输出 XML 渲染 | `render_paragraph_html()`, `build_output()` |

### 依赖关系

```
constants.py (leaf)
types.py (leaf)
styles.py → constants, types
runs.py → constants, types
paragraph.py → constants, runs, styles, types
table.py → constants, paragraph, styles, types
flat_opc.py → constants, types
render.py → runs, styles, types
```

无循环依赖。`xml/` 包不依赖任何 COM 或 Windows 专用库。

## 核心数据结构

### RunInfo
```python
@dataclass
class RunInfo:
    text: str                     # 文本内容
    bold: bool = False
    italic: bool = False
    underline: bool = False
    subscript: bool = False
    superscript: bool = False
    style_class: str = ""         # CSS 类名；"" = 继承段落基类
```

### ParagraphInfo
```python
@dataclass
class ParagraphInfo:
    index: int                    # 1-based 段落序号
    page: int                     # 所在页码
    runs: list[RunInfo]           # 合并后的 runs
    outline_level: int            # -1=正文, 0-8=标题 1-9
    align: str = ""               # 对齐方式
    hyperlinks: dict[int, str]    # run_index → URL
    inline_shapes: list[InlineShapeInfo]
    style_class: str = ""         # 段落多数样式
```

### InlineShapeInfo
```python
@dataclass
class InlineShapeInfo:
    run_index: int                # 段落内 run 插入位置
    rid: str                      # 关系 ID（如 "rId7"）
    width: int = 0                # 内部保存原始 EMU，输出为 pt
    height: int = 0               # 内部保存原始 EMU，输出为 pt
```

### StyleRegistry

```python
@dataclass
class StyleRegistry:
    _fp_to_class: dict[frozenset, str]   # 属性指纹 → 类名
    _class_to_props: dict[str, dict]     # 类名 → CSS 属性
    _next: int = 1                        # 自增计数器

    def get_or_create(self, props: dict) -> str  # 注册样式，返回类名
    def render_style_block(self) -> str           # 生成 <style> 块
```

**用途**：单次 `read_page` 调用中跨页面共享。相同 CSS 属性指纹在多个页面间共用同一类名（如 `c1`, `c2`）。这些类名是工具生成的输出伪类，只用于压缩 XML-like 返回文本，不是 Word 样式集或文档样式名。Paragraph 级别取多数 runs 的样式作为基类，匹配的 runs 的 `style_class` 清空以减少 `<span>` 嵌套。

## 三段式段落解析

`parse_paragraph()` 是核心解析函数，采用三阶段流水线：

### Phase 1 — 收集原始 runs

遍历 `<w:p>` 的直接子元素：
- `<w:r>` → 调用 `_collect_run()`：提取图片（如果有 `<w:drawing>`），解析文本，计算 CSS 属性
- `<w:hyperlink>` → 拆解内部 `<w:r>`，绑定 URL

**注意**：仅含有图片（无 `<w:t>` 文本）的 `<w:r>` 只产生 `InlineShapeInfo`，不加入 `raw_runs`。其 `run_index` 设为 `len(raw_runs)`，即"虚拟插入点"。

### Phase 2 — 合并连续 runs

按以下条件合并连续的 `raw_runs`：
1. CSS 属性指纹相同（`frozenset(props.items())`）
2. URL 相同
3. 语义格式相同（粗体、斜体、下划线、上下标）

合并后的 runs 通过 `StyleRegistry.get_or_create()` 获取工具生成的伪类名。

图片的 `run_index` 通过 `old_to_new` 映射重定向到合并后的索引。若 `old_to_new` 为空（纯图片段落），默认为 0。

### Phase 3 — 确定段落基类

统计 `merged_runs` 中所有非空 `style_class`，取多数类作为段落的 `style_class`。匹配的 runs 清空 `style_class`，避免生成无意义的 `<span class="...">`。

## 图片处理

### 提取（`_extract_image_from_run`）

支持三种图片格式：
1. **DrawingML** (`<w:drawing>` → `<wp:inline>` / `<wp:anchor>`)：现代格式
2. **VML** (`<w:pict>` → `<v:imagedata>`)：旧版格式

从 `<wp:extent cx="..." cy="...">` 提取原始 EMU 值。若 `wp:extent` 不存在或全 0，回退到 `<a:ext>` (位于 `pic:spPr/a:xfrm`)。内部保留 EMU，渲染输出时统一换算为 pt。

图片二进制数据存于 `_inline_shapes` 全局缓存，通过 MCP 资源 `inline-shape://{document}/{rid}` 访问。

### 渲染

```xml
<!-- 原始输出（修复前） -->
<img rid="rId7" width="4" height="4"/>

<!-- 修复后 -->
<img src="inline-shape://doc-id/rId7" width="343.05pt" height="315.9pt"/>
```

- `document` 参数从 `build_output()` → `render_paragraph_html()` 逐级传递
- 当 `document` 为空字符串时回退到 `rid` 属性（向后兼容）

### 图片位置保持

图片通过 `run_index` 插在 runs 之间，`render_paragraph_html()` 按 `max(len(runs), max(run_index+1))` 遍历，确保图片出现在正确的文本位置之间。

## CSS 样式系统

### 属性提取（`_extract_rpr_props`）

从 `<w:rPr>` 提取 CSS 相关属性：

| 类别 | 处理方式 | 示例 |
|------|----------|------|
| 语义标签 | 跳过（转为 HTML 语义标签） | `w:b` → `<b>`, `w:i` → `<i>`, `w:u` → `<u>`, `w:vertAlign` → `<sup>/<sub>` |
| 非渲染标签 | 跳过 | `rPrChange`, `ins`, `del`, `rStyle` |
| 字体 | 转为 `rFonts-*` CSS 属性 | `rFonts-ascii: "Times New Roman"` |
| 颜色 | `#RRGGBB` | `color: #0000FF` |
| 字号/尺寸 | 统一转为 pt | `sz: 12pt`, `spacing: 1.2pt` |
| 其他 | 直接映射 | `highlight: yellow` |

`hint` 属性（w:rFonts 上）被过滤，不影响视觉渲染。`noProof` 等无 val 的布尔型标签被跳过。

### 属性合并（`_effective_rpr_props`）

段落级 `<w:pPr><w:rPr>` 提供默认值，run 级 `<w:r><w:rPr>` 覆盖。`dict(para_props).update(run_props)` 确保 run 级优先。

### 类名去重

`StyleRegistry` 使用 `frozenset(props.items())` 作为指纹，相同属性集合共享同一伪类名。跨页面、跨段落均适用。伪类名只在当前 `read_page` 输出中有意义，不对应 Word 的 `doc.Styles(...)`。

### CSS 渲染

```html
<style>
    c1 { r-fonts-ascii: "Times New Roman"; sz: 12pt; sz-cs: 12pt }
    c2 { r-fonts-east-asia: "宋体"; sz: 12pt; sz-cs: 12pt }
</style>
```

属性名经过 `_camel_to_kebab()` 转换（camelCase → kebab-case）。`<style>` 块位于 `<document>` 下、所有 `<page>` 之前。

## 输出格式

```xml
<document>
  <style>
    c1 { ... }
  </style>
  <page number="1" align="center">
    <heading index="1" level="1" class="c1" align="left">标题文本</heading>
    <para index="2">正文内容</para>
    <para index="3"><img src="inline-shape://doc/rId7" width="343.05pt" height="315.9pt"/></para>
    <br index="4"/>
    <table index="1" rows="2" cols="3">
      <tr>
        <td>
          <para index="5">单元格内容</para>
        </td>
      </tr>
    </table>
  </page>
</document>
```

- `<heading>` 支持 `<heading>...</heading>` 嵌套（`close_to_level()` 逻辑）
- `index` 为 1-based 段落序号，`level` 为 1-based 标题层级
- 空段落以 `<br/>` 自闭合标签表示
- `align` on `<page>` 为页面多数对齐；偏离的段落可覆盖
- `class` 引用 `<style>` 块中的类名

## 页面边界检测

`find_page_boundaries()` 是唯一的 COM 互操作函数：

```
for para in doc.Paragraphs:
    page = para.Range.Information(WD_ACTIVE_END_PAGE_NUMBER)
    # 检测页面变化，记录字符范围边界
```

返回列表：`[(page_num, char_start, char_end, start_para_index), ...]`

页面切换时 `char_start`/`char_end` 用于 `doc.Range()` 导出该页的 WordOpenXML。`start_para_index` 用于恢复段落索引计数。

## 内联图片缓存

`_inline_shapes: dict[str, dict[str, tuple[str, bytes]]]`：
- 外层 key：`document` ID
- 内层 key：`rid`（关系 ID）
- 值：`(content_type, binary_data)`

每次 `read_page` 调用时，`_resolve_media_parts()` 解析 rels 映射，新的图片二进制数据追加到缓存。同一文档的图片跨页面共享。

## 平台独立性

| 模块 | Windows 依赖 | Linux 可测试 |
|------|-------------|-------------|
| `xml/constants.py` | 无 | ✓ |
| `xml/types.py` | 无 | ✓ |
| `xml/flat_opc.py` | 无 | ✓ |
| `xml/styles.py` | 无 | ✓ |
| `xml/runs.py` | 无 | ✓ |
| `xml/paragraph.py` | 无 | ✓ |
| `xml/table.py` | 无 | ✓ |
| `xml/render.py` | 无 | ✓ |
| `tools/read_page.py` | COM (`doc.Paragraphs`, `Range.Information`, `WordOpenXML`) | ✗ |

`xml/` 包仅依赖 Python stdlib (`xml.etree.ElementTree`, `dataclasses`, `collections`, `html`, `base64`)。

### Linux 上测试 xml/ 包

```bash
# 1. 准备工作：从 Windows 导出 WordOpenXML
#    在 Windows 上运行 export_open_xml 工具，保存输出为 test.opc.xml

# 2. Linux 上直接测试解析
python3 -c "
from office_automation.xml import parse_flat_opc, parse_paragraph, build_output, StyleRegistry, NS
# ... 完整流水线 ...
"
```

无需 `pywin32` 或 COM 环境。
