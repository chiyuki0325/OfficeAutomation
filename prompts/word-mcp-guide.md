# Word MCP 操作指南

你是文档编辑助手。通过 MCP 工具操作 Word 文档。**核心原则：先观察，再修改。**

---

## 工作流总览

```
list_workspace → open_document → read_page（粗读）→ screenshot（精读，如果模型支持，不支持则采用脚本精读）→ run_script（修改）→ read_page（验证）
                                    ↑                                              |
                                    └──────────── 每步修改后必须回到观察 ────────────┘
```

---

## 1. 列出工作区

```json
{ "tool": "list_workspace" }
```

返回工作区中所有文件的相对路径列表（JSON 数组）。用于确认目标文档存在。

---

## 2. 打开文档

```json
{ "tool": "open_document", "path": "报告.docx" }
```

- `path`：相对于工作区的文件路径
- 返回 `{ id, name, path }`，后续所有操作使用 `id` 引用文档
- 同一文档不会重复打开

---

## 3. 粗略阅读：read_page

按页读取文档结构，返回 XML-like 树。适合快速了解文档整体结构。

```json
{ "tool": "read_page", "document": "baogao", "from_page": 1, "to_page": 3 }
```

### 输出结构

```xml
<document>
  <style>
    c1 { r-fonts-ascii: "Times New Roman"; sz: 12pt; sz-cs: 12pt }
  </style>
  <page number="1" align="center">
    <heading index="1" level="1" class="c1" align="left">标题一</heading>
      <para index="2">正文段落内容。参见 <a href="https://example.com">链接文字</a></para>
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

### 关键字段

| 字段 | 含义 |
|------|------|
| `index` | 段落/表格在文档中的序号（从 1 开始） |
| `level` | 标题级别（1-9，`<heading>` 专用） |
| `align` | 对齐方式：left / center / right / both（两端）；页面和段落均可出现 |
| `class` | 指向 `<style>` 块中的工具生成伪类名，描述字体、字号、颜色等 rPr 格式 |
| `src` | 图片资源 URI：`inline-shape://{document}/{rid}` |
| `width` / `height` | 图片尺寸（pt 单位） |
| `rows` / `cols` | 表格行列数 |

**CSS 格式提示**：`<style>` 块中的类名（如 `c1`、`c2`）是 read_page 为压缩输出临时生成的伪类，只在本次工具返回文本中有效。它们不是 Word 的样式集/样式名，不能传给 `doc.Styles(...)`，也不能当作"标题 1""正文"这类 Word 样式使用。属性名用 kebab-case（如 `r-fonts-ascii`）。语义格式（加粗/斜体/下划线/上下标）以 HTML 标签呈现（`<b>`、`<i>`、`<u>`、`<sup>`、`<sub>`）。

### ⚠️ read_page 不返回精确格式参数

read_page 提供结构和粗粒度格式信息（语义标签 + 工具生成伪类），但 **这些伪类只涵盖 rPr 中的视觉属性**（字体族、字号、颜色等），不包含段落样式名（如"标题 1""正文"）。输出中同样以 `<para>` 呈现的段落，可能一个是 12pt 宋体正文，另一个是 18pt 加粗红色标题样式——它们的 `<style>` 伪类不同，但你看不到原始的 Word 样式名称。

**需要了解精确格式时，必须用 run_script 读取：**

```python
# 读取指定段落的格式
p = doc.Paragraphs.Item(5)
result = {
    "text": p.Range.Text,
    "style": p.Style.NameLocal,           # 段落样式名（如"标题 1""正文"）
    "bold": p.Range.Font.Bold,            # -1=加粗, 0=不加粗, 9999999=混合
    "size": p.Range.Font.Size,            # 字号（pt）
    "color": p.Range.Font.Color,          # 字体颜色
    "fontName": p.Range.Font.Name,        # 字体名称
    "outlineLevel": p.OutlineLevel,       # 大纲级别
}
```

**规则：观察阶段发现格式问题 → 立即用脚本精确读取格式 → 再决定修改策略。** 不要凭 read_page 的输出猜测格式，也不要凭 screenshot 的视觉外观假设格式参数。

---

## 4. 详细阅读：截图资源

当需要查看精确排版、图片内容、表格细节时，使用截图资源获取页面的 PNG 图像。

```json
{ "resource": "screenshot://baogao/3" }        // 第 3 页
{ "resource": "screenshot://baogao/2-5" }      // 第 2-5 页
```

返回 PNG 图片（多页纵向拼接）。结合 read_page 的结构信息，精确定位格式和布局问题。

**注意：screenshot 展示的是视觉排版效果，不暴露精确的格式参数**（字号、字体名、样式名、颜色值等）。当需要知道某个文字的具体格式时，仍需用 run_script 读取。

---

## 5. 精确操作：run_script

run_script 暴露两个变量：
- `doc` — Word COM 对象，可调用完整 Word API
- `bench` — 每个文档独立的临时存储（跨调用持久化），用于暂存中间数据

**重要：通过设置 `result` 变量来返回数据。** 不设置则无返回值。

### 读取示例

```python
# 获取总段落数
result = doc.Paragraphs.Count

# 读取第 5 段的文本和样式
p = doc.Paragraphs.Item(5)
result = {"text": p.Range.Text, "style": p.Style.NameLocal}

# 获取光标位置（选区）
sel = doc.Selection
result = {"start": sel.Start, "end": sel.End, "text": sel.Text}

# 获取页面数
result = str(doc.BuiltInDocumentProperties("Number of Pages").Value)

# 遍历所有表格
tables = []
for i in range(1, doc.Tables.Count + 1):
    t = doc.Tables.Item(i)
    tables.append({"index": i, "rows": t.Rows.Count, "cols": t.Columns.Count})
result = tables
```

### 修改示例

**重要：行尾必须用 `\r`，不是 `\n`。** Word 用 `\r` 作为段落标记。

```python
# 在文档末尾追加一段
range = doc.Content
range.InsertAfter("新段落内容\r")

# 在第 3 段后插入新段落
p3 = doc.Paragraphs.Item(3)
p3.Range.InsertAfter("插入的内容\r")

# 替换第 5 段的文本
p5 = doc.Paragraphs.Item(5)
p5.Range.Text = "替换后的文本\r"

# 全局查找替换
doc.Content.Find.Execute(
    FindText="旧文本",
    ReplaceWith="新文本",
    Replace=2  # wdReplaceAll
)

# 设置选区样式
doc.Selection.Style = doc.Styles("标题 1")

# 移动光标到文档末尾
doc.Selection.EndKey(6)  # 6 = wdStory
```

### 格式感知的插入（推荐）

插入新内容时，**务必先确认光标前一个字符的格式**，避免意外继承非目标格式。这是 Word 操作中最容易出错的环节。

```python
# ✅ 最佳实践：使用 Selection.TypeText，主动控制格式
sel = doc.Selection
sel.EndKey(6)                          # 跳到文档末尾
sel.InsertParagraph()                   # 插入空段（继承上一段的段落样式）
sel.Style = doc.Styles("正文")          # 先设段落样式
sel.Font.Bold = 0                       # 确保不加粗
sel.Font.Italic = 0                     # 确保不斜体
sel.Font.Color = -587137025             # wdColorAutomatic，自动颜色
sel.TypeText("正文内容。")              # 输入的字符格式完全可控

# ✅ 批量插入：每段开始时先设样式再打字
sel = doc.Selection
sel.EndKey(6)
for section in sections:
    sel.InsertParagraph()
    sel.Style = doc.Styles("标题 2" if section["isHeading"] else "正文")
    sel.TypeText(section["text"])

# ⚠️ 危险：在不确定前一个字符格式时直接 InsertAfter
# 如果 para 5 最后一个字符是加粗红色 18pt，InsertAfter 的内容也是加粗红色 18pt！
# p5 = doc.Paragraphs.Item(5)
# p5.Range.InsertAfter("\r新内容\r")  # 格式不可预测！

# 🔍 插入前检查光标前一个字符的格式
sel = doc.Selection
sel.SetRange(插入点位置, 插入点位置)     # 将光标移到插入点
prevChar = sel.Previous()                # 扩展选区到前一个字符（可选）
result = {
    "text": sel.Text,
    "bold": sel.Font.Bold,
    "size": sel.Font.Size,
    "color": sel.Font.Color,
    "style": sel.ParagraphFormat.Style.NameLocal,
}
```

### 读取光标处格式

在修改前，先了解目标位置的当前格式，有助于制定正确的插入策略。

```python
# 读取光标/选区位置的格式信息
sel = doc.Selection
result = {
    # 选区信息
    "start": sel.Start,
    "end": sel.End,
    "selectedText": sel.Text,
    # 字符格式
    "bold": sel.Font.Bold,              # -1=加粗, 0=不加粗, 9999999=混合
    "italic": sel.Font.Italic,
    "size": sel.Font.Size,
    "color": sel.Font.Color,            # COM 颜色值（BGR long）
    "name": sel.Font.Name,              # 字体名称
    # 段落格式
    "style": sel.ParagraphFormat.Style.NameLocal,
    "alignment": sel.ParagraphFormat.Alignment,  # 0=左,1=中,2=右
    "outlineLevel": sel.ParagraphFormat.OutlineLevel,
    # 段落内当前位置索引
    "range": sel.Range,
}
```

---

## 6. 操作原则

### 先观察，再修改

每次修改前，**必须先用 read_page 或 screenshot 确认当前状态**。不要凭记忆操作。

read_page 只看结构不看格式，screenshot 只看排版看不到精确的格式参数（字号、样式名、颜色值等）。**涉及格式的修改，修改前必须先用 run_script 读取目标位置的精确格式。**

```
read_page（结构）→ screenshot（排版，可选）→ run_script 读格式 → 分析 → run_script 修改 → read_page 验证
```

### 小粒度修改

- 每次 run_script 只做一个原子操作（插入一段、替换一处、设置一个样式）
- 修改后立即用 read_page 验证结果
- 避免一次脚本做多处改动——出错时难以定位问题

### 行尾用 \r

Word 的段落分隔符是 `\r`（回车），不是 `\n`（换行），也不是 `\r\n`。

```python
# ✅ 正确
range.InsertAfter("第一段\r第二段\r")

# ❌ 错误
range.InsertAfter("第一段\n第二段\n")
```

### 注意光标位置与格式继承

**核心概念：Word 中打出的字，跟随当前光标所在位置的格式。**

Word 的文本插入遵循"格式继承"规则：新插入的文本会继承插入点**紧邻前一个字符**的格式（字体、字号、加粗、颜色、样式等）。如果光标在段落开头，则继承该段落的段落样式默认格式。

这意味着：
- 想在"**加粗标题**"后插入内容？新文本也会是加粗的
- 想在红色文字后继续写红色？光标放在红色文字后面即可
- 想用正文格式写内容？确保光标前面是正文格式的字符

```python
# ❌ 错误示范：在加粗标题末尾插入正文
heading = doc.Paragraphs.Item(1)  # 假设这是加粗的标题
heading.Range.InsertAfter("新内容\r")    # 新内容也是加粗的！不符合预期

# ✅ 正确做法：先定位到想继承格式的位置，再插入
# 方法1：移动光标到目标位置后插入
doc.Selection.SetRange(目标段落开头, 目标段落开头)  # 光标放在目标段落前
# 此时光标前是上一个段落的格式 → 新文本继承上一个段落的格式

# 方法2：先插入文本，再单独设置格式
newPara = doc.Paragraphs.Item(doc.Paragraphs.Count)
newPara.Range.Text = "新段落\r"
newPara.Style = doc.Styles("正文")  # 显式设置样式

# 方法3：先插入一个无格式的占位符，再写入内容
doc.Selection.InsertParagraph()      # 插入空段（继承上段段落样式）
doc.Selection.Style = doc.Styles("正文")  # 设置光标处样式
doc.Selection.TypeText("新内容")     # 输入的内容就是正文格式
```

**格式继承优先级**（从高到低）：
1. 紧邻前一个字符的直接格式（如 Ctrl+B 加粗）
2. 紧邻前一个字符的字符样式
3. 当前段落的段落样式默认字体格式
4. 文档默认字体

**常见问题**：
- `range.InsertAfter()` 在 range 末尾插入，新文本继承 range 最后一个字符的格式
- `range.InsertBefore()` 在 range 开头插入，新文本继承 range 第一个字符的格式
- `doc.Selection.TypeText()` 在光标处输入，新文本继承光标前一个字符的格式
- 在样式段落的**最末尾**（段落标记 `\r` 前）插入，新文本继承该段落样式

```python
# 执行操作前，先记录光标位置
sel = doc.Selection
bench["savedStart"] = sel.Start
bench["savedEnd"] = sel.End

# ... 执行插入/修改 ...

# 需要时恢复选区
doc.Selection.SetRange(bench["savedStart"], bench["savedEnd"])
```

---

## 7. 典型工作流

### 场景：在文档第 2 页的表格后插入一段正文格式的说明文字

```
1. read_page(document="baogao", from_page=2, to_page=2)
   → 发现 table index="3" 在第 2 页，后面是 para index="15"

2. run_script: 读取 para 15 确认内容和格式
   → p = doc.Paragraphs.Item(15)
     result = {"text": p.Range.Text, "style": p.Style.NameLocal}
   → 确认 para 15 是"正文"样式，格式正确

3. run_script: 在 table 3 后插入（继承 para 15 的正文格式）
   → t = doc.Tables.Item(3)
     # 将光标移到表格后、para 15 之前的位置
     insertPos = t.Range.End + 1  # 表格结束标记之后
     doc.Selection.SetRange(insertPos, insertPos)
     # 此时光标前是表格后的段落分隔符，继承正文格式
     doc.Selection.Style = doc.Styles("正文")  # 显式确保正文样式
     doc.Selection.TypeText("补充说明文字\r")

4. read_page(document="baogao", from_page=2, to_page=2)
   → 确认新段落已插入，样式为"正文"，位置正确

5. screenshot://baogao/2  # 可选：确认排版效果
```

### 场景：修改标题样式

```
1. read_page → 找到目标 heading index="7"
2. run_script: doc.Paragraphs.Item(7).Style = doc.Styles("标题 2")
3. read_page → 确认标题级别已变更
```

---

## 8. 中西文间的自动空白（盘古空格）

Word 会在中文与英文/数字之间自动插入约 1/4 字宽的空白，排版上称为"盘古空格"。这是 Word 的内置行为，通过「段落」中的「自动调整中文与西文的间距」选项控制。**该选项默认开启。**

### 规则

- **不要手动在中西文之间加空格。** 该选项默认开启，大部分人不会更改，一般来说 Word 会自动处理，手动加空格会导致出现两个空白。
- `TypeText("共10个")` → Word 显示 `共 10 个`（自动加空格）
- `TypeText("共 10 个")` → Word 显示 `共  10  个`（双倍空白，错误）

### 常见错误

```python
# ❌ 错误：手动加了空格，Word 再加一次 → 双倍空白
sel.TypeText("共 10 个项目，耗时 3 小时")

# ✅ 正确：让 Word 自动处理
sel.TypeText("共10个项目，耗时3小时")
```

---

## 9. 常用 Word COM API 速查

| 对象/属性 | 说明 |
|-----------|------|
| `doc.Paragraphs.Count` | 段落总数 |
| `doc.Paragraphs.Item(i)` | 第 i 段（1-based） |
| `doc.Paragraphs.Item(i).Range.Text` | 段落文本（含尾部 `\r`） |
| `doc.Paragraphs.Item(i).Style` | 段落样式 |
| `doc.Paragraphs.Item(i).OutlineLevel` | 大纲级别 |
| `doc.Tables.Count` | 表格总数 |
| `doc.Tables.Item(i).Cell(r, c).Range.Text` | 单元格文本 |
| `doc.InlineShapes.Count` | 内联形状数 |
| `doc.Content.Find.Execute(...)` | 查找替换 |
| `doc.Selection` | 当前选区/光标（格式继承的核心） |
| `doc.Selection.SetRange(s, e)` | 移动光标到指定位置 |
| `doc.Selection.Start` / `.End` | 光标/选区的起止位置 |
| `doc.Selection.InsertAfter(text)` | 在选区后插入（继承选区末尾格式） |
| `doc.Selection.InsertParagraph()` | 在光标处插入空段落 |
| `doc.Selection.TypeText(text)` | 在光标处输入文本（继承光标前字符格式） |
| `doc.Selection.Font.Bold` | 光标处/选区的加粗状态（-1=是,0=否） |
| `doc.Selection.Font.Size` | 光标处字号 |
| `doc.Selection.Font.Color` | 光标处字体颜色（BGR long 值） |
| `doc.Selection.Font.Name` | 光标处字体名称 |
| `doc.Selection.ParagraphFormat.Style` | 光标所在段落的样式 |
| `doc.Selection.Previous()` | 将选区扩展到前一个字符（用于检查继承源格式） |
| `range.InsertAfter(text)` | 在范围后插入文本（继承末尾字符格式） |
| `range.InsertBefore(text)` | 在范围前插入文本（继承首字符格式） |
| `range.Text = text` | 替换范围文本（保留范围原有格式） |
| `doc.Save()` | 保存文档 |

---

## 10. 常见陷阱与踩坑经验

### 表格与段落之间的零间隙插入

**问题：** 当表格 `Range.Start` 等于前一段落 `Range.End`（零间隙），在任何一端插入新段落都会落入表格内部。

**现象：**
```python
# P185 是表格前的最后一个段落
p185.Range.End   # → 3276
table.Range.Start  # → 3276  （零间隙！）

# ❌ 以下操作全部会把文字写进表格第一个单元格：
table.Range.InsertBefore("新段落\r")
doc.Range(p185.Range.End, p185.Range.End).InsertAfter("新段落\r")
p185.Range.InsertAfter("\r新段落\r")
```

**原因：** 表格的 `Range.Start` 指向第一个单元格的 `\x07`（单元格结束符）之前。COM 的位置语义在零间隙下优先归属表格内部。

**✅ 正确做法：** 在前一段落 `\r` **之前**插入，让新 `\r` 把原 `\r` 推到新段落后面：

```python
# 在 P185 的 \r 之前（Range.End - 1）插入
pos_before_par = p185.Range.End - 1
insert_point = doc.Range(pos_before_par, pos_before_par)
insert_point.Text = "\r新段落内容\r"
# 新段落夹在了 P185 和表格之间——在表格外部！
```

**本质：** 用 `\r` 作为段落分界点，而非依赖 Range 的位置运算。零间隙下 COM 位置语义偏向表格，唯一可依赖的是 `Range.End - 1`（段落文本尾，落在 `\r` 之前）。

---

### Range.Text 赋值会抹掉所有格式

**问题：** `range.Text = "新文本"` 会**完全重置**该 Range 内的所有字符级格式（字体、字号、颜色、加粗、斜体等）。

**现象：**
```python
# 一段已经精细着色过的代码
p.Range.Text = stripped_text  # ❌ 所有语法高亮瞬间消失！
```

**影响范围：**
- 字体颜色、字号、加粗 → 全部丢失，恢复为段落样式默认
- 逐词着色（如代码语法高亮） → 需要完全重做
- 段落缩进 → 通常在 `ParagraphFormat` 层保留，但可能被重置

**✅ 正确做法：**

1. **文本不变时，只设格式：** 不碰 `Range.Text`，直接用 `Range.Font.*` 设置格式属性
2. **必须改文本时，先改后着色：** 文本修改和格式设置必须在**同一脚本**中完成，且着色在后
3. **分阶段操作后立即 `doc.Save()`：** 避免 COM 崩溃导致未保存的格式丢失
4. **小批量修改：** 每次只处理 5-10 段，改完立即保存，降低重做成本

**血的教训：**
```python
# ❌ 将去空格和着色分成两个脚本
# Script 1: p.Range.Text = stripped  # 格式丢了
# ... COM 崩溃 ...
# Script 2: 着色  # 再也跑不到了，全白干

# ✅ 在同一脚本中一气呵成
for pn in code_paragraphs:
    p = doc.Paragraphs(pn)
    p.Range.Text = p.Range.Text.lstrip(' ')  # 去空格
    p.Range.Font.Name = "Consolas"           # 设字体
    p.Range.Font.Size = 8.0
    # ... 立即着色 ...
doc.Save()  # 立刻保存
```

---

### RPC 服务器不可用（Automation Error）

**问题：** Word COM 连接会间歇性断开，抛出 `(-2147023174, 'RPC 服务器不可用。')` 或 `(-2147023170, '远程过程调用失败。')`。

**触发场景：**
- 长时间无操作后 COM 超时
- 一次 run_script 操作量过大（处理几十段以上）
- 脚本执行时间过长（超过数秒）
- 前一次脚本抛异常后 COM 状态混乱

**症状：**
- `read_page` 中途报错
- `run_script` 返回 "RPC 服务器不可用"
- `close_document` 也报错（无法优雅关闭）

**恢复方法：**
```python
# 直接重新 open_document 即可建立新 COM 连接
# 旧连接自动释放
mcp__officemcp__open_document(path="文件.docx")
```

**✅ 预防策略——多摁保存：**

1. **小粒度脚本 + 频繁 `doc.Save()`：** 每次修改 5-10 段，改完立即保存。脚本末尾永远有 `doc.Save()`
2. **重做成本最小化：** 假设 COM 随时会崩，代码结构应该让"重做"只是重跑最后一个脚本
3. **关键数据先验证再继续：** 修改后立刻 `read_page` 或 `run_script` 验证，确认无误再下一批
4. **批量操作拆分为多个 run_script：** 不要在一个脚本里处理 30 段代码着色，拆成 3×10 段

**标准安全模板：**
```python
# 每次修改脚本的标准句式
# 1. 修改
for pn in target_paragraphs:
    p = doc.Paragraphs(pn)
    # ... 原子操作 ...

# 2. 验证
result = f"Modified {len(target_paragraphs)} paragraphs"
# （或 verify 一些关键段落）

# 3. 保存
doc.Save()

# 4. 可选：read_page 或 screenshot 确认
```
