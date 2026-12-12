# Banyan WPS Add-in - 开发文档

本文档面向开发者，提供架构说明、API 使用指南、调试技巧等信息。

## 架构概览

### 模块划分

```text
src/
├── main.ts              # 入口模块，初始化配置和注册回调
├── moulds/              # 业务模块
│   ├── ribbon.ts        # Ribbon UI 管理
│   ├── citation.ts      # 引注管理
│   ├── bibliography.ts  # 参考文献管理
│   ├── refresh.ts       # 刷新功能
│   ├── finalize.ts      # 文档定稿
│   ├── preference.ts    # 设置管理
│   └── taskpane.ts      # 任务窗格（主模块）
├── ui/                  # UI 组件
│   ├── taskpane.ts      # 任务窗格（UI 逻辑）
│   ├── preference.ts    # 设置对话框
│   └── components/
│       └── banyan-checkbox.ts  # 自定义复选框
└── utils/               # 工具函数
    ├── field.ts         # 域操作工具
    ├── http.ts          # HTTP 通信
    ├── config.ts        # 配置管理
    ├── i10n.ts          # 国际化
  ├── log.ts           # 日志工具
  ├── operation-lock.ts # 操作锁
    ├── progress.ts      # 进度提示
    └── window.ts        # 窗口管理
```

### 数据流

```text
用户操作 → Ribbon 按钮
    ↓
业务模块（moulds/）
    ↓
工具函数（utils/）
    ↓
WPS API / HTTP API
    ↓
更新文档 / 更新 UI
```

## 核心模块详解

### 1. 入口模块 (main.ts)

**职责**：

- 加载全局配置
- 注册 Ribbon 回调函数

**初始化流程**：

1. 初始化 `Application.PluginStorage`
2. 调用 `registerRibbonCallbacks()` 注册回调

### 2. Ribbon 模块 (ribbon.ts)

**职责**：

- 管理 Ribbon UI 的 8 个按钮
- 处理按钮点击事件
- 管理主题切换

**按钮列表**：

- `btnCitation` - 插入/编辑引注
- `btnChapterBreak` - 插入章节分隔符
- `btnBibliography` - 插入/编辑参考文献表
- `btnCitationPane` - 打开引注窗格
- `btnRefresh` - 刷新
- `btnUnlink` - 定稿
- `btnSettings` - 设置
- `btnDarkTheme` - 暗色主题切换

**关键函数**：

- `OnAddinLoad(ribbonUI)` - 缓存 ribbonUI 对象
- `OnAction(control)` - 处理按钮点击
- `GetImage(control)` - 返回按钮图标路径
- `OnGetEnabled(control)` - 返回按钮启用状态
- `OnGetPressed(control)` - 返回按钮按下状态（toggleButton）

**主题切换**：

- 通过 BroadcastChannel 同步主题状态
- 主题模式持久化到 `Application.PluginStorage`（由 `utils/config.ts` 管理）
- 调用 `refreshRibbonIcons()` 刷新所有按钮图标

### 3. 引注模块 (citation.ts)

**职责**：

- 插入和编辑引注
- 创建和更新域代码
- 渲染引注内容

**关键函数**：

- `onCitationEvent()` - 处理插入/编辑引注事件
- `addIntextCitation()` / `editIntextCitation()` - 插入/编辑正文引注
- `addNoteCitation()` / `editNoteCitation()` - 插入/编辑脚注引注

**工作流程**：

1. 检查光标位置（`wps.Selection.StoryType === wdMainTextStory`）
2. 检查引用样式（`getPreference().style`）
3. 判断操作模式（添加 vs 编辑）
4. 调用后端 API（`request("citation")`）
5. 创建或更新域（`range.Fields.Add()` 或 `field.Data = ...`）
6. 渲染内容（`renderStyledField()`）：写入文本 → 应用引注 Word 样式 → 应用 TextUnit 局部样式

新增引注会先创建红色占位域（`{ INTEXT_CITATION }` 或 `{ NOTE_CITATION }`），如果后续刷新或渲染未能完成，用户能在文档中看到明显的异常反馈。

### 4. 参考文献模块 (bibliography.ts)

**职责**：

- 插入和编辑参考文献表
- 收集引注上下文
- 应用标题/条目样式
- 为条目添加跳转书签

**关键函数**：

- `onBibliographyEvent()` - 处理插入/编辑参考文献表事件
- `insertBibliography()` - 插入新参考文献表
- `editBibliographyEntry()` - 编辑参考文献条目
- `collectCitationContexts()` - 收集引注上下文

**工作流程**：

1. 检查光标位置
2. 检查引用样式
3. 收集当前章节的所有引注上下文
4. 插入红色临时占位域（`{ BIBLIOGRAPHY }`），提供插入阶段及异常残留时的视觉反馈
5. 调用后端 API（新增书目走 `request("refresh")`，编辑条目走 `request("bibliography")`）
6. 删除当前章节已有的书目域（`deleteExistingBibliography()`）
7. 插入新的参考文献表（`insertBibliography()`）
8. 使用 `renderStyledField()` 渲染：写入文本 → 应用标题/条目 Word 样式 → 应用 TextUnit 局部样式
9. 为书目条目添加书签（`addBookmarkToField()`）

### 5. 刷新模块 (refresh.ts)

**职责**：

- 刷新引注和参考文献
- 批量处理所有引注
- 更新参考文献表

**关键函数**：

- `onRefreshEvent()` - 处理刷新事件
- `refresh(range?, syncItems?)` - 刷新指定章节范围
- `refreshAll(syncItems?)` - 遍历刷新所有章节

**工作流程**：

1. `onRefreshEvent()` 读取 `refreshAll` 设置
2. 若 `refreshAll=true`，调用 `refreshAll()`；否则调用 `refresh()` 仅刷新当前章节
3. `refreshAll()` 逐章节计算更新范围（`getUpdateRange()`）并调用 `refresh()`
4. `refresh()` 收集该章节引注并批量调用后端 API（`request("refresh")`）
5. 更新每个引注的域数据和渲染结果
6. 若该章节存在书目，则刷新书目并为条目添加书签

**性能优化**：

- 批量请求而非逐个请求
- 缓存参考文献表位置
- 倒序删除域，避免索引变化

### 6. 定稿模块 (finalize.ts)

**职责**：

- 将域代码转换为纯文本
- 备份文档
- 解除域链接

**关键函数**：

- `onFinalizeEvent()` - 处理定稿事件
- `backupDocument()` - 备份文档
- `unlinkFields()` - 解除域链接

**工作流程**：

1. 显示确认对话框
2. 备份文档（`backupDocument()`）
3. 遍历所有 Banyan 域
4. 解除引注域和参考文献域链接（`field.Unlink()`）
5. 删除章节分隔符域（`field.Delete()`）
6. 显示处理统计信息

**安全措施**：

- 备份文件命名：`原文件名-MM-DD HH-MM-SS.扩展名`
- 使用原子性文件替换
- 备份失败则中止操作

### 7. 设置模块 (preference.ts)

**职责**：

- 管理全局设置和章节设置
- 管理章节分隔符
- 提供设置对话框

**关键函数**：

- `onPreferenceEvent()` - 显示设置对话框
- `onInsertChapterBreakEvent()` - 插入章节分隔符
- `getPreference()` - 获取当前章节设置
- `setPreference()` - 设置当前章节设置
- `removePreference()` - 删除文档中现有设置

**对话框行为**：

- 设置对话框通过 `Application.ShowDialog` 以 `isModal=true` 打开
- 对话框脚本为 classic script（`type="text/javascript"`），避免 WPS 对 ESM 入口的启动迟滞
- WPS 宿主在部分环境存在窗口焦点缺陷：对话框关闭后可能切回之前激活窗口

**设置层级**：

- **全局设置**：存储在文档自定义属性（`CustomDocumentProperties`）的 `BANYAN_PREF` 中（JSON 编码）
  - `syncItems`: 刷新时是否同步条目元数据
  - `refreshAll`: 是否刷新所有章节
- **章节设置**：第一章存放在 `BANYAN_PREF`；插入章节分隔符后，各章的章节设置存放在其前一个章节分隔符域的 Data 中
  - `style`: 引用样式
  - `extraSource`: 手动添加的未引用文献
  - `bibliographyTitleStyle`: 参考文献标题样式名
  - `bibliographyEntryStyle`: 参考文献条目样式名

### 8. 任务窗格模块 (taskpane.ts)

**职责**：

- 管理任务窗格的创建和显示
- 提供引注列表界面
- 支持章节导航

**关键函数**：

- `toggleTaskpaneVisibility()` - 切换任务窗格显示
- `notifyTaskpaneCitationsRefreshed()` - 通知任务窗格刷新

**UI 逻辑** (ui/taskpane.ts)：

- `loadCitations()` - 加载引注列表
- `renderCitationList()` - 渲染引注列表
- `jumpToCitation()` - 跳转到引注位置
- `showItemInLibrary()` - 在 Zotero 中定位条目

### 9. 域操作工具 (field.ts)

**职责**：

- 读写域数据
- 渲染富文本
- 应用样式
- 管理书签

**关键函数**：

- `readFieldData<T>(field)` - 从域读取 JSON 数据
- `renderField(field, tokens)` - 渲染域内容
- `renderStyledField(field, applyFieldStyle, tokens)` - 按“写入文本 → 应用字段样式 → 应用 TextUnit 样式”的顺序渲染带 Word 样式的域
- `renderRange(range, tokens)` - 渲染范围内容
- `applyStyleToField(field, styleName)` - 应用样式
- `applyCitationStyle(field)` - 应用引注样式
- `addBookmarkToField(field, bookmarkName)` - 添加书签
- `getBibliographyBookmarkName(entryId)` - 获取参考文献书签名
- `normalizeBookmarkName(name)` - 按 Word/WPS 规则归一化书签名（字母开头，仅字母/数字/下划线，最长 40 个字符）

**Token 渲染**：

- 带 Word 样式的 Field 必须使用 `renderStyledField()`，确保 TextUnit 的颜色、粗斜体、上下标、链接等局部样式最后应用，覆盖 Word 样式默认值
- 支持粗体、斜体、上标、下标
- 支持颜色、背景色
- 支持超链接（URL 和书签）
- 支持 HTML 标签解析

**占位文本**：

- 引注占位：`{ INTEXT_CITATION }` / `{ NOTE_CITATION }`
- 参考文献表占位：`{ BIBLIOGRAPHY }`
- 占位文本统一使用红色（`FIELD_PLACEHOLDER_COLOR`），用于在插入、刷新或渲染未完成时给用户明显反馈

### 10. HTTP 通信模块 (http.ts)

**职责**：

- 与 Zotero 后端通信
- 处理请求和响应
- 错误处理

**关键函数**：

- `request<T>(endpoint, data)` - 发送 HTTP 请求

**端点**：

- `POST /banyan/citation` - 获取/编辑引注
- `POST /banyan/bibliography` - 编辑参考文献条目
- `POST /banyan/refresh` - 刷新引注与题录
- `POST /banyan/style` - 获取当前样式

**错误处理**：

- 网络错误 → 提示启动 Zotero
- `cancelled` → 静默返回 null
- 其他错误 → 显示错误信息

### 11. 配置管理模块 (config.ts)

**职责**：

- 管理插件配置
- 通过 `Application.PluginStorage` 持久化插件设置

**关键函数**：

- `loadConfig()` - 初始化配置存储
- `getConfig(key, defaultValue)` - 获取配置项
- `setConfig(key, value, options)` - 设置配置项

**配置存储**：

- `Application.PluginStorage`（由 WPS 持久化）

### 12. 国际化模块 (i10n.ts)

**职责**：

- 提供多语言支持
- 根据 WPS 语言自动选择

**关键函数**：

- `useI10n(localeData)` - 创建翻译函数

**使用示例**：

```typescript
const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { key: "中文" },
  [wps.Enum.msoLanguageIDEnglishUS]: { key: "English" }
})
t("key") // 根据 WPS 语言自动选择
```

## WPS API 使用指南

### 1. 域操作

#### 创建域

```typescript
const field = range.Fields.Add(
  range,
  wps.Enum.wdFieldAddin,  // 域类型
  "BANYAN_CITATION {id}",  // 域代码
  false  // 不保留格式
)
```

#### 域数据存储

```typescript
// 存储
field.Data = JSON.stringify(data)

// 读取
const data = JSON.parse(field.Data)
```

#### 域结果操作

`Field.Result` 落在域内部：`Result.End` 就是域结束标记的位置，在它之后插入必须用
`getWholeFieldRange()` 取 `[Code.Start - 1, Result.End + 1]`。

```typescript
// 设置显示文本
field.Result.Text = "引注文本"

// 设置格式
field.Result.Font.Bold = true
field.Result.Font.Italic = true
field.Result.Font.Superscript = true
```

#### 解除域链接

```typescript
// 保留渲染结果，删除域代码
field.Unlink()

// 删除域和内容
field.Delete()
```

### 2. 范围操作

#### 复制范围

```typescript
// 避免修改原范围
const copy = range.Duplicate
```

#### 折叠范围

```typescript
// 折叠到开始
range.Collapse(wps.Enum.wdCollapseStart)

// 折叠到结束
range.Collapse(wps.Enum.wdCollapseEnd)
```

#### 设置范围

```typescript
// 设置起止位置
range.SetRange(start, end)
```

#### 移动范围

```typescript
// 移动到下一个字符
range.Move(wps.Enum.wdCharacter, 1)

// 移动到下一个段落
range.Move(wps.Enum.wdParagraph, 1)
```

### 3. 脚注操作

#### 添加脚注

```typescript
const note = range.Footnotes.Add(range)
```

#### 访问脚注内容

```typescript
const noteRange = note.Range
const field = noteRange.Fields.Item(1)
```

### 4. 样式操作

#### 应用样式

```typescript
// 应用自定义样式
range.Style = "样式名"

// 应用内置样式
range.Style = wps.Enum.wdStyleFootnoteText
```

#### 创建样式

```typescript
const style = wps.ActiveDocument.Styles.Add(
  "样式名",
  wps.Enum.wdStyleTypeCharacter  // 字符样式
)
style.BaseStyle = wps.Enum.wdStyleDefaultParagraphFont
```

### 5. 书签操作

#### 添加书签

```typescript
wps.ActiveDocument.Bookmarks.Add(normalizeBookmarkName("书签名"), range)
```

#### 超链接到书签

```typescript
wps.ActiveDocument.Hyperlinks.Add(
  range,
  undefined,  // 地址
  "书签名",   // 子地址
  undefined,  // 提示
  undefined   // 显示文本
)
```

### 6. 文档自定义属性 (CustomDocumentProperties)

文档级设置（`syncItems`、`refreshAll` 等全局项以及第一章的章节设置）保存在文档自定义属性 `BANYAN_PREF` 中，值为 JSON 编码的字符串。相关实现见 `src/modules/preference.ts`。

#### 读取属性

```typescript
const props = wps.ActiveDocument.CustomDocumentProperties
const raw = props.Item("BANYAN_PREF").Value // JSON 字符串
const pref = JSON.parse(raw)
```

#### 写入属性

```typescript
const props = wps.ActiveDocument.CustomDocumentProperties
const value = JSON.stringify(pref)
// 属性已存在时直接更新
props.Item("BANYAN_PREF").Value = value
// 属性不存在时新增（link=false，type=4 表示文本类型）
props.Add("BANYAN_PREF", false, 4, value)
```

#### 删除属性

```typescript
wps.ActiveDocument.CustomDocumentProperties.Item("BANYAN_PREF").Delete()
```

## WPS 与 Word 的 API 差异

移植或改写宿主交互代码（尤其 `src/utils/field.ts`）前先对照本节。条目均为实测（Word 16.0 /
WPS 12.1.0.28505，COM 脚本，2026-09-17）。

### 创建 ADDIN 域的结果范围

WPS 用 `Fields.Add(range, wdFieldAddin, code, false)` 直接得到带分隔符、结果范围可写的域，写
`Result.Text` 落在域内。Word 实测直接创建的 ADDIN 域没有分隔符、`Result` 是空折叠范围，写
`Result.Text` 会落到域外正文。

本插件只跑 WPS，可以直连；VBA 侧先用 `wdFieldQuote` 中转再换成 ADDIN 代码（`modField.bas` 的
`FieldCreateRawAddinField`，与 Zotero `insertFieldRaw` 同法）。

### 脚注创建后的插入点（两宿主都会带进脚注，条件不同）

- WPS 实测：`Footnotes.Add` 之后插入点**无条件**留在新建脚注内（`Selection.StoryType =
  wdFootnotesStory`），与插入点原先在哪里、传的是选区范围还是文档范围都无关。
- Word 实测：插入点**正好落在插入位置**时被带进脚注（“在光标处插入引注”正是这种情形；早先
  “Word 不动选区”的结论来自插入点在他处的对照），插入点在他处则不动。

从脚注情节回到正文的手段也有差别：

- Word：`Selection.GoTo(wdGoToPage, wdGoToAbsolute, n)` 返回的仍是脚注情节的范围（Word 的
  `GoTo` 是情节内的），`Select()` 后仍停在脚注；只有选中正文范围（`Content.Collapse(wdCollapseEnd)`
  再 `Select()`，或 `SetRange`）才回得去。
- WPS：`Selection.GoTo(...)` 会回到正文情节（story 1）。

因此创建/重建脚注后必须显式回移（`restoreMainTextAfterNote()`）；否则下一步要么在脚注里插入
（两宿主都报错：“脚注只能添加到文档的主体部分” / “Value does not fall within the expected
range”），要么让以选区为锚的范围计算落到脚注情节上。

### 越界的位置

WPS 实测 `Range.SetRange(pos, pos)` 越界 2 个字符以上不报错，静默变成 `0-0`（插入会落到文档
开头）；恰越界 1 个字符时落到 `Content.End`。Word 实测 `SetRange` 钳制到 `Content.End - 1`，
`ActiveDocument.Range(pos, pos)` 越界则抛 4608（数值超出范围）。删除文档末尾的域/脚注后，插入
前先钳制位置（`clampInsertPosition()`，同 VBA），否则在 WPS 会插到文档开头。

### WPS 特有行为

**`WindowSelectionChange` 异步派发**：宿主稍后才投递选区变化事件，同步的“深度守卫”拦不住自触
发事件（点击引注列表跳转时出现约 100 ms 的抖动循环）。taskpane 用“自触发选区过滤 + 用户改动
延后处理”，见 `src/ui/taskpane.ts`。

**宿主对象标识**：`wps.ActiveDocument !== wps.ActiveDocument`，每次访问都可能返回新的包装对
象，不要用文档对象做缓存键。

**样式与属性读取开销**：遍历 `Styles` 集合极慢（725–1334 ms/次），单次宿主属性读取也是毫秒级；
`Application.Language`、`CustomXMLPart`、`PluginStorage` 读取会拖慢对话框首帧。按名称取样式
（`Styles.Item(name)` 约 2.7 ms）；样式名未变时跳过 `Range.Style` 写入；热点路径缓存语言/主题。

**对话框窗口焦点**：打开时不一定聚焦（`autofocus` 可能不生效），初始化期间 `alert()` 会抢走焦
点，关闭后可能切回上一个窗口。首控件显式 `focus()` 并在 `focus` 事件重试；启动路径用非阻塞提
示；保持 `isModal=true`。

**HTML 脚本类型**：对话框与任务窗格脚本必须是 classic script（`type="text/javascript"`），
ESM 入口会显著拖慢窗口打开。

### 样式赋值与直接字符格式

两宿主实测（在**已物化**的 ADDIN 域结果上，即带分隔符、结果范围可写的域）：

- 赋**字符**样式：两宿主都会清掉直接字符格式（含粗体/斜体/上下标/大小写/字体名/字号/颜色/
  底纹），**同名重复赋值也清**。
- 赋**段落**样式：WPS 一律清除；Word 取决于该样式——新建的空段落样式（本插件的书目题录/标题
  样式就是这种）**不清除**，自带字符格式的内置样式（如 `wdStyleFootnoteText`）会清除。
- `Range.Text = …` 重写会继承原有的直接格式（两宿主一致）。

因此两侧的段落样式路径都显式复位；字符样式路径每轮重写样式即可，不要加“同名跳过”门禁
（见下列契约 2）。

### 域与渲染契约（两个实现共享）

1. **域后定位用整域范围** `Range(Code.Start - 1, Result.End + 1)`：`Result.End` 就是域结束标记
   本身，在它处插入会落进域内（两宿主一致）。对应 VBA 的 `BibliographyWholeFieldRange`。
2. **样式赋值是渲染前的清除步骤**：字符样式赋值自带清除，所以字符样式路径每轮都要写样式，
   **不要加“同名跳过”的门禁**——它会静默取消清除，占位域的红色会留在屏幕上（本端口踩过）。
   段落样式赋值不清除，需要显式复位（`clearDirectCharacterFormatting()`）。
3. **渲染顺序**：写结果文本 → 隐藏域代码 →（段落样式路径）清除直接格式 → 套样式 → 应用 marks。
   `Range.Text = …` 会继承结果上原有的直接格式，marks 必须最后落。
4. **重新渲染丢弃结果上的直接字符格式**：内容由后端富文本决定，手动改的字体/颜色不保留
   （FEATURES.md §8）；写文本同时会销毁范围内的超链接，因此不必手动删链接，但每轮都要重新添加。
5. **创建/重建脚注后回移插入点**：见“脚注创建后的插入点”。
6. **有意分歧：迁移循环的逐项隔离**。VBA 的 `FieldMigrate*` 只有函数级 `On Error GoTo`，一处失
   败即放弃后续；本端口按 `CLAUDE.md`“单个域失败不能影响其他域”改为逐项 `try/catch` + 计数日
   志。差异保留，不反向同步。

## 尾注 API 实测（WPS）

移植尾注前，用 `wps-js-addin-debug-bridge`（`wps-bridge run`）在真实 WPS 12.1.0.28505（Windows，
2026-11-12）中运行探针脚本：探针在临时文档里逐项操作，跑完不保存。结果如下；需求背景与探针清单见
`internal/HANDOVER-ENDNOTES.md` 第 4 节。

### 对象模型与 story

- `ActiveDocument.Endnotes` 可用：`Count` / `Item(i)` / `Add(Range, Reference?, Text?)` / `Location` /
  `Convert()` / `SwapWithFootnotes()`。
- `ActiveDocument.Content.EndnoteOptions.Location` 可读写，取值 `wdEndOfSection = 0`、
  `wdEndOfDocument = 1`（`wps.Enum` 中同名常量）。
- `Wps.Endnote` 有 `Range`、`Reference`、`Index`、`Delete()`。
- 仓库依赖的 `wps-jsapi-declare`（v2.2.0）已包含 `Endnotes`、`Endnote`、`EndnoteOptions`、
  `wdEndnotesStory`（= 3）、`WdEndnoteLocation` 以及 `wdStyleEndnoteReference` / `wdStyleEndnoteText`，
  移植不需要补本地声明。
- `note.Reference.StoryType = wdMainTextStory (1)`，`note.Range.StoryType = wdEndnotesStory (3)`。
- `ActiveDocument.StoryRanges.Item(wps.Enum.wdEndnotesStory)` 在文档有尾注时返回该 story 的 Range（可读
  `Start` / `End` / `Text`）；**没有尾注时返回 `null`，不抛错**，取用前必须判空。
- `Endnotes.Add` 之后插入点无条件留在新建尾注的 story（与脚注相同），创建/重建后必须
  `restoreMainTextAfterNote()` 回移。
- 光标在尾注正文时 `Selection.StoryType = 3`、`Selection.Endnotes.Count = 1`，可用于判断光标是否在尾注
  里；要定位具体是哪一条尾注，仍需拿 `Selection.Range` 与各 `note.Range` 比对。`Selection.Footnotes`
  行为相同。

### 范围计数

- `Range(posA, posB).Endnotes.Count` 是 range-scoped 的：只统计引用标记落在该范围内的尾注；collapsed
  range（如 `Range(insertion, insertion)`）上同样可用。
- tail 规则因此可以直接实现，不需要遍历 `Endnotes` 集合：
  `Range(insertionPoint.Start, Content.End).Endnotes.Count` 判断插入点之后是否还有尾注，
  `Range(Content.Start, insertionPoint.Start).Endnotes.Count` 判断插入点之前是否有尾注。

### 创建、删除与自定义 Reference

- `Endnotes.Add(range, "1")` 的自定义 Reference 生效；`Reference` 范围包含引用标记和自定义文本两部分
  （自定义 `"1"` 时 `Reference` 长度为 2、`Reference.Text` 为 `"1"`）。
- 不传自定义 Reference 时编号由宿主自动维护，`Reference.Text` 为控制字符 `\u0002`。
- **不能原地改 Reference 文本**：`note.Reference.Text = …`，或把 `Reference.Start + 1` 到
  `Reference.End` 的范围赋文本，都会破坏引用标记——Reference 只剩标记字符，新文本落在正文。自定义
  Reference 变化必须删除旧 note 后重建（Word 的原地改法在 WPS 不可用）。
- `note.Delete()` 在选区位于该尾注内部时可正常调用、不报错；删除后选区仍在尾注 story。

### 尾注正文中的域

- 尾注 story 的正文可以创建和读取 ADDIN 域：`note.Range.Fields.Add(...)`、`Field.Code` / `Field.Data`
  读写正常，`Field.Result.StoryType = 3`，`Field.Data` 往返一致。
- `StoryRanges.Item(wdEndnotesStory).Fields` 可以收集尾注区的所有域（含书目域），供刷新路径使用；域后
  定位仍用整域范围 `[Code.Start - 1, Result.End + 1]`（见“域与渲染契约”）。

### 重建 note：不用 FormattedText，改用 Copy/Paste

- **`Range.FormattedText` setter 在 WPS 不可靠**：把旧 note 正文赋给新 note 会重复插入一遍，脚注、尾注
  都复现；现有 footnote 重建路径也受影响（Word 侧用 `FormattedText` 搬运正文的方案在 WPS 不可用）。
- 替代方案实测可用：`oldNote.Range.Copy()` + `newNote.Range.Paste()`。正文、ADDIN 域、`Field.Data`、
  段落结构均原样复制，且不会重复；脚注、尾注都适用。
- 重建顺序沿用“创建新 note → 从旧 note 搬运正文 → 删除旧 note”，只是搬运步骤必须换成 Copy/Paste。

### 尾注区末尾与转换

- 在尾注 story 末尾（`StoryRanges.Item(wdEndnotesStory).End - 1` 处 `InsertParagraphAfter`）插入的段落会
  落进**最后一个尾注的 Range**——与 Word 相同，宿主把尾注区 Bibliography 算作最后一个 note 的一部分。
  因此把书目块追加到尾注区末尾可行，但它会并入最后一个 note，不能当作独立块处理。
- story range 的 `Start` / `End` 是 story 自己的坐标系，不能与 `ActiveDocument.Range()` 的主正文坐标
  混用；直接按正文坐标构造的范围落在主正文 story，不能用来操作尾注 story。
- 跨 story 操作一律从已有对象派生范围：`field.Code.Duplicate`（域）、`note.Range.Duplicate`（尾注正文）、
  `StoryRanges.Item(wdEndnotesStory).Duplicate`（story range），再在派生范围上 `SetRange` 定位。
- `Endnotes.Convert()` 把尾注转换为脚注，`Footnotes.Convert()` 把脚注转换为尾注；实测转换后
  `Endnotes.Count` / `Footnotes.Count` 与 story 内容同步变化，等价于 GUI 的“转换至尾注/脚注”。

### 移植硬约束（摘要）

1. **正文搬运用 `Copy()` + `Paste()`**，不要用 `FormattedText` 赋值。
2. **跨 story 坐标从对象派生**（`field.Code.Duplicate` / `note.Range.Duplicate` / story range），不要拿主正文
   坐标跨 story 操作。
3. **自定义 Reference 变化必须重建 note**，不能原地改文本。
4. **`StoryRanges.Item(wdEndnotesStory)` 可能为 `null`**（文档无尾注时），取用前判空。
5. **尾注区末尾的书目块并入最后一个尾注**，定位、校验、删除都按“最后一个 note 的一部分”处理。

### 尚未验证的部分

- section-end 的 PDF/text 顺序、转换后 Bibliography 的落点、重开文档后结构是否保持、旧 WPS 的降级行为，
  都是 GUI/兼容性实测项，见 `internal/HANDOVER-ENDNOTES.md` 第 6 节。
- Reference 上的 rich text/link 格式、`Endnotes.SwapWithFootnotes` 的语义本轮未单独验证。

## 调试技巧

### 1. 控制台日志

```typescript
console.log("调试信息")
console.warn("警告信息")
console.error("错误信息")
```

在 WPS 开发者工具中查看（F12）

### 2. 域代码查看

在 WPS 中按 `Alt+F9` 切换域代码显示

### 3. 网络请求

在浏览器开发者工具的 Network 标签中查看 HTTP 请求

### 4. 断点调试

在浏览器开发者工具中设置断点：

1. 打开 Sources 标签
2. 找到对应的源文件
3. 点击行号设置断点

### 5. 桌面日志

正式版默认不写桌面日志。`src/utils/log.ts` 顶部保留了明显的源码开关：

```typescript
const DESKTOP_DEBUG_LOG = false
```

- `logInfo`、`logWarn`、`logError` 始终输出到控制台。
- 只有把 `DESKTOP_DEBUG_LOG` 改为 `true` 并重新构建/重载加载项后，日志才会写入桌面文件
  `Banyan-for-WPS-debug.log`。正式构建在开关为 `false` 时不会包含桌面写入代码。
- 排查用户问题时可让用户编辑源码中的该常量并重启复现，随后收集桌面日志；完成后恢复
  `false` 并删除桌面上的日志文件。不要提交 `true`，发布门禁会拒绝包含桌面日志写入代码的产物。

- 适用于定位宿主行为差异、网络异常和字段遍历问题
- 测试入口另外写出的 `Banyan-for-WPS-performance.log` 仅用于开发测试，不在正式包中

## 构建和部署

### 开发模式

```bash
npm run dev
```

- 支持热更新
- 在 WPS 中加载 `http://localhost:3889/index.html`

### 构建生产版本

```bash
npm run build
```

- 输出到 `dist/` 目录
- 自动复制 `manifest.xml` 和 `ribbon.xml`
- 处理 UI HTML 文件路径
- 复制静态资源（assets）
- 设置对话框采用 classic script 产物 `dist/ui/preference.js`

### 部署

1. 将 `release/Banyan_<version>/` 目录复制到 Zotero 插件的 `chrome/content/` 目录
2. 使用 `dev/install.js` 或 `dev/install.ts` 部署到 WPS jsaddons 目录
3. 重启 WPS

## 性能优化

### 1. 批量操作

- 刷新时批量请求所有引注，而非逐个请求
- 倒序遍历域集合，避免删除时索引变化

```typescript
// 正确：倒序遍历
for (let i = fields.Count; i >= 1; i--) {
  const field = fields.Item(i)
  field.Delete()
}

// 错误：正序遍历（删除后索引变化）
for (let i = 1; i <= fields.Count; i++) {
  const field = fields.Item(i)
  field.Delete()  // 删除后，后续域的索引会变化
}
```

### 2. 缓存

- 缓存参考文献表位置，避免重复查找
- 缓存 Ribbon UI 对象，避免重复获取

```typescript
// 缓存 ribbonUI
const app = Application as WPSMergedRoot & { ribbonUI?: WPS.RibbonUi }
if (!app.ribbonUI) {
  app.ribbonUI = ribbonUI
}
```

### 3. 懒加载

- Token 验证采用部分验证（至少一个有效）而非全部验证
- 域数据按需解析，不预加载

### 4. 进度提示

使用 `withProgress` 包裹长时间操作：

```typescript
await withProgress("正在刷新引注...", async () => {
  // 长时间操作
})
```

## 常见问题

### 问题：无法连接到 Zotero

**原因**：

- Zotero 未启动
- Banyan 插件未启用
- Zotero HTTP Server 未使用标准端口 23119 或调试端口 23124

**解决**：

1. 启动 Zotero
2. 在 Zotero 中启用 Banyan 插件
3. 确认 Zotero HTTP Server 使用标准端口 23119 或调试端口 23124

### 问题：引注显示为 { BANYAN_CITATION }

**原因**：

- 刷新失败
- 网络错误
- 样式数据错误

**解决**：

1. 点击"刷新"按钮
2. 检查网络连接
3. 重新选择引用样式

### 问题：定稿失败

**原因**：

- 文档未保存
- 文件系统权限不足
- 磁盘空间不足

**解决**：

1. 保存文档
2. 检查文件权限
3. 清理磁盘空间

### 问题：主题不同步

**原因**：

- BroadcastChannel 不支持

**解决**：

1. 手动刷新窗口
2. 重新打开任务窗格

### 问题：设置对话框焦点行为异常

**现象**：

- 对话框打开后不一定立即获得窗口焦点
- 对话框关闭后可能切换到之前激活的窗口

**说明**：

- 该行为已通过最小化对照实验确认属于 WPS 宿主问题
- 当前策略是保持 `ShowDialog(..., true)` 以降低交互干扰

## 代码规范

### 命名规范

- 函数：驼峰命名法（`onCitationEvent`）
- 常量：大写下划线命名法（`THEME_SYNC_CHANNEL_NAME`）
- 类型：帕斯卡命名法（`CitationSource`）

### 类型安全

- 使用 TypeScript 严格模式
- 所有函数必须有明确的返回类型
- 使用类型守卫验证运行时数据

### 错误处理

- 对外部 I/O（HTTP、文件系统、WPS 宿主 API）应在调用层或边界层做异常处理
- 错误信息必须清晰明确
- 用户取消操作不显示错误
- 宿主属性写入（`Field.ShowCodes`、`Range.Font`、`Range.Shading`）与范围/选区操作
  （`Select`、`SetRange`、`Content.Start/End`）实测不会抛错，不要为“宿主可能不支持”补
  `try/catch`；异常处理留给真正会失败的外部 I/O 与单个域损坏等边界

## FEATURES 对齐状态（基于当前代码）

当前已完成一次对齐修复，涉及：

1. 刷新按钮按 `refreshAll` 设置切换“当前章节 / 全文档”。
2. 章节分隔符插入增加“段落开头”校验。
3. 新增参考文献表路径补齐条目书签。
4. 引注与书目插入路径增加红色占位域视觉反馈。

后续对齐（2026-09-05）：

1. 文档级设置存储从 Custom XML Part 迁移为文档自定义属性 `BANYAN_PREF`（JSON 编码），相关文档已同步。
2. 保存设置（设置对话框、编辑参考文献条目）时保留章节已有的 `extraSource`，避免未显式修改时误清除手动添加的文献。

### 注释规范

- 复杂逻辑必须添加注释
- 公共 API 必须添加 JSDoc 注释
- 避免无意义的注释

## 测试

### 手动测试清单

- [ ] 插入正文引注
- [ ] 插入脚注引注
- [ ] 编辑引注
- [ ] 插入参考文献表
- [ ] 编辑参考文献条目
- [ ] 刷新（手动按钮）
- [ ] 刷新（插入/编辑引注后的自动刷新）
- [ ] 插入章节分隔符
- [ ] 定稿
- [ ] 打开引注窗格
- [ ] 切换主题
- [ ] 修改设置

### 测试环境

- WPS Office 2019
- WPS Office 2021
- Windows 10
- Windows 11

### 性能测试

- 小文档（< 10 个引注）
- 中等文档（10-50 个引注）
- 大文档（50-200 个引注）
- 超大文档（> 200 个引注）

开发服务器运行期间，Ribbon 会显示“运行调试代码”按钮，它指向 `test/debug.ts`：一个快速、
随时改写、随时删除的人工临时调试入口。它是唯一需要弹窗反馈的入口（结果直接弹在眼前；
该弹窗是宿主模态，会阻塞页面直到点掉，因此只用于人工点击，不要接自动化），
默认展示运行环境与当前文档的域统计。

耗时的性能测试在 `test/index.ts`，由调试桥执行：

```shell
npm run test:wps
```

它在终端回显完整报告，同时把报告覆盖写入桌面的
`Banyan-for-WPS-performance.log`
（`[PASS]`/`[FAIL]`/`[TIME]`/`[SUMMARY]` 行可直接解析，终端按 `failed=` 设置退出码）。
测试会在 WPS 里创建临时文档，跑完 `test/` 下的 HTTP、域、citation、刷新和参考文献表测试
后无保存关闭。citation 测试通过 `test/automation.ts` 的无对话框注入工具构造 item/source
并调用字段工厂，不触发 `\style` 或 `\citation` GUI 路由。测试入口只在开发模式下加载。
测试入口自带闭环，不会留下残留文档：

- **互斥**：同一时刻只跑一轮，重复调用直接拒绝（桥不能强杀页面 JS，被中止的命令还会继续跑）；
- **清理**：临时文档带 `BANYAN_TEST_FIXTURE` 标记，开跑前先扫掉上次异常中断（刷新页面、
  重启宿主）留下的残留，只动带标记的文档；
- **宿主生命周期**：`test:wps` 现在由 `scripts/run-wps-test.mjs` 驱动。它先确认没有
  已在运行的 WPS（WPS 单实例，桥无法在旧实例上接入开发页），临时从 `publish.xml`
  摘掉已安装的终端用户加载项（其文件被插件更新后 WPS 会弹“加载项已被修改，是否继续
  加载？”模态，挡住开发页；跑完原样恢复），用绝对路径的探针文档启动 WPS，并把本次
  启动的 WPS 关掉；本来就开着的实例不会被碰（脚本会直接报错要求先关闭）。

因此调试时不要在一轮测试跑着的时候刷新页面或重启 WPS：那会打断 `finally`，
残留要等下一轮开跑时才被清掉。
刷新性能测试还会将富文本渲染拆分为结果文本写入、字段样式、局部 mark 样式和链接处理，并在独立夹具中对照 `Application.Options` 的分页、拼写检查和语法检查开关；测试结束后会恢复这些选项及屏幕刷新状态。

### 发布前门禁

发布前运行 `npm run verify:release`：依次执行 `npm run lint:check`、`npx tsc --noEmit`、
`npm run build`，再对构建产物做静态检查——`dist/` 与 `release/Banyan_<version>/` 逐文件一致、
`index.html`/`manifest.xml`/`ribbon.xml` 与设置对话框、引注窗格的 `ui/*.html` 及其脚本/图片引用齐全、
无开发期产物、Ribbon 控件与 `OnAction`/标签/图标一致、功能覆盖矩阵完整。静态检查只认 `release/` 产物，因此旧版本
缺少 `ui/*.html` 的坏包会直接失败。

加 `--live` 时追加执行真实 WPS 套件作为功能 E2E 门禁（需要 WPS 与调试桥，与 `npm run test:wps`
相同）：

```shell
npm run verify:release -- --live
```

各功能的 live 入口如下（门禁会断言这些命令出现在本文档中；开发服务器运行时可用它们手动触发）：

| 功能 | 自动化覆盖 | live E2E 命令 |
| --- | --- | --- |
| 正文 / 脚注 / 尾注引注 | `citation`、`endnote`、`endnote-scenarios` | `npm run test:wps` |
| 参考文献表 | `bibliography` | `npm run test:wps` |
| 刷新 | `refresh`、`refresh-report` | `npm run test:wps` |
| 章节分隔符 | `endnote`、`endnote-scenarios`（范围/章节逻辑） | `npx wps-bridge click btnChapterBreak` |
| 转换 Zotero 域 | —（仅宿主脚注↔尾注转换场景） | `npx wps-bridge click btnConvert` |
| 定稿 | — | `npx wps-bridge click btnUnlink` |
| 设置 | `refresh-report`（偏好读写、样式切换刷新） | `npx wps-bridge click btnSettings` |
| 引注窗格 | — | `npx wps-bridge click btnCitationPane` |
| 暗色主题 | — | `npx wps-bridge click btnDarkTheme` |

## 尾注实现与验收（WPS）

> 状态：已实现并通过自动化测试与跨宿主产物一致性验收；GUI/PDF 端到端仍需人工验证。
> 基准实现：Word VBA 前端（插件仓库的 `integrations/Banyan-for-Word-VBA` 子模块）；需求与行为矩阵见
> `internal/HANDOVER-ENDNOTES.md`。

### 1. 代码结构

尾注支持没有把“注释种类”写进 `Field.Data`：同一份 `NoteCitation` 数据可以放进脚注或尾注，
种类只由宿主备注集合（story）决定，因此用户在 WPS 里执行“脚注↔尾注转换”后数据仍然有效
（与 VBA 的 `note.Range.StoryType` 判定一致）。

| 层 | 变化 |
|---|---|
| `src/utils/field.ts` | `NoteType` / `NoteHandle` / `NoteCitationFieldPair`；`createNoteCitationAtRange(..., noteType)`、`rebuildNoteCitationAtRange(..., noteType)`（引用变化时用 Copy/Paste 搬运正文，`Range.FormattedText` 在 WPS 会重复插入）；`collectNoteCitationsInRange` / `collectAllNoteCitations` 同时返回脚注与尾注；`noteTypeInDocument` / `noteTypeForNewNote` / `endnoteLocation` / `isEndnoteGlobalMode` / `isEndnoteSectionMode` / `getNoteStoryRange` / `collectBibliographyFieldsInNoteStory`；`buildCitationContext`（endnote → `page: 0` + `noteType: "endnote"`，footnote → 引用页 + `noteType: "footnote"`，in-text 不带）；`duplicateRangeLike`（跨 story 范围必须从域/story 派生）；`getWholeFieldRange` 改为 story-safe |
| `src/modules/chapter-break.ts` | 位置版 `getChapterBreakBoundsAtPosition` / `getUpdateRangeAtPosition`；`getUpdateRangeForSelection`（注释 story 内映射到引用标记）；`noteReferenceStartAtSelection`；`getNoteBibliographyScope`（tail-range 规则：插入点之后仍有尾注时必须用 ChapterBreak 定界，范围内含尾注引注的 Word section 必须恰好一个） |
| `src/modules/bibliography.ts` | 按 story 分派插入：主正文（in-text/脚注/分节尾注）与尾注区全局块；尾注 document-end 模式拒绝主正文插入；主正文/尾注区书目互斥；所有收集/删除/插入/原地 diff 路径 story-safe；`deleteBibliographyFieldsInNoteStories()` 清理转换残留 |
| `src/modules/refresh.ts` | 四种路径：in-text、footnote、section-end endnote（每个主正文书目块独立 scope 请求）、global endnote（整篇一次请求、尾注区单块）；`refreshAll` 在 global 模式单次刷新；样式切换时尾注相关变更整篇迁移/刷新 |
| `src/modules/citation.ts` | 注释 story 内可编辑已有引注、不可新建；主正文引用标记与注释正文内均可定位；新建种类按 `noteTypeForNewNote(pref.noteType)` |
| `src/modules/convert.ts` | Zotero 脚注/尾注域均转 `note-citation`，在 note 内原地替换域、保留注释正文；成功后把 `noteType` 写回已有偏好 |
| `src/modules/finalize.ts` | 定稿解除链接覆盖尾注正文中的 Banyan 域 |
| `src/modules/preference.ts` + `src/ui/preference.*` | 全局 `noteType: auto/footnote/endnote`（章节 override 不携带）；设置对话框新增“注释类型”下拉，非 note-citation 样式下禁用；改值提示用户用 WPS 转换命令 |

### 2. 实现中确认的 WPS 行为细节

除“尾注 API 实测（WPS）”一节外，实现阶段又确认了两条与 Word 不同、必须写进代码的地方：

1. **`Field.Code` 派生的 Range 不是普通范围**：从 `Field.Code` `Duplicate`/`SetRange` 得到的范围读
   `Range.Text` 只返回域代码（不含域结果与段落标记），对它做 `Delete()` 只删结果、保留域结构。
   因此“整行删除”不能依赖该范围的 Text 启发式：用 `Field.Delete()` 删整个域，再用 story 的普通
   范围（`ActiveDocument.Range()` 或 `getNoteStoryRange(...)`）删紧随的段落标记。
   `getWholeFieldRange()` 目前只用于插入定位（`InsertAfter`/`Fields.Add`），不受影响；后续不要
   用它做 Text 判定或 Delete。
2. **`Range.FormattedText` 赋值会重复插入源内容**（脚注/尾注都复现），重建注释正文改用
   `Copy()` + `Paste()`；脚注原有重建路径也一并修正。

### 3. 验证

自动化（`npm run test:wps`，真实 WPS 12.1.0.28505 + Banyan 后端 debug 端口）：

- 全量：`tests=73 passed=73 failed=0`。新增 `test/endnote.test.ts` 12 个用例（创建、重建保留批注、
  双集合收集、种类检测、尾注位置模式、story 与尾注区书目、context 字段、4 条书目范围规则、安全删除）\n  与 `test/endnote-scenarios.test.ts` 9 个场景矩阵用例（见 3.1；新增“文档末尾 + 主正文书目”用例）。
- 性能基准（`npx wps-bridge run ./test/endnote-bench.ts --expect-report`）：5 章 × 10 尾注引注夹具。

| 指标 | 结果 | 结论 |
|---|---|---|
| 收集章节内 note 引注：range-scoped 集合 + 引用位置过滤 vs 全量遍历（VBA 风格） | 277 ms vs 488 ms（另一轮 1.835 s vs 2.917 s） | range-scoped 快约 1.6–1.76 倍，保留当前实现 |
| `Range(pos, Content.End).Endnotes.Count`（tail 规则预读） | 1.6–11.4 ms/次 | 直接使用宿主原生计数，无需手工遍历 |
| `noteTypeInDocument()`（50 尾注 + 50 脚注） | 优化前 683 ms → 首个命中即短路后 37 ms | 已改为命中即返回（结果等价，量级参考） |
| `getChapterBreakBoundsAtPosition`（5 个 ChapterBreak） | 41–87 ms/次 | 章节数少、可接受；`refreshAll` 只按章节调用 |

跨宿主产物一致性（`test/consistency/`，同一 `scenario-data.json` 在 Word 16 与 WPS 中构造）：

```powershell
# Word 侧（本机 Word 16，约 15–35 s）
pwsh -NoProfile -ExecutionPolicy Bypass -File .\test\consistency\run-word.ps1
# WPS 侧（需 dev server + 调试桥）
npx wps-bridge run ./test/consistency/wps-scenario.ts --arg "<项目>/test/consistency/out/wps-fields.json"
node test\consistency\compare.mjs --word test\consistency\out\word-fields.json --wps test\consistency\out\wps-fields.json
```

结果：`scenarios=7 passed=7`（A 正文引注、B 脚注 note citation、C 尾注 note citation、
D reference 变化重建、E 主正文书目块、F 尾注区全局书目块、G Zotero 域原地转换）。
比较口径是**域产物**（域代码 / `Field.Data` / 顺序 / story / storyType / 引用文本 / 书签 /
note 正文），不比较文档逐字节内容；容忍项与用法见
[test/consistency/README.md](../test/consistency/README.md)。

### 3.1 GUI/端到端 .docx 结构验证

用真实 WPS 构造文档并保存 `.docx`，再拆包检查 OOXML（比 PDF 可靠：PDF 分不清尾注引用、自定义标记
文本和普通正文）。工具见 [test/e2e/README.md](../test/e2e/README.md)：

```powershell
npx wps-bridge run ./test/e2e/build-docs.ts --launch --timeout 600000
pwsh -NoProfile -ExecutionPolicy Bypass -File .\test\e2e\inspect-docx.ps1
```

结果（2026-11-13，WPS 12.1.0.28505）：**5 个文档 / 20 项结构断言全部 PASS**。

| 场景 | 关键结构 |
|---|---|
| 分节尾注（两节 + 两个 ChapterBreak） | `settings.xml` 的 `w:endnotePr/w:pos=sectEnd`；2 个正文 `w:endnoteReference`；2 个 `BANYAN_CITATION` 在 `endnotes.xml`；4 个 `BANYAN_BIBLIOGRAPHY` 在 `document.xml`，首块位于**分节符之后**（即第一节尾注之后）；注释区无书目域 |
| 文档末尾尾注 + 尾注区书目 | `w:pos` 缺省（OOXML 默认 `docEnd`）；2 个正文尾注引用；书目域在 `endnotes.xml` 并并入最后一个尾注；正文无书目域 |
| 文档末尾尾注 + 主正文书目（注释前） | `w:pos` 缺省；2 个正文尾注引用；书目域在 `document.xml`，`endnotes.xml` 无书目域 |
| 脚注→尾注（`Footnotes.Convert()` + `refreshAll()`） | 2 个正文尾注引用；2 个 `BANYAN_CITATION` 在 `endnotes.xml`；主正文书目保留；注释区无书目域 |
| 尾注→脚注（`Endnotes.Convert()` + `refreshAll()`） | 1 个正文脚注引用；1 个 `BANYAN_CITATION` 在 `footnotes.xml`；`footnotes.xml` 无书目残留 |

结构验证中确认的宿主细节（已写入 [test/e2e/README.md](../test/e2e/README.md)）：

- `SaveAs2` / `mkdirSync` 在 Windows 上只接受反斜杠路径，`mkdirSync` 非递归；
- WPS 把文档级尾注位置写在 `settings.xml` 的 `w:endnotePr`（默认 `docEnd` 时省略 `w:pos`），不写 `sectPr`；
- Banyan 使用自定义引用标记，注释正文开头是字面编号 + `Endnote Reference` 字符样式，不是 `w:endnoteRef`；
- 尾注区全局书目块并入最后一个 `w:endnote`（与 Word 一致）。

场景矩阵（`test/endnote-scenarios.test.ts`，9 个用例，已并入全量套件；Word 侧 `test/testEndnoteScenario.bas` 使用同名同覆盖的 9 个用例，`test\Run-Tests.ps1` 68/68）：覆盖 section-end 与 document-end 的“书目在注释前 / 后”（含文档末尾主正文直接插入）、以及脚注 ↔ 分节末尾 ↔ 文档末尾的六个方向转换；刷新用 mock fetch，转换走 WPS 原生 API。全量 73/73 PASS。\n\n### 4. 尚未验证 / 已知限制

- GUI/PDF 外观：尾注在每节末尾/文档末尾的实际排版、Bibliography 在 PDF 中的视觉位置仍需人工检查；
  其 OOXML 结构（尾注引用、域、story、书目位置、段落样式）已由 3.1 的 20 项断言验证。
- 用真实 Zotero 文档跑一次“转换 Zotero 域”GUI 流程（自动化用原语复刻转换产物，G 通过）。
- 尾注区书目中的 `banyan://` 链接/Hyperlink mark 未单独覆盖（主正文 link 已覆盖）。
- 旧 WPS 缺少 `Endnotes` API 时的完整降级路径：代码已做 try/catch 与脚注回退，未在旧版本实测。
- `Endnotes.SwapWithFootnotes` 语义未验证（用户应使用“转换至尾注/转换至脚注”命令）。
