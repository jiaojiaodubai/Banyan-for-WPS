# 跨宿主产物一致性测试工具（Word VBA ↔ WPS）

用于验收 WPS 尾注移植：**同一场景**在 Word（VBA 基准实现）与 WPS（本仓库实现）中各建一次域，比较两宿主**创建的域**是否一致。不比较文档逐字节内容，也不比较 PDF 版面。

比较范围（就是本工具的输出）：

- 域代码（去 `ADDIN` 前缀、去多余空白后比较）
- `Field.Data`（按 JSON 深度比较）
- 域的 story 归属与顺序（正文 / 脚注正文 / 尾注正文 / 尾注区 story + story 内序号 + 宿主 story 枚举）
- 域的渲染结果文本
- note citation 的引用标记文本（`note.Reference.Text`）、引用标记所在 story、note 正文文本（含用户 annotation）
- 新建书签集合
- 每场景 Banyan 域总数 / note 数量

## 目录

| 文件 | 作用 |
| --- | --- |
| `scenario-data.json` | 两侧共用的场景输入数据（id、富文本 marks、reference、书目 Data、annotation 文本、书目样式名）。**两侧都读这一份**，保证输入逐字段一致。 |
| `word-scenario.bas` | Word 侧场景模块（VBA，仅 ASCII），由 `run-word.ps1` 注入临时文档后执行。 |
| `run-word.ps1` | Word 侧 runner：COM 启动 Word、注入 Banyan VBA 模块与场景模块、跑 A–G、写 `out/word-fields.json`、清理文档与进程。 |
| `wps-scenario.ts` | WPS 侧场景模块（本仓库 `src/utils/field.ts`、`src/modules/bibliography.ts`），用调试桥在真实 WPS 中执行，写同 schema 的 JSON。 |
| `compare.mjs` | Node 比对脚本：读两份 JSON，逐场景输出 `[PASS]` / `[FAIL]`，有差异时退出码非 0。 |
| `.gitignore` | 忽略 `out/`（产物不提交）。 |

当前场景 A–G 全部就绪（输出 `schemaVersion: 2`）；F/G 的输入同样在 `scenario-data.json` 中。

## 前置条件

- Windows + Word 16（VBA 工程访问已启用）：Word 侧 runner 默认导入同一插件仓库的
  `integrations/Banyan-for-Word-VBA/src` 下的 VBA 源码（相对本脚本定位）；单独克隆本仓库时
  用 `-WordRepoRoot` 指定 Word 前端仓库。
- WPS + 本仓库 dev server + wps-js-addin-debug-bridge：WPS 侧由调试桥在加载项页面内执行。**不要**在跑本工具时再开另一个调试桥客户端。
- Node 18+（`compare.mjs` 只用内置模块）。

## 一、跑 Word 侧

在插件工作区的本仓库目录（`integrations/Banyan-for-WPS`）执行：

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File .\test\consistency\run-word.ps1
```

成功时输出：

```text
Running scenarios A-G in Word 16.0 ...
Word side OK: 7 scenario(s), 14 field record(s) -> ...\test\consistency\out\word-fields.json
```

可选参数：

```powershell
# 输出到别处 / 指定 Word 前端仓库 / 调整 COM 运行硬超时（秒）
pwsh -File .\test\consistency\run-word.ps1 -OutputPath D:\tmp\word-fields.json -WordRepoRoot D:\Banyan-for-Word-VBA -RunTimeoutSeconds 300
```

runner 的清理约定：

- 文档以「不保存」方式关闭，随后 `Quit()` Word、`ReleaseComObject`；
- 只 Kill **本次脚本启动后新出现**的 WINWORD 进程，用户自己开着的 Word 不会被碰；
- 内置 watchdog：若 `Run` 因 VBA 编译错误弹窗等卡住超过 `-RunTimeoutSeconds`，会强制结束本次启动的 Word 进程后退出非 0。

## 二、跑 WPS 侧（由 Lead 在真实 WPS 中执行）

dev server 与调试桥就绪后，在仓库根目录执行：

```powershell
npx wps-bridge run ./test/consistency/wps-scenario.ts --arg "<本仓库>/test/consistency/out/wps-fields.json"
```

- `--arg` 可省略；省略时写到 `%TEMP%\banyan-consistency-wps.json`，页面日志会打印实际路径（`[CONSISTENCY] wps-json=...`）。
- 脚本会新建临时文档、跑 A–G、写 JSON，最后关闭临时文档（不保存）并恢复原文档与光标。
- 该脚本**不要**与 `npm run test:wps` 同时运行（都操作活动文档，且调试桥单页面串行）。

## 三、比对

```powershell
node test\consistency\compare.mjs `
  --word test\consistency\out\word-fields.json `
  --wps  test\consistency\out\wps-fields.json
```

参数可省略（默认就是上面两个路径），也支持按位置传：

```powershell
node test\consistency\compare.mjs --word <word.json> --wps <wps.json> --verbose
```

输出与退出码：

```text
[INFO] word: ... (host=word, version=Word 16.0, ...)
[INFO] wps:  ... (host=wps, version=WPS 12.1.0.28505, ...)
[PASS] A-intext-citation
[FAIL] D-note-citation-rebuild
       notes[0].referenceText: word="[42]" wps="[41]"
[SUMMARY] scenarios=7 passed=6 failed=1 wordFields=14 wpsFields=14
```

- 退出码 `0`：全部场景一致；
- `1`：存在差异（上面会逐条列出 word/wps 值）；
- `2`：参数或文件错误（路径不存在、JSON 非法等）。

`compare.mjs` 只做**只读比对**，不会修改任何输入文件。

## 场景清单（A–G）

| 场景 | 内容 |
| --- | --- |
| A `A-intext-citation` | 正文 in-text citation：固定 id + 富文本 content（含 italic / bold / color / superscript / `banyan://` link marks）。 |
| B `B-footnote-note-citation` | 脚注 note citation：自定义 reference `"1"`、富文本 content、note 正文里的用户 annotation。 |
| C `C-endnote-note-citation` | 尾注 note citation：同上，`Endnotes` 集合与 `wdEndnotesStory` 归属。 |
| D `D-note-citation-rebuild` | note citation 重建：先把 reference 从 `"1"` 改成 `"[42]"` 走重建路径，再比较重建后的域代码 / Field.Data / 引用文本 / note 正文（用户 annotation 必须保留）。 |
| E `E-bibliography-block` | 主正文书目块：1 个 bibliography-title + 2 个 bibliography-entry（固定 id/Data/content），比较域顺序、域代码、Field.Data、书签名。 |
| F `F-endnote-story-bibliography` | 尾注区全局书目块：先插 2 个尾注 note citation，再在 endnote story 末尾插入 1 title + 2 entries（+2 书签）。比较域代码 / Field.Data / 顺序 / story 归属（必须都在 endnote story，`storyType=3`）/ 书签名。宿主会把块并入最后一个 note 的 Range，这是已接受的宿主限制（两侧都应一致）。 |
| G `G-zotero-note-conversion` | Zotero 注域 → Banyan note citation 原地转换：构造带 `ADDIN ZOTERO_ITEM CSL_CITATION {...}` 域 + 用户 annotation 的脚注/尾注 note，转换后比较域代码 / Field.Data / note 数量不变 / 引用标记仍在主正文（`referenceStoryType=1`）/ annotation 保留。 |

每个场景结束前会清理由它创建的全部对象，因此每个场景的 `totals` 都应是「只包含本场景产物」的干净状态。

### G 的实现说明（重要）

- **Word 侧**直接调用 `modConvert.ReplaceZoteroFieldInNote`（公共函数，与真实转换流程同一实现）。
- **WPS 侧** `src/modules/convert.ts` 只导出 `onConvertEvent`（事件入口，依赖后端响应与文档 Zotero 偏好），无法在无后端场景中直接复用；`wps-scenario.ts` 用 `field.ts` 公共原语复刻了其私有 `replaceZoteroFieldInNote` 的同一序列（旧域起点插新域 → 写 Data/渲染样式 → 删旧域），转换数据取自 `scenario-data.json` 的固定响应样本。
- 因此 G 比较的是**转换产物形状**（域/Data/note 正文/引用标记/story），不是 `onConvertEvent` 的事件流程与网络路径；后者由 `npm run test:wps` 的 convert 用例覆盖。

## 比较契约与容忍项

按 `CLAUDE.md` 的跨宿主原则，**产物一致**指「域协议层面的产物一致」，以下宿主差异被有意忽略（三类数据在 `word-scenario.bas`、`wps-scenario.ts`、`compare.mjs` 中做同样的归一化）：

| 容忍项 | 处理方式 | 原因 |
| --- | --- | --- |
| 域代码前缀与空白 | 去掉 `ADDIN` 前缀、连续空白压成一个空格后比较 | `ADDIN` 是 Word 域类型语法，不是 Banyan 协议的一部分。 |
| 自动编号/注释引用标记/段落标记等控制字符 | 文本比较前删除 `\u0000-\u0008`、`\u000B`、`\u000C`、`\u000E-\u001F`、`\u007F`（含 `\u0002` note 引用标记、`\u0007` 单元格标记） | 两个宿主对自动编号、note 引用标记、story 结尾段落标记的表示方式不同。 |
| 空白差异 | `CR`/`LF`/`TAB` 视为空格，连续空白压成一个空格，再 `trim` | Word/WPS 对 story 末尾换行、段落标记的计入范围不同。 |
| 隐藏书签 | 忽略名字以 `_` 开头的书签（Word 内部书签惯例） | 宿主内部书签不是 Banyan 产物。 |
| 样式名 | `styleName` 只写入 JSON 便于排查，`compare.mjs` **不比较** | 内置样式（脚注文本/尾注文本等）名称随宿主语言与版本本地化。 |
| 嵌套 HYPERLINK 域 | 统计 Banyan 域总数时只数 `BANYAN_*` 域 | 富文本 link mark 由宿主渲染成嵌套 `HYPERLINK` 域，属于宿主表示层，不是 Banyan 域。 |
| `codeRaw` | 只写入 JSON 便于排查，不比较 | 原始代码的空白/`ADDIN` 写法是宿主实现细节；比较用归一化后的 `code`。 |

注意：`storyType`（1 正文 / 2 脚注 / 3 尾注）与 `referenceStoryType` **参与比较**——它们正是 F/G 断言「块在尾注 story」「引用标记仍在主正文」的依据，不属于可容忍差异。

`Field.Data` 的深比较：对象键顺序无关，数组顺序、类型、数值必须完全一致；这是两侧「输入一致 → 产物一致」的核心断言。

## 已知宿主差异（实测记录）

- **Word 侧（实测，A–G）**：
  - 自定义 reference 时 `note.Reference.Text` 就是 `"1"`（不含控制字符）；`note.Range.Text` 不含结尾 `\r`；annotation 从「整个域之后」插入会落在 note 正文内且重建/转换后保留。
  - F：尾注区书目块插入 endnote story 末尾后会并入**最后一个 note**的 `Range`（`note.Range.Fields.Count` 变成 4、`note.Range.Text` 也包含书目文本，`endnoteFields=5`）；这是宿主限制、需求已接受，WPS 应对齐。
  - G：`ReplaceZoteroFieldInNote` 只替换域，note 数量与种类不变，引用标记仍在主正文（`referenceStoryType=1`）。
- **WPS 侧（实测，A–E 5/5 PASS）**：Word 16 vs WPS 12.1.0.28505，A–E 的域代码 / Field.Data / story / 引用文本 / note 正文 / 书签全部一致。
- 若后续比对出现差异，请把 `[FAIL]` 行贴回交接文档；确认属于宿主表示层差异的，再补进上面的容忍项表格，**不要**为了通过而放宽域代码 / Field.Data / story / storyType / bookmarks 的比较。

## 故障排查

### Word 侧弹出「编译错误」对话框

Word 会因此挂起并阻塞所有 COM 调用。先关掉弹窗（或结束**本次 runner 启动的** WINWORD），再重跑；runner 的 watchdog 与 finally 已处理「脚本被卡住」的场景，但仍建议先确认没有残留：

```powershell
# 只查看；确认进程是自动化启动的（而不是用户开着的文档）再 Stop-Process
Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object Id, StartTime, MainWindowTitle
```

### `RunConsistencyScenario returned no JSON`

VBA 抛错会被 COM 包装成 PowerShell 异常，异常信息里含 Word 的描述（Debug 配置下 `DiagnosticsReraiseIfDev` 会放大业务错误）。先看 runner 打印的 `WORD SIDE FAILED:` 行，再按需用 `-RunTimeoutSeconds` 放宽/收紧。

### WPS 侧 `FileSystem.WriteFile` 失败

`--arg` 传入的目录不存在时脚本会先尝试创建一级目录；若仍失败，改用省略 `--arg` 的默认 `%TEMP%` 路径，再把文件复制到 `test/consistency/out/` 后比对。

### 输出 JSON 带 UTF-8 BOM

Word 侧用 ADODB.Stream 写 UTF-8（会带 BOM）。`run-word.ps1`、`compare.mjs` 都已剥离 BOM；用编辑器/脚本自行读取时注意处理。

## 扩展新场景

新增场景时保持以下约定：

1. 输入只加到 `scenario-data.json`（唯一数据源），两侧场景函数从同一键读取；
2. `word-scenario.bas` 与 `wps-scenario.ts` 各加一个 `ConsistencyScenarioX` / `scenarioX`，并在入口的 scenario 列表里注册；场景结束前清理由它创建的全部对象；
3. 输出复用现有 schema（`fields` / `notes` / `bookmarks` / `totals`）；新增比较维度时同步改 `compare.mjs` 并在本 README 的「比较契约与容忍项」里说明；
4. 若某宿主只能复刻实现（而不是调用真实入口），在本 README 明确写出「比较的是产物形状，不是模块事件流程」。
