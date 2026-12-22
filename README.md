# EndNote 快速助手

`@local/endnote-helper` 是一个 DSH 插件：既有 `endnote_helper` 代理工具，也在左侧栏“自动化任务”下面提供独立的 **EndNote 辅助** 小窗。它对 Word 论文中的数字方括号、作者-年份、上标数字和脚注/尾注引文做不调用大模型的确定性解析与 EndNote 记录映射；在 Windows + 已安装 Microsoft Word 和 EndNote CWYW 的环境里，还可以生成真正的 EndNote 原生域稿。

> 当前版本：**0.4.0**。新增作者-年份正文引文、Word 上标数字引文与 Word 脚注/尾注引文。侧栏小窗、期刊要求读取与官方 `.ens` 校验、批注引文转换、未引用文献隔离库备注、小窗底部的 DSH token 用量显示，以及可配置存储位置和自动并入汇总库继续保留。`analyze` / `prepare` 是完全离线、只读输入的两档；`native` 需要有 Word/EndNote 的 Windows 环境。插件本身不调用大模型，源论文和原始 EndNote 库不会被写入。

## 功能

| action | 做什么 |
| --- | --- |
| `analyze` | 读取 `.docx` 和 EndNote 库快照，匹配每条参考文献到库记录号，写出 `report.md` 与 `analysis.json`。不写 Word，不启动应用。 |
| `prepare` | 在 `analyze` 基础上另存 `<原文件名>.endnote-preview.docx`：把全部正文数字引文替换为 `{Author, Year #RecNum}` 临时引文。仍保留原静态参考文献表，用于核对映射。 |
| `native` | 在 Windows 上复制隔离库、启动 Word/EndNote CWYW，运行 `ENFormatBibliography`，输出 **`<原文件名>.endnote-native.docx`**（真正的 `EN.CITE` + `EN.REFLIST` 域）以及本次使用的隔离库 ZIP。只写输出目录，不修改源论文或原库。 |

工具参数：

- `document_path`：输入 `.docx` 的绝对路径（只读；不支持 PDF / `.doc`）。
- `library_path`：EndNote `.enl`、它的 `.Data` 目录，或 `.Data/sdb/sdb.eni` 绝对路径。`native` 需要能定位到完整 `.enl` + `.Data`。
- `output_dir`：报告、分析和生成物目录。

支持的引文格式：

- 数字方括号：`[1]`、`[3, 4]`、`[29-31]`。
- **括号型作者-年份**：`(Fei et al., 2025)`、`(Fei et al., 2025; Wang et al., 2024)`。按第一作者姓氏和年份匹配已匹配到库的参考文献；遇到同作者同年的多个候选时不猜，原文保持不动。叙述式 `Smith et al. (2020)` 尚未支持。
- **Word 上标数字**：上标格式的 `1,2` 或 `[1]`。上标由 run 的 `vertAlign=superscript` 识别，不是按普通数字猜测；替换后会清除该段上标格式，由所选 EndNote 样式控制最终显示。
- **Word 脚注/尾注**：读取 `word/footnotes.xml`、`word/endnotes.xml` 内实际注文，识别并替换其中的引文，再交给 EndNote 格式化。脚注引文与正文引文一起校验。

参考文献表支持 `[n]` 编号式，以及 `References` / `参考文献` 标题下、每条一段的无编号作者-年份表（内部顺序编号只用于映射，不写进 Word）。`native` 要求参考文献条目和标题是正文顶层段落（不能位于表格或文本框），并且标题存在。

## DSH 小窗（侧栏“自动化任务”下方）

插件注册 `sidebar.panellist` 入口 `endnote-helper`（order 20，排在 order 10 的“自动化任务”之后），点击打开 `main` 面板“EndNote 辅助”。窗口里依次是：

主面板占满 DSH `main` 主内容区的宽度（不再有 920px 最大宽度、缩放、拖动或调整大小）；高度按主内容区顶部到窗口底边动态计算，超过时由面板自己的 `overflow-y: auto` 纵向滚动区显示鼠标滚轮滚动条，窗口尺寸变化会重新计算。回收站另有侧栏入口，位于 EndNote 辅助下方。

1. **论文（.docx）**：输入绝对路径，或用文件选择器上传（上传文件先进入插件 `out/ui/uploads/` 暂存；点击生成时会把原件归档到 F 盘任务文件夹，见下）。
2. **期刊要求（网址或文件）**：输入网址或要求文件路径；`读取要求并检索样式` 会读取 HTML/PDF/DOCX/TXT，提取 `.ens` 链接；若没有，会调用 DSH 的 Web 搜索并尝试读取候选官方页面。`其他要求` 只作为读取/检索的上下文，不用于生成 `.ens`。
3. **输出样式 `.ens`**：只有在读取要求后出现。有官方 `.ens` 时自动下载并用文件头校验；没有时显示“未获取到官方 .ens”，要求上传 `.ens` 或从 **Numbered / Vancouver** 中明确点击选择。
4. **格式要求**：带 `Numbered` / `Vancouver` 两个快捷选项；没有官方 `.ens` 时清空输入并强制由用户选择，不能依赖 EndNote 当前样式。
5. **其他要求**：自由文本，只用于检索/读取上下文。
6. **存储位置**：可自行选择 EndNote 数据位置（只读源库 `.enl`）、汇总库位置（`.enl`，成功后自动入库目标）和论文任务归档根目录；点“保存存储位置”持久化。

### 一篇论文一个归档文件夹

固定汇总根目录：`F:\论文数据\endnote\endnotes汇总库\`（可用环境变量 `DSH_ENDNOTE_PAPERS_ROOT` 覆盖）。点击“生成原生 EndNote 稿”时，每次新建一个文件夹：

```
F:\论文数据\endnote\endnotes汇总库\
  20261222-论文名称\
    原始文件\
      论文名称.docx
      要求-xxx.pdf                 （本地要求文件时）
      要求网址.txt                 （要求是网址时）
      其他要求.txt
      Numbered.ens 或上传的 .ens
    manifest.json
    report.md
    analysis.json
    论文名称.endnote-preview.docx
    论文名称.endnote-native.docx
    论文名称.endnote-native-library.zip
    论文名称.unused-references.json
```

- 文件夹名是 **北京时间当天日期（YYYYMMDD）+ 原论文文件名去掉 `.docx`**，例如 `20261222-论文名称`。同名文件夹已存在时自动用 `-2`、`-3` 区分，不会混进上一篇的目录。
- 上传阶段的文件仍先在插件 `out/ui/uploads/` 暂存，这样选择、读取要求、校验样式时可以修改；点击“生成原生 EndNote 稿”时才复制到 F 盘任务文件夹。新的转换不再把结果写到 `out/ui/runs`。
- 该文件夹里既有原稿、要求文件和所用 `.ens` 的原件副本，也有该次分析、报告、原生稿和隔离库 ZIP。原稿、原库仍不被修改；EndNote 的库处理逻辑保持现状（输出隔离库副本及其 Notes 未使用标记）。
- 汇总根目录下另有独立的 `EndNote汇总库.enl` 及 `EndNote汇总库.Data`，已放入测试论文《引用_renumbered_v12.docx》的 **75 条引文记录**（Journal Article 类型；75 个记录号与原分析一一对应）。这份汇总库是独立副本，原来的 `F:\论文数据\endnote\My EndNote Library.enl` 没有被修改或覆盖。

### 存储位置设置与自动入库

窗口中的“存储位置”可设置三个绝对路径并点“保存存储位置”持久化（保存于插件 `out/ui/storage-settings.json`）：

- **EndNote 数据位置**：转换时读取的源 `.enl`，必须与同名 `.Data/sdb/sdb.eni` 配对；只读，不改原库。新安装默认是 `%USERPROFILE%\Documents\EndNote\My EndNote Library.enl`（可用 `DSH_ENDNOTE_LIBRARY` 覆盖）；实际以你在窗口里保存的位置为准。
- **汇总库位置**：每次成功生成原生稿后自动追加引文记录的 `.enl`，必须带 `.Data`。默认是 `%USERPROFILE%\Documents\EndNote\EndNoteHelper汇总库.enl`（可用 `DSH_ENDNOTE_AGGREGATE_LIBRARY` 覆盖）。如果你把它改到一个尚不存在的新位置，保存时会把当前汇总库复制到新位置作为种子；若当前汇总库也不存在，则以 EndNote 数据位置里的源库为种子创建。
- **论文任务归档根目录**：每次转换新建 `YYYYMMDD-论文名` 子文件夹的位置。默认是 `%USERPROFILE%\Documents\EndNote\EndNoteHelper任务`（可用 `DSH_ENDNOTE_PAPERS_ROOT` 覆盖）。

自动入库在每次原生转换成功后运行：取最终正文实际引用到的唯一记录号（包括批注转成的引文），把源库中的对应记录追加到汇总库，不改动已有记录；按归一化 DOI 去重，无 DOI 时用题名 + 第一作者姓氏 + 年份。重复记录跳过；新记录分配下一个记录号并复制源记录的排序键。界面与 `report.md` 会显示“新增 / 已存在跳过 / 入库后记录总数”；如果入库失败，原生稿仍保留，但界面会显示“自动入库失败”及原因，`analysis.aggregate_ingest` 也保留错误。

2026-12-22 实测：对同一篇测试论文再跑一次，汇总库返回新增 0、重复 75，记录数保持 75；另外在隔离副本上把一个源记录改成新 DOI 后，汇总库正确新增为记录 76，再次入库不重复新增。

窗口底部有用户提示：“本插件允许使用批注插入引文，但不保证批注内容正确，也不保证所有批注都是引文；只有同时包含作者、文献题名、期刊名、DOI 且核对通过的批注才会被处理，其余批注保持原样。”

若已启用 DSH 的 `dsh-usage-billing`，窗口底部会读取 `/usage-billing?view=dock`，显示今日与累计 tokens、费用；没有该插件时显示“未检测到用量统计插件”。这个数字是该插件记录的本机 DSH 总用量，本插件不额外调用大模型。

### 样式优先级与严格执行

期刊要求优先：

1. 要求文本/网页直接提供官方 `.ens`；
2. 否则用期刊名/要求和 `其他要求` 拼接检索，优先从期刊/出版社页面找 `.ens` 链接并下载；
3. 都没有官方 `.ens` 时，只能由用户上传 `.ens`，或明确点击 `Numbered` / `Vancouver`；
4. 永远不会根据自由文本自动合成 `.ens`。

官方 `.ens` 自动下载时先检查大小和 EndNote 样式文件头 `RSFTSTYL`，随后复制到 `Documents\EndNote\Styles`（重名时添加后缀）并验证。格式化前通过 Word 文档变量 `EN.Layout` 的 `<Style>` 指定所选样式（必须等于已安装 `.ens` 的主文件名），不依赖 EndNote 应用当前显示样式。官方链接下载失败时会给出候选链接并要求上传，不能把“搜索失败”说成“官方不存在”。

`.ens` 搜索使用 DSH 的 Web 服务；若本机没有可靠的互联网访问，可能只能得到候选链接而无法自动下载，此时回退到上传/手选。

## 批注引文、重排与未引用文献

小窗流程先读取正文与脚注/尾注中的引文和静态文献表，再把它们替换成 EndNote 临时引文；Word 批注仍保留在这份预览副本中。批注按以下规则处理：

面板标题右侧有“使用说明”按钮，打开后会看到当前插件的操作说明。首次打开面板会自动弹出该说明；窗口底部的“不再提示”会关闭窗口并在本机记住不再自动弹出（`localStorage` 键 `endnote-helper.guide.v1.dismissed`），仍可通过标题旁的“使用说明”手动重开。

- 只处理同时能读出 **作者、文献题名、期刊名、DOI** 的顶层批注，并且 DOI 必须唯一命中隔离库中的一条记录；批注文字要包含该记录第一作者姓氏、题名字词和期刊词。回复、已解决、缺字段、字段不一致、多个 DOI、没有库记录或 DOI 歧义的批注都跳过，原样保留并写入 `comment_citations.skipped` 原因。
- 一条合格批注只产生一条引文：在 `w:commentRangeEnd` 后面插入 `{Surname, Year #RecNum}` 临时引文，不改锚定文字；然后只从**输出副本**移除这条批注的标记和批注体。原稿不变。
- 合格批注和原有数字引文一起参与 Word `ENFormatBibliography`。EndNote 按正文首次出现顺序重新编号，因此引用编号与旧静态表的编号可能不同。
- 默认范围是正文、表格和图注，并扩展读取 Word 脚注/尾注；文本框段落仍会被跳过。发现文本框有类似引文的内容时，会在 `issues`/报告中给出 warning，提示人工检查。原文和报告都不会因此被改写。

生成原生稿后，以原生引文域中的实际唯一记录号为准：

- 原静态参考文献表中**没有被正文或已处理批注引用**的条目，不出现在最终 `EN.REFLIST` 中；不删除库记录。
- 插件在输出隔离库 ZIP 中给这些记录追加 `Notes` 备注：`[EndNote Helper] 当前论文未使用 — <论文名>`，并输出 `<stem>.unused-references.json` 和在报告中列出。原库不受影响。
- 正文引用但没有匹配到静态文献表条目的情况仍按原有分析的 error/warning 返回，不会静默删掉引文。

端到端验证（2026-12-22）：带一条合格批注的副本生成 64 个 `EN.CITE` 域、91 次记录引用，原批注数降为 0；从正文去掉对记录 75 的全部引用后，最终书目为 74 条，隔离库中记录 75 的 `Notes` 被追加标记且 `quick_check` 通过。

## 原生 action（Windows）

前置条件：

1. 已安装 Microsoft Word（桌面版）及可用的 EndNote CWYW Word 模板；已安装 EndNote 桌面版。`native` 代理工具仍依赖 EndNote 当前输出样式；DSH 小窗会通过 `EN.Layout` 显式指定用户在窗口中确认的样式。
2. 调用前关闭已有的 Word 和 EndNote 进程。`native` 会自己启动无界面的 Word 和 EndNote，不会结束用户已打开的进程；检测到已有进程时会拒绝执行。
3. `library_path` 指向一份元数据已经正确的 EndNote 库。**这个 action 不会自动修改参考类型或作者姓名**。

流程与安全边界：

- 先在 `output_dir` 写预览稿和报告；从预览移除原静态参考文献条目，仅在后面紧跟“纯空白段落”时一并移除这个分隔段，再由 Word COM 运行 EndNote 的 `ENFormatBibliography`。
- 生成 `EN.REFLIST` 后，把完整书目域（含字段结束段）移到原 References 标题后，而不是留在文档最末尾；随后校验并清理 EndNote 新增的空段。
- EndNote 使用输入库在 `output_dir` 内的临时副本。成功后该副本会压缩成 `<原文件名>.endnote-native-library.zip`（含 `.enl` 与 `.Data`）；以后更新最终稿时请解压并打开这份库。
- 为避开此机已知的 Word + Zotero 启动模板冲突，若 `%APPDATA%\Microsoft\Word\STARTUP\Zotero.dotm` 存在，会临时将其改名为 `Zotero.dotm.endnote-helper-temp-disabled`，Word 结束后立即恢复并对比 SHA-256；若发现残留备份则拒绝执行，不会覆盖。
- 输入论文与输入库的哈希在结束时复核，必须与调用时一致。遇到缺样式、超时、载荷缺失、作者字段异常、书目位置不对等失败，不会把损坏稿当作原生稿返回。
- 代理工具 `native` 使用当前 EndNote 输出样式；DSH 小窗的工作流使用 `EN.Layout` 显式设置 `Numbered` / `Vancouver` 或已安装的官方 `.ens`。v0.3.0 已实测：应用当前样式为 Vancouver 时，文档变量设为 Numbered 的稿输出样式为 Numbered；下载并安装的测试 `.ens` 同理可用。

## 本机样例结果

对隔离副本 `引用_renumbered_v12.docx` 和修正库运行 v0.2.0 的 `native`，成功（一次约 24 秒）：

- 63 个原生 `EN.CITE` 域；共 90 次记录引用，覆盖 75 个唯一记录号。12 个较大的合并引文由 Word 的嵌套 `EN.CITE.DATA` 数据字段承载（`w:fldData`，仍为完整、可更新的 EndNote 原生引文）。
- 1 个 `EN.REFLIST` 字段，75 条编号 1–75 的参考文献，位于 `References` 标题正下方；其后的正文表格/图注内容与预览逐段一致。
- 最终文档为 282 段（与预览相同），0 个残留 `{...#n}` 临时引文，10 个 HYPERLINK 字段被 Word 规范化为 10 个 `w:hyperlink` 元素；2 个表格、12 个节、8 个内嵌图形保留。
- 全部 90 个引文记录都是 Journal Article，作者字段已正确拆分为独立 `<author>`；无换行合并作者。
- 文字样式与域结构自检通过；`EN.Libraries` 指向修正副本 `EndNoteHelper-V12-corrected`，布局为 `Numbered`。
- 验证素材与手工报告在 `out/v12/`；v0.2.0 的端到端测试输出在 `out/native-action-test-3/` 与 `out/native-action-tool-test-2/`（均未改动源文件）。原始坏库的负向测试输出在 `out/native-action-badlib-test-1/`，它被正确拒绝且没有生成原生稿。

### 本机样例库的重要提醒

本机原始库的 75 条记录的 `reference_type=17`，在本机 EndNote 中实际是 **Bill** 而不是 Journal Article；作者字段使用 LF 分隔。直接用该库格式会得到 `ref-type name="Bill"` 和合并作者的错误书目。我们只为**隔离副本**做了修正：

- Journal Article 类型号改为本机 EndNote 实际存储的 `0`；
- 73 条多作者记录的 `author` 分隔改为 CR；
- 未改任何作者姓名、题名、DOI 或原始库中的文献内容。

修正副本位于 `out/v12/library-corrected/EndNoteHelper-V12-corrected.enl`，另有 ZIP。原始库仍保持原状态（打开它时 EndNote 自动新增了一条排序缓存 `csort`，但文献记录逐条一致）。**不要用原始库直接更新最终稿。**

另外 3 条库记录与原始手写文献表的第一作者不一致（记录 3、8、67），报告会给出 warning。公开记录核对提示记录 3 第一作者应为 `Li, Feng`（非库中 `Feng, Li`），记录 67 应为 `De Vivo, Marco`（非 `Vivo, Marco De`）；本次没有擅自改这些姓名。它们会影响 EndNote 输出的书目作者。

## 离线部分的工作方式

`analyze` 先用归一化 DOI 精确匹配；无唯一 DOI 时回退到标题词覆盖、年份和作者。它还会检查已有 EndNote 引文域：旧记录号是否对应当前库、字段是否缺少记录数据或为空。`prepare` 删除这些旧域，改写为当前库记录号的临时引文，保留静态参考文献表作为对照。

`report.md` 是中文摘要与问题清单；`analysis.json` 包含全部 75 条参考条目、63 组引文、临时引文与映射。工具只向模型返回紧凑摘要与文件路径；解析不调用大模型、不联网。

先看报告的读者应优先读取 `out/v12/report.md`（本机已完成的原生报告）或 `native` 新输出目录的 `report.md`。`prepare` 的 `<stem>.endnote-preview.docx` 只是中间稿：有临时引文和静态参考文献表，不是原生稿。

## 开发与测试

```powershell
python -X utf8 -m unittest discover -s tests -p "test_*.py" -v
```

2026-12-22 的测试：**12 个单元/契约测试全部通过**（原有 9 个 + 新增的括号型作者-年份、无编号参考文献表、上标文本范围 3 个）。`out/author-year-workflow-test-1/` 是 `Annotated` Author-Date 样式原生稿实测（3 个 `EN.CITE` 域、2 个唯一记录、2 条书目）；`out/footnote-workflow-test-1/` 是用 Word COM 生成真实 `word/footnotes.xml` 脚注后跑通的原生稿（正文 1 域、脚注 1 域，共 2 域，脚注内有真正的 `ADDIN EN.CITE` 域）。上标样例在 `out/native-work/superscript-test-preview.docx`。另有 v0.3.0 的批注、未引用文献、样式下载安装与 UI API 实机测试输出，分别位于 `out/comment-workflow-numbered-test-1/`、`out/unused-workflow-test-1/` 和 `out/ui/runs/`；归档目录与自动入库 E2E 已实测，测试任务文件夹已删除，汇总库保留。

`native` 的 Windows 实现分三处：

- `index.js`：`endnote_helper` 的 action schema、紧凑渲染和 native 超时。
- `src/endnote_helper.py`：analysis / preview / CLI，`run('native', ...)` 懒加载原生模块。
- `src/endnote_native.py` + `src/native_word.ps1`：隔离库、进程/恢复保护、Word COM 脚本、`EN.REFLIST` 移动和 XML 自检。

本机原生流程依赖 Word COM 与 EndNote CWYW 的 `Application.Run("ENFormatBibliography")`。这个路线和 `EN.CITE` / `EN.REFLIST` 校验思路参考了公开项目 [EndNote for Word](https://github.com/felimet/endnote-for-word) 的文档；没有复制或依赖该项目的代码。

## 实际限制与未覆盖面

- `native` 是 Windows 专属；不适用于 macOS、Linux、WPS、Word 网页版或没有 EndNote CWYW 的环境。
- 具体依赖当前 EndNote 版本的 `ENFormatBibliography` 宏、Word 的字段行为、EndNote 安装样式；未在 EndNote 20/21/其他语言版或其它 Word 版本上实机测试。
- 只支持上述已实现的引文格式；不处理叙述式作者-年份、受保护/只读文档、修订模式或表格/文本框内的参考文献表。作者-年份同一作者同年有多个候选时不猜；脚注/尾注引用顺序的校验按正文组在前、注文组在后进行，最终编号和脚注显示格式由所选 EndNote 样式决定。
- 不对任意库自动修复；错误参考类型/作者分隔符会由自检拒绝，或者只给 warning。此机原始库的 Bill 问题是实例，不是通用修复机制。
- DSH 小窗可以读取要求、搜索并尝试自动下载 `.ens`；没有网络或官方页面动态渲染时可能只能给出候选链接，必须人工上传。代理工具 `native` 仍只使用 EndNote 当前样式。
- 默认范围与已知边界：批注按锚点处理；正文表格/图注随文档读取；脚注/尾注引文已支持，文本框被跳过并给出 warning。无法保证批注中的“作者/题名/期刊名”是完整规范写法，只做 DOI + 库记录 + 文本证据的确定性核对，因此界面有“不保证”提示，提交前需人工复核。
- 如果用户同时上传官方 `.ens`、或在有官方 `.ens` 时手动点击内置样式，界面以后者作为显式覆盖（官方仍是默认优先项）。
- 输出未做人工版式审查；已通过 Word COM 打开/保存、XML 结构自检和与独立对照稿的一致校验。字段更新渲染后的版式仍建议用户自己打开确认。
