# eqnum 工程状态（2026-12-03）

## 1. 项目目标

在 WPS 文字（Linux）中为公式自动编号，当前主形态是 JS 加载项（任务窗格 + 功能区），`src/wps-eqnum.js` 同时保留宏入口：

- 任务窗格提供「编号当前公式」「本章重编号」「全文重编号」「插入引用」「刷新引用」，设置 / 文档统计 / 日志均为可收起抽屉
- 功能区并入内置「插入」标签的「公式编号」分组
- 支持全文连续编号 `(1)` 与按章编号 `(2.1)`，章层级可配置
- 按章编号必须与章节号联动：`STYLEREF` + `SEQ 公式 \s`
- 显示公式用无边框两栏表格排版：左列公式居中，右列编号右对齐，表格对齐版心
- 引用使用原生题注引用或本工具书签 REF，重编号后自动刷新（重建同名书签）

## 2. 环境与探测结论

**运行环境**
- WPS 文字 12.0 / 12.1.2.29183，Linux，`/usr/lib/office6`
- 宏编辑器为 JSA：模块顶层只能放函数声明，不能有变量初始化或函数调用
- 所有脚本都必须把常量和辅助函数放在入口函数内部

**已验证可用**
- `Document.OMaths`、`OMath.Type`（0=显示，1=行内）
- `InlineShapes` + `OLEFormat.ProgID`
- `Fields.Add(..., -1, " SEQ/STYLEREF/REF ... ", ...)`、`Field.Update()`、`Fields.Update()`
- `Bookmarks` 创建 / `Exists` / 删除
- `CustomDocumentProperties` 读写
- `Range.ConvertToTable("\t")` 保留 OMML 公式
- 表格：边框关闭、宽度百分比、`Cell.Width`、垂直居中、单元格合并、内边距 0
- `ListFormat.ListString` 读取标题自动编号
- `InsertCaption("公式", ...)` 可用，会生成 `STYLEREF 1 \s` + `SEQ 公式 \s 1`
- 原生交叉引用（类型=1 整项题注）会生成 `REF _Ref...`，**结果带外层括号**
- 表格单元格内的题注字段可被原生交叉引用识别
- `STYLEREF 2 \n` / `STYLEREF 2 \w` / `STYLEREF "标题 2" \n` 都能返回 `1.1`、`1.2`
- `SEQ 公式 \s 2` 按标题 2 重置；`SEQ EQNUM` 与 `SEQ 公式` 是独立计数器
- `CommandBars` 可定位「插入 → 引用 → 交叉引用」（Id=775），`Execute()` 能打开原生对话框

**已验证不可用 / 有限制**
- `Range.Areas` 不存在：Writer 不支持不连续多选
- 单元格 / 列的 `PreferredWidthType = 1`（自动宽度）不生效
- `AutoFitBehavior(1)`（按内容）会让表格总宽缩成内容宽
- 原生交叉引用对话框无法通过 API 预选「公式」，只能打开后手动选一次
- `Dialogs.Item(41).Show()` 报错；`ExecuteMso("InsertCrossReference")` 是空操作
- `CommandBars.FindControl(0, 775)` 返回空，必须扫描菜单栏定位

## 3. 目标文档与扫描数据

- `可配置型卫星定位接收机软件架构设计方案.docm`
- 7556 段落、8217 OMaths（显示 548 / 行内 7669）、71 InlineShapes、7363 域、16 书签、31 表格
- 标题 1 共 9 个，标题 2 共 52 个；`ListString` 可读

**显示公式分类（早期只统计 Type=0）**

| 分类 | 数量 |
|---|---|
| 可编号（独占段落、非表格） | 100 |
| 正文混排 | 231 |
| 表格内 | 74 |
| 同段多公式 | 143 |
| 读取失败 / 其他对象 | 0 |

**全文重编号候选**
- 候选 **988 个**，全部为 `Type=1` 行内公式、独占段落、编号在下一段
- 已确认这些是合法公式编号，不是 `(1.14)中得到：` 这类正文引用
- 例：段 #252 公式段只有公式，段 #253 只有 `(1.1)`
- 已修复误判：编号后面必须是纯非打印字符；跨段下一段若含公式/对象，只接受“编号 + 非打印字符 + 对象”
- StyleSeparator 允许字符集合：`\v \n \r \u001E \u001F \u2028 \u2029`（不含分页符 `\f`）

**现有编号**
- 显示公式段落中旧编号 103 处，混有正文引用（如“式(2.85)”“由(1.9)可知”）
- MathType 公式 7 个（显示 3、行内 4、表格内 3）
- MathType 域：`ZEqnNum` 66、`SEQ MTEqn/MTSec` 12、`MTPlaceRef` 3，其中 38 个结果显示“错误”

## 4. 已确认的需求决策

- **编号当前**：不限制公式 Type；混排时先确认再拆成独立段落；只编当前公式，不触发全文重排
- **全文重编号**：只处理“公式后面已有编号”的公式；允许空格、制表符、软/硬换行、StyleSeparator，不跨分页/分节符；编号后若还有正文，不算公式编号
- **多公式段**：暂不处理（2C）
- **旧编号清理**：只清公式尾部编号，正文引用不动（3A）；跨段旧号也识别并删除
- **MathType**：保留原有编号，不纳入新编号体系
- **编号外观**：半角括号；连续 `(1)`；按章 `(2.1)`；层级可配置
- **章节联动**：按章始终使用 `STYLEREF <层级> \n` + `SEQ 公式 \s <层级>`，不使用“普通文本章号 + 显式 `SEQ \r`”方案
- **版式**：无边框两栏表格，表宽 = 版心宽 100%，右列宽按最长编号计算，左列 = 版心宽 − 右列宽
- **引用**：原生题注引用（整项题注，带括号）或本工具 `EQNUM_REF_` 书签 REF；前缀默认“式”
- **设置存储**：文档自定义属性
- **刷新引用**：`全部 / 仅本工具 / 不刷新`，默认“仅本工具”
- **子公式编号**：设置项保留，暂不生效

## 5. 宽度方案（已实测）

- 版心宽 = `PageSetup.PageWidth - LeftMargin - RightMargin`，目标文档约 415.3pt / 14.65cm
- 表格 `PreferredWidthType = 2`、`PreferredWidth = 100`
- 右列 `Cell(1,2).Width = 编号宽度`
- 左列 `Cell(1,1).Width = 版心宽 - 编号宽度`
- 编号宽度公式：`字符数 × 字号 × 0.55 + 8pt`，限制 32–64pt
  - 五号字下 `(2.1)` ≈ 36pt / 1.27cm
  - `(10.123)` ≈ 48pt / 1.69cm
- 之后再设回表格 100% 不会重置列宽

## 6. 文件清单

| 路径 | 用途 |
|---|---|
| `src/wps-eqnum.js` | 主功能，全部入口宏 |
| `src/wps-eqnum-scan.js` | 早期只读扫描与编号预览 |
| `probe/wps-eqnum-probe.js` | 第一轮 API 能力探测 |
| `probe/wps-eqnum-probe2.js` | 第二轮 OMaths / 现有编号探测 |
| `probe/wps-eqnum-proto1.js` | 单公式排版链路原型（20 项 PASS） |
| `probe/wps-eqnum-width-test*.js` | 编号列宽度试验 1–3（3 为最终方案） |
| `probe/wps-eqnum-styleref-test.js` | STYLEREF 兼容性探测 |
| `probe/wps-eqnum-caption-test*.js` | 题注、交叉引用、表格内题注探测 |
| `probe/wps-eqnum-caption-paren-test.js` | 原生题注引用是否带括号 |
| `probe/wps-eqnum-caption-level2*.js` | 二级章 `STYLEREF` / `SEQ \s` 探测 |
| `probe/wps-eqnum-xref-dialog-test.js` | 原生交叉引用对话框 API 探测 |
| `probe/wps-eqnum-commandbar-test.js` | `CommandBars.ExecuteMso` 探测 |
| `probe/wps-eqnum-commandbar-scan.js` | 扫描菜单栏，定位交叉引用 Id=775 |
| `可配置型卫星定位接收机软件架构设计方案.docm` | 目标文档；测试一律使用副本 |

## 7. 主脚本实现状态

**入口宏（`src/wps-eqnum.js`）**
- `EQNUM_CURRENT()`：编号光标所在公式，不重排其他公式
- `EQNUM_RENUMBER()`：全文重编号
- `EQNUM_REFRESH()`：
  - `1` = 只刷新当前章节已有编号
  - `2` = 刷新全文已有编号
  - `3` = 扫描并重编号当前章节（只扫描章节段落范围）
- `EQNUM_SETTINGS()`：编号模式、章层级、起始值、引用前缀、刷新引用策略
- `EQNUM_INSERT_REF()`：打开 WPS 原生交叉引用对话框（CommandBars Id=775），失败回退输入框 + 书签 REF
- `EQNUM_UPDATE_REFS()`：单独刷新全文引用（`all` 模式，较慢）

**核心机制**
- 公式识别：全文重编号按“公式后面已有编号”筛选；编号当前不限 Type；已生成表格通过右单元格书签 `EQNUM_NUM_xxxx` 识别
- 建表（v30）：建 **1×2 空表**（`Tables.Add(段尾, 1, 2)`）→ 取公式片段的 `Range.WordOpenXML()` → `Cell(1,1).Range.InsertXML(xml)` → 删原段落
  - 不能用 `ConvertToTable("\t")`：制表符会被吸进数学区，右栏出现裸 `m:r`，引用被当成公式对象
  - 不能用 `ConvertToTable(0)` + `Cell.Split`：右栏克隆 `<m:rPr/>`，编号仍落在数学区
  - 不能用 `Cell.Range.FormattedText` 赋值：加载项环境下跨进程死锁，必卡死
  - 不能用剪贴板：可用，但每处理一个公式就覆盖一次用户剪贴板
  - 插入后校验：左栏 `OMaths > 0`，右栏必须为 0，否则记 WARN / FAIL
- 编号：右单元格写入 `( STYLEREF <层级> \n . SEQ 公式 \s <层级> )`；连续模式为 `( SEQ 公式 )`；套用「题注」样式并恢复字号
- 章节联动：按章模式保留 `STYLEREF` + `SEQ \s`，性能优化不改变编号结构
- 书签：`EQNUM_NUM_0001` 起，覆盖整段编号
- 重排：扫描 → **倒序**删除旧号/写题注字段 → 更新书签内全部域 → 按 `CFG.refreshRefs` 刷新引用
  - 倒序理由：前面的表格化不会让后面已捕获的 Range/OMath 失效
  - 2026-11-24 试过正序 + 临时书签 `EQNUM_ANC_` 锚点：更慢（2556s vs 1883s），已回退
  - 结论：换顺序不是性能杠杆，单条开销来自每次编辑触发的整篇重排；正序还需额外维护锚点
  - 下一段定位改为 `nextParagraphAfter`（`Paragraph.Next` → 段尾折叠区域），不再依赖段落序号；扫描阶段仍保留序号兜底
  - `removeOldNumber` 支持传入实时段落对象（`trail.nextPara`），倒序时仍走 `paraIndex` 兜底
- 旧编号处理（v11）：`EQNUM_CURRENT` / `EQNUM_REFRESH` / `EQNUM_RENUMBER` 共用 `removeOldNumber`
  - 旧编号单独成段时整段删除；范围删除后只剩 `1.1)`、`)` 等残片也删整段
  - 同段旧号由建表清理逻辑处理
  - **已彻底移除** `mergeTrailingIntoFormula`：WPS 上跨 OMath 的文本替换会留残片、破坏结构
  - 回归理由：用户要求文档内容干净，接受删除开销（隐藏方案会让旧编号永久留在文件里）
- 旧编号引用（v31）：编号写完后用 `readdRefBookmarks` 在**新编号范围上重建同名 `_Ref…` 书签**，正文原生 REF 域一个字符都不改，F9 即显示新编号
  - 重建失败的书签才用 `repointRefFields` 改写域代码指向新书签；域数 > 4000 时跳过兜底，避免 O(n²) 卡死
  - **不再**询问“更新 / 忽略”，也**不再**替换正文里手打的纯文本引用（如 `式(1.1)`）；面板上的单选组与“执行前不再弹确认框”已移除
  - 纯文本引用不复写是刻意取舍：无法区分“手动引用”和“公式编号文本”，替换会误伤正文
- 排版：表级内边距、表级段落格式、`Cells.VerticalAlignment` 批量垂直居中（失败回退逐单元格）
- 引用书签：`EQNUM_INSERT_REF` 插入 REF 后用 `EQNUM_REF_xxxx` 包住域
- 引用刷新默认 `ours`：只遍历 `EQNUM_REF_` 书签，不扫描 7486 个域
- 章节扫描：`chapterBounds` 定位当前章节起止段 → `collectFormulas` 只扫该范围

## 8. 性能实测与预估

**第 1 章 123 个公式实测：倒序 vs 正序**

| 版本 | 循环总用时 | 单条耗时 |
|---|---|---|
| 倒序（v2） | 1883 秒 | 2.6s → 26s 递增 |
| 正序 + 书签锚点（v3） | 2556 秒 | 7s → 30s |

- 正序的单条耗时几乎全部落在「定位删号」：13–28 秒；转表/排版/写号只有几十毫秒
- 说明真正的瓶颈是**每次编辑触发的整篇重排**，与处理方向无关；换顺序无法解决
- 编号域更新仅 3.3 秒（123 个）、引用 `ours` 24ms，都不是瓶颈
- 引用 `all` 模式 874 个 `_Ref` 曾耗时 914 秒，默认已改为 `ours`

**历史尝试（均已否决，勿重复）**
- `mergeTrailingIntoFormula`（v6）：把旧号段并进公式段再转表，省一次删除；WPS 上跨 OMath 的文本替换会留残片、破坏结构，**已彻底移除**
- `pauseHeavyUpdates` / `resumeHeavyUpdates`（v5）：实测对本项目无收益，代码保留
- 写号 `deferUpdate=true`：收益仅约 1–2 秒，风险不值得，已放弃
- 隐藏旧编号（v9）：旧编号会以隐藏文字永久留在文件里，且按书签统一删除依旧过慢，已回退（见第 8 节末）
- 制表位替代表格：删号耗时不变（表格不是元凶），写号反而从 ~0.1s 涨到 4.2s，已否决

**章节模式第 3 项**
- 只扫描当前章节范围，预计 1–2 分钟，而不是全文 10 分钟
- 章号仍由 `STYLEREF` 解析，不受扫描范围影响

## 9. 已知限制与风险

- 全文重编号只处理“后面已有编号”的公式；没有编号的公式不会自动编号；同段多公式仍跳过；非本工具表格内公式不处理
- 题注章号依赖 `STYLEREF`：公式位于第一个标题之前时可能显示“未找到关联章节样式”
- 旧 `SEQ EQNUM` 域不参与 `SEQ 公式` 计数；切换后需一次全文重编号
- 文档中其他手动「公式」题注会共用 `SEQ 公式` 计数器
- 连续模式起始值只作用于全文重编号的第一个公式
- 正文已有 `式(2.85)` 是普通文本，按设计**不会**被改写；重编号后可能与新编号不一致，需人工核对
- MathType 公式保留旧编号；38 个损坏域不处理
- `Cell.Range.Text = ""` 清空编号单元格已验证；建表已改为 `Tables.Add` + `InsertXML(WordOpenXML())`，不再依赖 `ConvertToTable`
- 原生交叉引用对话框无法预选「公式」，需手动选一次
- 刷新引用默认只刷 `EQNUM_REF_` 书签；原生 `_Ref` 需 F9 / 打印，或建表后重建的同名书签
- 旧版本插入的引用没有 `EQNUM_REF_` 书签，`ours` 模式会提示未找到
- 若中途失败，文档可能处于部分修改状态；必须使用副本并先备份

## 10. 回归测试顺序

1. 关闭 WPS，复制目标 `.docm` 作为测试副本（目录里有锁文件 `.~...docm`）
2. 加载项已部署到 `jsaddons/eqnum_0.2.10`（build 1）；各按钮直接在加载项页执行，只有「编号设置」会打开右侧面板
3. 在设置抽屉里确认：编号模式、章层级、刷新引用=仅本工具（改动即写入当前文档，无需保存按钮）
4. 光标放到第 1 章，点「本章重编号」
   - 日志开头版本应为 `2026-12-03-v47`
   - 检查表格右列编号、公式在左列、表宽等于版心
   - 旧编号与新编号不同的公式，正文原生引用按 F9 后应显示新编号，且光标停在章号上不再弹公式编辑器
5. 检查域代码：`STYLEREF <层级> \n` + `SEQ 公式 \s <层级>`
6. 点「插入引用」，确认原生交叉引用对话框能打开，类型选「公式」，整项题注显示 `(2.1)`
7. 单章稳定后再跑「全文重编号」；监控 `旧号/转表/排版/写号/编号域/引用域` 日志
8. 宏版回归：把 `src/wps-eqnum.js` 粘贴到宏编辑器，运行同一批 `EQNUM_*` 入口
9. 性能仍受限于「每次编辑触发整篇重排」，暂不再做单项优化；如需提速只能减少编辑次数

## 11. 运行方式与安全约定

- 宏编辑器 → 新建脚本 → 粘贴完整文件 → 运行对应 `EQNUM_*` 入口
- 可在 WPS 自定义工具栏/快速访问栏绑定这些宏
- 主脚本会修改当前文档，执行前必须备份，优先使用副本
- 探测/宽度/题注试验只在新文档或只读模式下运行
- 目标 `.docm` 是否已被修改需在下次开始时确认；不要直接在唯一正式文档上跑全文重编号

## 12. 加载项版本（2026-11-24 起）

**决定**：宏版性能优化暂停（倒序/正序、自动分页、合并旧号均无实质收益），改为加载项版，好处是不随文档保存、UI 可自定义。

**环境确认**
- WPS 12.1.2.29183，`/usr/lib/office6`，自带 `addons/jsapi`、`kcef`、`kwpsjsrunner`
- 加载项目录：`~/.local/share/Kingsoft/wps/jsaddons`（已存在）
- 官方约定：WPS 启动后读取 `jsaddons/publish.xml`，再加载对应组件目录下的 `ribbon.xml` + `main.js`
- **必须自带 `index.html`**（官方模板也带），内容只需一行引入 `./main.js`；文档里“WPS 自动创建 index.html”的说法不可依赖
- **对象模型入口是 `window.Application`**，不是 `wps.WpsApplication()`；直接写 `typeof wps.X` 会抛 ReferenceError，导致回调静默失败（v0.1.0 的故障原因）
- 常用 API（来自官方模板 `@wps-jsapi/wps`）：
  - `Application.ShowDialog(url, title, w, h, modal)`
  - `Application.CreateTaskPane(url)` / `GetTaskPane(id)` / `PluginStorage` / `ribbonUI.InvalidateControl(id)`
  - `GetUrlPath()` 用 `document.location` 推算加载项根路径
  - `alert()` 可用
- 离线安装格式（源自 wpsjs 2.2.3 `src/lib/build.js`）：
  ```xml
  <jsplugins>
    <jsplugin name="eqnum" type="wps" url="eqnum_0.1.1" version="0.1.1"
              enable="enable_dev" install="null" customDomain=""/>
  </jsplugins>
  ```
  目录为 `jsaddons/eqnum_0.1.1/`，`url` 就是该相对目录名
- WPS 首次加载后会在 jsaddons 下生成 `authaddin.json`（记录 name/path/md5/enable/isload）与 `jsaddinblockhost.ini`；未签名加载项在 `enable_dev` 下可以加载
- 调试：加载项页面按 `ALT + F12` 打开调试器，`console.log` 输出在 Console

**已创建文件**
| 路径 | 用途 |
|---|---|
| `addon/index.html` | 加载项入口：依次引入 `js/shim.js` → `js/wps-eqnum.js` → `main.js`（按钮可直接调用核心） |
| `addon/ribbon.xml` | 「插入」标签 → 「公式编号」分组：编号当前公式(large) / 本章重编号 / 全文重编号 / 插入引用(large) / 刷新引用 / 编号设置 |
| `addon/main.js` | 功能区回调：面板可见则投递动作，否则在本页直接执行核心；启动时预创建隐藏面板 |
| `addon/ui/panel.html` | 任务窗格：5 个等宽竖排按钮 + 进度条/中止/界面响应；设置、文档统计、日志为可收起抽屉 |
| `addon/images/eqnum-current.png` | 功能区「编号当前公式」大按钮图标（32×32，x + 蓝色 (1)） |
| `addon/images/eqnum-insert-ref.png` | 功能区「插入引用」大按钮图标（32×32，文档 + 箭头 + 橙色 (1)） |
| `addon/js/shim.js` | 适配层：`Application` 别名、`confirm/alert/InputBox` 转到面板日志、`console.log` 汇总到 `EQNUM_BUS` |
| `addon/js/panel.js` | 面板逻辑：设置随文档自动读写、调度动作、日志渲染、轮询动作队列 |
| `addon/install.sh` | 复制到 jsaddons 并维护 publish.xml；**把 `src/wps-eqnum.js` 复制为 `js/wps-eqnum.js`**（单一实现来源） |
| `addon/package.sh` | 构建发布包：`dist/eqnum-<版本>-build<N>-linux.{tar.gz,zip}`（版本/build 取自 main.js） |
| `addon/pkg/` | 发布包模板：`install.sh` / `uninstall.sh`（自动识别 jsaddons 路径）/ `README.txt` |
| `dist/eqnum-0.2.10-build1-linux.tar.gz`、`.zip` | 可直接分发的安装包，解压后 `bash install.sh` |
| `addon/uninstall.sh` | 删除目录并移除 publish.xml 条目 |

**架构：核心逻辑复用宏脚本**
- 面板页按 `shim.js → wps-eqnum.js → panel.js` 顺序加载，直接调用全局入口 `EQNUM_CURRENT/EQNUM_RENUMBER/EQNUM_REFRESH/EQNUM_INSERT_REF/EQNUM_UPDATE_REFS`
- `addon/js/wps-eqnum.js` 只是运行时副本：`install.sh` 从 `src` 复制到安装目录，`package.sh` 打包前也用 `src` 覆盖，**禁止以它为改动来源**（build 1 曾因打包用了旧副本导致修复未生效）
- `wps-eqnum.js` 里所有辅助函数与 `CFG/state` 都在 `EQNUM_MAIN()` 内部，加载时不会执行任何逻辑
- `main()` 增加 `if (typeof mode === "undefined" || !mode) return;` 作为保险
- 面板自己读写文档属性（键名与宏版一致：`EQNUM_MODE/LEVEL/START/REF_PREFIX/REFRESH_REFS`），不调用 `EQNUM_SETTINGS`
- 进度/中止：`renumberAll` 为 `async`，每条公式后 `await eqnumUiGap()` 让出线程，面板可实时刷新日志与进度条

**阶段 0 验证结果（已通过）**
- 功能区出现「公式编号」选项卡
- 环境自检输出：WPS 文字 12.0（Build 12.1.2.29183）、7556 段、8217 公式、7363 域、16 书签、31 表格、自定义属性 5、视图类型 3
- `CreateTaskPane`、`ShowDialog` 均为 function
- **`Options.Pagination` 本来就是 false**，宏版“关闭自动分页”优化从一开始就是空操作

**阶段 1（0.2.1）**
1. 功能区按钮 → 打开右侧任务窗格（已可用）
2. 面板显示文档名、设置、统计、日志；新增「本工具编号」计数
3. 「刷新范围」默认选「扫描并重编号当前章节」，并根据计数给出黄色提示
4. 语义澄清：**「刷新」只处理本工具已生成的编号表**（`EQNUM_NUM_` 书签），
   原始文档首次必须用「扫描并重编号当前章节」或「全文重编号」，否则提示“没有本工具生成的编号公式”

**阶段 2（0.2.2）**
- `renumberAll` 改为 `async`，每条公式处理完 `await yieldToUi()`（内部 `setTimeout(0)`），让面板能实时重绘
- 中止：面板「中止」按钮置 `window.EQNUM_CANCEL = true`，循环在下一个让出点检查并 `break`，
  `renumberAll` 返回 `{cancelled:true}`，仍会执行编号域与引用更新，保证已处理部分一致
- 调用链：`EQNUM_* → EQNUM_MAIN → main() → runRenumber/runRefresh → await renumberAll`
- 面板按返回值是否 thenable 决定何时恢复按钮；动作标签带上范围（扫描并重编号 / 刷新当前章节 / 刷新全文）
- 兼容：宏环境没有 `setTimeout` 时 `yieldToUi` 立即 resolve，仍为同步执行
- 风险：JSA 若不支持 `async/await` 语法，宏编辑器会解析失败；加载项（Chromium）无此问题

**后续阶段**
1. 阶段 3：插入引用改为面板内选择编号列表，不再依赖 `InputBox` / 原生交叉引用对话框
2. 阶段 4：性能与体验收尾（批量排版、操作可取消），必要时兼容 `wpsjs build/publish`

**阶段 2b（0.2.3）：文档界面重绘**
- 原因：全程 `ScreenUpdating=false`，且 `setTimeout(0)` 的间隙太短，WPS 主线程来不及重绘，所以文档区看起来“卡死”
- 做法：新增 `eqnumUiGap()`，每条公式后临时把 `ScreenUpdating` 置 true，停留 `window.EQNUM_UI_GAP` 毫秒再关掉
- 面板新增「界面响应」下拉（0 / 50 / 100 / 200 ms，默认 50），存 `localStorage`
- 预期效果：从“整篇全黑卡死”变成“每条公式卡一下、中间能看到文档刷新”
- 局限：单条公式内部的编辑（旧号删除 5–27 秒）仍会占用 WPS 主线程，无法通过让出线程消除；总时长增加约 123×间隔

**阶段 2c（0.2.4）：间隙强制重绘**
- `eqnumUiGap()` 打开 `ScreenUpdating` 后，额外尝试 `Application.ScreenRefresh()` 与
  `Application.ActiveWindow.ScreenRefresh()`，不存在时静默跳过
- 配合面板「界面响应」100/200ms 观察是否真的能看到文档刷新

**阶段 2d（0.2.6）：进度条 + 中止**
- 核心新增 `reportProgress(done, total, text)`，通过 `window.EQNUM_PROGRESS` 回调给面板
  - `renumberAll` 每条公式前上报 `序号-1 / 总数`，结尾上报「更新编号域」「刷新引用」「完成」
  - 全文重编号 / 章节扫描开始前上报阶段文字（该阶段是同步调用，界面可能短暂无响应）
- 面板新增进度文字 + 进度条（`progText` / `progBar`），100% 变绿；「中止」立即改进度文字
- 每公式后的界面响应间隔默认 **50ms**，实现位置仍是 `eqnumUiGap()`（临时开 `ScreenUpdating`）
- 中止语义：置 `window.EQNUM_CANCEL`，当前公式处理完后跳出循环，**仍会**更新已编号公式的域

**制表位原型（probe/wps-eqnum-tabstop-test.js）**
- 目的：验证“不要表格、改右对齐制表位”后，**删旧号那一步是否变便宜**（表格版中转表+排版+写号仅约 284ms，旧号却要 5–27s）
- 做法：从当前章节末尾向前取 N 个“公式段 + 独立编号段”候选，依次
  删旧号段 → 设右对齐制表位（版心宽，`TabStops.Add(pos, 2, 0)`）→ 公式后插 `\t` → 写 `( STYLEREF 1 \n . SEQ 公式 \s 1 )`
- 输出：每条的分段耗时与平均值；`TabStops` 不支持时会标“制表位失败”
- 注意：探针不建书签、不处理引用，仅用于计时对比；必须用副本

**制表位原型结论（2026-11-24，已否决）**
- 8 个样本：总 561 秒；平均 删号 65872ms、制表位 2ms、插制表符 7ms、写号 4185ms
- 删号依旧 52–142 秒 → **表格不是元凶**，去掉表格不会变快
- 写号从表格版的 ~0.1s 涨到 4.2s（字段直接插正文，每次 Update 触发重排）
- 注意：探针未设 `ScreenUpdating=false`，与正式流程不可直接比，但“表格无关”这一结论成立
- 下一步：用 `probe/wps-eqnum-delete-cost-test.js` 拆解删号开销（按序号取段落 / 读文本 / 删整段 vs 删跨段范围）

**删号拆解结论（2026-11-24）**
- 平均：取段落 62ms、读文本 4ms、删整段 51714ms、删跨段范围 55488ms
- 结论：**段落删除本身**（约 50 秒/次）才是瓶颈，与按序号取段落、删除方式无关
- 下一步候选：不删段落，改为“删编号文字 + 空段设为隐藏文字”，见 `probe/wps-eqnum-hidepara-test.js`

**隐藏空段原型结论（2026-11-24）**
- 探针 6 个样本：删编号文字 52304ms、**设隐藏 3ms**、制表位+插入 16ms、写号 3563ms，`Font.Hidden` 生效 6/6
- 用户目视确认：隐藏旧编号段后**没有多余空行**，编号右对齐正常
- v9 曾按此实现（整段含段落标记设 `Font.Hidden = true`，`ensureHiddenTextOff()` 关闭隐藏文字显示）
- 代价：旧编号文本以隐藏形式永久留在文档里
- 待验证（`probe/wps-eqnum-hidepara-test.js` 的 `EQNUM_HIDEBATCH_TEST`）：
  先隐藏 + 加 `HPROBE_DEL_` 书签，编号结束后按书签统一删除。关键是**删除已隐藏段落**
  是否仍要 ~50 秒/条；同探针还会试 `Find/Replace`（格式=隐藏）能否一次批量删除

**隐藏方案最终结论（2026-11-24，已放弃）**
- 用户实测：按书签统一删除仍然过慢，说明删除开销与“是否隐藏”无关
- 用户决策：为保持文档内容干净，接受删除开销 → 主脚本回退到隐藏方案之前的删除逻辑（v10）
- `EQNUM_HIDEBATCH_TEST` 探针保留，供以后复查 WPS 行为

**注意**
- 加载项与宏共用同一套对象模型，性能瓶颈（每次编辑整篇重排）不会因改加载项而消失
- 宏版仍是可用版本，加载项未稳定前不要删 `src/wps-eqnum.js`

**阶段 5（0.2.9 build 1）**
- 面板：5 个等宽竖排按钮（编号当前公式 / 本章重编号 / 全文重编号 / 插入引用 / 刷新引用）；设置、文档统计、日志均为可收起抽屉；进度条 + 中止 + 界面响应间隔
- 功能区：并入内置「插入」标签的「公式编号」分组。WPS 不支持挂接「公式助手」等上下文标签，A–E 五个 idMso 候选全部落到自定义标签，该方案已作废
- 建表（v30）：1×2 空表 + `Cell(1,1).Range.InsertXML(公式.WordOpenXML())`；右栏无数学属性，引用点击不再弹公式编辑器
- 旧编号引用（v31）：只重建同名 `_Ref` 书签；删除面板「更新/忽略」单选与「执行前不再弹确认框」，不再替换纯文本引用
- 调试代码（v32）：移除分阶段停点（`stageStop` / `EQNUM_STAGE`）、`EQNUM_DEBUG_SCAN` 入口与面板调试输入框；`probe/` 目录探针保留备查
- 多文档与设置（v33）：`ensureDocument` 改为跟随活动窗口文档（不再按 OMaths 数量激活其它文档）；`Selection` 优先取 `ActiveWindow.Selection`；面板执行前把界面设置写入 `window.EQNUM_SETTINGS_OVERRIDE`，核心以它覆盖文档属性，修复“选连续仍按章编号”
- 混排拆分（v34）：行内公式先转显示公式；拆分后按“原对象 → 位置 → 附近 → 全文最近”逐级找回公式；清理零宽字符/对象占位符，避免把成功拆分误判为混排
- 拆分校验（v36）：拆段前记录 OMath 的 `WordOpenXML` 与文本；拆段后先在同段±2 段内按 XML/文本核对，找不到才全文搜索（>4000 公式跳过）。搬运公式直接使用拆段前记录的 XML，避免拆碎后只搬到碎片；若碎片段落已无正文则自动清理
- 选中公式与拆段（v41）：参照公式在拆段前记录（文本 + oMath 本体 XML）；**正文内不做行内→显示转换**（WPS 转换会插入软回车，导致公式看似独立成行却仍在同段），改为在“公式前正文末字符之后 / 公式后正文首字符之前”插入段落标记，失败才回退 `OMath.InsertParagraphBefore/After`，再把残留软回车替换为 `\r`；显示转换推迟到公式进入表格左栏之后执行。拆段后继续用同一 OMath 对象读 `Range` 定位，按本体 XML/文本核对，搜索仅作兜底
- 安装位置：`~/.local/share/Kingsoft/wps/jsaddons/eqnum_0.2.12`，`publish.xml` 条目 `version="0.2.12"`
- 已验证：单公式编号全阶段、本章重编号批量路径、引用 F9 更新、引用点击不再弹公式编辑器
- 版本约定：功能未稳定前保持主版本号，只递增 `EQNUM_ADDON_BUILD`（面板标题、安装日志、安装包名均带 build）；0.2.10、0.2.11、0.2.12 均从 build 1 开始计数

## 13. 当前状态：0.2.12 build 6（2026-12-24）

**代码位置**
- 核心唯一实现：`src/wps-eqnum.js`（版本日志 `2026-12-24-v92`）；`addon/js/wps-eqnum.js` 只是 `install.sh` / `package.sh` 生成的副本，**不要直接改**
- 加载项：`addon/main.js`（0.2.12 build 6）、`addon/js/panel.js`（0.2.12 build 6）、`addon/js/shim.js`、`addon/ui/panel.html`、`addon/index.html`、`addon/ribbon.xml`、`addon/images/eqnum-reflow-widths.png`
- 安装包：`dist/eqnum-0.2.12-build6-linux.tar.gz` / `.zip`；安装目录 `~/.local/share/Kingsoft/wps/jsaddons/eqnum_0.2.12`
- 提交：0.2.10 build 1 为 `4b2e97a`；build 2–31 为 `7fe1499`；build 32–33 为 `a86d0c4`；0.2.11 build 1 为 `3fca8b5`；0.2.11 build 2–6 为 `c732397`；0.2.11 build 7、0.2.12 build 1–6 尚未提交（改动已并入 build 6）

**本轮修复/改动**
1. 编号后样式被覆盖（build 13 初修，0.2.10 build 1 补全）：表格建在下一段段首，WPS 会把下一段的段落样式与列表编号复制进两个单元格；下一行是标题时公式被染成标题，下一行是「编号」样式时公式带上相同的编号。做法：`preparePlainFormula` 建表前记录公式原段落样式 `srcStyle`，建表后与 `InsertXML` 后各调用一次 `resetCellParagraphs`：先用 `Range.ListFormat.RemoveNumbers()` 移除列表编号，再把单元格内每个段落 `Style` 设为 `srcStyle`（失败回退「正文」→「Normal」）。
2. 功能区按钮在面板隐藏时不执行（build 14–16）：原因是隐藏任务窗格页的计时器被挂起，投递到面板的动作不会执行。改为：
   - `addon/index.html` 依次加载 `shim.js → wps-eqnum.js → main.js`，按钮在本页直接调用 `window.EQNUM_*`
   - `main.js` 顶部设 `window.EQNUM_SYNC = true`；核心 `eqnumUiGap()` 见到它立刻 resolve，避免后台页卡在 `setTimeout`
   - `main.js` 的 `eqnumDispatch`：面板可见 → 投递执行；否则本页执行。跨页互斥用 `PluginStorage` 的 `EQNUM_RUNNING`（时间戳，TTL 30 分钟），启动时清空 `EQNUM_RUNNING` / `EQNUM_ACTION`
3. 面板预创建：`OnAddinLoad` 调 `eqnumPreloadPanel()` 隐藏创建；只有「编号设置」调 `eqnumEnsurePanel(true)` 显示，其余按钮只执行功能。
4. 设置随文档自动读写（build 17–18）：
   - `panel.html` 删除「保存」「重新读取」，改为「修改后自动保存到当前文档」提示
   - `panel.js`：`persistSettings()` 立即写 6 项属性（`EQNUM_MODE/LEVEL/START/REF_PREFIX/REFRESH_REFS/UI_GAP`）；下拉 `onchange` 立即写，两个文本框 `oninput` 走 400ms 防抖；起始值非法纠正为 1，空前缀回退「式」
   - `readSetting()` 区分“属性不存在”和“值非法”；`syncActiveDoc()`（每 1s）发现文档 key 变化时 `loadSettings()`：不存在 → 默认值；格式非法 → `notifyUser()`（日志 err + 自动展开日志抽屉）并整体回退默认值
   - 核心 `loadConfig()` 本来就每次从当前文档读属性，功能区按钮在面板隐藏时也按文档设置执行；面板执行时仍用 `window.EQNUM_SETTINGS_OVERRIDE` 保证所见即所得
5. 删除不再使用的 `initGapSetting()`、`propGet()` 与 `btnSave` 引用。
6. 连续公式被嵌入上一张表（0.2.10 build 3）：两个独立公式相邻时，先编号后一个会先生成表格；再编号前一个时，插入点（下一段段首）落在该表格的首个单元格内，`Tables.Add` 会把新表嵌进单元格并把左栏拆成上下两格。
   - build 2 曾尝试 `Table.Range.InsertParagraphBefore()` 取正文插入点，实测 WPS 把空段落插进了单元格，复查仍在表内，按 FAIL 跳过。
   - build 3 改为“原位建表”：先记录公式 XML，删除公式内容但保留段落标记，确认该位置只剩 `\r` 后，用 `Tables.Add(Range(pStart, pStart+1), 1, 2)` 把这个空段落整体替换成两栏表格，再把公式 XML 插入左栏；此路径不再删除原段落。空段落来自正文，右栏也不会克隆公式段落的数学属性。**实测仍被嵌入下一张表**。
   - build 4：按用户手动插表的验证结果，改为折叠范围 `Tables.Add(Range(pStart, pStart), 1, 2)`（空段落起点，不占用段落标记），期望表格落在空段落之前而不是下一张表内。实测通过（不再嵌套），但两张表之间遗留空行、行高不一致。
   - build 5（当前）：**统一两条流程**，所有公式都走原位建表——记录公式段落直接格式 → 删除公式内容保留段落标记 → 确认只剩 `\r` → `Tables.Add(Range(pStart, pStart), 1, 2)` → 清样式 → 插入公式 XML → 转显示公式；不再有“下一段段首建表”分支，因此不会再继承下一段样式或被嵌进下一张表。行距按公式原段落的 `LineSpacingRule/LineSpacing` 应用到两栏；写号完成后由 `removeLeftoverParagraph()` 删除表格后的遗留空段落（紧跟表格、不在表内、文本仅为 `\r` 才删，相邻表格会被 WPS 合并，用户已接受）。功能验收通过。
   - build 6：大文档性能试验。新增 `rangeInTable(rng)`，优先用 `Range.Information(12)`（wdWithInTable）判断是否在表格内，异常时回退到 `Tables.Count`；原 6 处 `Range.Tables.Count` 布尔判断全部改走该函数（`getOurTableInfo` 仍保留 `Tables.Item(1)` 取表对象）。逻辑不变，仅替换判定方式。
   - build 7：单公式路径只更新新编号之后的域。`updateOurSeqFields(doc, afterStart)` 支持过滤：跳过书签起点 ≤ 新编号书签起点的项；日志输出“本次需更新 N 个，跳过前面的 M 个”。批量路径仍全量更新（新编号可能影响全文）。若取不到新书签起点则退回全量更新。
   - build 8：`applyTableLayout` 去掉列宽设置后重复的第二次 `PreferredWidthType/PreferredWidth`（值未变，纯冗余写入）。
   - build 9：`applyTableLayout` 增加分项计时（读取宽度/字号、关闭自动调整+边框、首选宽度、内边距、表级段落格式、单元格水平对齐、垂直居中、设置列宽），单公式 `verbose=true`，批量关闭。大文档实测：`关闭自动调整+关闭边框` 约 9987 ms，`设置列宽` 约 538 ms，其余均 ≤5 ms。
   - build 10：把 `AllowAutoFit=false` 与 `Borders.Enable=0` 拆成两个计时项。大文档实测：`关闭自动调整` 10344 ms、`关闭边框` 5 ms，说明耗时集中在第一个需要布局的属性（很可能是整篇自动分页被触发）。
   - build 11：单公式路径套用批量路径的重排抑制（ScreenUpdating=false + pauseHeavyUpdates），finally 恢复。实测 `关闭自动调整` 仍为 10041 ms，抑制未生效或重排不受 Pagination 控制。
   - build 12：`applyTableLayout` 把“上下内边距”提到最前面作为探针并单独计时，同时在单公式路径输出「性能开关：…」。实测探针 2 ms、`关闭自动调整` 9970 ms，确认耗时由 `AllowAutoFit=false` 自身引起。
   - build 13：暂不调用 `table.AllowAutoFit = false`。实测 10 秒转移到「设置首选宽度」，且「性能开关」显示自动分页/拼写/语法均已关闭、视图已是普通。
   - build 14：宽度改为绝对磅值后 `设置首选宽度（绝对值）` 仍 9970 ms，确认与类型无关；同一次运行中「设置列宽」仅 542 ms、`建表完成` 1039 ms。
   - build 15：去掉表级 `PreferredWidth` 后，10 秒转移到「左右内边距」——凡是改变宽度的属性都会触发一次整篇重排，与具体属性无关。
   - build 16：`Tables.Add(..., 1, 2, 1, 2)`（AutoFitWindow）后，10 秒转移到「左右内边距」，说明建表参数未消除宽度相关的重排。
   - build 17：跳过左右内边距后，10 秒又转移到「设置列宽」——确认任何宽度写入都会触发一次整篇重排。
   - build 18：整表 XML 一次插入实测失败——插入后 `locateTableNear` 找不到表格并回退；「建表完成」升到 6760 ms，且「设置列宽」仍 10307 ms，证明宽度写入引发的整篇重排无法靠 XML 规避。
   - build 19：回退整表 XML 方案。
   - build 20：探针按“表格起点集合差异”识别新表——插入后所有后续表格起点后移，被误判为新增 20 张并执行删除，属严重缺陷（用户以重开文档恢复）。
   - build 21：折叠位置插入整表 XML 实测 `12ms`、`Tables.Count` 324→324，说明 WPS 静默忽略，未建表；按序号定位未触发（数量校验先行失败）。
   - build 22：临时文档探针结果——四种写法均为“表格数 0→0、文本长度增加约等于各自 XML 字符数”，即 WPS 的 `Range.InsertXML` 把 XML 当纯文本插入，不能用于建表。
   - build 23：删除全部 XML 建表代码，恢复常规建表。
   - build 24：批量汇总日志 + 面板「复制日志」按钮。
   - 26：`applyTableWidths` 先读当前列宽，与目标差 ≤0.5pt 时跳过写入（`列宽已匹配，跳过写入`），用于消除批量重编号的主要重排开销。实测（同一 93 公式文档第二次全文重编号）：排版 3255ms（约 3ms/个，全部命中“列宽已匹配”），但写号升到 54470ms（重排账单转移到写号），总时长 66896ms。
   - 27：修正重编号范围——`renumberAll` 遇到 `kind === "table"`（本工具已生成的两栏编号表）直接跳过，不再重建表格/重写 SEQ 域，只在循环结束后由 `updateOurSeqFields(doc)` 统一更新一次所有编号域；`applyTableWidths` 随之删除。日志新增“已是本工具编号表，跳过”“跳过已编号表 N 个”。连续模式下若第一候选是被跳过的表且起始值 >1，输出 WARN（无法重置，避免重复编号）。
   - 28：新增「适配编号列宽」功能（功能区「公式编号」卡 + 面板「运行」区；build 29 由「重排编号列宽」更名）。核心 `EQNUM_REFLOW_WIDTHS()` → `runReflowWidths(doc)`：
     - 有文本选区：收集选区 `[Start, End)` 内所有 `EQNUM_NUM_` 书签对应的本工具编号表；没有则弹窗“选区内没有本插件生成的表格公式编号，重排取消。”
     - 无选区：只看光标所在段落；若是本工具编号表则仅调整该表，否则弹窗“没有表格公式编号被选中，重排取消。”
     - 以目标范围内最长编号字符数计算右栏宽（`numberWidthFor`），左栏 = 版心宽 − 右栏；统一写入 `Cell(1,2).Width` / `Cell(1,1).Width`，日志逐表记录，结束弹窗汇总。
     - `shim.js` 保留原生 `alert` 为 `window.__EQNUM_NATIVE_ALERT`，核心新增 `popupAlert()`：取消类提示在面板隐藏（功能区直跑）时也能真正弹窗。
   - 已知实测（98 公式中等文档，build 25）：总 225408ms，平均 2300ms/个；旧号 73724、拆分 229、转表 17523、排版 118401、写号 4541、清理 164、让步 9759、其余 1067。结论：域更新（961ms）与清理/日志均非瓶颈，瓶颈是“已有表的列宽重写”和“删旧号重写”。
   - 性能结论：第一次重编号的「排版」约等于“每个新建表触发一次全文重排”，减少属性写入只会把重排转移到剩余的第一个几何写入，微优化无收益；超大文档（9200 公式）预计仍为每表一次重排量级，应使用「本章重编号」。
   - 33：修复多章节文档从第 2 章起旧编号删不净（残留 `3.1)` 与域导致跳号）及旧编号隐藏书签被删后 REF 引用失效；新增 `bookmarkNamesFromParagraphXml` 从段落 XML 提取隐藏书签。
   - 34（随 0.2.11 build 1 发布）：修复 33 引入的引用书签错位。对比“正常/异常大文档片段”确认：书签集合在 WPS 上会返回远超编号范围的 `_Ref`（整章，含图/表/标题引用），33 未按文本校验，`readdRefBookmarks` 又无条件删除重建，导致最后一个有引用的公式把整章书签全部抢走（`(1.122)` 63 个、`(3.97)` 79 个）。
     - `bookmarksInRange` 结果统一经 `filterRefBookmarksByText`：书签文本归一化后必须等于旧编号文本；文本不可读时仅接受唯一候选。
     - `bookmarkNamesFromParagraphXml` 改为按 `bookmarkStart/End` 的 `w:id` 配对并累计文本，同时填充 `bmTextCache`。
     - `readdRefBookmarks(..., oldText)` 增加归属校验：同名书签存在但文本不等于该公式旧编号时跳过并记 WARN，不再抢占；跳过项不进入 `repointRefFields` 映射。
     - 新增日志“候选 N 个，按文本匹配保留 M 个”“文本均不匹配，已全部忽略”。
     - 说明：build 33 的失败在“正常片段”里已存在（第 1 章 63 个书签早已堆叠），第 3 章重编号只是重复同一故障，并因结尾统一更新 REF 域而让第 1 章旧错位显现。
   - 35（随 0.2.11 build 2 发布）：修复连续模式下新增公式不递增。原公式域代码为 `SEQ 公式 \r 1 \* ARABIC`，`\r 1` 把序列钉死；`renumberAll` 又无条件下发 `CFG.start`（默认 1）给第一个普通公式。改为“起始锚点由用户手动勾选”：
     - 面板「运行」区、「编号当前公式」上方新增一行：复选框「编号重置于」+ 数字输入框（复用原设置抽屉的「起始值」，对应文档属性 `EQNUM_START`，设置抽屉中该行已删除）。未勾选时输入框禁用、本次不写 `\r`；勾选时只有本次编号范围内**第一个待编号**公式写 `\r N`，已有编号表跳过，其他已有 `\r` 一律保留。
     - 按章模式下复选框与输入框禁用，核心忽略 `anchorOn`。
     - 执行「编号当前公式」「本章重编号」「全文重编号」前，勾选状态下必须弹窗确认（单公式/批量两套文案），取消则不修改文档。
     - 勾选状态存 `PluginStorage` 的 `EQNUM_ANCHOR_ON`（会话内共享，执行后保持勾选）；`OnAddinLoad` 每次 WPS 启动重置为 `"0"`，不随文档持久化。
     - `shim.js` 在覆盖前捕获原生 `confirm` 为 `window.__EQNUM_NATIVE_CONFIRM`；核心新增 `popupConfirm()`，避免被 shim 的“点击即确认”吞掉。
   - 36（随 0.2.11 build 3 发布）：
     - 「编号当前公式」第二版：连续模式未勾选「编号重置于」、但该公式旧编号的域代码含 `\r N` 时，删除旧号前弹窗说明“确认后改为连续递增、其后编号会变化”，取消则不改文档。新增 `readRestartFromRange(rng)` 从旧编号范围的域代码提取 `\r N`；按章模式不提示（由 STYLEREF 控制）。
     - 「本章重编号」未找到可重编号公式时，提示与「全文重编号」统一为“没有找到‘公式后面带编号’的公式。当前规则只重编号已有编号的公式。”，不再输出“完成：新建编号 0 个”的误导性汇总；同时修正日志中过时的“含未编号公式”表述。
   - 37（随 0.2.11 build 4 发布）：承接 build 3 的验证结果。用户实测①失败——对本工具**已编号**的公式点「编号当前公式」时，只会弹“该公式已编号”并提前返回，新的 `\r` 提示根本走不到。修复：
     - 在已编号分支中，连续模式且未勾选「编号重置于」时，读取右栏 SEQ 域代码里的 `\r N`；存在则弹窗询问是否改为连续编号。
     - 确认后新增 `clearRestartInNumberCell()`：只把该 SEQ 域代码改写为 `SEQ 公式 \* ARABIC` 并更新，保表格、`EQNUM_NUM_` 书签与引用关系不动；随后 `updateOurSeqFields(doc, 该书签起点)` 更新其后的编号域。
     - 取消则不改文档，仅记 WARN。按章模式、已勾选、无 `\r` 三种情况维持原“该公式已编号”提示。
     - 用户已验证 build 3 的第 3 项（本章重编号无候选提示）通过；第 2 项行为与预期不符，需求待重新理清，build 4 暂不改动这些分支。
   - 38（随 0.2.11 build 5/6 发布）：用户明确已编号公式的处理顺序——先取右栏 SEQ 域是否含 `\r`、再取「编号重置于」勾选状态：
     - 已勾选（build 6 起，无论原来是否含 `\r`）→ 询问是否改为从当前起始编号重新开始，确认后原地写 `\r N`；
     - 未勾选且含 `\r` → 询问是否退回连续编号，确认后去掉 `\r`；
     - 其余（按章模式等）→ 仍提示“该公式已编号”。
     - `clearRestartInNumberCell()` 泛化为 `setNumberRestartInCell(doc, table, startValue)`：`startValue>0` 写 `\r N`，`0` 去掉 `\r`；两种改写都只动右栏 SEQ 域，保留表格/书签/引用，随后更新其后的编号域。
   - 39（随 0.2.11 build 7 发布）：分栏文档编号表宽度按栏宽设置。原 `getTextWidth(doc)` 只读 `PageWidth - 左右页边距`，分栏时仍用整页版心宽，右栏编号被挤出栏外。
     - `getTextWidth(doc, rng)` 增加范围参数：按 `rng.Sections.Item(1).PageSetup.TextColumns` 判断，栏数 > 1 时返回单栏栏宽（优先 `TextColumns.Width`，失败取 `Item(1).Width`，再失败按“版心宽 − 栏间距”均分兜底）；栏数为 1 时返回值与旧版完全一致。
     - 单公式路径直接按新建表格所在节取宽；批量路径先用 `hasMultiColumn(doc)` 扫一次节：有分栏则 `layout.textWidth = 0`、逐表取所在栏宽，无分栏仍一次读取全程复用，不增加每公式的 COM 调用。
     - 「适配编号列宽」改为逐表按所在栏宽计算左栏，日志附带“左 X pt，栏宽 Y pt”。
     - 已知限制：栏数 ≥3 或栏宽过窄时，公式本身可能放不下，属于版式限制而非宽度计算问题。
   - 40（0.2.12 build 1–4）：公式编号的编号列宽度改为“栏宽的 1/8”（build 1 为 1/10、build 2 为 1/9，build 3 按实测调整为 1/8）。
     - `applyTableLayout` 删除按字符数估算的 `numberWidthFor`（原 32–64pt 上下限）及 `maxChars` 参数，直接 `numWidth = round(textWidth / 8)`，左栏占其余 7/8；单栏文档 `textWidth` 即版心宽，分栏文档为栏宽。
     - 随之删除批量与单公式路径为估算宽度而做的全文最长编号扫描（`listOurBookmarks` 遍历），批量略有性能收益。
     - 1/8 为固定比例、无最小/最大值；栏宽很窄时编号可能换行。
   - 41（0.2.12 build 4）：「适配编号列宽」恢复“按最宽编号字符数估算”的旧方案（`numberWidthFor`：字符数 × 字号 × 0.55 + 8，限 32–64pt），与公式编号的 1/8 规则互不影响。
     - 统计范围随编号模式：按章模式只统计当前章（用 `activeSelection` 定位光标所在段落 → `chapterBounds` 得到当前章段落范围 → 只取该范围内 `EQNUM_NUM_` 书签），全文连续模式统计全文。
     - 日志输出本次统计范围（当前章/全文）、编号数量与最长字符数；左栏仍按各表所在栏宽减去右栏。
   - 42（0.2.12 build 4）：修复“旧编号后紧跟分页/分节符时无法识别公式编号”。
     - 根因：`findTrailingNumber` 在匹配编号前先对整段文本做 `hasPageBreakText` 检查，WPS 把分页/分节符记在段落标记中（`\f`），导致同一段落里已有编号也被判为 blocked。
     - 改为：编号**之前**遇到分页/分节符才停止（blocked）；编号**之后**允许空白/分隔符以及分页/分节符（新增 `onlySeparatorsAfterNumber`）。
     - 本段没有编号且段落以分页/分节符结尾时仍停止，不跨页/跨节借用编号；准备继续查看下一段时仍保留 `ntFull` 的分页/分节检查。
     - `paragraphHoldsOnlyNumber` 增加“段落文本含 `\f` 不整段删除”保护，避免删除旧编号时连带删掉分页/分节符。
   - 43（0.2.12 build 5–6）：修复“分页/分节符前的旧编号能识别但删不干净”。
     - 样本对比（`拆分公式段落测试-拆分编号前/后.docx`）：编号段为 ` (13)`，段末带 `sectPr`，`(13)` 由 `QUOTE (` + `SEQ 公式 \* ARABIC` + `QUOTE )` 三个域组成；build 5 删除后残留 `13)` 和半个 `QUOTE )` 域代码。
     - build 5 原因：用 `Range.Text` 的字符数推算删除终点，而 WPS 的字符位置把域代码也算进去，删除范围落在域中间，把域劈开。
     - build 6 最终方案：确认 `\f` 就是段落标记本身、且标记前只剩空白与编号时，直接 `doc.Range(p.Range.Start, p.Range.End - 1).Delete()`——“删到段落标记之前”，编号、域代码、书签一次性清除，段落标记及其分节属性保留，不依赖字符数推算。
     - 段内存在独立分页符（`\f` 不是最后一个字符）时不整段清除，记 WARN 并回退为只删编号文本。
     - 注意：分节符段落会被保留为空段落（分节属性不能删），属于预期行为。

**已验证 / 待验证**
- 已验证：build 13 的标题样式恢复；单公式编号、本章/全文重编号等既有路径。
- 待验证（0.2.10 build 1）：下一行为「编号」样式时，表格内公式不再带列表编号与相同段落样式。
- 待验证（0.2.10 build 5）：相邻公式先编号后者再编号前者，应生成表格且无嵌套、两表之间不出现空行（可能合并为一张表）；表格行高与其它已编号表格一致；下一行为「编号」样式时不再被带样式。**已通过。**
- 已验证（0.2.10 build 28）：①选中包含多个编号表的区域 → 点「适配编号列宽」，所有表的右栏按区内最长编号统一；②不选中、光标停在某编号表内 → 只调整该表；③光标不在表内 → 弹出“没有表格公式编号被选中，重排取消。”；④选区不含编号表 → 弹出“选区内没有…，重排取消。”。**用户已验收通过。**
- build 29：仅把按钮名从「重排编号列宽」改为「适配编号列宽」（功能区、面板、日志、状态文字同步），逻辑不变。
   - 30：①「适配编号列宽」改为 large 按钮并加图标 `images/eqnum-reflow-widths.png`（`GetImage` 映射 `btnReflowWidths`）；②删除全部计时探测代码：`applyTableLayout` 的 `mark()/verbose` 分项、批量循环的 `Date.now()` 分项与 `sum*` 汇总、单公式 `tStage` 阶段计时、域更新/引用更新中的耗时告警与“用时”日志；保留总量状态与“性能开关/屏幕更新”运行日志。
   - 31：功能区顺序调整——把「适配编号列宽」移到「刷新引用」之前，使无图标的「刷新引用」「编号设置」相邻并显示在同一列；仅改 `ribbon.xml`，核心逻辑不变。
   - 32（当前，修 BUG）：多章节文档从第二个带公式章节起，旧编号删除不净（残留 `3.1)` 等域残片，导致新 SEQ 编号跳号）。修复：
     - `removeOldNumber` 定位旧编号段落改为**按编号范围实时定位**（`doc.Range(rs,rs).Paragraphs.Item(1)`），不再优先使用可能失效的 `trail.nextPara`；
     - 新增 `paragraphHoldsOnlyNumber()`：用「段落内无公式/嵌入对象 + 编号范围落在该段内」判断整段是否只剩编号，绕开 WPS 可能把域标记算进 `Range.Text` 导致 `paragraphOnlyNumber` 误判的路径，命中后整段删除；
     - 重编号循环在删号前用当前 `OMath` 重新执行 `findTrailingNumber`，扫描阶段缓存的范围失效时回退旧结果。
- 待验证（0.2.10 build 32）：用 `文档测试.docx` 从第 1 章起逐章「本章重编号」，再全文重编号；每章只应保留两栏编号表，不应再有 `x.y)` 独立段落；编号应连续（不再出现 (3.1)、(3.3) 跳号）。
- 33（当前，修 BUG）：本章重编号破坏原有编号引用（`REF _RefXXXX` 报未找到引用源）。分析 `编号后破坏引用.docx`：新编号表右栏没有任何 `_Ref`/`EQNUM_NUM_` 书签，正文 REF 域仍指向旧 `_Ref209188946/957`，只剩缓存结果。根因：WPS 书签集合可能屏蔽下划线开头的隐藏 `_RefXXXX`，`bookmarksInRange` 捕获为空 → 删旧编号整段后书签消失且未重建/未改指。修复：
     - 新增 `bookmarkNamesFromParagraphXml()`：从旧编号段落 `WordOpenXML` 中提取 `bookmarkStart` 名称（过滤 `EQNUM_`/`_GoBack`/`_Toc`），书签集合为空时兜底；
     - 章节扫描与单公式路径均接入该兜底；
     - `readdRefBookmarks` 增加“重建后复核 `Bookmarks.Exists`”，未生效则计入失败并交由 `repointRefFields` 改写 REF 域；
     - 写号时若书签范围无效或创建后不存在，输出 WARN/FAIL，不再静默；
     - 引用修复前检查新 `EQNUM_NUM_` 书签是否存在，避免改指到不存在的目标。
- 待验证（0.2.10 build 33）：用干净文档跑「本章重编号」，正文「式(1.5)」等 REF 域在 `更新引用`/`更新域` 后仍能正确显示；日志应出现“重建原生书签”或“域引用修复”，不再出现“新编号书签不存在”。
- 待验证（0.2.11 build 1）：在“正常大文档片段”对应的原始大文档上重编号第 3 章：每个旧编号的捕获应为 1 个（或出现“候选 N 个，按文本匹配保留 1 个”），不再把整章 79 个书签堆到 `(3.97)`；编号后正文式(3.x)引用正确，图/表/标题引用不受影响。注意：`正常大文档片段.docx` 中第 1 章 `(1.122)` 已堆叠 63 个 `_Ref`，属于 build 33 遗留损坏，build 34 不会自动修复。
- 已解决（2026-12-13 复核确认，原“未修复”记录作废）：大文档编号表格内残留 `m:oMath`（光标停在编号上会打开公式编辑器）。根因不是删旧号，而是早期建表方式：`ConvertToTable(0)` + `Cell.Split` 会让右栏从公式段落克隆 `<m:rPr/>`（数学属性），编号随之落进数学区；`ConvertToTable("\t")` 则把制表符吸进数学模型。解决方案为 v30 起的「1×2 空表 + `Cell(1,1).Range.InsertXML(公式.WordOpenXML())`」，右栏始终是普通段落；`writeNumberCell` 另做兜底清理并校验右栏 `OMaths=0`（代码注释见 `src/wps-eqnum.js` 建表方案取舍）。`异常大文档片段.docx` 中的 7 个 `m:oMath` 属旧版本产物，不代表现版本仍存在该问题。
- 已决定不做（2026-12-13）：对 `异常大文档片段.docx`、`编号后破坏引用.docx` 等被旧版本堆叠 `_Ref` 的文档开发批量恢复工具。这些是故障历史版本的中间调试产物，无恢复价值，直接从待办中移除。
- 待验证（0.2.10 build 27）：对混合文档跑“全文重编号”，本工具已生成的编号表应逐条打印“已是本工具编号表，跳过”，不再出现这些表的“排版/写号”分项；结束时统一更新一次编号域，编号与引用正确。
- 已决（2026-12-13，接受现状）：大文档宽度写入仍约 10 秒（WPS 整篇重排），XML 建表已排除，不再尝试“制表位 + 右对齐编号”的无表格版式；接受每次编号触发一次整篇重排。
- 已验证通过（0.2.11 build 2，2026-12-13）：①连续模式不勾选「编号重置于」→ 三个编号按钮均不弹窗、不写 `\r`，插到已编号公式前再编号会正常递增；②勾选并设 N → 弹窗确认，确认后本次第一个待编号公式写 `\r N`，已有编号表不动；取消后文档不变；③按章模式下复选框/输入框禁用；④执行一次后复选框仍保持勾选，重启 WPS 后回到未选中；⑤面板与功能区按钮共用同一 `EQNUM_START`。
- 已验证通过（0.2.11 build 5/6，2026-12-13）：已编号公式点「编号当前公式」时—①勾选「编号重置于」→ 询问是否从起始编号重新开始（原来含 `\r` 时提示里带原值，不含时提示“当前为连续编号”）；②未勾选且含 `\r` → 询问是否退回连续编号；③未勾选且不含 `\r`、按章模式、光标不在本工具编号表内 → 提示“该公式已编号”或原提示；取消均不改文档，确认后其后编号域已更新。
- 已解决（0.2.11 build 6，2026-12-13）：原“验证 2”预期偏差——用户重新明确规则：已勾选「编号重置于」时无论原来是否含 `\r` 都询问是否从当前起始值重新开始；build 6 实现并经用户验证通过。
- 待验证（0.2.12 build 4）：①公式编号仍按栏宽 1/8（分栏=单栏栏宽、单栏=版心宽），编号完整显示；②「适配编号列宽」恢复按字符数估算右栏（32–64pt 范围），按章模式下最宽编号只统计当前章、全文连续模式统计全文，日志能看到统计范围与编号数量；③旧编号后紧跟分页符/分节符的公式能被识别并重编号，分页/分节符不被删除；④普通文档的公式编号与适配编号列宽回归正常。
- 待验证（全路径回归）：统一建表流程后，下一段为普通文本、章节末尾、文档末尾等场景的编号仍正常，空段落标记均被清理。
- 待验证（build 14–18）：功能区按钮在面板关闭时直接执行；启动不弹面板；设置改动即时落盘；切到无设置文档显示默认值；手工把 `EQNUM_LEVEL` 等属性改成非法值后切回该文档应提示并回退默认值。

**下一步**
1. 用户实测 0.2.10 build 5：相邻公式场景 + 普通场景回归，重点看空行清理是否误删正文、行高是否一致、表格合并是否符合预期。
2. 可选：阶段 3 把「插入引用」改为面板内编号列表（不再依赖原生对话框）。
3. 提醒：改动后需删 `~/.local/share/Kingsoft/wps/jsaddons/authaddin.json` 并重启 WPS 才会重新扫描；`install.sh` 会从 `src` 复制核心到安装目录。
4. 工作区仅有 `拆分公式段落测试-拆分编号前.docx` / `-拆分编号后.docx` 两份测试文档的本地变动，未提交。

