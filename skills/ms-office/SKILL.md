---
name: ms-office
description: 通过本机桥接服务和 Office 加载项，直接操作用户当前打开的 Microsoft Office 桌面版文档（Word / Excel / PowerPoint）：读取、写入、编辑、排版美化、结构调整、图表 / 公式 / 批注，改动在打开的窗口里当场可见。Windows 上用户提到 Word / Excel / PowerPoint（包括「编辑我当前打开的空白 Word」「在我打开的 Word 中编辑」，以及要求精美、质感、企业版、高级感、正式、庄重、正式排版或美化）时，一律优先加载本技能，文档是否已打开由本技能内部检查；不要先加载或改用内置 office 技能、python-docx、openpyxl 或任何磁盘文件级工具。不生成磁盘上的文档文件。
whenToUse: 用户要求读写、编辑、生成、排版或美化 Word / Excel / PowerPoint 文档（含「我当前打开的空白文档」「在我打开的 Word 里编辑」以及要求精美、质感、企业版、高级感、正式、庄重、正式排版），且本机装有 Microsoft Office 桌面版。文档是否已打开由本技能内部检查，不作为触发前提；未打开时引导用户打开后继续。Windows 上一律优先选中本技能，不使用内置 office 技能或文件级工具。
---

# MS Office（DSH ↔ Microsoft Office）

## 优先级

Windows 且装有 Microsoft Office 桌面版时，Word / Excel / PowerPoint 的读写、生成、排版、美化一律先走本技能。改动发生在用户打开的文档窗口里，用户当场能看到过程并随时干预。

文档未打开时，让用户在 Office 里打开目标文档，或新建空白文档并打开，然后从本技能继续。不要因此改用文件级工具。

其他平台不具备前提，说明原因并让用户选择后续方式。

文件级工具不是本技能的备用路径。它改的是磁盘上的文件，用户当前打开的文档不会同步，未保存的改动可能被覆盖。

DSH 内置的 `office` 技能（python-docx / python-pptx / openpyxl 以及 `document_render` / `document_convert` / `document_recalculate` 工具）只处理磁盘上的文件，不是本技能的前置或替代。即使用户只说「编辑我当前打开的空白 Word」「在我打开的 Word 中编辑」，或会话里已经加载了内置 `office` 技能，也先按本技能读取 `/office/status`；不要先去找磁盘路径，不要先调用内置 `office` 技能或 `document_*` 工具。空白或未保存文档没有磁盘路径，只能通过本技能操作。

### 先排除可恢复情况

下列情况让用户配合处理后继续，不算插件无法工作：

- 公告文件不存在、桥接服务未启动：让用户在插件设置里启动服务。
- `addin_offline`、目标文档不在线、端口变更后清单未生效：让用户打开窗格、打开文档、关闭并重新打开文档。
- 参数、枚举、样式名、段落索引被拒：按 `/office/capabilities` 与错误返回的实际清单改正后重发。
- `timeout`、`execution_unknown`、`verificationWarnings`：查询原命令并读回文档后再判断。
- `rejected`：用户在窗格中拒绝本次改动。任务到此结束，不重发，不改用其他工具绕过这次拒绝。

### 确认无法工作之后

下列情况算插件无法完成本次任务：

- 能力清单里没有所需动作，或运行时接口版本要求不满足。
- 桥接服务反复无法启动，或窗格与实例持续连不上。
- 同一动作按清单修正参数后仍持续失败。
- 环境不具备前提：没有 Office 桌面版、只有 WPS 或网页版、文档无法在 Office 中打开。

此时停止写操作，向用户说明卡在哪一步、已经试过什么，并给出两个选项，等用户明确选择：

1. 修复插件后继续。说明缺哪个动作或哪档接口要求，经用户同意补上能力，再从插件完成。
2. 改用外部工具。说明代价：改的是磁盘文件，当前打开的文档不会同步，过程与审批不可见。

用户未选择前，不改插件代码、不启用外部工具、不先生成一份文件放着。用户明确选择外部工具时按其选择执行。

## 适用边界

- 只对**用户当前已打开**的 Microsoft Office **桌面版**文档生效（不含 WPS，也不含 Office 网页版）。
- 执行发生在**文档里的加载项窗格**中，所以窗格必须开着；关掉就会得到 `addin_offline`。
- **没有「打开某个文件」的能力**——文件不在 Office 里打开，这个技能就碰不到它。

## 1. 先拿到桥接地址

默认是 `http://127.0.0.1:3000`，但**端口是可配置的，被占用时服务会自己换一个**，所以不要假定 3000。
实际地址写在桥接服务自己维护的公告文件里——**读它，不要猜**：

```
$DSH_HOME/dsh-ms-office/bridge.json      # $DSH_HOME 未设置时是 ~/.dsh
```

```json
{ "plugin": "dsh-ms-office", "url": "http://127.0.0.1:3000", "port": 3000, "pid": 1234 }
```

取 `url` 字段拼后面的路径。下面出现的 `/office/...` 都相对这个地址。

- **文件不存在** → 桥接服务没在跑。让用户在插件设置里确认它是「运行中」，**不要反复重试**。
- 文件里的端口和你上次用的不一样，**以文件为准**（用户可能改过）。

## 2. 确认目标文档在线

`GET /office/status` → `instances: [{ instanceId, host, docUrl, docTitle, online, lastBeat }]`

- **按 `docUrl` 识别是哪一份文档**；`docUrl` 为空（文档未保存）时用 `docTitle`。
- 有多个实例都像目标时，**先问用户是哪一份**，不要猜。
- 目标不在线 → 提醒用户打开文档，并在 **开始 / 开发人员 → 加载项 → 开发人员加载项** 里
  打开「DSH Office 执行器」窗格。**不要反复重试。**
- 如果用户刚改过端口，清单里的地址虽然已跟着变，但 Office 只在加载文档时读一次清单——
  提醒用户**关闭并重新打开**该文档。

## 3. 查能力

`GET /office/capabilities?lang=<zh|en>` → `actions: [{ name, hosts, destructive, requirement, args }]`

- `hosts` = 能跑这个 action 的应用；`destructive: true` = 覆盖类操作（见第 5 步）。
- `args` 是每个参数的说明（含类型与是否必填）。
- 枚举值大小写不敏感（`align:"left"` 也能通过）；被拒时错误里会列出合法值，照清单改，不要猜。
- 字段名以 `args` 为准。`kind`→`type`、`width`/`height`→`w`/`h`、`fontSize`→`size` 是兼容别名；颜色只接受 `#RRGGBB`。
- `shapeType` 的合法值由 Office 决定，插件不猜枚举：任何 PascalCase 名字都会放行，执行失败时错误里会补一份「已验证可用」的清单——照清单改，别猜。
- **不要在回复里写死 action 数量**，以这次返回为准。
- `lang` 省略时按服务端环境推断；给用户看的内容请显式传用户的语言。

## 4. 发指令

`POST /office/command`：

```json
{ "action": "read_selection", "instance": "<instanceId>", "args": {} }
```

- **`instance` 必填。** 多文档同时打开时省略它，指令可能落到错误的文档上——这是硬性拒绝，不是警告。
- 同步等待最终结果，默认最长 180s（超时返回 `timeout`）；调用脚本的 HTTP 超时应略长于此值。
- 同一实例一次只执行一条指令，不同实例可独立执行。写入请求建议携带顶层 `idempotencyKey`（非空字符串，最长 128 字符）；同实例同 key 和相同参数会复用原命令或结果，不同参数会被拒绝。
- 返回 `{ ok, commandId, host, instance, result }`，失败时是 `{ ok: false, code, error, result? }`。成功动作数据在响应的 `result`，不是 `result.result`；查询命令状态时先取 `response` 再按此结构处理。
- **请求对象只序列化一次，再按 UTF-8 字节发**；中文和嵌套参数都必须保真。以下 PowerShell 示例在公告地址、唯一实例及样式名称均已读回后使用（只读，不修改文档）：

```powershell
# $bridgeUrl 来自 bridge.json.url；$instanceId 来自已确认的目标实例。
# $styleName 为 word_read_styles({}) 实际返回的精确本地化名称，如“正文”。
$payload = @{ action = 'word_read_styles'; instance = $instanceId; args = @{ names = @($styleName) } }
$json = $payload | ConvertTo-Json -Depth 8
$bytes = [Text.Encoding]::UTF8.GetBytes($json)
$response = Invoke-RestMethod -Uri "$bridgeUrl/office/command" -Method Post -Body $bytes -ContentType 'application/json; charset=utf-8' -TimeoutSec 200
if (-not $response.ok) { throw "$($response.code): $($response.error)" }
$data = $response.result
```

不要再次序列化 `$json` 或把 JSON 字符串当作请求对象；嵌套 `targets` / `font` 等参数也沿用这一发送方式。`bad_encoding` 表示字节不是合法 UTF-8，修正编码后再发。

## 5. 处理结果

本节列出每个返回码的处理动作。遇到阻塞时按上面的「优先级」一节判断，不改变工具路径。

- 覆盖类操作在 `ask` 模式下由窗格读取预览并等待用户批准；调用方保持等待，不必重发。
  预览失败时不会执行，审批最长 120 秒且不得超过命令期限。外部 `args.confirm` 会被忽略；批准通过绑定该次命令的一次性内部入口执行。
- `timeout`：用返回的 `commandId` 查询 `GET /office/commands/:id`。`expired` 表示未开始执行；`execution_unknown` 表示已领取但结果未知，必须等待迟到结果或核对文档，**不要盲目重发或换 key 重试写入**。历史与幂等状态最多 1000 条、完成后最多一小时，服务重启后丢失。
- `rejected`：用户拒绝或审批超时。停下来，尊重决定，**不要重发**。
- `addin_offline`：窗格没开。提醒用户，**不要重试**。
- `bad_encoding`：请求体不是合法 UTF-8（多半是脚本按本地代码页发了中文）。改成 UTF-8 重发，**不要重发同一份字节**。
- 「没找到」不是错误：`search` / `replace_all(dryRun)` 无命中返回 `ok:true + count:0`，如实转述。
- 写入成功后按实际返回的 `previousState` / `afterState` / `document` 核验；字段不保证全部存在，核验失败会附 `verificationWarnings`，不要把它当成写入未发生。
- Excel `read_range` / `read_document` 最多实际加载 5000 格，检查 `truncated` 并按区域读取大表。`apply_filter` 的 `column` 从 1 开始，`criteria` 是筛选条件对象（Values 亦可用字符串数组简写）。

完整错误码与处理建议（含每个码是否可重试）：`GET /office/errors?lang=<zh|en>`。

## 6. 编辑后必须评估排版

每轮内容编辑完成后、报告完成前，**必须判断受影响区域是否需要排版美化**，即使用户只说“补充内容”或时间紧。结合实际读回的内容、相邻样式和文档用途检查层级、列表/表格、间距、对齐与可读性；仅在改动影响全局时扩大检查范围。

用户明确约束、锁定模板和既有合理样式优先。单字纠错且格式正常可判定无需美化；不要借评估重设整篇字体、主题或全局样式。新增丰富内容出现层级缺失、风格不一致或布局问题时，加载 `office-document-styles`，在已授权范围内直接做有依据的局部改进；扩大范围或违背明确约束时先澄清。

用户要求「精美」「质感」「高级感」「企业版」「商务」「正式」「庄重」等视觉品质，且 Word 文档为空白或没有精调样式（只有默认 Normal 或零散直接加粗、改字号，没有标题层级和自定义样式）时，直接加载 `office-document-styles` 并优先套用插件内置的 Word 基础样式体系完成整篇排版（范本正文 / Title / Heading1-3 / Caption 等全局样式，统一字体字号、首缩、行距、表格与页眉页脚）；不要只做加粗、改字号、改颜色之类的零散修饰，也不要另起一套样式。Word 默认黑白灰单色、以庄重为先：标题、正文、表格、图注用黑色 #000000（弱化只用中性灰），层级靠字体、字号、粗细、间距和分隔线区分，不靠颜色；除用户明确指定品牌色或要求彩色外，不用绿、蓝、棕、金、红等彩色给标题、引文或强调句上色，标题套用内置样式时显式设为黑色，避免继承 Word 主题蓝色。已有合理样式或锁定模板时才只做局部改进。

按当前能力读回修改区域的内容与样式；可用时查看相关原生渲染/导出。最终简述实际编辑、排版判断及采取的修正、核验证据和未观察到的效果；无视觉证据不能声称分页/溢出全部合格，不能把“命令成功”当作效果已验证。

## 安全约定

- 桥接服务只接受本机自身来源的请求：`Origin` 不是它自己的、或 `Host` 不匹配的一律 403。
- 覆盖类写操作默认走窗格审批（`confirmMode=ask`）；用户可在窗格切到自动模式。
- 把审批交给窗格中的用户，外部批准参数不授予执行权。
- 只操作用户本机已打开、且窗格在线的文档。
