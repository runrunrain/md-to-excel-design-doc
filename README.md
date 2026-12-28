# 设计文档转换器

双击项目根目录的 **MD-to-Excel.exe** 运行。发布文件面向 Windows x64，可以单独复制到其他文件夹或电脑。转换时使用程序内置的 Python、Tk、openpyxl 和 Pillow。

## 转换文档

1. 点击“添加 MD 文件”，可多选。将原稿引用的图片放在原稿指定的位置。
2. 选择输出目录。程序会记住手动选择的目录。首次使用且未设置目录时，输出到第一份 MD 所在目录下的“xlsx版本”。
3. 点击“开始转换”。每份 MD 生成一份工作簿。点选列表中的文档可查看输出路径、解析提示或失败原因，再点“打开输出目录”查看结果。

文件名末尾的“-待转化”在输出时去除。输出目录中已有同名工作簿时，转换成功后直接覆盖。某份文档缺图或格式有误时，其余文档继续转换。

## 输入约定

- 使用 UTF-8 Markdown，推荐按标准 200／300 稿编写，以一级标题标注文档名，以 `# 工作表：名称` 划分页签。段落和表格输出为可编辑单元格。标记为矩阵的表格按行列维度排版。
- 含正式导表需求的工作表可在页签标题下声明 `<!-- sheet-layout: config-table -->`，全页仅保留单张 Luban 格式平面表（前三行首列依次为 `##var`、`##type`、`##`）。此类页签在标准 200／300 框架内独立放行，从 `A1` 起按无合并单元格、前 3 行统一表头底色并冻结、可见网格线的原表样式导出，并支持发布到飞书。
- 独立成行的 `![说明](image/流程.png)` 从原稿目录定位并嵌入 PNG 或 JPEG。直接用作插图的其他格式应先转成 PNG。图片作为工作表中的图片对象保留。
- 独立的“矢量原图”“调度总览矢量图”SVG 链接在导出时略过。导出时跳过 `# 【审核说明】` 及其子节，遇到下一工作表恢复导出。正文和表格中的普通 Markdown 链接仅保留显示文字，不生成引用编号或引用索引。
- 界面仅在输出目录写入工作簿。源稿和图源可继续用于后续导出。

## 桌面工作区

左侧队列支持多选、移除及逐份查看结果。右侧显示输出位置和选中文档的详情。双击已完成的行可打开工作簿。部分失败时，修正图片或文档后点“重试失败项”。Ctrl+O 添加文件，Ctrl+Enter 开始转换，Delete 移除选中行。转换期间可以查看详情。

## 发布到飞书

### 绑定 MD 与批量同步

1. 添加 MD，打开「飞书绑定…」。逐份选中文档，粘贴知识库或电子表格链接，点击「检查并保存绑定」。窗口会显示目标标题。更换链接后再次保存即可换绑，也可解除绑定。保存只检查云端权限，不写入表格。
2. 点击「开始转换」。下次启动可在「飞书绑定…」里将全部已绑定文档加回队列。单独转换不会联网发布。
3. 选中一份或多份已完成的文档，点击「同步选中」。Ctrl 或 Shift 可多选，「全选」或 Ctrl+A 选中整个队列。核对文件与目标清单，整批只需确认一次。程序按顺序为每份目标备份、写入和复核。未绑定或未转换的条目跳过。失败不会阻止其余任务，成功项不会自动回滚。点选行可查看备份位置或错误原因。

绑定按 MD 的完整路径保存在当前用户的 `%LOCALAPPDATA%\MD-to-Excel\bindings.sqlite3`，不改动文档内容。移出队列不会解绑，移动或改名后需解除旧绑定并重新绑定。每个目标表格只能绑定一份 MD。即使链接不同，也会通过实际表格标识检查冲突。

同步使用本次转换生成的 XLSX。若 MD 或 XLSX 已变化，先重新转换。仅更新外部图片时也请重新转换。输出文件同名时请分开转换到不同目录。需发布手工调整的工作簿或临时指定另一个目标时，使用「单独发布 XLSX…」，该入口不改变绑定。

**替换范围是整本电子表格**，即使链接带有 `?sheet=` 也一样。保留原知识库节点、文档链接和文档级权限。所有旧页签（含隐藏页）会被移除，旧页签 ID、深层链接、引用、评论及其他云端专属功能可能失效。请在无人同时编辑时发布。

### 环境与范围

- 本地转换没有额外依赖。发布使用当前 Windows 用户已配置的 `lark-cli`（实测 1.0.97）。可用 `npm install -g @larksuite/cli` 安装，按 CLI 提示配置应用并用 `lark-cli auth login` 登录。需要知识库节点读取、电子表格读写、权限检查、文档导出及图片上传等权限。无需启动 feishu-sync。
- 接受飞书 `/wiki/` 下的电子表格与 `/sheets/` 直链。普通文档、多维表格、XLSX 附件等会在预检时被拒绝。
- 适用于本工具生成的工作簿。同步单元格值、合并区域、基础字体和配色、细边框、行列尺寸、冻结、网格线设置及单点定位的 PNG / JPEG。尺寸按飞书显示单位取整，缩进、富文本、超链接、批注、打印设置等无法保证保留。公式、日期、图表、数据验证、隐藏源页等不受支持。请勿用此入口归档任意 Excel 文件。

### 命令行

```powershell
$url = 'https://企业域名.feishu.cn/wiki/节点标识'
$book = '.\工作簿\300-示例.xlsx'
$plan = .\mdxlsx.exe publish $book --url $url --dry-run | ConvertFrom-Json
$plan
# 检查目标和范围，确认整簿替换后单独执行下一条
.\mdxlsx.exe publish $book --url $url --yes --expected-revision $plan.revision --expected-sha256 $plan.sha256
```

省略 `--yes` 时只读预检。可用 `--backup-dir` 指定本地备份目录。成功返回 `applied`、`backup`、`final_revision` 等字段，失败返回错误并以非零状态退出。脚本应先检查预检退出码和 `ok`。

### 实现方案与恢复

1. **预检**　直接读取已转换的 XLSX，解析知识库节点并核对目标类型、编辑及导出权限。与 feishu-sync 一样，身份认证交给 lark-cli。程序不保存登录凭据。桌面端与命令行共用同一套发布逻辑。
2. **备份**　从目标导出 XLSX，保存在源工作簿旁的「飞书备份」目录。打开备份核对页签，再检查目标版本。备份用于找回原内容，飞书评论、权限和历史记录不属于 XLSX 备份。
3. **暂存**　用 lark-cli 在同一表格内创建带随机前缀的临时页，分批写入值和样式，再上传浮动图片。暂存页对协作者可见。新旧页签合计上限为 100，单页限制 5 万行、200 列、50 万个矩形范围内的单元格。
4. **核对与切换**　检查版本增量，导出并对比原页内容、临时页数据、合并区域、图片及锚点。核对通过后再次检查版本，按 ID 批量重命名并移除旧页，最后导出正式表格复核。
5. **异常处理**　飞书多步写入没有全程事务保护，版本检查也无法锁住协作者。暂存失败时保留旧页，可能留下 `_mdxlsx_` 开头的临时页。核实备份及旧页完好后只清理本次临时页。若提示切换失败、超时或复核失败，先检查线上页签和飞书版本历史，必要时恢复发布前的版本。请勿直接重复提交。

## 常规设置

点右上角「设置」，在「常规」页保存添加文档的默认目录和工作簿输出目录。默认文档目录留空时，文件选择器会打开上次成功添加文档的目录。输出目录留空时，根据第一份 MD 自动决定。设置保存在当前 Windows 用户的 `%LOCALAPPDATA%\MD-to-Excel\settings.json`，重启、移动 EXE 或升级后可以继续使用。

## CLI 和 Agent skill

解压发布包，将 `mdxlsx.exe` 与 `MD-to-Excel.exe` 放在一起。CLI 直接使用主程序内置的转换器，可以从 PowerShell 或自动化脚本调用，支持带空格的多个路径。

```powershell
.\mdxlsx.exe version
.\mdxlsx.exe check ".\设计稿\200-实体.md"
.\mdxlsx.exe convert -o ".\工作簿" ".\设计稿\200-实体.md" ".\设计稿\300-战报.md"
.\mdxlsx.exe skill install
.\mdxlsx.exe skill status
```

业务命令输出 UTF-8 JSON。`check` 和 `convert` 的 `results` 每项有 `input`、`ok` 和错误或结果。转换成功时 `output` 为实际文件路径。退出码 0 表示成功，1 表示操作失败或批次中有失败，2 表示命令用法错误。使用 `mdxlsx --help` 和子命令帮助查看参数。主程序原有的 `MD-to-Excel.exe --output 目录 文件…` 入口继续有效。

「设置 → CLI 与 Skill → 启用 CLI 并安装 Skill」可从单独的 GUI EXE 解出 CLI 并安装 `mdxlsx-desktop`。默认目录为 `%USERPROFILE%\.agents\skills`，CLI 的 `--skills-dir` 可指定其他客户端目录。移动应用后重新安装 skill 以刷新程序路径。常规设计稿优先调用应用 skill；只有明确指定特殊排版、保留手工版式或调整转换规则时，才进入独立的 `md-to-excel-design-doc` 流程。

## 检查更新与回退

点击应用名下方的版本号，会进入「版本更新」并立即检查 [GitHub 最新正式版](https://github.com/runrunrain/md-to-excel-design-doc/releases/latest)。发现新版时，点击「安装新版」即可更新。程序会关闭并在替换完成后重启。其他打开的转换器实例应先关闭。

「设置 → 版本更新」可保存自定义 HTTPS 清单地址、选择本地发布目录中的 `release.json`、恢复官方源或回退上一版。升级需要程序所在目录的写入权限。

```powershell
.\mdxlsx.exe update status
.\mdxlsx.exe update check "D:\发布包\release.json"
.\mdxlsx.exe update apply "D:\发布包\release.json"
.\mdxlsx.exe update rollback
```

更新器比较三段版本号，校验产品标识、Windows 程序内置版本和 SHA-256。校验通过后使用 Windows 文件替换操作，把当前 EXE 保存为 `MD-to-Excel.previous.exe`。一次保留一个可回退版本。清单中的哈希用于校验文件一致性，发布者身份取决于你选择的来源。CLI 是稳定的控制台入口，升级替换的是内含转换逻辑、界面和 skill 模板的主程序。需要刷新已安装的 skill 时重新运行 `skill install`。

## 构建与发布

Windows x64，Python 3.13（带 Tcl/Tk 与 py launcher）及系统 .NET Framework 4.x。编辑 `VERSION` 和 `release-notes.txt`，执行 `build.cmd`。版本号同时写入桌面界面、CLI、PE 文件属性和发布清单。

构建输出包括根目录的两个 EXE、`release.json` 以及 `dist/md-to-excel-版本-windows-x64.zip`。离线分发使用 ZIP；在线发布时，将主 EXE 和清单以原名放在同一个 HTTPS 目录，也可作为同一 GitHub Release 的两个独立附件。官方更新入口读取 [最新发布清单](https://github.com/runrunrain/md-to-excel-design-doc/releases/latest/download/release.json)。

发布时，将与 `VERSION` 对应的 `v版本号` 标签推送到 GitHub。把 `release.json`、`MD-to-Excel.exe` 和便携 ZIP 一起上传到同一个正式 Release。附件上传完整后，再把该 Release 发布为最新版本。

```powershell
.\.venv\Scripts\python.exe -m unittest
```
