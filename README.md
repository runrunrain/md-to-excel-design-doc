# 设计文档转换器

双击项目根目录的 **MD-to-Excel.exe** 运行。发布文件面向 Windows x64，可以单独复制到其他文件夹或电脑。转换时使用程序内置的 Python、Tk、openpyxl 和 Pillow。

## 转换文档

1. 点击“添加 MD 文件”，可多选。将原稿引用的图片放在原稿指定的位置。
2. 选择输出目录。程序会记住手动选择的目录。首次使用且未设置目录时，输出到第一份 MD 所在目录下的“xlsx版本”。
3. 点击“开始转换”。每份 MD 生成一份工作簿。点选列表中的文档可查看输出路径、解析提示或失败原因，再点“打开输出目录”查看结果。

文件名末尾的“-待转化”在输出时去除。已有同名工作簿时，依次另存为“名称 (2).xlsx”等。某份文档缺图或格式有误时，其余文档继续转换。

## 输入约定

- 使用 UTF-8 Markdown，推荐按标准 200／300 稿编写，以一级标题标注文档名，以 `# 工作表：名称` 划分页签。段落和表格输出为可编辑单元格。标记为矩阵的表格按行列维度排版。
- 独立成行的 `![说明](image/流程.png)` 从原稿目录定位并嵌入 PNG 或 JPEG。直接用作插图的其他格式应先转成 PNG。图片作为工作表中的图片对象保留。
- 独立的“矢量原图”“调度总览矢量图”SVG 链接在导出时略过。导出时跳过 `# 【审核说明】` 及其子节，遇到下一工作表恢复导出。正文和表格中的普通 Markdown 链接仅保留显示文字，不生成引用编号或引用索引。
- 界面仅在输出目录写入工作簿。源稿和图源可继续用于后续导出。

## 桌面工作区

左侧队列支持多选、移除及逐份查看结果。右侧显示输出位置和选中文档的详情。双击已完成的行可打开工作簿。部分失败时，修正图片或文档后点“重试失败项”。Ctrl+O 添加文件，Ctrl+Enter 开始转换，Delete 移除选中行。转换期间可以查看详情。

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
