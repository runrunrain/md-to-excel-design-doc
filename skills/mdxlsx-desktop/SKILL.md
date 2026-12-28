---
name: mdxlsx-desktop
description: 标准 200／300 策划 Markdown 转可编辑 XLSX 的首选入口。批量导出、嵌图、输入检查、查看桌面工具版本时直接调用 mdxlsx CLI。用户明确要求特殊布局或调整转换规则时才使用独立 md-to-excel-design-doc。
---

# 桌面转换器

常规导出直接运行随应用提供的 `mdxlsx.exe`，无需开启 GUI。多份 MD 一次传入；使用用户指定的输出目录。Windows PowerShell 示例：

```powershell
& 'MDXLSX_CLI_PATH' convert --output 'D:\输出' 'D:\稿件\200-示例-待转化.md'
```

在 WSL 调用同一个 Windows EXE，程序路径按挂载路径访问，参数中的输入、输出路径用 `wslpath -w` 转为 Windows 路径。安装后若应用移位，在新目录重新运行 `mdxlsx.exe skill install` 以刷新入口。

读取 stdout 的 JSON，按 results 逐份报告实际输出路径或错误。退出码 1 可能包含已成功的条目，修复输入后只重试失败文件。转换成功后直接覆盖输出目录中的同名工作簿。正文链接保留显示文字，审核区略过，配图需在原稿引用的位置。声明 `<!-- sheet-layout: config-table -->` 的 Luban 正式配置表页（全页单张表、前三行首列依次为 `##var`／`##type`／`##`）可在标准 200／300 框架内独立放行，从 `A1` 起按无合并单元格、前 3 行统一表头底色并冻结、显示网格线的原表样式导出并兼容飞书发布；此类页签直接走 `mdxlsx`，无需切换独立脚本。

用户要求体检时运行 `check 文件…`；版本查询使用 `version`。用户明确要求定制列宽、合并布局、保留人工排版或改变转换规则时，转用独立 `md-to-excel-design-doc`。默认转换遇到缺图、目录权限或应用路径问题时，先解决该问题，不切换引擎。

## 发布到飞书电子表格

仅在用户要求同步至飞书时调用 `publish 工作簿.xlsx --url 链接 --dry-run`，读取目标标题、版本、新旧页签和工作簿摘要。只支持电子表格或指向它的知识库链接，链接中的页签参数不缩小替换范围。用户授权指定工作簿替换指定整本表格后，使用 `publish 工作簿.xlsx --url 链接 --yes --expected-revision 预检版本 --expected-sha256 预检摘要`。原文档链接保留，旧页签 ID、评论及引用可能失效。报告备份路径与新版本，异常时先核对云端状态，不自动重试写入。
