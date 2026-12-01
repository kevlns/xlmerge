---
name: xlmerge
description: "处理 Git 中的 Excel 三方冲突，支持 Agent 根据项目规则裁决并写回，也支持浏览器逐项审阅。"
---
<!-- Copyright © 2026 Vant <sl_kevln@163.com> -->

# Vant · XLMerge

在冲突仓库用 `detect` 定位工作簿，`prepare` 生成三方差异。根据稳定 ID 和业务规则生成裁决 JSON，用 `apply --manifest <清单> --decisions <裁决> --no-commit` 写回并暂存，再核对 Git 索引和项目验证结果。人工审阅使用 `launch`（后台）或 `resolve`（前台）；`status` 和 `cancel` 使用原审阅清单。

在 Vant 会话的 shell 中，示例里的 `v-cli` 代表插件入口：PowerShell 写作 `node "$env:DSH_VANT_CLI"`，sh 写作 `node "$DSH_VANT_CLI"`。后接 `xlmerge` 和对应参数。完整参数与交付条件见[操作与边界](references/project.md)。

macOS 含公式的工作簿使用独立桌面 Excel 进程计算，首次运行时按系统提示允许自动化 Excel。安装在自定义目录时，以 XLMERGE_EXCEL_APP 指定 Microsoft Excel.app。
