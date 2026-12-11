---
name: ppt-engine-ops
description: 用 slidep 引擎校验和批量更新 .slide 页面，或导出 PPTX 预览、嵌入视频、运行 pptkit 结构审计与拼版。需要排查入库、文件占用、媒体丢失或静态检查告警时使用。
license: MIT
---

# PPT 引擎操作

## 输入、输出与限制

| 操作 | 输入 | 输出 |
| --- | --- | --- |
| 静态检查 | UTF-8 `.slide` 文件或目录，可选调色板 | 文本或 JSON 报告 |
| 校验及入库 | 数字命名的 `.slide` 源文件，写入时另需已创建的 PPTX 工作副本 | 校验日志、已更新的工作副本、失败时的 `failed.txt` |
| 导出 | 当前版 PPTX | 按页编号的 PNG；PowerPoint 导出保持画布比例 |
| 嵌视频 | 工作副本、从 1 起算的页码、视频文件和摆放区域 | 就地更新的 PPTX |
| 审计及拼版 | 成品 PPTX 或同一版的逐页图 | 结构报告或拼版 PNG |

命令行检查需要 Python 3.9+，拼版另需 Pillow。引擎脚本依赖 Windows、`editor_sdk.exe` 与兼容的 `slidep`，COM 操作依赖 Windows 桌面 PowerPoint。静态检查只覆盖本仓库支持的 DSL 子集。结构审计使用启发式规则，人工确认源数据、画面、字体替换和播放行为。需要制作规划时加载 `ppt-production`，需要视觉验收时加载 `ppt-visual-qa`。

## 工作流

1. 确认源文件排序、目标工作副本和实际依赖。本技能的示例从本技能目录运行；`scripts/` 为脚本位置，其余路径换成项目路径。PowerShell 脚本保留 UTF-8 BOM 以兼容 Windows PowerShell 5.1。
2. 先执行 `pptkit.py check`，再用引擎校验。启动时通过 `-ExePath` 或环境变量 `PPT_ENGINE_EXE` 指定引擎；`-Cli` 可指定兼容 CLI，默认查找 `slidep`。非默认端口要同时配置 CLI；脚本的 `-Port` 用于引擎恢复。
3. 用 3–6 页的小批量顺序入库。部分失败时按 `SUMMARY` 与 `failed.txt` 查出失败页，仅重试对应页并核对成品；成功页可能已经写入。
4. 关闭目标文稿后导出布局预览，逐页检查。布局稳定后嵌入媒体并保存。避免后续入库覆盖媒体；确需改动时重新审计和复验。
5. 用审核后的最新 PPTX 复导变更页并放映测试。没有 PowerPoint 时可用 LibreOffice 将 PPTX 转为 PDF、用 Poppler 导出 PNG，由静态预览完成可见部分检查，保留播放验证状态。

## 示例

下例更新第 03、07 页，并检查一个要求 15 页且至少 5 页有动画的工作副本。只校验时去掉 `-Pptx`。仅运行结构审计和拼版时可跳过引擎。

```powershell
python scripts/pptkit.py selftest
python scripts/pptkit.py check ./slides
& ./scripts/start-engine.ps1 -ExePath $env:PPT_ENGINE_EXE
& ./scripts/push-pages.ps1 -Dir ./slides -Pptx ./deck.pptx -Pages '03,07'
& ./scripts/export-preview.ps1 -Pptx ./deck.pptx -Out ./preview
python scripts/pptkit.py audit ./deck.pptx --expect-slides 15 --min-anim 5 --json
python scripts/pptkit.py sheet ./preview --out ./sheet.png --guides
```

嵌入视频时使用工作副本，坐标按 1280px 基准宽度换算；默认入页播放并循环，关闭行为用 `-NoAutoPlay` 或 `-NoLoop`。同页重新运行会替换脚本之前嵌入的视频。保存后运行 `audit --expect-video 1`（数量按实际要求填写），再用放映模式验证。

```powershell
& ./scripts/insert-video.ps1 -Pptx ./deck.pptx -Slide 9 -Video ./demo.mp4 -Left 60 -Top 300 -Width 560 -Height 315
```

报表字段、调色板、错误恢复与常见误判见[操作参考](references/failure-modes.md)。
