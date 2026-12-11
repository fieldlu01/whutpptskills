# whutpptskills

面向课程汇报、学术答辩和技术方案的 PowerPoint 技能组合。先确定逐页设计，再生成或修改演示文稿，最后用结构审计、逐页渲染和放映检查验收。也可单独审计已有 PPTX。

| 技能 ID | 何时使用 | 主要产物 |
| --- | --- | --- |
| [ppt-production](skills/ppt-production/SKILL.md) | 新建、扩写或改版演示文稿 | 设计契约、PPTX、交付说明 |
| [ppt-engine-ops](skills/ppt-engine-ops/SKILL.md) | 操作 `slidep` 引擎、导出预览、嵌视频或审计文件 | 更新后的 PPTX、预览图、诊断报告 |
| [ppt-visual-qa](skills/ppt-visual-qa/SKILL.md) | 对当前版本逐页审查或交付复验 | 带页码的问题清单、复验结论 |

## 安装

将需要的技能目录完整复制到客户端的技能搜索路径，保留目录名、`SKILL.md` 及同目录下的脚本和参考资料。在仓库根目录执行以下示例可安装全部三个技能。

| 客户端 | 项目路径 | 用户级路径 |
| --- | --- | --- |
| OpenCode | `.opencode/skills/` | `~/.config/opencode/skills/` |
| Codex | `.agents/skills/` | `~/.agents/skills/` |

```powershell
$target = Join-Path $env:USERPROFILE '.config/opencode/skills'
New-Item -ItemType Directory -Path $target -Force | Out-Null
Copy-Item -Path ./skills/* -Destination $target -Recurse -Force
```

```sh
mkdir -p ~/.config/opencode/skills
cp -R skills/. ~/.config/opencode/skills/
```

按客户端替换目标路径。复制前检查是否已有同名技能和本地自定义。重新加载客户端后，用技能 ID 验证发现。入口遵循 [Agent Skills 规范](https://agentskills.io/specification)。客户端路径见 [OpenCode Skills](https://opencode.ai/docs/skills/) 和 [Codex Skills](https://developers.openai.com/codex/skills/)。

## 快速验证

以下命令从仓库根目录运行。项目输入以此处的示例文件名表示。

```text
python skills/ppt-engine-ops/scripts/pptkit.py selftest
python skills/ppt-engine-ops/scripts/pptkit.py check slides
python skills/ppt-engine-ops/scripts/pptkit.py audit deck.pptx --json
python skills/ppt-engine-ops/scripts/pptkit.py sheet preview --out sheet.png --guides
```

| 操作 | 依赖 |
| --- | --- |
| `check`、`audit` | Python 3.9+。安装 Pillow 可使用可识别字体的实际度量，缺失时使用估算。 |
| `sheet` | Python 3.9+ 和 Pillow。输入为同一版的逐页 PNG/JPEG。 |
| `selftest` | 安装 Pillow 和 python-pptx 可覆盖字体度量及合成 PPTX 分支。 |
| 引擎启动与入库 | Windows PowerShell、单独安装的 `editor_sdk.exe` 及兼容的 `slidep` CLI。仓库只提供封装脚本。 |
| COM 预览及视频嵌入 | Windows 桌面 PowerPoint。其他平台可借助 LibreOffice 和 Poppler 生成静态预览。 |

`check` 和 `audit` 的退出码为 `0`（无 ERROR）、`1`（有 ERROR）或 `2`（输入或用法错误）。WARN 仍需复核。图表分组、媒体部件和图注编号只是结构信号，布局、数据来源和播放行为要用成品逐项确认。完整命令与恢复办法见 [引擎操作](skills/ppt-engine-ops/SKILL.md)。

## 使用示例

- 「用这份材料制作 15 页答辩稿」加载 `ppt-production`，先定页序、数据来源、媒体计划及视觉约定。
- 「将 03、07 两页重新入库，并导出预览」加载 `ppt-engine-ops`，用工作副本验证并更新指定页，再导出当前版本。
- 「审查这份已完成的 PPTX，先列问题」加载 `ppt-visual-qa`，逐页确认并给出定位、修法和复验状态。

公开示例用合成数据和中性文件名。分享 PPTX、预览或审计 JSON 前，检查其中的文件路径、备注、图片、链接与文本片段。许可证见 [LICENSE](LICENSE)。
