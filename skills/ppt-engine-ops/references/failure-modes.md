# 操作参考

## 命令与结果

| 命令 | 关键参数及行为 |
| --- | --- |
| `start-engine.ps1` | `-ExePath`、`-Port`、`-TimeoutSec`；检查指定端口的本地监听。既有引擎可复用。 |
| `push-pages.ps1` | `-Dir`、`-Pptx`、`-Pages '03,07'`、`-BatchSize`、`-Retry`、`-Cli`、`-Port`；数字页号转为从 0 开始的 CLI 索引。需要 CLI 返回退出码 0 与 `"ok": true`。 |
| `export-preview.ps1` | `-Pptx`、`-Out`、`-Width`；输出 `p01.png` 等，成功后清理目标目录中过期的同格式编号图。给不同版本使用不同输出目录。 |
| `insert-video.ps1` | `-Pptx`、`-Slide`、`-Video`、`-Left`、`-Top`、`-Width`、`-Height`、`-NoAutoPlay`、`-NoLoop`；坐标按 1280px 的参考宽度换算，视频需可由目标 PowerPoint 解码。 |
| `pptkit.py check` | 单页或目录；支持 `--palette`、`--json`、`--verbose`。同时提供全套源码才能比较跨页分母。 |
| `pptkit.py audit` | 支持 `--expect-slides`、`--expect-video`、`--min-anim`、`--min-charts`、`--max-clicks`、`--naming` 等；用 `audit --help` 获取完整列表。 |
| `pptkit.py sheet` | Pillow 必需；输入只放同版本的页图，使用零填充文件名保证顺序。拼版按原图比例缩放；`--guides` 使用 60/1280 与 60/720 的相对边界作参考。 |

调色板示例为 UTF-8 JSON 对象 `{"primary":"#1E4FA8","body":"#1A2230","background":"#FFFFFF"}`。不用调色板时省略该参数。

将以下片段另存为 `slides/01.slide`，运行 `python scripts/pptkit.py check slides` 可试用静态检查。引擎的完整组件和校验规则以安装版本为准。

```jsx
<Slide style={{ width: 1280, height: 720, background: '#FFFFFF' }}>
  <Text style={{ left: 60, top: 72, width: 800, height: 48, fontSize: 34 }}>路径规划示例</Text>
</Slide>
```

`check`、`audit` 的退出码为 0（无 ERROR）、1（有 ERROR）、2（输入或用法错误）。`--json` 输出 `title`、`stats`、`issues`、`notes`、`failed`；CI 需要把 WARN 作为验收门槛时，另按 `issues[].severity` 应用项目规则。报告可能带路径和幻灯片原文，发布前检查并脱敏。

## 按症状排查

| 症状 | 处置 |
| --- | --- |
| `fetch failed`、`ECONNREFUSED` | 确认 CLI 的端口配置与监听进程。若本项目引擎已退出，按配置重启，从失败页继续。 |
| 端口被占 | 核对占用进程，或为本项目改用空闲端口并同步配置 CLI。 |
| `presentation is not open` 或提交返回 500 | 确认 CLI 会话已打开目标工作副本，单独运行失败页查看完整诊断。 |
| `parse failed` 或带行号的语法错误 | 按源文件行号检查 JSX 标签、花括号、字符串引号、转义与公式内容。 |
| 提交成功但画面未变化 | 核对工作副本路径、零基页索引和预览时间；用同一副本重新导出单页确认。 |
| 图片或字体找不到 | 核对命令工作目录与资源路径，或换成可用的项目资源。 |
| 导出空白、旧图或文件被占用 | 保存并关闭目标 PowerPoint 文档，释放引擎中的该文件句柄，使用新预览目录重导。仍为空白时检查元素边界、比例与渲染器兼容。 |
| 视频为黑框或丢失 | 先放映以区分静态占位与播放故障，再核对媒体部件、引用与编码。引擎改写页面后优先从已验证的副本恢复或重新嵌入。 |
| 打开提示修复 | 保留错误副本供排查，回退到最近能打开的版本，从失败步骤重做。 |

## 读懂审计信号

- `E104` 是文字溢出或自动缩字估算。先看填充容器与实际渲染，核对字体和 `normAutofit`；优先删字、增容器高度，再调整字号。
- `W201` 要结合正文、图注和副标题的角色复核。`W202` 按文字色、底色与文字角色汇总；含透明层、渐变或复杂背景时看实际渲染。
- `E111` 提示需复核堆叠与分组。折线或柱图按现用引擎的 schema 指定分组；教材或模板刻意采用堆叠时，按图表语义和原始数据核对。
- `W205` 的点击预算看点击触发次数。动画效果可能并发，不一定消耗点击；最终以放映顺序为准。
- `W209` 根据文本形状中以 `图 N` 或 `表 N` 开头的编号作启发式检查。逐图核对图下表上、编号与素材的一一对应、单位及来源；图像化图注、外语图注不由此规则验证。
- `--expect-video` 比对媒体部件数。媒体部件存在时仍要确认目标页引用及实际播放。

修改审计规则前后运行 `python scripts/pptkit.py selftest`。安装 Pillow 和 python-pptx，确保相关分支没有因为缺少依赖被跳过。
