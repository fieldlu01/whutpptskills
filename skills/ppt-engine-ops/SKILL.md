---
name: PPT 引擎操作
description: 用命令行引擎批量生成、导出、校验演示文稿（PPTX）时使用。覆盖引擎启动与重启、分批入库带重试、整页导出 PNG、视频嵌入与自动播放、成品结构校验，以及各类崩溃与静默失败的急救办法。
---

# PPT 引擎操作

引擎是「源文件 → PPTX」的转换器。它跑起来的时候很好用，出问题时错误信息往往指不到真正原因——这一篇记的是**症状到处置**的对应关系。

先记三条：

1. **报错里的行号是源文件行号**，不是逻辑错误
2. **静默失败比崩溃多**：不报错但成品缺失是常态，所以必须有独立校验
3. **批量越大越不稳**，3–6 页一批是经验上限

## 标准工作流

```
1. 启动引擎
2. 写单页源文件 → 单页校验（改一处验一处）
3. 全部写完 → 分批入库（3–6 页一批，批间留 2 秒）
4. 整页导出 PNG → 逐页目检
5. 嵌入视频 / 补动画（媒体放最后）
6. 独立审计成品（页数 / 媒体 / 动画点击次数 / 文字溢出 / 对比度）
7. 复制成最终交付文件名
```

第 5 步放在第 4 步之后是刻意的：**媒体嵌入会重写幻灯片 XML**，先目检再嵌媒体，能避免"改了布局又丢视频"的往返。

`pptkit.py` 贯穿第 2、6 步。它是纯 Python，不依赖 PowerPoint，任何机器都能跑。

## 常用命令

### 环境准备

`.ps1` 需要 PowerShell + 已装的 PowerPoint（Windows）。`pptkit.py` 只需要 Python 3。

```powershell
# 启动或重启引擎
powershell -File scripts/start-engine.ps1

# 先确认检查工具本身没坏（25 项自测）
python scripts/pptkit.py selftest
```

引擎日志与命令记录落在项目的隐藏目录里。出问题先看日志**最后 30 行**，报错通常只出现一次。

### 批量入库

```powershell
powershell -File scripts/push-pages.ps1 -Dir .\slides -Pptx .\deck.pptx -BatchSize 4 -Retry 3
```

脚本做三件事：按编号排序、每页先校验再提交、失败自动重试并记录到 `failed.txt`。

失败页不要跳过继续，**先单独提交那一页**看完整报错。

### 整页导出

```powershell
powershell -File scripts/export-preview.ps1 -Pptx .\deck.pptx -Out .\preview -Width 1280
```

导出前会先关掉引擎进程，否则文件被占用会导出成旧内容。看图前不要相信"应该没问题"。

### 嵌入视频

```powershell
powershell -File scripts/insert-video.ps1 -Pptx .\deck.pptx -Slide 9 -Video .\demo.mp4 `
    -Left 60 -Top 300 -Width 640 -Height 300 -AutoPlay -Loop
```

用 PowerPoint COM 插入，插完必须**立刻**跑审计确认媒体还在。COM 操作偶尔会把已有媒体挤掉。

### 源码检查（渲染前）

```powershell
python scripts/pptkit.py check .\slides\ --palette palette.json
```

抓语法错、字号越界、元素出界、图表没写 `grouping`、latex 双反斜杠、占位文字、页码错位。改一处验一处，比入库后回滚便宜得多。

### 成品审计

```powershell
python scripts/pptkit.py audit .\deck.pptx `
    --expect-slides 15 --expect-video 1 --min-anim 5
```

直接读 PPTX 的 zip，不经过 PowerPoint。检查项见 `python scripts/pptkit.py audit --help` 与 `references/failure-modes.md` 的「审计层」一节。退出码 `0/1/2`，`--json` 可进 CI。

除结构项外，`audit` 还查学术风底线：图表/表格没有编号图注会报 `W209`（图注编号重复、跳号、未按页递增也一并报）。这是 `ppt-production` 里「默认学术风」的可执行部分。

### 预览拼版

```powershell
python scripts/pptkit.py sheet .\preview\ --out sheet.png --cols 5 --guides
```

`--guides` 叠加 60px 安全区参考线。跨页看节奏用它，逐页挑细节还是得看原图。

## 故障速查

详细症状表见 `references/failure-modes.md`。最常撞的六个：

| 症状 | 处置 |
| --- | --- |
| 请求全部失败 / `fetch failed` | 引擎退了。杀掉重启，不要连环重试 |
| 批量中途报解析失败 | 批量降到 1，定位到具体页 |
| 导出 PNG 空白或旧内容 | 文件被占用，杀掉 POWERPNT 与引擎再导 |
| 成品里视频不见了 | 后续入库覆盖了媒体部件，重新嵌 |
| 折线图两条线叠成一条 | 图表分组被当成堆叠，显式指定分组 |
| 报「演示文稿是只读副本」 | 引擎进程锁着文件，保存前必须先关掉 |
| 看图没问题但审计报溢出 | 先看有没有填充：无填充文本框不裁切，是误报 |
| 审计说文字溢出但图上看不出 | `normAutofit` 把字号悄悄压小了，看 E104 的「实际渲染约 Npx」 |

## 关键纪律

- **不要在一页里试三种版式再挑**。改到满意再入库，反复入库会累积脏数据。
- **不要用"看起来对"代替校验**。导出的图和内部结构都可能不符，两个都要看。
- **媒体最后嵌，嵌完立即验**。这是唯一可靠的顺序。
- **不要在清理中间文件后再检查**。源文件、预览图在交付前都留着。
- **相对路径按命令执行目录解析**，不是源文件目录。用绝对路径，或先切到项目根。
- **改检查规则之前先跑 `selftest`**，改完再跑一次。误报会让整套工具失去意义。

## 跨平台导出

没有 PowerPoint 时：

```bash
soffice --headless --convert-to pdf deck.pptx
pdftoppm -png -r 96 deck.pdf preview/p
```

缺点是不能校验 PPTX 内部结构，所以校验脚本要单独跑。

## Windows PowerShell 的坑

- 含中文的 `.ps1` 必须存成 **UTF-8 带 BOM**，否则 Windows PowerShell 5.1 会按 GBK 读入，引号被打乱导致语法错
- 脚本开头设 `[Console]::OutputEncoding = [System.Text.Encoding]::UTF8`，否则中文输出乱码
- COM 对象用完要 `ReleaseComObject` + `GC::Collect`，否则僵尸实例会拖垮下一次操作
