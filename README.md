# whutpptskills

一套用于 OpenCode 的 PPT 制作技能，把「做一套演示文稿」拆成三个可复用的部分：**流程怎么走**、**引擎怎么驱动**、**成品怎么验收**。

来源是一次真实交付：15 页学术汇报，从 10 页扩到 15 页，中途踩了引擎崩溃、图表堆叠、文字溢出、视频被覆盖等一串坑。这里记的是踩完之后剩下的东西。

## 技能一览

| 技能 | 回答的问题 | 什么时候加载 |
| --- | --- | --- |
| `ppt-production` | 这套 PPT 该长什么样、按什么顺序做 | 接到「做一份 PPT / 改一下 / 扩到 N 页」的需求时 |
| `ppt-engine-ops` | 工具怎么调、挂了怎么救 | 要跑命令、批量生成、导出、嵌媒体的时候 |
| `ppt-visual-qa` | 做完了怎么确认没毛病 | 每轮改完之后做目检时 |

按这个顺序走：前两个决定「做对」，第三个决定「看起来对」。

## 目录结构

```
skills/
├── ppt-production/
│   ├── SKILL.md
│   └── references/
│       ├── design-contract.md      设计契约模板（含两套现成配色）
│       ├── page-rhythm.md          页数基线与扩页六方向
│       └── defect-catalog.md       27 条缺陷的现象 → 定位 → 修法
├── ppt-engine-ops/
│   ├── SKILL.md
│   ├── references/
│   │   └── failure-modes.md        按症状索引的故障对照表
│   └── scripts/
│       ├── start-engine.ps1        启动 / 重启引擎
│       ├── push-pages.ps1          分批入库，带重试与失败清单
│       ├── export-preview.ps1      整页导出 PNG
│       ├── insert-video.ps1        嵌入视频 + 自动播放 + 循环
│       └── verify-deck.ps1         页数 / 媒体 / 动画 / 图表校验
└── ppt-visual-qa/
    ├── SKILL.md
    └── references/
        └── defect-catalog.md       逐页目检的缺陷目录
```

## 安装

**OpenCode 全局**（推荐，所有项目可用）：

```powershell
# Windows
Copy-Item .\skills\* "$env:USERPROFILE\.config\opencode\skills\" -Recurse -Force
```

```bash
# macOS / Linux
cp -R skills/* ~/.config/opencode/skills/
```

**项目内**：把 `skills/` 放进项目的 `.opencode/` 目录。

**配置引用**（不复制文件也能用）：

```jsonc
{
  "skills": ["./whutpptskills/skills"]
}
```

安装后重开会话，`skill` 工具里就能看到三个技能 ID。

## 核心约定

四条硬纪律，不可让步：

- 正文 ≥ 20px，卡内小标题 ≥ 22px，页标题 ≥ 32px
- 白底占比 ≥ 60%
- 禁止均分构图（三等分卡、对半栏、等宽并排一律改掉）
- 封面 ≤ 4 层信息，不出现任何数据指标

## 脚本用法

需要 Windows PowerShell + 已安装的 PowerPoint（`export-preview.ps1` 与 `insert-video.ps1` 依赖 COM）。

```powershell
# 启动引擎
.\skills\ppt-engine-ops\scripts\start-engine.ps1

# 分批入库
.\skills\ppt-engine-ops\scripts\push-pages.ps1 -Dir .\slides -Pptx .\deck.pptx -BatchSize 4 -Retry 3

# 导出预览
.\skills\ppt-engine-ops\scripts\export-preview.ps1 -Pptx .\deck.pptx -Out .\preview

# 嵌入视频
.\skills\ppt-engine-ops\scripts\insert-video.ps1 -Pptx .\deck.pptx -Slide 9 -Video .\demo.mp4 `
    -Left 60 -Top 300 -Width 640 -Height 300

# 成品校验
.\skills\ppt-engine-ops\scripts\verify-deck.ps1 -Pptx .\deck.pptx -ExpectSlides 15 -ExpectVideo 1 -MinAnimSlides 5
```

`verify-deck.ps1` 不依赖 PowerPoint，直接读 PPTX 的 zip 结构，任何一项与预期不符就以非零码退出，适合放进交付前的检查流程。

## 一个提醒

所有 `.ps1` 脚本必须存为 **UTF-8 带 BOM**。Windows PowerShell 5.1 会按 GBK 读取无 BOM 的文件，中文引号被打乱后报出一堆 `MissingEndParenthesisInMethodCall`，而真正的原因是编码。这个仓库里的脚本已经处理好了。

## License

MIT
