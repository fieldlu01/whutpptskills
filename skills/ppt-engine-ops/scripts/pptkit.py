#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pptkit —— 演示文稿质量工具链

交付与验证命令：

  check   源码静态检查：在渲染之前就抓住字号越界、元素出界、图表分组缺失
  audit   成品深度审计：直接读 PPTX 的 zip，检查排版溢出、字体缺失、对比度、
          媒体完整性、页码一致性——不依赖 PowerPoint，也不依赖渲染引擎
  sheet   预览拼版：把逐页 PNG 拼成带标尺的对照图，用来看跨页节奏和撞版
  selftest 验证检查规则；完整自测需要 Pillow 和 python-pptx

设计原则：

  1. 只报能定位、能修的问题。每条都带规则号、页码、具体数值和修法。
  2. 宁可漏报也不误报。估算类检查（文字溢出）用保守阈值。
  3. 不依赖 PowerPoint 与渲染引擎。任何 CI、任何机器都能跑。

用法：
    python pptkit.py check  slides/ --palette palette.json
    python pptkit.py audit  deck.pptx --expect-slides 15 --expect-video 1
    python pptkit.py sheet  preview/ --out sheet.png --cols 5
    python pptkit.py selftest

退出码：0 = 无 ERROR，1 = 有 ERROR，2 = 参数或文件错误。
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

# ---------------------------------------------------------------- 环境

def _init_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


_init_stdout()

# ---------------------------------------------------------------- 常量

EMU_PER_PX = 9525          # 1280px 画布 = 12192000 EMU
EMU_PER_PT = 12700
PT_PER_PX = 0.75           # 96dpi 下 1px = 0.75pt
DEFAULT_INSET_EMU = 91440  # PowerPoint 默认文本框内边距 0.1in

SEV_ORDER = {"ERROR": 0, "WARN": 1, "INFO": 2}

# 字号硬下限，单位 px（与 ppt-production 技能的四条硬纪律一致）
FLOOR_BODY_PX = 20.0
FLOOR_CARD_TITLE_PX = 22.0
FLOOR_PAGE_TITLE_PX = 32.0

# CJK 字符在等宽近似里按 1.0 em 计，拉丁按 0.52 em 计
CJK_RANGES = (
    (0x2E80, 0x9FFF), (0x3000, 0x303F), (0xF900, 0xFAFF),
    (0xFF00, 0xFFEF), (0x20000, 0x2FA1F),
)

PLACEHOLDER_PAT = re.compile(
    r"(待补|待定|TODO|FIXME|Lorem ipsum|XXX|xxx|占位|请填写|示例邮箱|\[\s*\]|\{\{[^}]*\}\})",
    re.IGNORECASE,
)

PAGE_NUM_PAT = re.compile(r"(?<!\d)(\d{1,3})\s*/\s*(\d{1,3})(?!\d)")

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def q(tag: str) -> str:
    """'a:rPr' -> '{ns}rPr'"""
    prefix, _, local = tag.partition(":")
    return "{%s}%s" % (NS[prefix], local)


# ---------------------------------------------------------------- 报告

@dataclass
class Issue:
    severity: str          # ERROR / WARN / INFO
    rule: str              # E104 / W201 ...
    where: str             # "P07" 或 "slide6.xml" 或文件路径
    message: str
    fix: str = ""

    def as_dict(self) -> dict:
        return {
            "severity": self.severity, "rule": self.rule,
            "where": self.where, "message": self.message, "fix": self.fix,
        }


@dataclass
class Report:
    title: str
    issues: list[Issue] = field(default_factory=list)
    stats: dict = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)

    def add(self, severity: str, rule: str, where: str, message: str, fix: str = "") -> None:
        self.issues.append(Issue(severity, rule, where, message, fix))

    def error(self, *a, **kw) -> None:
        self.add("ERROR", *a, **kw)

    def warn(self, *a, **kw) -> None:
        self.add("WARN", *a, **kw)

    def info(self, *a, **kw) -> None:
        self.add("INFO", *a, **kw)

    @property
    def errors(self) -> list[Issue]:
        return [i for i in self.issues if i.severity == "ERROR"]

    @property
    def warnings(self) -> list[Issue]:
        return [i for i in self.issues if i.severity == "WARN"]

    def sorted_issues(self) -> list[Issue]:
        return sorted(
            self.issues,
            key=lambda i: (SEV_ORDER.get(i.severity, 9), i.where, i.rule),
        )

    def render(self, verbose: bool = False) -> str:
        out: list[str] = []
        out.append("")
        out.append("=" * 68)
        out.append("  " + self.title)
        out.append("=" * 68)

        if self.stats:
            width = max(len(k) for k in self.stats)
            for k, v in self.stats.items():
                out.append("  %-*s  %s" % (width, k, v))
            out.append("-" * 68)

        shown = self.sorted_issues() if verbose else [
            i for i in self.sorted_issues() if i.severity != "INFO"
        ]

        if not shown:
            out.append("  没有发现问题。")
        else:
            for i in shown:
                out.append("  %-5s [%s] %-6s %s" % (i.severity, i.rule, i.where, i.message))
                if i.fix:
                    out.append("        → %s" % i.fix)

        n_e = len(self.errors)
        n_w = len(self.warnings)
        out.append("-" * 68)
        if n_e:
            out.append("  结果：FAIL  （ERROR %d / WARN %d）" % (n_e, n_w))
        elif n_w:
            out.append("  结果：PASS 但有告警（ERROR 0 / WARN %d）" % n_w)
        else:
            out.append("  结果：PASS")
        for note in self.notes:
            out.append("  · " + note)
        out.append("")
        return "\n".join(out)

    def as_dict(self) -> dict:
        return {
            "title": self.title,
            "stats": self.stats,
            "issues": [i.as_dict() for i in self.sorted_issues()],
            "notes": self.notes,
            "failed": bool(self.errors),
        }


# ---------------------------------------------------------------- 字符串与几何工具

def char_width_em(ch: str) -> float:
    cp = ord(ch)
    for lo, hi in CJK_RANGES:
        if lo <= cp <= hi:
            return 1.0
    if ch in "，。、；：！？（）【】《》""''":
        return 1.0
    if ch == " ":
        return 0.28
    if ch.isdigit():
        return 0.55
    if ch.isupper():
        return 0.62
    return 0.52


def text_width_em(s: str) -> float:
    return sum(char_width_em(c) for c in s)


def parse_srgb(el) -> str | None:
    """从节点里找 a:srgbClr，返回 RRGGBB"""
    if el is None:
        return None
    for node in el.iter():
        if node.tag == q("a:srgbClr"):
            return node.get("val")
    return None


def relative_luminance(hex_color: str) -> float:
    hex_color = hex_color.lstrip("#")
    if len(hex_color) != 6:
        return 0.0
    r, g, b = (int(hex_color[i:i + 2], 16) / 255.0 for i in (0, 2, 4))

    def lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def contrast_ratio(fg: str, bg: str) -> float:
    l1, l2 = relative_luminance(fg), relative_luminance(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def emu_to_px(v: float) -> float:
    return v / EMU_PER_PX


def sz_to_px(sz: float) -> float:
    return sz / 100.0 / PT_PER_PX


# ---------------------------------------------------------------- PPTX 读取层

class Deck:
    """只读的 PPTX 视图，全部基于 zip + ElementTree。"""

    def __init__(self, path: Path):
        self.path = Path(path)
        if not self.path.exists():
            raise FileNotFoundError(str(self.path))
        self.zf = zipfile.ZipFile(self.path)
        self.names = self.zf.namelist()
        # zip 里可能混用 / 与 \，统一成 /
        self.entries = {n.replace("\\", "/"): n for n in self.names}

        self._rels_cache: dict[str, dict[str, str]] = {}
        part = "ppt/presentation.xml"
        try:
            root = self.read_xml(part)
            rels = self.rels_for(part)
            self.slide_names = [rels[node.get(q("r:id"))] for node in root.iter(q("p:sldId"))]
        except Exception:
            self.zf.close()
            raise

    def close(self) -> None:
        try:
            self.zf.close()
        except Exception:
            pass

    def read(self, normalized_name: str) -> bytes:
        return self.zf.read(self.entries[normalized_name])

    def read_xml(self, normalized_name: str):
        from xml.etree import ElementTree as ET
        return ET.fromstring(self.read(normalized_name))

    # -- 关系

    def rels_for(self, part: str) -> dict[str, str]:
        """返回 {rId: target(相对 package 的规范化路径)}"""
        if part in self._rels_cache:
            return self._rels_cache[part]
        d, _, f = part.rpartition("/")
        rels_name = f"{d}/_rels/{f}.rels"
        out: dict[str, str] = {}
        if rels_name in self.entries:
            from xml.etree import ElementTree as ET
            try:
                root = ET.fromstring(self.read(rels_name))
            except Exception:
                root = None
            if root is not None:
                for rel in root:
                    rid = rel.get("Id")
                    target = rel.get("Target", "")
                    if rel.get("TargetMode") == "External":
                        out[rid] = "external:" + target
                        continue
                    if target.startswith("/"):
                        full = target.lstrip("/")
                    else:
                        base = d.split("/") if d else []
                        parts = target.split("/")
                        for p in parts:
                            if p == "..":
                                if base:
                                    base.pop()
                            elif p and p != ".":
                                base.append(p)
                        full = "/".join(base)
                    out[rid] = full
        self._rels_cache[part] = out
        return out

    # -- 画布

    @property
    def canvas_emu(self) -> tuple[int, int]:
        root = self.read_xml("ppt/presentation.xml")
        for el in root.iter(q("p:sldSz")):
            return int(el.get("cx")), int(el.get("cy"))
        return 12192000, 6858000

    @property
    def canvas_px(self) -> tuple[float, float]:
        cx, cy = self.canvas_emu
        return emu_to_px(cx), emu_to_px(cy)

    def media_entries(self) -> list[str]:
        return [n for n in self.entries if re.match(r"^ppt/(slides/)?media/", n)]

    def chart_entries(self) -> list[str]:
        return [n for n in self.entries if re.match(r"^ppt/(slides/)?charts/chart\d+\.xml$", n)]


# ---------------------------------------------------------------- 字体度量

class FontMetrics:
    """
    用真实字体文件量文字宽度，而不是按 em 猜。

    按 em 估算时，「P03–P04」这种混排会算出 63px，实际只有 58px——
    一个连字符就能把结果推出容差。这里直接调 Pillow 的 getlength()，
    拿到字体自己的 advance width。找不到字体文件时退回估算并在报告里标注。
    """

    def __init__(self) -> None:
        self._cache: dict[tuple[str, int], object] = {}
        self._glyphs: dict[tuple[str, str], bool] = {}
        self._files: dict[str, str] = {}
        self._build_index()

    def _build_index(self) -> None:
        try:
            import winreg
        except ImportError:
            return
        for root, sub in (
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        ):
            try:
                k = winreg.OpenKey(root, sub)
            except OSError:
                continue
            i = 0
            while True:
                try:
                    n, v, _t = winreg.EnumValue(k, i)
                    i += 1
                except OSError:
                    break
                base = re.split(r"\s*&\s*|\s+\(", n)[0].strip()
                if base and isinstance(v, str):
                    fname = v if os.path.isabs(v) else os.path.join(
                        os.environ.get("WINDIR", r"C:\Windows"), "Fonts", v)
                    if os.path.exists(fname):
                        self._files.setdefault(base.lower(), fname)

    @property
    def exact(self) -> bool:
        return bool(self._files)

    def resolve(self, face: str | None) -> str | None:
        if not face:
            return None
        key = face.strip().lower()
        if key in self._files:
            return self._files[key]
        alias = {"微软雅黑": "microsoft yahei", "思源黑体": "noto sans sc",
                 "宋体": "simsun", "黑体": "simhei", "等线": "dengxian"}
        alt = alias.get(key)
        if alt and alt in self._files:
            return self._files[alt]
        return None

    def _font(self, path: str, size_px: float):
        key = (path, int(round(size_px)))
        if key not in self._cache:
            try:
                from PIL import ImageFont
                self._cache[key] = ImageFont.truetype(path, int(round(size_px)))
            except Exception:
                self._cache[key] = False
        return self._cache[key]

    def _covers(self, path: str, text: str) -> bool:
        """
        这个字体文件真的能画出这些字符吗？

        PowerPoint 用 <a:ea> 里的中文字体渲染中文；如果某个字体缺字，
        Pillow 会悄悄回退到自带位图字体，量出来的宽度完全不对。
        所以量之前先用 getmask 确认字形存在——这是本工具唯一
        「量错不如不量」的地方，宁可退回估算也不给错数字。
        """
        for ch in text:
            if ch in " \t\r\n":
                continue
            key = (path, ch)
            hit = self._glyphs.get(key)
            if hit is None:
                hit = self._glyph_ok(path, ch)
                self._glyphs[key] = hit
            if not hit:
                return False
        return True

    @staticmethod
    def _glyph_ok(path: str, ch: str) -> bool:
        try:
            from PIL import Image, ImageDraw, ImageFont
            font = ImageFont.truetype(path, 32)
            img = Image.new("L", (72, 48), 0)
            ImageDraw.Draw(img).text((4, 4), ch, font=font, fill=255)
            box = img.getbbox()
        except Exception:
            return False
        if box is None:
            return False
        w = box[2] - box[0]
        h = box[3] - box[1]
        # 真实 CJK 字形在 32px 下至少 26px 宽；豆腐块只有十几像素
        return w >= 18 and h >= 18

    def width(self, text: str, size_px: float, face: str | None) -> float:
        if not text:
            return 0.0
        path = self.resolve(face)
        if path and self._covers(path, text):
            font = self._font(path, size_px)
            if font:
                try:
                    return float(font.getlength(text))
                except Exception:
                    pass
        return text_width_em(text) * size_px


_METRICS: FontMetrics | None = None


def get_metrics() -> FontMetrics:
    global _METRICS
    if _METRICS is None:
        _METRICS = FontMetrics()
    return _METRICS


# ---------------------------------------------------------------- 形状模型

@dataclass
class Run:
    text: str
    size_px: float | None
    color: str | None
    face: str | None
    bold: bool


@dataclass
class Para:
    runs: list[Run] = field(default_factory=list)
    line_spacing: float = 1.2

    @property
    def text(self) -> str:
        return "".join(r.text for r in self.runs)

    @property
    def size_px(self) -> float:
        sizes = [r.size_px for r in self.runs if r.size_px]
        return max(sizes) if sizes else 0.0


@dataclass
class Shape:
    idx: int                     # 文档顺序 = z 序，越大越靠上
    kind: str                    # sp / pic / graphicFrame / grpSp
    left: float
    top: float
    width: float
    height: float
    fill: str | None = None
    paras: list[Para] = field(default_factory=list)
    wrap: bool = True
    autofit: str | None = None
    inset_l: float = emu_to_px(DEFAULT_INSET_EMU)
    inset_r: float = emu_to_px(DEFAULT_INSET_EMU)
    inset_t: float = emu_to_px(DEFAULT_INSET_EMU)
    inset_b: float = emu_to_px(DEFAULT_INSET_EMU)
    name: str = ""
    geom: str | None = None       # prstGeom 的 prst 值，或 custGeom

    @property
    def has_text(self) -> bool:
        return any(p.text.strip() for p in self.paras)

    @property
    def text(self) -> str:
        return " ".join(p.text for p in self.paras).strip()

    @property
    def max_size(self) -> float:
        sizes = [p.size_px for p in self.paras if p.size_px]
        return max(sizes) if sizes else 0.0

    @property
    def area(self) -> float:
        return max(0.0, self.width) * max(0.0, self.height)

    def contains_point(self, x: float, y: float) -> bool:
        return (self.left <= x <= self.left + self.width
                and self.top <= y <= self.top + self.height)

    @property
    def center(self) -> tuple[float, float]:
        return self.left + self.width / 2, self.top + self.height / 2


def parse_para(p) -> Para:
    para = Para()
    pPr = p.find(q("a:pPr"))
    if pPr is not None:
        lnSpc = pPr.find(q("a:lnSpc"))
        if lnSpc is not None:
            pct = lnSpc.find(q("a:spcPct"))
            if pct is not None:
                try:
                    para.line_spacing = int(pct.get("val")) / 100000.0 * 1.2
                except (TypeError, ValueError):
                    pass
    for r in p:
        if r.tag == q("a:r"):
            t = r.find(q("a:t"))
            if t is None or t.text is None:
                continue
            rPr = r.find(q("a:rPr"))
            size = None
            color = None
            face = None
            bold = False
            if rPr is not None:
                if rPr.get("sz"):
                    try:
                        size = sz_to_px(int(rPr.get("sz")))
                    except ValueError:
                        size = None
                bold = rPr.get("b") in ("1", "true")
                color = parse_srgb(rPr.find(q("a:solidFill")))
                for tag in ("a:latin", "a:ea", "a:cs"):
                    el = rPr.find(q(tag))
                    if el is not None and el.get("typeface"):
                        face = el.get("typeface")
                        break
            para.runs.append(Run(t.text, size, color, face, bold))
        elif r.tag == q("a:br"):
            para.runs.append(Run(" ", None, None, None, False))
    return para


def build_shapes(root) -> list[Shape]:
    """按文档顺序抽取形状；顺序即 z 序。"""
    shapes: list[Shape] = []
    idx = 0

    def rect_of(sp):
        xfrm = None
        spPr = sp.find(q("p:spPr"))
        if spPr is not None:
            xfrm = spPr.find(q("a:xfrm"))
        if xfrm is None:
            # 图片 / 图表用 p:spPr 或 p:xfrm
            for path in ("p:spPr", "p:grpSpPr"):
                node = sp.find(q(path))
                if node is not None:
                    xfrm = node.find(q("a:xfrm"))
                    if xfrm is not None:
                        break
        if xfrm is None:
            return None
        off = xfrm.find(q("a:off"))
        ext = xfrm.find(q("a:ext"))
        if off is None or ext is None:
            return None
        return (emu_to_px(int(off.get("x", 0))), emu_to_px(int(off.get("y", 0))),
                emu_to_px(int(ext.get("cx", 0))), emu_to_px(int(ext.get("cy", 0))))

    for node in root.iter():
        if node.tag not in (q("p:sp"), q("p:pic"), q("p:graphicFrame"), q("p:grpSp")):
            continue
        idx += 1
        r = rect_of(node)
        if r is None:
            continue
        kind = node.tag.split("}")[-1]
        shp = Shape(idx=idx, kind=kind, left=r[0], top=r[1], width=r[2], height=r[3])

        spPr = node.find(q("p:spPr"))
        if spPr is not None:
            fill = spPr.find(q("a:solidFill"))
            if fill is not None:
                shp.fill = parse_srgb(fill)
            # 几何类型：判断一个形状是否真的「铺满」这块区域时要用。
            # custGeom（任意多边形）的 bbox 常常和它实际画的细条毫无关系：
            # 卡片左侧 5px 的装饰竖条，bbox 会和整张卡片一样大。
            prst = spPr.find(q("a:prstGeom"))
            if prst is not None:
                shp.geom = prst.get("prst") or "rect"
            elif spPr.find(q("a:custGeom")) is not None:
                shp.geom = "custGeom"
            else:
                shp.geom = None

        nv = node.find(q("p:nvSpPr") + "/" + q("p:cNvPr"))
        if nv is None:
            nv = node.find(q("p:nvPicPr") + "/" + q("p:cNvPr"))
        if nv is not None:
            shp.name = nv.get("name", "")

        txBody = node.find(q("p:txBody"))
        if txBody is not None:
            bodyPr = txBody.find(q("a:bodyPr"))
            if bodyPr is not None:
                if bodyPr.get("wrap") == "none":
                    shp.wrap = False
                for attr, slot in (("lIns", "inset_l"), ("rIns", "inset_r"),
                                   ("tIns", "inset_t"), ("bIns", "inset_b")):
                    if bodyPr.get(attr) is not None:
                        try:
                            setattr(shp, slot, emu_to_px(int(bodyPr.get(attr))))
                        except ValueError:
                            pass
                for child in bodyPr:
                    local = child.tag.split("}")[-1]
                    if local in ("normAutofit", "spAutoFit", "noAutofit"):
                        shp.autofit = local
                        break
            shp.paras = [parse_para(p) for p in txBody.findall(q("a:p"))]

        shapes.append(shp)
    return shapes


def slide_background(root) -> str:
    bg = root.find(q("p:cSld") + "/" + q("p:bg"))
    if bg is not None:
        c = parse_srgb(bg)
        if c:
            return c
    return "FFFFFF"


def resolve_background(shapes: list[Shape], target: Shape, slide_bg: str) -> tuple[str, str]:
    """
    按 z 序找文字所在位置的真实底色。

    只看形状自己的填充是错的：标题白字所在的 Box 没有填充，
    它坐在上方那条深蓝色带上——底色要取「在它下面、覆盖它中心点、
    且最靠上的那个有填充的形状」。

    但还有第二层陷阱：卡片左侧的装饰竖条（custGeom 任意多边形）
    它的包围盒和整张卡片一模一样，按包围盒判断就会把底色认成
    深蓝主色，然后报出「深蓝文字压在深蓝底上」这种荒谬结论。
    所以这里还要求形状的**实际几何**覆盖中心点：
    custGeom 一律跳过（无法仅凭 bbox 判断它画了多大），
    圆角矩形 / 椭圆按内切判据放宽。
    """
    cx, cy = target.center
    for s in reversed(shapes):
        if s.idx >= target.idx:
            continue
        if not s.fill:
            continue
        if s.geom == "custGeom":
            continue
        if s.contains_point(cx, cy):
            return s.fill, (s.name or f"形状#{s.idx}")
    return slide_bg, "页面底色"


def looks_like_page_title(shape: Shape, canvas_h: float) -> bool:
    return shape.has_text and shape.max_size >= FLOOR_PAGE_TITLE_PX - 0.5


def is_cover_like(shapes: list[Shape], canvas_w: float, canvas_h: float) -> bool:
    """
    封面 / 目录 / 封底没有顶条。

    判据：存在一个几乎通栏、位于顶部、高度 60–90px 的有填充形状。
    """
    for s in shapes:
        if not s.fill:
            continue
        if s.top <= 12 and 55 <= s.height <= 95 and s.width >= canvas_w * 0.9:
            return False
    return True


# ---------------------------------------------------------------- 源码（.slide）解析

TAG_RE = re.compile(r"<[^>]*>")


class SlideNode:
    __slots__ = ("name", "attrs", "children", "line", "text", "self_closing", "parent")

    def __init__(self, name: str, attrs: dict[str, str], line: int, self_closing: bool):
        self.name = name
        self.attrs = attrs
        self.children: list["SlideNode"] = []
        self.line = line
        self.text = ""
        self.self_closing = self_closing
        self.parent: "SlideNode | None" = None

    def __repr__(self) -> str:
        return f"<{self.name} @{self.line}>"


def _scan_attrs(text: str, i: int) -> tuple[dict[str, str], int]:
    """
    从 i 开始扫属性，直到匹配的 '>'。
    返回 (attrs, 结束位置)。属性值可含引号字符串与 {表达式}。
    """
    attrs: dict[str, str] = {}
    n = len(text)
    while i < n:
        while i < n and text[i] in " \t\r\n":
            i += 1
        if i >= n:
            break
        if text[i] == ">":
            return attrs, i
        if text[i] == "/" and i + 1 < n and text[i + 1] == ">":
            return attrs, i

        k_start = i
        while i < n and (text[i].isalnum() or text[i] in "_-:$."):
            i += 1
        if i == k_start:
            i += 1
            continue
        key = text[k_start:i]

        while i < n and text[i] in " \t\r\n":
            i += 1
        if i >= n or text[i] != "=":
            attrs[key] = ""
            continue
        i += 1
        while i < n and text[i] in " \t\r\n":
            i += 1
        if i >= n:
            break

        ch = text[i]
        if ch in "'\"":
            qc = ch
            i += 1
            start = i
            while i < n and text[i] != qc:
                if text[i] == "\\":
                    i += 1
                i += 1
            attrs[key] = text[start:i]
            i += 1
        elif ch == "{":
            start = i
            depth = 0
            while i < n:
                c = text[i]
                if c in "'\"":
                    qc = c
                    i += 1
                    while i < n and text[i] != qc:
                        if text[i] == "\\":
                            i += 1
                        i += 1
                elif c == "{":
                    depth += 1
                elif c == "}":
                    depth -= 1
                    if depth == 0:
                        i += 1
                        break
                i += 1
            attrs[key] = text[start:i]
        else:
            start = i
            while i < n and text[i] not in " \t\r\n>":
                i += 1
            attrs[key] = text[start:i]
    return attrs, i


def parse_style(raw: str) -> dict[str, str]:
    """把 {{ left: 60, position: 'absolute' }} 解析成 dict。"""
    out: dict[str, str] = {}
    if not raw:
        return out
    body = raw.strip()
    if body.startswith("{{"):
        body = body[2:]
    if body.endswith("}}"):
        body = body[:-2]
    body = body.strip()
    if body.startswith("{") and body.endswith("}"):
        body = body[1:-1]

    i, n = 0, len(body)
    depth = 0
    cur: list[str] = []

    def flush(chunk: str) -> None:
        t = chunk.strip()
        if not t:
            return
        d = 0
        qc = ""
        colon = -1
        for k, c in enumerate(t):
            if qc:
                if c == qc and t[k - 1] != "\\":
                    qc = ""
            elif c in "'\"":
                qc = c
            elif c in "{[(":
                d += 1
            elif c in "}])":
                d -= 1
            elif c == ":" and d == 0:
                colon = k
                break
        if colon > 0:
            key = t[:colon].strip().strip("'\"")
            val = t[colon + 1:].strip()
            # 去掉包裹字符串值的引号：'absolute' -> absolute
            if len(val) >= 2 and val[0] == val[-1] and val[0] in "'\"":
                val = val[1:-1]
            if key:
                out[key] = val

    while i < n:
        c = body[i]
        if c in "'\"":
            qc = c
            cur.append(c)
            i += 1
            while i < n:
                cur.append(body[i])
                if body[i] == qc and body[i - 1] != "\\":
                    i += 1
                    break
                i += 1
            continue
        if c in "{[(":
            depth += 1
        elif c in "}])":
            depth -= 1
        if c == "," and depth == 0:
            flush("".join(cur))
            cur = []
        else:
            cur.append(c)
        i += 1
    flush("".join(cur))
    return out


def parse_slide_source(text: str) -> tuple[list[SlideNode], list[Issue]]:
    """把 .slide 源码解析成节点树；同时返回结构性问题（标签不配对等）。"""
    roots: list[SlideNode] = []
    stack: list[SlideNode] = []
    issues: list[Issue] = []
    i, n = 0, len(text)
    line = 1

    while i < n:
        if text[i] != "<":
            # 标签之间的文字：要收进父节点，否则 S106 占位检查永远读到空串
            nxt = text.find("<", i)
            if nxt < 0:
                nxt = n
            chunk = text[i:nxt]
            if stack is not None and stack and chunk.strip():
                stack[-1].text += chunk
            line += chunk.count("\n")
            i = nxt
            continue

        if text.startswith("<!--", i):
            end = text.find("-->", i)
            if end < 0:
                issues.append(Issue("ERROR", "S101", "-", "注释未闭合", "补上 -->"))
                break
            line += text.count("\n", i, end)
            i = end + 3
            continue

        # 闭合标签
        if i + 1 < n and text[i + 1] == "/":
            end = text.find(">", i)
            if end < 0:
                issues.append(Issue("ERROR", "S101", f"行 {line}", "闭合标签未结束", "补上 >"))
                break
            name = text[i + 2:end].strip()
            if not stack:
                issues.append(Issue("ERROR", "S101", f"行 {line}",
                                    f"多余的闭合标签 </{name}>（没有对应的开始标签）",
                                    "删除该标签或补上开始标签"))
            else:
                if stack[-1].name != name:
                    issues.append(Issue("ERROR", "S101", f"行 {line}",
                                        f"标签交叉：期望 </{stack[-1].name}>，实际 </{name}>",
                                        "检查这一段的嵌套顺序"))
                    for k in range(len(stack) - 1, -1, -1):
                        if stack[k].name == name:
                            # 弹出被跳过的节点，尾随文字归到最近的有效父节点
                            del stack[k:]
                            break
                else:
                    stack.pop()
            line += text.count("\n", i, end)
            i = end + 1
            continue

        # 开始标签
        start_line = line
        j = i + 1
        braces = 0
        qc = ""
        while j < n:
            c = text[j]
            if qc:
                if c == qc and text[j - 1] != "\\":
                    qc = ""
            elif c in "'\"":
                qc = c
            elif c == "{":
                braces += 1
            elif c == "}":
                braces -= 1
            elif c == ">" and braces <= 0:
                break
            j += 1
        if j >= n:
            issues.append(Issue("ERROR", "S101", f"行 {start_line}",
                                "标签未闭合到文件结尾", "检查这个标签的属性引号与花括号是否配对"))
            break

        head = text[i + 1:j]
        self_closing = head.rstrip().endswith("/")
        if self_closing:
            head = head.rstrip()[:-1]

        m = re.match(r"\s*([A-Za-z][\w.\-]*)", head)
        if not m:
            i = j + 1
            continue
        name = m.group(1)
        attrs, _ = _scan_attrs(text, i + 1 + m.end())

        node = SlideNode(name, attrs, start_line, self_closing)
        if stack:
            node.parent = stack[-1]
            stack[-1].children.append(node)
        else:
            roots.append(node)
        if not self_closing:
            stack.append(node)
        line += text.count("\n", i, j)
        i = j + 1

    for node in stack:
        issues.append(Issue("ERROR", "S101", f"行 {node.line}",
                            f"<{node.name}> 没有闭合",
                            "补上对应的闭合标签"))
    return roots, issues


def walk(nodes: Iterable[SlideNode]) -> Iterable[SlideNode]:
    for n in nodes:
        yield n
        yield from walk(n.children)


# ---------------------------------------------------------------- check：源码检查

def cmd_check(args: argparse.Namespace) -> int:
    src = Path(args.source)
    if not src.exists():
        print(f"路径不存在：{src}", file=sys.stderr)
        return 2

    files = sorted(p for p in (src.iterdir() if src.is_dir() else [src])
                   if p.suffix == ".slide")
    if not files:
        print(f"没有找到 .slide 文件：{src}", file=sys.stderr)
        return 2

    palette: set[str] = set()
    if args.palette:
        try:
            spec = json.loads(Path(args.palette).read_text(encoding="utf-8"))
            for v in spec.values():
                if isinstance(v, str) and re.fullmatch(r"#?[0-9A-Fa-f]{6}", v):
                    palette.add(v.lstrip("#").upper())
        except Exception as exc:
            print(f"调色板读取失败：{exc}", file=sys.stderr)
            return 2

    report = Report(f"源码检查 · {src}")
    page_numbers: list[tuple[str, int, int]] = []
    denominators: dict[int, list[str]] = {}
    no_page_required: set[str] = set()

    for f in files:
        text = f.read_text(encoding="utf-8", errors="replace")
        roots, struct_issues = parse_slide_source(text)
        tag = f.stem
        for iss in struct_issues:
            iss.where = f"{tag} {iss.where}"
            report.issues.append(iss)

        nodes = list(walk(roots))
        if not nodes:
            continue

        # -- 画布尺寸：从 <Slide style={{ width, height }}>
        slide_node = next((n for n in nodes if n.name == "Slide"), None)
        canvas_w, canvas_h = 1280.0, 720.0
        if slide_node:
            st = parse_style(slide_node.attrs.get("style", ""))
            canvas_w = float(re.sub(r"[^\d.]", "", st.get("width", "1280")) or 1280)
            canvas_h = float(re.sub(r"[^\d.]", "", st.get("height", "720")) or 720)

        if not _has_top_band(nodes, canvas_w):
            no_page_required.add(tag)

        # -- 字号下限
        # 分三层，与 audit 的口径保持一致，避免"源码检查比成品审计更吵"。
        for node in nodes:
            st = parse_style(node.attrs.get("style", ""))
            fs = st.get("fontSize")
            if not fs:
                continue
            try:
                px = float(re.sub(r"[^\d.]", "", fs))
            except ValueError:
                continue
            if px >= FLOOR_BODY_PX - 0.01:
                continue
            txt = _node_text(node)[:24]
            if px < 13 - 0.01:
                report.warn("S102", f"{tag} 行{node.line}",
                            f"字号 {px:g}px 低于注释下限 13px：「{txt}」",
                            "投影到后排完全看不清；改到 13px 以上")
            elif (px >= 15 and len(txt) >= 20 and _in_filled_box(node)
                  and not _is_top_zone(node) and not _is_bottom_zone(node, canvas_h)):
                # 卡片里的一整段小字才是正文缺陷；
                # 顶栏章节标识、页脚、短数字标签、卡内 14px 注释都不算。
                report.warn("S102", f"{tag} 行{node.line}",
                            f"卡片正文 {px:g}px 低于 {FLOOR_BODY_PX:g}px 下限：「{txt}」",
                            "卡片里是正文，不是注释；改到 20px 或删字")
            else:
                report.info("S102", f"{tag} 行{node.line}",
                            f"注释层文字 {px:g}px：「{txt}」",
                            "副标题/图注/参考文献可接受；若是正文需改到 20px")

        # -- 元素出界（只检查承载内容的节点；装饰色块出血是设计）
        for node in nodes:
            if not _carries_content(node):
                continue
            st = parse_style(node.attrs.get("style", ""))
            if st.get("position") != "absolute":
                continue
            for key, limit in (("left", canvas_w), ("top", canvas_h)):
                v = st.get(key)
                if not v:
                    continue
                try:
                    num = float(re.sub(r"[^\d.\-]", "", v))
                except ValueError:
                    continue
                if num < -1 or num > limit + 1:
                    report.error("S103", f"{tag} 行{node.line}",
                                 f"<{node.name}> 的 {key}={num:g} 超出画布 0–{limit:g}",
                                 "改坐标；出界元素在导出图上会被裁掉")
            w = st.get("width")
            left = st.get("left")
            if w and left:
                try:
                    ww = float(re.sub(r"[^\d.]", "", w))
                    ll = float(re.sub(r"[^\d.\-]", "", left))
                    if not st.get("width", "").endswith("%") and ll + ww > canvas_w + 1:
                        report.error("S103", f"{tag} 行{node.line}",
                                     f"<{node.name}> 右边越界：left {ll:g} + width {ww:g} "
                                     f"= {ll + ww:g} > {canvas_w:g}",
                                     f"把 left 或 width 改到合计 ≤ {canvas_w:g}")
                except ValueError:
                    pass

        # -- 图表分组：折线图必须显式 clustered
        for node in nodes:
            if node.name != "Chart":
                continue
            ctype = node.attrs.get("chartType", "")
            grouping = node.attrs.get("grouping", "")
            if ctype in ("lineChart", "barChart", "columnChart") and not grouping:
                report.error("S104", f"{tag} 行{node.line}",
                             f"{ctype} 没有指定 grouping，默认可能被当成堆叠 → 数值翻倍",
                             "显式写 grouping='clustered'")

        # -- 数学公式：只有「双反斜杠 + 字母」才是转义错误
        #    `\\` 后跟空格/&/行尾 是 LaTeX 的换行符（cases 环境常用），合法。
        for node in nodes:
            if node.name != "Math":
                continue
            latex = node.attrs.get("latex", "")
            bad = re.search(r"\\\\[A-Za-z]", latex)
            if bad:
                report.error("S105", f"{tag} 行{node.line}",
                             f"latex 里出现「\\\\{bad.group(0)[2:]}」："
                             "会渲染成字面量而不是公式",
                             "改成单反斜杠，例如 \\frac；只有换行才用 \\\\")

        # -- 占位文字
        for node in nodes:
            if node.name not in ("Text",):
                continue
            t = _node_text(node)
            if t and PLACEHOLDER_PAT.search(t):
                report.error("S106", f"{tag} 行{node.line}",
                             f"残留占位文字：「{t[:30]}」",
                             "交付前必须替换；不确定的内容去问，不要编")

        # -- 页码
        for node in nodes:
            if node.name != "Text":
                continue
            t = _node_text(node)
            if not t:
                continue
            m = PAGE_NUM_PAT.search(t)
            if not m:
                continue
            st = parse_style(node.attrs.get("style", ""))
            top_v = 0.0
            parent_top = st.get("top")
            if parent_top:
                try:
                    top_v = float(re.sub(r"[^\d.\-]", "", parent_top))
                except ValueError:
                    top_v = 0.0
            # 页脚区域（占位符在父容器里定位，所以这里只要有 "n / N" 就收）
            num, den = int(m.group(1)), int(m.group(2))
            page_numbers.append((tag, num, den))
            denominators.setdefault(den, []).append(tag)

        # -- 调色板
        if palette:
            for node in nodes:
                raw = json.dumps(node.attrs, ensure_ascii=False)
                for c in re.findall(r"#([0-9A-Fa-f]{6})\b", raw):
                    if c.upper() not in palette:
                        report.info("S109", f"{tag} 行{node.line}",
                                    f"出现调色板外的颜色 #{c.upper()}",
                                    "若是有意为之请加进调色板；否则统一到槽位色")

    # -- 页码一致性
    if page_numbers:
        den_set = set(d for _, _, d in page_numbers)
        if len(den_set) > 1:
            report.error("S107", "全篇",
                         f"页码分母不一致：{sorted(den_set)}",
                         "加页后全局替换分母，不要逐页手改")
        expected_total = max(den_set)
        for tag, num, den in page_numbers:
            try:
                idx = int(tag.lstrip("0") or "0") if tag.isdigit() else None
            except ValueError:
                idx = None
            if idx is not None and num != idx:
                report.warn("S107", tag,
                            f"文件名是第 {idx} 页，但页脚写 {num}",
                            "复制页面后忘记改页码")

        # 每页应当有且只有一个页码；封面/目录/封底没有通栏顶条，不要求页码
        counts: dict[str, int] = {}
        for tag, _, _ in page_numbers:
            counts[tag] = counts.get(tag, 0) + 1
        for f in files:
            c = counts.get(f.stem, 0)
            nodes_f = list(walk(parse_slide_source(
                f.read_text(encoding="utf-8", errors="replace"))[0]))
            if c == 0 and f.stem not in no_page_required:
                report.warn("S108", f.stem, "没有找到页码", "每页都要有 NN / 总数")
            elif c > 1:
                report.warn("S108", f.stem, f"找到 {c} 处形如 NN / NN 的文本", "确认只有页脚一处")

        report.stats["页码分母"] = sorted(den_set)

    report.stats["文件数"] = len(files)
    report.stats["节点总数"] = sum(1 for f in files
                                   for _ in walk(parse_slide_source(
                                       f.read_text(encoding="utf-8", errors="replace"))[0]))
    if palette:
        report.stats["调色板槽位"] = len(palette)

    return _emit(report, args)


def _node_text(node: SlideNode) -> str:
    """节点自身文字 + 子孙文字，去掉多余空白，并把 HTML 实体还原。"""
    import html as _html
    parts: list[str] = []
    if node.text.strip():
        parts.append(_html.unescape(node.text.strip()))
    for child in node.children:
        t = _node_text(child)
        if t:
            parts.append(t)
    return " ".join(parts)


def _in_filled_box(node: SlideNode) -> bool:
    """
    这个节点是否在「有背景色的容器」里？

    源文件里卡片就是带 background 的 <Box>。卡片里的文字属于正文，
    字号下限 20px；卡片外的文字多为副标题/图注，13px 起即可。

    注意排除两种假卡片：根节点 <Slide>（它自己的 background 是页面底色），
    以及白色/透明底色的容器——那只是分组，不是视觉上的卡片。
    """
    cur = node.parent
    while cur is not None and cur.parent is not None:   # 跳过 Slide
        st = parse_style(cur.attrs.get("style", ""))
        bg = (st.get("background") or st.get("backgroundColor") or "").strip().lower()
        if bg and bg not in ("none", "transparent", "#fff", "#ffffff", "white"):
            return True
        cur = cur.parent
    return False


def _has_top_band(nodes: list[SlideNode], canvas_w: float) -> bool:
    """有没有「通栏顶条」。没有就是封面/目录/封底，不要求页码。"""
    for n in nodes:
        st = parse_style(n.attrs.get("style", ""))
        bg = (st.get("background") or "").strip()
        if not bg:
            continue
        try:
            top = float(re.sub(r"[^\d.\-]", "", st.get("top", "")) or 0)
            h = float(re.sub(r"[^\d.]", "", st.get("height", "")) or 0)
            w = float(re.sub(r"[^\d.]", "", st.get("width", "")) or 0)
        except ValueError:
            continue
        if top <= 2 and 55 <= h <= 95 and w >= canvas_w * 0.9:
            return True
    return False


def _carries_content(node: SlideNode) -> bool:
    """承载内容（文字 / 图 / 表 / 视频 / 公式）的节点；纯装饰色块不算。"""
    if node.name in ("Text", "Image", "Chart", "Table", "Video", "Math", "Icon"):
        return True
    return bool(_node_text(node))


def _is_bottom_zone(node: SlideNode, canvas_h: float) -> bool:
    """沿父链找绝对定位的 top，判断是否落在页脚带。"""
    cur: SlideNode | None = node
    while cur is not None:
        st = parse_style(cur.attrs.get("style", ""))
        top = st.get("top")
        if top:
            try:
                if float(re.sub(r"[^\d.\-]", "", top)) >= canvas_h - 60:
                    return True
            except ValueError:
                pass
        cur = cur.parent
    return False


def _is_top_zone(node: SlideNode) -> bool:
    """是否在顶栏带（页标题 / 章节标识）。"""
    cur: SlideNode | None = node
    while cur is not None:
        st = parse_style(cur.attrs.get("style", ""))
        top = st.get("top")
        if top:
            try:
                if float(re.sub(r"[^\d.\-]", "", top)) < 80:
                    return True
            except ValueError:
                pass
        cur = cur.parent
    return False


# ---------------------------------------------------------------- audit：成品审计

def _measure_text_width(paras: list[Para], default_size: float = 18.0) -> float:
    """按 run 的实际字体与字号量出单行宽度（px）。"""
    m = get_metrics()
    total = 0.0
    for para in paras:
        for run in para.runs:
            size = run.size_px or default_size
            total += m.width(run.text, size, run.face)
    return total


def _estimate_height(shape: Shape, avail_w: float) -> tuple[float, int]:
    """
    按可用宽度估算所需高度，返回 (高度, 总行数)。

    wrap=none 的形状不折行；但它也不裁切——PowerPoint 会让文字溢出显示。
    所以这类形状只在「它是有填充的容器」时才算缺陷，否则溢出不可见。
    """
    m = get_metrics()
    total = 0.0
    total_rows = 0
    for para in shape.paras:
        if not para.text.strip():
            total += (para.size_px or 18.0) * para.line_spacing
            total_rows += 1
            continue
        line_w = 0.0
        max_size = 0.0
        for run in para.runs:
            size = run.size_px or 18.0
            max_size = max(max_size, size)
            line_w += m.width(run.text, size, run.face)
        if not shape.wrap:
            rows = 1
        else:
            rows = max(1, math.ceil(line_w / avail_w))
        total += rows * (max_size or 18.0) * para.line_spacing
        total_rows += rows
    return total + shape.inset_t + shape.inset_b, total_rows


def cmd_audit(args: argparse.Namespace) -> int:
    path = Path(args.pptx)
    if not path.exists():
        print(f"文件不存在：{path}", file=sys.stderr)
        return 2

    try:
        deck = Deck(path)
    except Exception as exc:
        print(f"无法打开 PPTX：{exc}", file=sys.stderr)
        return 2

    report = Report(f"成品审计 · {path.name}")
    slides = deck.slide_names
    media = deck.media_entries()
    charts = deck.chart_entries()

    videos = [m for m in media if re.search(r"\.(mp4|wmv|avi|mov|m4v)$", m, re.I)]
    audios = [m for m in media if re.search(r"\.(mp3|wav|m4a)$", m, re.I)]
    pics = [m for m in media if re.search(r"\.(png|jpe?g|svg|gif|bmp|emf|wmf)$", m, re.I)]

    canvas_w, canvas_h = deck.canvas_px
    metrics = get_metrics()

    report.stats["幻灯片"] = len(slides)
    report.stats["画布"] = f"{canvas_w:.0f} × {canvas_h:.0f} px"
    report.stats["视频 / 音频"] = f"{len(videos)} / {len(audios)}"
    report.stats["图片 / 图表"] = f"{len(pics)} / {len(charts)}"
    report.stats["文字测量"] = "真实字体度量" if metrics.exact else "字符宽度估算（未找到字体文件）"
    if not metrics.exact:
        report.notes.append("未找到字体文件，宽度按系数估算；阈值已放宽以减少误报")

    if args.expect_slides and len(slides) != args.expect_slides:
        report.error("E101", "全篇", f"页数 {len(slides)} ≠ 预期 {args.expect_slides}",
                     "确认是否漏推了页面")

    if args.expect_video and len(videos) != args.expect_video:
        report.error("E110", "全篇",
                     f"视频 {len(videos)} ≠ 预期 {args.expect_video}"
                     "（媒体部件可能被后续写入覆盖）",
                     "重新嵌入视频，然后不要再对该页做写入")

    if abs(canvas_w / canvas_h - 16 / 9) > 0.01:
        report.warn("E102", "全篇", f"画布比例 {canvas_w / canvas_h:.3f} 不是 16:9",
                    "确认是有意为之；其他比例在多数投影仪上会留黑边")

    if args.naming and not re.search(args.naming, path.name):
        report.error("E107", "文件名", f"「{path.name}」不符合命名规则 {args.naming}",
                     "缺字段就问，不要编")

    installed = {n.lower() for n in metrics._files}
    used_faces: dict[str, list[str]] = {}
    palette_used: dict[str, int] = {}
    anim_slides: list[str] = []
    video_slides: list[str] = []
    clicks_total = 0
    max_clicks = ("-", 0)
    page_texts: dict[str, list[tuple[int, int]]] = {}
    title_map: dict[str, list[str]] = {}
    text_all: dict[str, str] = {}
    overflow_hits = 0
    body_sizes: list[tuple[str, float]] = []
    content_slides: list[str] = []
    contrast_hits: dict[tuple[str, str, str], dict] = {}
    captions: list[tuple[str, int, str]] = []
    table_count = 0

    for idx, sname in enumerate(slides, start=1):
        tag = f"P{idx:02d}"
        try:
            root = deck.read_xml(sname)
            raw = deck.read(sname).decode("utf-8", "replace")
        except Exception as exc:
            report.error("E109", tag, f"XML 解析失败：{exc}", "该页可能已损坏")
            continue

        shapes = build_shapes(root)
        slide_bg = slide_background(root)
        table_count += sum(1 for _ in root.iter(q("a:tbl")))
        cover_like = is_cover_like(shapes, canvas_w, canvas_h)
        if not cover_like:
            content_slides.append(tag)

        # ---- 动画：按「点击次数」衡量节奏，效果数只作统计
        if "<p:timing>" in raw:
            anim_slides.append(tag)
            effects = len(re.findall(r'presetID="\d+"', raw))
            clicks = len(re.findall(r'nodeType="clickEffect"', raw))
            clicks_total += clicks
            if clicks > max_clicks[1]:
                max_clicks = (tag, clicks)
            if clicks > args.max_clicks:
                report.warn("W205", tag,
                            f"这一页要按 {clicks} 次空格才播完",
                            "把次要元素改成「与上一动画同时」，或减少入场元素")

        # ---- 视频引用
        has_video = "<p:video" in raw
        has_media_rel = bool(re.search(r"videoFile|\.mp4|\.wmv|\.avi", raw))
        if has_video or has_media_rel:
            video_slides.append(tag)
            if not (has_video and has_media_rel):
                report.error("E110", tag,
                             "视频引用不完整：有 <p:video> 但缺少媒体关系，或反之",
                             "重新嵌入视频")

        # ---- 逐个形状
        for shp in shapes:
            # 出界：只看承载内容的形状。装饰性色块故意出血是设计，不是缺陷。
            if shp.has_text or shp.kind in ("pic", "graphicFrame"):
                over_x = max(0.0, -(shp.left)) + max(0.0, shp.left + shp.width - canvas_w)
                over_y = max(0.0, -(shp.top)) + max(0.0, shp.top + shp.height - canvas_h)
                if over_x > args.overflow_tolerance or over_y > args.overflow_tolerance:
                    where = f"{shp.text[:16]}" if shp.has_text else shp.name or "图形"
                    report.warn("E105", tag,
                                f"「{where}」超出画布（左 {shp.left:.0f} 上 {shp.top:.0f} "
                                f"右 {shp.left + shp.width:.0f} 下 {shp.top + shp.height:.0f}）",
                                "导出图上会被裁掉；检查坐标与尺寸")

            if not shp.has_text:
                continue

            txt = shp.text
            text_all[tag] = (text_all.get(tag, "") + " " + txt).strip()

            # 图注 / 表注：中文规范是「图下、表上」，编号连续
            mcap = re.match(r"^(图|表)\s*(\d{1,2})(?![\d\-–—.])", txt.strip())
            if mcap:
                captions.append((mcap.group(1), int(mcap.group(2)), tag))

            # 占位文字
            if PLACEHOLDER_PAT.search(txt):
                report.error("E106", tag, f"残留占位文字：「{txt[:28]}」",
                             "交付前必须替换；不确定就去问，不要编")

            # 字号与字体
            in_footer = shp.top >= canvas_h - 60        # 页脚条带 660–720
            in_topband = shp.top < 80                   # 顶栏 / 页标题带
            sizes: list[float] = []
            for para in shp.paras:
                for run in para.runs:
                    if not run.text.strip() or not run.size_px:
                        continue
                    sizes.append(run.size_px)
                    if run.face:
                        used_faces.setdefault(run.face, []).append(tag)

            if sizes and not in_footer and not in_topband:
                body_sizes.extend((tag, s) for s in sizes)
                smallest = min(sizes)
                # 字号判定分三层，都对应可解释的界线：
                #   < 13px            → 低于注释硬下限，投影一定糊，必须改
                #   13–19px + 有填充卡片 → 卡片里的正文，属于正文低于 20px，必须改
                #   13–19px + 无填充     → 双语副标题 / 图注 / 参考文献，属注释层级
                if smallest < 13 - 0.01:
                    report.warn("W201", tag,
                                f"字号 {smallest:g}px 低于注释下限 13px：「{txt[:18]}」",
                                "投影到后排完全看不清；改到 13px 以上")
                elif smallest < FLOOR_BODY_PX - 0.01:
                    if shp.fill:
                        report.warn("W201", tag,
                                    f"卡片正文 {smallest:g}px 低于 {FLOOR_BODY_PX:.0f}px 下限"
                                    f"：「{txt[:18]}」",
                                    "卡片里是正文，不是注释；改到 20px 或删字")
                    else:
                        report.info("W201", tag,
                                    f"注释层文字 {smallest:g}px：「{txt[:18]}」",
                                    "作为副标题/图注/参考文献可接受；若是正文需改到 20px")

            # 页码（封面类页面不要求）
            m = PAGE_NUM_PAT.search(txt)
            if m and not cover_like:
                page_texts.setdefault(tag, []).append((int(m.group(1)), int(m.group(2))))

            # 标题重复
            if looks_like_page_title(shp, canvas_h) and len(txt) >= 4:
                title_map.setdefault(txt, []).append(tag)

            # 对比度：底色按 z 序解析，而不是只看形状自己的填充
            if args.check_contrast:
                bg_color, bg_src = resolve_background(shapes, shp, slide_bg)
                # 同一个文本框里逐 run 报会刷屏：按（颜色, 字号）合并成一条
                groups: dict[tuple[str, float], list[str]] = {}
                for para in shp.paras:
                    for run in para.runs:
                        if not run.text.strip() or not run.color:
                            continue
                        size = round(run.size_px or shp.max_size or 20.0)
                        groups.setdefault((run.color, size), []).append(run.text.strip())
                for (fg, size), texts in groups.items():
                    ratio = contrast_ratio(fg, bg_color)
                    if ratio >= 4.5 - 0.01:
                        continue
                    bucket = "正文" if size >= FLOOR_BODY_PX - 0.5 else "注释"
                    key = (fg, bg_color, bucket)
                    info = contrast_hits.setdefault(
                        key, {"ratio": ratio, "pages": [], "text": "", "src": bg_src})
                    info["ratio"] = min(info["ratio"], ratio)
                    if tag not in info["pages"]:
                        info["pages"].append(tag)
                    if not info["text"]:
                        info["text"] = "".join(texts)[:16]

            # 溢出：只查有填充的容器——无填充的文本框溢出不可见，不算缺陷
            if not shp.fill:
                continue
            avail_w = max(1.0, shp.width - shp.inset_l - shp.inset_r)
            avail_h = max(1.0, shp.height - shp.inset_t - shp.inset_b)
            need_h, rows = _estimate_height(shp, avail_w)
            if need_h <= avail_h + args.overflow_tolerance:
                continue

            ratio = avail_h / need_h
            if shp.autofit == "normAutofit":
                # 会自动缩小字号硬塞进去：页面上看不出溢出，但字号被悄悄压小了
                eff = (shp.max_size or 20.0) * ratio
                if eff < FLOOR_BODY_PX - 0.5:
                    report.error("E104", tag,
                                 f"文字靠自动缩放塞进卡片：声明 {shp.max_size:.0f}px，"
                                 f"实际渲染约 {eff:.0f}px：「{shp.text[:18]}」",
                                 "减字或加高卡片；不要依赖自动缩放")
                elif ratio < 0.85:
                    report.warn("E104", tag,
                                f"文字超出容器约 {need_h - avail_h:.0f}px，"
                                f"会被自动缩到约 {eff:.0f}px：「{shp.text[:18]}」",
                                "减字或加高度，保住设计字号")
                continue
            if ratio < 0.9:
                overflow_hits += 1
                if overflow_hits > args.max_overflow_report:
                    report.info("E104", tag, "还有更多溢出未逐条列出", "用 --max-overflow 调大")
                    continue
                report.error("E104", tag,
                             f"文字溢出容器：需要约 {need_h:.0f}px，容器内高 {avail_h:.0f}px"
                             f"（{rows} 行，{shp.max_size:.0f}px）：「{shp.text[:18]}」",
                             "优先删字，其次加高度；最后才缩字号且不低于 20px")

        for c in re.findall(r'srgbClr val="([0-9A-Fa-f]{6})"', raw):
            palette_used[c.upper()] = palette_used.get(c.upper(), 0) + 1

    # ---- 页码一致性
    if page_texts:
        dens = {d for v in page_texts.values() for _, d in v}
        if len(dens) > 1:
            report.error("E107", "全篇", f"页码分母不一致：{sorted(dens)}",
                         "加页后全局替换分母，不要逐页手改")
        for idx, sname in enumerate(slides, start=1):
            tag = f"P{idx:02d}"
            if tag not in content_slides:
                continue
            nums = page_texts.get(tag)
            if not nums:
                report.warn("E108", tag, "内容页没有页码", "每页都要有 NN / 总数")
            elif len(nums) > 1:
                report.warn("E108", tag, f"有 {len(nums)} 处页码：{[n for n, _ in nums]}",
                            "确认只留页脚一处")
            elif nums[0][0] != idx:
                report.warn("E108", tag, f"页脚写 {nums[0][0]}，实际是第 {idx} 页",
                            "复制页面后忘记改页码")

    # ---- 标题重复（复制页面忘改标题）
    for t, tags in title_map.items():
        if len(tags) > 1:
            report.warn("W207", " / ".join(tags), f"标题重复：「{t[:26]}」",
                        "复制页面后忘记改标题")

    # ---- 字体缺失
    if args.check_fonts and installed:
        missing = {f: t for f, t in used_faces.items() if f.lower() not in installed}
        for face, tags in list(missing.items())[:6]:
            uniq = sorted(set(tags))[:4]
            report.warn("E103", ",".join(uniq),
                        f"字体「{face}」本机未安装，会被替换成别的字体",
                        "换成本机已有的字体；字宽变化会导致折行位置全变")

    # ---- 正文字号统计（告警已在逐形状扫描时按上下文发出，这里只汇总）
    if body_sizes:
        ok = sum(1 for _, v in body_sizes if v >= FLOOR_BODY_PX - 0.5)
        report.stats["正文字号"] = (f"{ok}/{len(body_sizes)} 处 ≥ {FLOOR_BODY_PX:.0f}px"
                                    f"（{ok / len(body_sizes) * 100:.0f}%）")

    # ---- 对比度汇总：按「文字色 / 底色」成对报告，而不是逐形状刷屏
    if contrast_hits:
        for (fg, bgc, bucket), info in sorted(
                contrast_hits.items(), key=lambda kv: kv[1]["ratio"]):
            pages = ",".join(info["pages"][:6]) + ("…" if len(info["pages"]) > 6 else "")
            ratio = info["ratio"]
            head = (f"#{fg} on #{bgc} 对比度 {ratio:.2f}:1（{bucket}）"
                    f"：「{info['text']}」")
            # 3.0:1 是 WCAG 大字号的及格线。低于它是真的看不清；
            # 3.0–4.5 之间是常见的弱化/强调色，只作提示不出告警。
            if ratio < 3.0 and bucket == "正文":
                report.warn("W202", pages, head,
                            "加深文字或改底色；投影仪对比度比显示器更差")
            else:
                report.info("W202", pages, head,
                            "低于严格 AA，但属于弱化/强调用法；介意就加深一档")

    # ---- 图表：分组方式
    for cname in charts:
        try:
            croot = deck.read_xml(cname)
        except Exception:
            continue
        chart_no = re.search(r"chart(\d+)", cname)
        label = f"chart{chart_no.group(1)}" if chart_no else cname
        for series_tag in ("lineChart", "barChart"):
            for node in croot.iter(q("c:" + series_tag)):
                grouping = node.find(q("c:grouping"))
                val = grouping.get("val") if grouping is not None else None
                if val in ("percentStacked", "stacked"):
                    report.error("E111", label,
                                 f"{series_tag} 的分组方式是 {val}（堆叠），"
                                 "折线会被画成数值累加",
                                 "显式设成 clustered")
                elif val is None:
                    report.warn("E111", label, f"{series_tag} 没有写分组方式，依赖默认值",
                                "显式写 clustered，别赌默认")

    # ---- 媒体
    if videos and not video_slides:
        report.error("E109", "全篇", f"有 {len(videos)} 个视频部件但没有任何页引用",
                     "重新嵌入到目标页")
    if args.min_charts and len(charts) < args.min_charts:
        report.warn("W204", "全篇", f"图表 {len(charts)} 张，少于建议的 {args.min_charts}",
                    "趋势 / 对比 / 占比至少覆盖两类")
    if args.min_anim and len(anim_slides) < args.min_anim:
        report.warn("W205", "全篇",
                    f"含动画页 {len(anim_slides)}，少于预期的 {args.min_anim}",
                    "确认动画是否被后续写入覆盖")

    # ---- 学术风：图表/表格必须有编号图注（图下、表上），编号连续
    #      只按「一个形状的文字以 图N / 表N 开头」认定图注，
    #      正文里的「如图 3 所示」不算，避免误报。
    for kind, count in (("图", len(charts)), ("表", table_count)):
        seq = [(n, tag) for k, n, tag in captions if k == kind]
        if count and not seq:
            report.warn("W209", "全篇", f"未识别到编号为「{kind} N」的题注",
                        "在图下或表上补上题注并标明数据来源")
        if not seq:
            continue
        nums = [n for n, _ in seq]
        used = set(nums)
        if len(used) != len(nums):
            dup = sorted(n for n in used if nums.count(n) > 1)
            report.warn("W209", "全篇", f"{kind}注编号重复：{dup}", "每个编号只用于一个题注")
        missing = sorted(set(range(1, max(nums) + 1)) - used)
        if missing or 0 in used:
            report.warn("W209", "全篇", f"{kind}注编号未从 1 连续编号：{sorted(used)}",
                        "补上缺失的题注，或全篇重编号")
        # 同页形状的 XML 顺序与视觉阅读顺序可能不同。
        by_page: dict[str, list[int]] = {}
        for n, tag in seq:
            by_page.setdefault(tag, []).append(n)
        in_page_order = [n for page in by_page.values() for n in sorted(page)]
        if in_page_order != sorted(nums):
            report.warn("W209", "全篇", f"{kind}注编号未按页递增：{in_page_order}",
                        "按页序重排题注编号")

    total = sum(len(deck.read(n)) for n in media)
    report.stats["含动画页"] = (f"{len(anim_slides)}（总点击 {clicks_total} 次，"
                                f"最多在 {max_clicks[0]} = {max_clicks[1]} 次）")
    report.stats["媒体体积"] = f"{total / 1024:.0f} KB"
    report.stats["文件体积"] = f"{path.stat().st_size / 1024:.0f} KB"
    if videos and total < 50 * 1024:
        report.warn("E110", "全篇", f"有 {len(videos)} 个视频，但媒体总量只有 {total / 1024:.0f} KB",
                    "多半是外链而非内嵌；重新嵌入")

    # ---- 调色板
    if args.palette:
        try:
            spec = json.loads(Path(args.palette).read_text(encoding="utf-8"))
            allowed = {v.lstrip("#").upper() for v in spec.values()
                       if isinstance(v, str) and re.fullmatch(r"#?[0-9A-Fa-f]{6}", v)}
            allowed.update({"FFFFFF", "000000"})
            off = {c: n for c, n in palette_used.items() if c not in allowed}
            if off:
                top = sorted(off.items(), key=lambda kv: -kv[1])[:6]
                report.warn("W203", "全篇",
                            "调色板外颜色：" + "、".join(f"#{c}(×{n})" for c, n in top),
                            "统一到槽位色，或把新色登记进 DESIGN.md")
        except Exception as exc:
            report.warn("W203", "参数", f"调色板读取失败：{exc}", "检查 JSON 格式")
        report.stats["颜色数"] = len(palette_used)

    deck.close()
    return _emit(report, args)


# ---------------------------------------------------------------- sheet：预览拼版

def cmd_sheet(args: argparse.Namespace) -> int:
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        print("需要 Pillow：pip install pillow", file=sys.stderr)
        return 2

    src = Path(args.dir)
    if not src.is_dir():
        print(f"不是有效的图片目录：{src}", file=sys.stderr)
        return 2
    if args.cols < 1 or args.thumb_width < 2 or args.limit < 0:
        print("列数与缩略图宽度必须为正，宽度至少 2px，页数上限不能为负。", file=sys.stderr)
        return 2

    files = sorted(p for p in src.iterdir()
                   if p.suffix.lower() in (".png", ".jpg", ".jpeg"))
    if args.limit:
        files = files[:args.limit]
    if not files:
        print(f"没有图片：{src}", file=sys.stderr)
        return 2

    cols = args.cols
    rows = math.ceil(len(files) / cols)
    tw, th = args.thumb_width, int(args.thumb_width * 9 / 16)
    pad, label_h = 16, 26
    margin = 24
    W = margin * 2 + cols * tw + (cols - 1) * pad
    H = margin * 2 + rows * (th + label_h) + (rows - 1) * pad

    sheet = Image.new("RGB", (W, H), "#EDEFF3")
    draw = ImageDraw.Draw(sheet)

    try:
        font = ImageFont.truetype("C:/Windows/Fonts/msyh.ttc", 16)
    except Exception:
        try:
            font = ImageFont.truetype("C:/Windows/Fonts/simhei.ttf", 16)
        except Exception:
            font = ImageFont.load_default()

    for i, f in enumerate(files):
        r, c = divmod(i, cols)
        x = margin + c * (tw + pad)
        y = margin + r * (th + label_h + pad)
        try:
            with Image.open(f) as source:
                im = source.convert("RGB")
        except (OSError, ValueError) as exc:
            print(f"无法读取预览图 {f}：{exc}", file=sys.stderr)
            return 2
        scale = min(tw / im.width, th / im.height)
        iw, ih = max(1, round(im.width * scale)), max(1, round(im.height * scale))
        im = im.resize((iw, ih), Image.LANCZOS)
        x += (tw - iw) // 2
        y += (th - ih) // 2
        sheet.paste(im, (x, y))
        draw.rectangle([x, y, x + iw - 1, y + ih - 1], outline="#B9C0CC")

        if args.guides:
            # 60px 安全区参考线（按缩略比例换算）
            gx = int(60 * iw / 1280)
            gy = int(60 * ih / 720)
            right, bottom = x + iw - 1 - gx, y + ih - 1 - gy
            for (x0, y0, x1, y1) in (
                (x + gx, y + gy, right, y + gy),
                (x + gx, bottom, right, bottom),
                (x + gx, y + gy, x + gx, bottom),
                (right, y + gy, right, bottom),
            ):
                draw.line([x0, y0, x1, y1], fill="#E0605B", width=1)

        label = args.label_format.format(n=i + 1, name=f.stem)
        draw.text((margin + c * (tw + pad) + 2, margin + r * (th + label_h + pad) + th + 4),
                  label, fill="#3A4354", font=font)

    out = Path(args.out)
    sheet.save(out)
    print(f"拼版已写出：{out}  ({W}×{H}, {len(files)} 页)")
    return 0


# ---------------------------------------------------------------- 输出

def _emit(report: Report, args: argparse.Namespace) -> int:
    if getattr(args, "json", False):
        print(json.dumps(report.as_dict(), ensure_ascii=False, indent=2))
    else:
        print(report.render(verbose=getattr(args, "verbose", False)))
    return 1 if report.errors else 0


# ---------------------------------------------------------------- selftest

def cmd_selftest(args: argparse.Namespace) -> int:
    """用合成样例断言工具能真的抓到缺陷——而不是只会说 PASS。"""
    import tempfile

    failures: list[str] = []
    checks = 0

    def expect(label: str, cond: bool, detail: str = "") -> None:
        nonlocal checks
        checks += 1
        if cond:
            print(f"  ok   {label}")
        else:
            print(f"  FAIL {label}" + (f"  ({detail})" if detail else ""))
            failures.append(label)

    print("源码解析与检查")

    # -- 标签不配对
    roots, iss = parse_slide_source(
        "<Slide style={{ width: 1280, height: 720 }}>\n"
        "  <Box style={{ left: 10 }}>\n"
        "</Slide>\n"
    )
    expect("抓到未闭合标签", any(i.rule == "S101" for i in iss),
           f"issues={[i.message for i in iss]}")

    # -- 属性里的引号与花括号不干扰标签识别
    roots, iss = parse_slide_source(
        "<Slide style={{ width: 1280, height: 720, background: '#FFFFFF' }}>\n"
        "  <Text style={{ fontSize: 20 }}>hello</Text>\n"
        "</Slide>\n"
    )
    names = [n.name for n in walk(roots)]
    expect("正确切分嵌套标签", names == ["Slide", "Text"], f"got={names}")
    expect("属性含引号不误报", not iss, f"issues={[i.message for i in iss]}")

    # -- style 解析
    st = parse_style("{{ left: 60, top: 96, width: 620, position: 'absolute' }}")
    expect("解析 style 对象", st.get("left") == "60" and st.get("position") == "absolute",
           f"got={st}")

    # -- 字号下限：卡片里的长段落要报，卡外注释不报
    d = Path(tempfile.mkdtemp())
    (d / "01.slide").write_text(
        "<Slide style={{ width: 1280, height: 720, background: '#FFFFFF' }}>\n"
        "  <Box style={{ position: 'absolute', left: 60, top: 200, width: 500,\n"
        "              background: '#F6F9FD', padding: 20 }}>\n"
        "    <Text style={{ fontSize: 16 }}>这是一整段放在卡片里的正文，字号只有十六像素，投影时后排会看不清</Text>\n"
        "  </Box>\n"
        "  <Text style={{ fontSize: 14 }}>图注：卡外的注释文字属于注释层</Text>\n"
        "  <Text style={{ fontSize: 20 }}>07 / 15</Text>\n"
        "</Slide>\n", encoding="utf-8")
    ns = argparse.Namespace(source=str(d), palette=None, json=True, verbose=True)
    import io, contextlib
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        cmd_check(ns)
    data = json.loads(buf.getvalue())
    warns = [i for i in data["issues"] if i["rule"] == "S102" and i["severity"] == "WARN"]
    expect("抓到卡片正文 16px", len(warns) == 1, f"warns={[w['message'] for w in warns]}")
    expect("卡外 14px 注释不误报",
           not any("卡外" in w["message"] for w in warns), f"warns={[w['message'] for w in warns]}")

    # -- 页码：没有顶条的封面类页面不要求页码
    d2 = Path(tempfile.mkdtemp())
    (d2 / "01.slide").write_text(
        "<Slide style={{ width: 1280, height: 720 }}>\n"
        "  <Text style={{ fontSize: 60 }}>封面标题</Text>\n"
        "</Slide>\n", encoding="utf-8")
    ns2 = argparse.Namespace(source=str(d2), palette=None, json=True, verbose=True)
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        cmd_check(ns2)
    data2 = json.loads(buf.getvalue())
    expect("封面不要求页码（不误报）",
           not any(i["rule"] == "S108" for i in data2["issues"]),
           f"rules={[i['rule'] for i in data2['issues']]}")

    print("成品审计")

    # -- 合成一个有缺陷的 PPTX
    try:
        from pptx import Presentation
        from pptx.util import Emu, Pt
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
    except ImportError:
        print("  skip 合成 PPTX（未安装 python-pptx）")
    else:
        tmpd = Path(tempfile.mkdtemp())
        bad = tmpd / "bad.pptx"
        prs = Presentation()
        prs.slide_width = Emu(12192000)
        prs.slide_height = Emu(6858000)
        s1 = prs.slides.add_slide(prs.slide_layouts[6])

        # 1) 有填充的卡片 + 塞不下的文字 → 应当报溢出
        card = s1.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Emu(9525 * 60), Emu(9525 * 100), Emu(9525 * 300), Emu(9525 * 60))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(0xF6, 0xF9, 0xFD)
        tfc = card.text_frame
        pc = tfc.paragraphs[0]
        rc = pc.add_run()
        rc.text = "这一段文字会被塞进一个只有六十像素高的卡片里所以一定会溢出"
        rc.font.size = Pt(20)   # 20px 字号，60px 高只放得下两行

        # 2) 占位文字 + 极小字号 + 低对比度
        tb = s1.shapes.add_textbox(Emu(9525 * 400), Emu(9525 * 100),
                                   Emu(9525 * 300), Emu(9525 * 40))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = "待补 联系邮箱"
        r.font.size = Pt(9)               # 12px
        r.font.color.rgb = RGBColor(0xF0, 0xF0, 0xF0)

        # 2b) 正文级低对比度：20px 的浅灰压在浅色卡片上 → 必须报 WARN
        c2 = s1.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Emu(9525 * 60), Emu(9525 * 500), Emu(9525 * 500), Emu(9525 * 90))
        c2.fill.solid()
        c2.fill.fore_color.rgb = RGBColor(0xF6, 0xF9, 0xFD)
        p2 = c2.text_frame.paragraphs[0]
        r2 = p2.add_run()
        r2.text = "正文级低对比度文字"
        r2.font.size = Pt(15)             # 20px
        r2.font.color.rgb = RGBColor(0x8A, 0x93, 0xA6)

        # 3) 出界的图片占位（承载内容，不是装饰）
        s1.shapes.add_textbox(Emu(9525 * 1200), Emu(9525 * 300),
                              Emu(9525 * 300), Emu(9525 * 100)).text_frame.text = "出界内容"

        prs.save(bad)

        ns = argparse.Namespace(
            pptx=str(bad), expect_slides=None, expect_video=None, naming=None,
            max_clicks=3, min_anim=0, min_charts=0, overflow_tolerance=12,
            max_overflow_report=10, check_fonts=False, check_contrast=True,
            palette=None, json=True, verbose=True,
        )
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = cmd_audit(ns)
        data = json.loads(buf.getvalue())
        rules = {i["rule"] for i in data["issues"]}
        expect("抓到占位文字", "E106" in rules, f"rules={sorted(rules)}")
        expect("抓到文字溢出（有填充的卡片）", "E104" in rules, f"rules={sorted(rules)}")
        expect("抓到元素出界", "E105" in rules, f"rules={sorted(rules)}")
        expect("抓到低对比度", "W202" in rules, f"rules={sorted(rules)}")
        n_w202 = len([i for i in data["issues"] if i["rule"] == "W202"])
        expect("低对比度按色对合并成一条，不逐 run 刷屏", n_w202 <= 2, f"n={n_w202}")
        expect("抓到过小字号", "W201" in rules, f"rules={sorted(rules)}")
        expect("有 ERROR 时退出码为 1", code == 1, f"code={code}")

        # 4) 不误报：无填充的文本框溢出属于正常（文字会可见地溢出，不被裁切）
        ok = tmpd / "ok.pptx"
        prs2 = Presentation()
        prs2.slide_width = Emu(12192000)
        prs2.slide_height = Emu(6858000)
        s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
        tbox = s2.shapes.add_textbox(Emu(9525 * 60), Emu(9525 * 60),
                                    Emu(9525 * 160), Emu(9525 * 24))
        tbox.text_frame.text = "窄框长文字但不裁切"
        prs2.save(ok)

        ns2 = argparse.Namespace(
            pptx=str(ok), expect_slides=None, expect_video=None, naming=None,
            max_clicks=3, min_anim=0, min_charts=0, overflow_tolerance=12,
            max_overflow_report=10, check_fonts=False, check_contrast=False,
            palette=None, json=True, verbose=True,
        )
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            cmd_audit(ns2)
        data = json.loads(buf.getvalue())
        rules2 = {i["rule"] for i in data["issues"]}
        expect("无填充文本框溢出不算缺陷（不误报）", "E104" not in rules2,
               f"rules={sorted(rules2)}")

        # 5) 学术风：有图表/表格但没有编号图注 → 报；图注连续 → 不报
        cap_deck = tmpd / "nocap.pptx"
        p3 = Presentation()
        p3.slide_width = Emu(12192000)
        p3.slide_height = Emu(6858000)
        s3 = p3.slides.add_slide(p3.slide_layouts[6])
        s3.shapes.add_table(3, 3, Emu(9525 * 100), Emu(9525 * 200),
                            Emu(9525 * 500), Emu(9525 * 150))
        p3.save(cap_deck)
        ns3 = argparse.Namespace(
            pptx=str(cap_deck), expect_slides=None, expect_video=None, naming=None,
            max_clicks=3, min_anim=0, min_charts=1, overflow_tolerance=12,
            max_overflow_report=10, check_fonts=False, check_contrast=False,
            palette=None, json=True, verbose=True,
        )
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            cmd_audit(ns3)
        d3 = json.loads(buf.getvalue())
        expect("抓到缺编号图注", any(i["rule"] == "W209" for i in d3["issues"]),
               f"rules={sorted({i['rule'] for i in d3['issues']})}")
        expect("零图表仍检查最低图表数", any(i["rule"] == "W204" for i in d3["issues"]))

        ok_deck = tmpd / "withcap.pptx"
        p4 = Presentation()
        p4.slide_width = Emu(12192000)
        p4.slide_height = Emu(6858000)
        s4 = p4.slides.add_slide(p4.slide_layouts[6])
        s4.shapes.add_table(3, 3, Emu(9525 * 100), Emu(9525 * 200),
                            Emu(9525 * 500), Emu(9525 * 150))
        for i, cap in enumerate(("图 1 路径长度收敛曲线", "表 1 参数设置"), start=1):
            tb = s4.shapes.add_textbox(Emu(9525 * 100), Emu(9525 * (60 * i)),
                                       Emu(9525 * 400), Emu(9525 * 24))
            tb.text_frame.text = cap
        p4.save(ok_deck)
        ns4 = argparse.Namespace(
            pptx=str(ok_deck), expect_slides=None, expect_video=None, naming=None,
            max_clicks=3, min_anim=0, min_charts=0, overflow_tolerance=12,
            max_overflow_report=10, check_fonts=False, check_contrast=False,
            palette=None, json=True, verbose=True,
        )
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            cmd_audit(ns4)
        d4 = json.loads(buf.getvalue())
        expect("图注连续时不误报", not any(i["rule"] == "W209" for i in d4["issues"]),
               f"issues={[i['message'] for i in d4['issues'] if i['rule'] == 'W209']}")

    # 回归保护：卡片左侧的装饰竖条（custGeom）bbox 和卡片一样大，
    # 但它只覆盖 5px。若按 bbox 判底色，就会把卡片正文判成「深蓝压深蓝」。
    card = Shape(idx=1, kind="sp", left=0, top=0, width=400, height=100,
                 fill="E8EFF8", geom="roundRect")
    bar = Shape(idx=2, kind="sp", left=0, top=0, width=400, height=100,
                fill="1E4FA8", geom="custGeom")
    body = Shape(idx=3, kind="sp", left=30, top=30, width=300, height=40)
    bg, src = resolve_background([card, bar, body], body, "FFFFFF")
    expect("装饰竖条（custGeom）不抢底色", bg == "E8EFF8", f"got=#{bg} from {src}")

    print("度量与估算")
    m = get_metrics()
    if not m.exact:
        print("  skip 实测字体宽度（缺少 Pillow 或可识别的字体文件）")
    if m.exact:
        w_cjk = m.width("原理简析", 20, "Noto Sans SC")
        expect("CJK 20px 四字宽约 80px", 70 <= w_cjk <= 92, f"got={w_cjk:.1f}")
        w_en = m.width("Application Status", 16, "Noto Sans SC")
        expect("英文 16px 宽度明显小于等字数中文", w_en < 16 * 18 * 0.75,
               f"got={w_en:.1f}")

    # 溢出估算：卡片内 20px 文字
    card = Shape(idx=1, kind="sp", left=0, top=0, width=300, height=60, fill="F6F9FD")
    card.paras = [Para(runs=[Run("这一段文字会被塞进一个只有六十像素高的卡片里所以一定会溢出",
                                20.0, "1A2230", "Noto Sans SC", False)])]
    need, rows = _estimate_height(card, 300 - 19.2)
    expect("估算出多行需求（>2 行）", rows > 2, f"rows={rows} need={need:.0f}")

    small = Shape(idx=2, kind="sp", left=0, top=0, width=600, height=200, fill="F6F9FD")
    small.paras = [Para(runs=[Run("短文本", 20.0, "1A2230", "Noto Sans SC", False)])]
    need2, rows2 = _estimate_height(small, 600 - 19.2)
    expect("短文本不误报溢出", need2 < 200, f"need={need2:.0f}")


    print("色彩")
    expect("黑白对比度为 21", abs(contrast_ratio("000000", "FFFFFF") - 21.0) < 0.1,
           f"got={contrast_ratio('000000', 'FFFFFF'):.2f}")
    expect("同色对比度为 1", abs(contrast_ratio("1E4FA8", "1E4FA8") - 1.0) < 0.01)

    print()
    if failures:
        print(f"自测失败：{len(failures)}/{checks} 项")
        for f in failures:
            print("  - " + f)
        return 1
    print(f"自测全部通过：{checks} 项")
    return 0


# ---------------------------------------------------------------- CLI

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pptkit",
        description="演示文稿质量工具链：源码检查 / 成品审计 / 预览拼版",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    sub = p.add_subparsers(dest="cmd", required=True)

    c = sub.add_parser("check", help="检查 .slide 源码")
    c.add_argument("source", help=".slide 文件或目录")
    c.add_argument("--palette", help="调色板 JSON，如 {\"primary\":\"#1E4FA8\", ...}")
    c.add_argument("--json", action="store_true")
    c.add_argument("--verbose", action="store_true", help="连 INFO 一起显示")
    c.set_defaults(func=cmd_check)

    a = sub.add_parser("audit", help="审计成品 PPTX")
    a.add_argument("pptx")
    a.add_argument("--expect-slides", type=int, default=0)
    a.add_argument("--expect-video", type=int, default=0)
    a.add_argument("--min-anim", type=int, default=0, help="至少多少页含动画")
    a.add_argument("--max-clicks", type=int, default=3,
                   help="单页最多几次点击动画（默认 3；按空格次数计，不按效果数）")
    a.add_argument("--min-charts", type=int, default=0)
    a.add_argument("--naming", help="文件名规则正则")
    a.add_argument("--palette", help="调色板 JSON")
    a.add_argument("--overflow-tolerance", type=float, default=12.0,
                   help="溢出容忍量（px），默认 12")
    a.add_argument("--max-overflow-report", type=int, default=10)
    a.add_argument("--no-font-check", dest="check_fonts", action="store_false")
    a.add_argument("--no-contrast", dest="check_contrast", action="store_false")
    a.add_argument("--json", action="store_true")
    a.add_argument("--verbose", action="store_true")
    a.set_defaults(func=cmd_audit, check_fonts=True, check_contrast=True)

    s = sub.add_parser("sheet", help="把预览 PNG 拼成对照图")
    s.add_argument("dir", help="PNG 目录")
    s.add_argument("--out", default="sheet.png")
    s.add_argument("--cols", type=int, default=5)
    s.add_argument("--thumb-width", type=int, default=320)
    s.add_argument("--limit", type=int, default=0)
    s.add_argument("--guides", action="store_true", help="叠加 60px 安全区参考线")
    s.add_argument("--label-format", default="#{n:02d}  {name}")
    s.set_defaults(func=cmd_sheet)

    t = sub.add_parser("selftest", help="用合成样例验证工具本身")
    t.set_defaults(func=cmd_selftest)

    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
