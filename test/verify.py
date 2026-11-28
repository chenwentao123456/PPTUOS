#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPTUOS 产物校验器：检查一个「处理后」的 pptx / 字体包目录 / 诊断报告是否合格。

用法：
  python test/verify.py --pptx out\\sample_basic_UOS.pptx --mode remap [--orig test\\samples\\sample_basic.pptx]
  python test/verify.py --pptx out\\sample_basic_UOS.pptx --mode flatten --orig test\\samples\\sample_basic.pptx
  python test/verify.py --pptx "out\\sample_basic_UOS字体包" --mode fontpack
  python test/verify.py --pptx "out\\sample_basic_诊断报告.html" --mode diagnose
  python test/verify.py --pptx ... --report out\\verify_basic_remap.json   # 供 qa.ps1 解析

检查内容（按模式）：
  zip 完整性（CRC、重复条目、必需部件、rels 悬空、Content_Types 悬空）、页数一致、
  python-pptx 能重新打开、remap 后不应残留 Windows 专有字体 / 不应残留固定磅值行距
  (a:spcPts) / 不应残留 spAutoFit、flatten 每页恰好一张整页图片且无文字、字体包
  结构完整（脚本 LF/无 BOM/bash -n、manifest 与文件一致）、诊断报告非空且为中文 HTML；
  可选（--orig 且本机有 PowerPoint COM）：双份渲染 PNG 后算 MAD，flatten 应 < 2.0。

退出码：0 全部通过（可有警告）；1 有 FAIL；2 参数/环境错误。
"""
import argparse
import io
import json
import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile

# ---------------------------------------------------------------- 依赖（缺了给出可读提示）
try:
    from lxml import etree
except ImportError:  # pragma: no cover
    sys.stderr.write("缺少 lxml，请用项目自带的 Python：\n"
                     "C:\\Users\\tian1\\.dsh\\dsh-runtimes\\dsh-primary-runtime\\dependencies\\python\\python.exe\n")
    raise SystemExit(2)

try:
    from PIL import Image
except ImportError:  # pragma: no cover
    Image = None

try:
    import numpy as np
except ImportError:  # pragma: no cover
    np = None

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}
A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
R = "{%s}" % NS["r"]
REL = "{%s}" % NS["rel"]

FONT_ELEMS = {"latin", "ea", "cs", "sym", "font"}
XML_ENC_RE = re.compile(rb"""^\s*<\?xml[^>]*encoding=["']([^"']+)["']""")
SLIDE_LIKE_PREFIXES = ("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/",
                       "ppt/notesSlides/", "ppt/notesMasters/")
# 与 FontCatalog 对齐：这些拉丁字体按「度量兼容」由 fontconfig 自动替换，映射后保留也可接受
METRIC_COMPAT = {
    "arial", "arial black", "times new roman", "courier new",
    "liberation sans", "liberation serif", "liberation mono", "liberation sans narrow",
    "dejavu sans", "dejavu serif", "dejavu sans mono",
    "noto sans", "noto serif", "carlito", "caladea",
}
BUILTIN_UOS_ALIASES = {
    "source han sans cn", "source han sans sc", "source han serif cn", "source han serif sc",
    "noto sans cjk sc", "noto serif cjk sc", "wenquanyi micro hei", "wenquanyi zen hei",
    "wenquanyi zen hei mono",
}
FALLBACK_WINDOWS_FONTS = [
    "微软雅黑", "Microsoft YaHei", "微软雅黑 Light", "宋体", "SimSun", "新宋体", "NSimSun",
    "黑体", "SimHei", "楷体", "KaiTi", "仿宋", "FangSong", "等线", "DengXian", "等线 Light",
    "隶书", "幼圆", "华文细黑", "华文中宋", "华文楷体", "华文仿宋", "Calibri", "Cambria",
    "Segoe UI", "Consolas", "Trebuchet MS", "Georgia", "Verdana", "Tahoma",
]


def setup_console_utf8():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleOutputCP(65001)
            ctypes.windll.kernel32.SetConsoleCP(65001)
        except Exception:
            pass


def norm(s):
    return " ".join(str(s).split()).lower()


# ---------------------------------------------------------------- 结果收集

class Result(object):
    def __init__(self):
        self.checks = []  # list[dict(level,name,detail)]

    def add(self, level, name, detail=""):
        self.checks.append({"level": level, "name": name, "detail": detail})
        return level == "PASS"

    def ok(self, name, detail=""):
        return self.add("PASS", name, detail)

    def warn(self, name, detail=""):
        return self.add("WARN", name, detail)

    def fail(self, name, detail=""):
        return self.add("FAIL", name, detail)

    @property
    def passed(self):
        return not any(c["level"] == "FAIL" for c in self.checks)

    def counts(self):
        d = {"PASS": 0, "WARN": 0, "FAIL": 0}
        for c in self.checks:
            d[c["level"]] += 1
        return d


# ---------------------------------------------------------------- OOXML 工具

def read_zip_member(zf, name):
    return zf.read(name)


def parse_xml(data, what="XML"):
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)
    return etree.fromstring(data, parser)


def part_dir(part):
    """ppt/slides/slide1.xml -> ppt/slides"""
    return posixpath.dirname(part)


def rels_part_of(part):
    d = part_dir(part)
    b = posixpath.basename(part)
    return (d + "/_rels/" + b + ".rels") if d else ("_rels/" + b + ".rels")


def load_rels(zf, part):
    """返回 {rId: (target, external)}；没有 rels 文件返回 {}。"""
    rp = rels_part_of(part)
    try:
        data = zf.read(rp)
    except KeyError:
        return {}
    out = {}
    try:
        root = parse_xml(data)
    except Exception:
        return out
    for rel in root.findall(REL + "Relationship"):
        rid = rel.get("Id") or ""
        target = rel.get("Target") or ""
        external = (rel.get("TargetMode") or "").lower() == "external"
        out[rid] = (target, external)
    return out


def resolve_rel_target(part, target):
    """把 rels 里的相对 Target 解析为 zip 内路径；取不到返回 None。"""
    t = target.split("#")[0]
    if not t:
        return None
    t = t.replace("\\", "/")
    if t.startswith("/"):
        return t.lstrip("/")
    base = part_dir(part)
    return posixpath.normpath(posixpath.join(base, t)) if base else posixpath.normpath(t)


def get_slide_parts(zf):
    """按 presentation.xml 的 sldIdLst 顺序返回 slide part 名；失败时按文件名排序兜底。"""
    try:
        pres = parse_xml(zf.read("ppt/presentation.xml"))
        rels = load_rels(zf, "ppt/presentation.xml")
        ids = [el.get(R + "id") for el in pres.findall(".//" + P + "sldIdLst/" + P + "sldId")]
        parts = []
        for rid in ids:
            if rid in rels:
                resolved = resolve_rel_target("ppt/presentation.xml", rels[rid][0])
                if resolved and resolved in zf.namelist():
                    parts.append(resolved)
        if parts:
            return parts
    except Exception:
        pass
    parts = [n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
    parts.sort(key=lambda n: int(re.search(r"(\d+)\.xml$", n).group(1)))
    return parts


def slide_size(zf):
    """返回 (cx, cy) EMU；读不到返回 (0, 0)。"""
    try:
        pres = parse_xml(zf.read("ppt/presentation.xml"))
        sz = pres.find(P + "sldSz")
        if sz is not None:
            return int(sz.get("cx") or 0), int(sz.get("cy") or 0)
    except Exception:
        pass
    return 0, 0


def ppt_xml_parts(zf):
    """引擎 RemapFixer 会遍历的 XML 部件（ppt/ 与 docProps/ 下所有 .xml）。"""
    return [n for n in zf.namelist()
            if n.lower().endswith(".xml") and (n.startswith("ppt/") or n.startswith("docProps/"))]


def iter_font_refs(zf, names):
    """遍历部件里的字体引用：yield (part, raw_name)。跳过主题引用（+mn-lt 之类）。"""
    for part in names:
        try:
            root = parse_xml(zf.read(part))
        except Exception:
            continue
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            local = etree.QName(el).localname
            if local not in FONT_ELEMS:
                continue
            face = el.get("typeface")
            if not face:
                continue
            face = face.strip()
            if not face or face.startswith("+"):
                continue
            yield part, face


def count_local(zf, names, localname):
    out = {}
    for part in names:
        try:
            root = parse_xml(zf.read(part))
        except Exception:
            continue
        n = sum(1 for el in root.iter() if isinstance(el.tag, str)
                and etree.QName(el).localname == localname)
        if n:
            out[part] = n
    return out


def count_with_parent(zf, names, child_local, parent_local):
    """统计父元素为 parent_local 的 child_local 数量（例如 lnSpc 下的 spcPts）。"""
    out = {}
    for part in names:
        try:
            root = parse_xml(zf.read(part))
        except Exception:
            continue
        n = 0
        for el in root.iter():
            if not isinstance(el.tag, str) or etree.QName(el).localname != child_local:
                continue
            parent = el.getparent()
            if parent is not None and isinstance(parent.tag, str) \
                    and etree.QName(parent).localname == parent_local:
                n += 1
        if n:
            out[part] = n
    return out


def slide_texts(zf, slides):
    """每页所有 a:t 文本，返回 list[list[str]]。"""
    out = []
    for part in slides:
        try:
            root = parse_xml(zf.read(part))
            out.append([t.text or "" for t in root.findall(".//" + A + "t")])
        except Exception:
            out.append([])
    return out


def content_type_map(zf):
    """返回 (defaults{ext:type}, overrides{part:type})。"""
    defaults, overrides = {}, {}
    try:
        root = parse_xml(zf.read("[Content_Types].xml"))
    except Exception:
        return defaults, overrides
    for el in root.findall("{%s}Default" % NS["ct"]):
        ext = (el.get("Extension") or "").lower()
        defaults[ext] = el.get("ContentType") or ""
    for el in root.findall("{%s}Override" % NS["ct"]):
        pn = (el.get("PartName") or "").lstrip("/")
        overrides[pn] = el.get("ContentType") or ""
    return defaults, overrides


# ---------------------------------------------------------------- 通用检查

def check_zip(zf, res):
    bad = zf.testzip()
    if bad:
        res.fail("zip 完整性（CRC）", "损坏的条目：%s" % bad)
    else:
        res.ok("zip 完整性（CRC）", "所有条目 CRC 正常")

    names = zf.namelist()
    dup = sorted({n for n in names if names.count(n) > 1})
    if dup:
        res.fail("无重复条目", "重复条目（PowerPoint 会提示修复）：%s" % ", ".join(dup[:8]))
    else:
        res.ok("无重复条目", "%d 个部件" % len(names))

    required = ["[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml",
                "ppt/_rels/presentation.xml.rels"]
    missing = [r for r in required if r not in names]
    if missing:
        res.fail("必需部件齐全", "缺少：%s" % ", ".join(missing))
        return
    res.ok("必需部件齐全", "presentation.xml / rels / Content_Types 均在")

    # rels 目标都存在（悬空关系是「需要修复」的头号原因）
    dangling = []
    for part in names:
        if not part.endswith(".rels"):
            continue
        source_part = None
        d = posixpath.dirname(part)
        if posixpath.basename(d) == "_rels":
            source_part = posixpath.join(posixpath.dirname(d), posixpath.basename(part)[:-5])
        if source_part is None:
            continue
        try:
            root = parse_xml(zf.read(part))
        except Exception:
            res.fail("rels 可解析", "无法解析 %s" % part)
            continue
        for rel in root.findall(REL + "Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            target = rel.get("Target") or ""
            resolved = resolve_rel_target(source_part, target)
            if resolved is None:
                continue
            if resolved not in names:
                dangling.append("%s -> %s" % (part, target))
    if dangling:
        res.fail("rels 无悬空引用", "%d 处：%s" % (len(dangling), "; ".join(dangling[:6])))
    else:
        res.ok("rels 无悬空引用", "所有内部关系目标都存在")

    # Content_Types 的 Override 不能指向不存在的部件
    defaults, overrides = content_type_map(zf)
    bad_over = [pn for pn in overrides if pn not in names]
    if bad_over:
        res.fail("Content_Types 无悬空声明", "指向不存在的部件：%s" % ", ".join(bad_over[:6]))
    else:
        res.ok("Content_Types 无悬空声明", "%d 个 Default、%d 个 Override" % (len(defaults), len(overrides)))

    # 所有 XML 部件都能解析；声明编码必须与实际字节一致（否则 PowerPoint 报"文件损坏/需要修复"）
    xml_parts = [n for n in names if n.lower().endswith(".xml")]
    xml_bad, xml_enc_bad = [], []
    for n in xml_parts:
        data = zf.read(n)
        try:
            parse_xml(data)
        except Exception as e:
            xml_bad.append("%s：%s" % (n, str(e).splitlines()[0][:140]))
        m = XML_ENC_RE.match(data)
        if m:
            enc = m.group(1).decode("ascii", "replace").lower()
            wide = (data.startswith(b"\xff\xfe") or data.startswith(b"\xfe\xff")
                    or data.lstrip().startswith(b"\x00<"))
            if enc in ("utf-16", "utf-16le", "utf-16be", "utf-32", "ucs-2") and not wide:
                xml_enc_bad.append("%s（声明 %s，实际为 UTF-8 字节）" % (n, enc))
    if xml_bad:
        res.fail("XML 部件可解析", "%d 处失败：%s" % (len(xml_bad), "; ".join(xml_bad[:6])))
    else:
        res.ok("XML 部件可解析", "%d 个 XML 部件全部可解析" % len(xml_parts))
    if xml_enc_bad:
        res.fail("XML 声明编码与实际字节一致",
                 "%d 处声明 utf-16 却按 UTF-8 存储（PowerPoint 打开会报文件损坏）：%s"
                 % (len(xml_enc_bad), "; ".join(xml_enc_bad[:8])))
    else:
        res.ok("XML 声明编码与实际字节一致", "文件头声明与字节编码一致")


def check_open_with_python_pptx(path, res, expected_pages=None):
    try:
        from pptx import Presentation
    except ImportError as e:
        res.fail("python-pptx 可用", "无法导入 python-pptx：%s" % e)
        return
    try:
        prs = Presentation(path)
    except Exception as e:
        res.fail("python-pptx 能重新打开", "打开失败：%s" % e)
        return
    n = len(prs.slides)
    if expected_pages is not None and n != expected_pages:
        res.fail("python-pptx 能重新打开", "打开成功但页数 %d != 期望 %d" % (n, expected_pages))
    else:
        res.ok("python-pptx 能重新打开", "共 %d 页" % n)


def check_pages(zf, res, orig_path):
    slides = get_slide_parts(zf)
    if not slides:
        res.fail("页数", "找不到任何 slide 部件")
        return slides, 0
    # presentation.xml 的 sldIdLst 数量应与 slide 部件数量一致
    pres_count = 0
    try:
        pres = parse_xml(zf.read("ppt/presentation.xml"))
        pres_count = len(pres.findall(".//" + P + "sldIdLst/" + P + "sldId"))
    except Exception:
        pass
    if pres_count and pres_count != len(slides):
        res.fail("页数（sldIdLst vs slide 部件）",
                 "presentation.xml 有 %d 页，实际 slide 部件 %d 个" % (pres_count, len(slides)))
    else:
        res.ok("页数", "%d 页" % len(slides))

    if orig_path:
        try:
            with zipfile.ZipFile(orig_path) as zf0:
                n0 = len(get_slide_parts(zf0))
            if n0 != len(slides):
                res.fail("页数与原件一致", "原件 %d 页，产物 %d 页" % (n0, len(slides)))
            else:
                res.ok("页数与原件一致", "%d 页" % n0)
        except Exception as e:
            res.warn("页数与原件一致", "原件无法读取，跳过对比：%s" % e)
    return slides, len(slides)


# ---------------------------------------------------------------- flatten 模式

def check_flatten(zf, res, slides, size, orig_path, assets_dir):
    cx, cy = size
    if cx <= 0 or cy <= 0:
        res.fail("页面尺寸", "读不到 sldSz，无法判断整页图片是否铺满")
    defaults, _ = content_type_map(zf)
    names = zf.namelist()
    bad_pages = []
    missing_media = []
    not_full = []
    text_left = []
    pic_sizes = []
    for i, part in enumerate(slides, 1):
        try:
            root = parse_xml(zf.read(part))
        except Exception as e:
            bad_pages.append("第%d页 XML 解析失败：%s" % (i, e))
            continue
        cSld = root.find(P + "cSld")
        if cSld is None:
            bad_pages.append("第%d页没有 p:cSld" % i)
            continue
        spTree = cSld.find(P + "spTree")
        if spTree is None:
            bad_pages.append("第%d页没有 p:spTree" % i)
            continue
        pics, others = [], []
        for child in spTree:
            if not isinstance(child.tag, str):
                continue
            local = etree.QName(child).localname
            if local == "pic":
                pics.append(child)
            elif local == "sp":
                c_nv = child.find(".//" + P + "cNvPr")
                nm = (c_nv.get("name") or "") if c_nv is not None else ""
                if nm.startswith("PPTUOS 链接热区"):
                    continue  # 1.0.3 起：超链接转成透明热区，属预期结构
                others.append(local)
            elif local not in ("nvGrpSpPr", "grpSpPr"):
                others.append(local)
        has_timing = root.find(P + "timing") is not None
        has_trans = root.find(P + "transition") is not None

        def pic_name(pic_el):
            c = pic_el.find(".//" + P + "cNvPr")
            return (c.get("name") or "") if c is not None else ""

        full_page = [p_el for p_el in pics if pic_name(p_el) == "PPTUOS 整页图片"]
        if has_timing:
            # 1.0.4：含动画的页面按“逐形状转图片”保留，允许一张或多张图片；
            # 纯媒体页会保留整页图片 + 媒体对象。这里校验动画目标 id 全部存在。
            ids = set()
            for child in spTree:
                if not isinstance(child.tag, str):
                    continue
                c_nv = child.find(".//" + P + "cNvPr")
                if c_nv is not None and c_nv.get("id"):
                    try:
                        ids.add(int(c_nv.get("id")))
                    except Exception:
                        pass
            bad_targets = []
            for spTgt in root.findall(".//" + P + "spTgt"):
                sid = spTgt.get("spid")
                try:
                    if sid is None or int(sid) not in ids:
                        bad_targets.append(str(sid))
                except Exception:
                    bad_targets.append(str(sid))
            if bad_targets:
                bad_pages.append("第%d页动画/媒体时序引用了不存在的形状 id：%s" % (i, ",".join(bad_targets[:5])))
            if not pics:
                bad_pages.append("第%d页有 p:timing 但没有任何图片" % i)
        elif len(pics) != 1:
            bad_pages.append("第%d页 spTree 里有 %d 张图片（应为 1）" % (i, len(pics)))
        if not has_timing and has_trans:
            res.warn("flatten 切换效果", "第%d页无动画但保留了 p:transition" % i)
        if others:
            bad_pages.append("第%d页残留形状：%s" % (i, ", ".join(sorted(set(others))[:6])))
        txt = root.findall(".//" + A + "t")
        if txt:
            text_left.append("第%d页残留 %d 段文字" % (i, len(txt)))
        for sib in cSld:
            local = etree.QName(sib).localname
            if local not in ("spTree", "bg", "clrMapOvr"):
                res.warn("flatten cSld 结构", "第%d页 cSld 里还有 p:%s" % (i, local))
        rels = load_rels(zf, part)
        for pi, pic in enumerate(pics, 1):
            is_full = pic_name(pic) == "PPTUOS 整页图片"
            blip = pic.find(".//" + A + "blip")
            rid = blip.get(R + "embed") if blip is not None else None
            if not rid or rid not in rels:
                missing_media.append("第%d页第%d张图片 r:embed=%r 无法在 rels 中解析" % (i, pi, rid))
                continue
            resolved = resolve_rel_target(part, rels[rid][0])
            if not resolved or resolved not in names:
                missing_media.append("第%d页第%d张图片部件不存在：%s" % (i, pi, resolved))
                continue
            ext = posixpath.splitext(resolved)[1].lstrip(".").lower()
            if ext not in defaults:
                missing_media.append("第%d页第%d张图片扩展名 .%s 未在 [Content_Types].xml 声明" % (i, pi, ext))
            elif ext in ("png", "jpg", "jpeg") and not defaults[ext].startswith("image/"):
                missing_media.append("第%d页第%d张图片的 ContentType 不是 image/*：%s" % (i, pi, defaults[ext]))
            try:
                data = zf.read(resolved)
                if len(data) < 200:
                    missing_media.append("第%d页第%d张图片过小（%d 字节）：%s" % (i, pi, len(data), resolved))
                elif Image is not None:
                    im = Image.open(io.BytesIO(data))
                    if is_full:
                        pic_sizes.append(im.size)
                        if im.size[0] < 640:
                            res.warn("整页图片分辨率", "第%d页图片只有 %dx%d，UOS 上放大可能模糊" % (i, im.size[0], im.size[1]))
            except Exception as e:
                missing_media.append("第%d页第%d张图片无法读取：%s" % (i, pi, e))
        # 整页铺满：只对“PPTUOS 整页图片”检查 off=0,0 ext=sldSz
        check_full = full_page if has_timing else pics
        for pic in check_full:
            if pic_name(pic) != "PPTUOS 整页图片":
                continue
            xfrm = pic.find(".//" + A + "xfrm")
            if xfrm is None:
                not_full.append("第%d页图片缺少 a:xfrm" % i)
                continue
            off = xfrm.find(A + "off")
            ext = xfrm.find(A + "ext")
            try:
                ok = (off is not None and ext is not None
                      and int(off.get("x")) == 0 and int(off.get("y")) == 0
                      and int(ext.get("cx")) == cx and int(ext.get("cy")) == cy)
            except Exception:
                ok = False
            if not ok:
                not_full.append("第%d页图片未铺满整页（off/ext 与 sldSz 不一致）" % i)
    if bad_pages:
        res.fail("页面结构（整页图 / 逐形状图 / 链接热区）",
                 "%d 页异常：%s" % (len(bad_pages), "; ".join(bad_pages[:8])))
    else:
        res.ok("页面结构（整页图 / 逐形状图 / 链接热区）", "%d 页结构符合 1.0.4 预期（整页图页 1 张；动画页逐形状 p:pic；链接为透明热区）" % len(slides))
    if text_left:
        res.fail("无残留文字框", "; ".join(text_left[:8]))
    else:
        res.ok("无残留文字框", "slide XML 中没有任何 a:t 文本")
    if missing_media:
        res.fail("图片文件与 r:embed/Content_Types", "; ".join(missing_media[:8]))
    else:
        res.ok("图片文件与 r:embed/Content_Types", "每页图片都在 ppt/media 中且关系、类型声明正确")
    if not_full:
        res.fail("整页图片铺满页面", "; ".join(not_full[:8]))
    elif cx > 0 and cy > 0:
        res.ok("整页图片铺满页面", "off=(0,0)，ext=(%d,%d) EMU（仅整页图片页）" % (cx, cy))
    if pic_sizes:
        res.ok("整页图片可解码", "示例尺寸 %dx%d" % pic_sizes[0])
    # 后备：flatten 时若某页保留原样，引擎会在警告里说明；这里用「残留形状/文字」已经覆盖

    # 固化产物仍保留主题/母版/版式的字体引用：引擎会做一遍重映射，
    # 这里确保 UOS 缺失的 Windows 字体名没有残留（否则 WPS 打开会提示字体缺失/替换）。
    try:
        forbidden, _, _ = load_font_data(assets_dir)
    except Exception:
        forbidden = set()
    if forbidden:
        left = {}
        for part, face in iter_font_refs(zf, ppt_xml_parts(zf)):
            k = norm(face)
            if k in forbidden:
                left.setdefault(k, {"raw": face, "parts": set(), "count": 0})
                left[k]["parts"].add(part)
                left[k]["count"] += 1
        if left:
            detail = "; ".join("%s×%d（%s）" % (v["raw"], v["count"], part_short(sorted(v["parts"])[0]))
                               for _, v in sorted(left.items(), key=lambda kv: -kv[1]["count"])[:8])
            res.fail("固化产物无 Windows 缺失字体名", "%d 个字体仍会在 UOS 上缺失：%s" % (len(left), detail))
        else:
            res.ok("固化产物无 Windows 缺失字体名", "主题/母版/版式中已无映射表里的 Windows 字体名")


# ---------------------------------------------------------------- remap 模式

def load_font_data(assets_dir):
    """返回 (forbidden 集合, uos 可用集合, 原始映射字典)。缺失文件时用兜底列表。"""
    mapping_path = os.path.join(assets_dir, "mapping.json")
    uos_path = os.path.join(assets_dir, "uos_fonts.json")
    forbidden, uos_names, map_from = set(), set(), {}
    try:
        with io.open(mapping_path, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        for item in data.get("mappings") or []:
            if not isinstance(item, dict):
                continue
            frm = item.get("from") or item.get("windows") or item.get("name")
            to = item.get("to") or item.get("replacement") or item.get("uos")
            if isinstance(to, str):
                to = [t.strip() for t in re.split(r"[;,]", to) if t.strip()]
            if isinstance(frm, str) and frm.strip() and isinstance(to, list) and to:
                map_from[norm(frm)] = [str(t) for t in to]
    except Exception:
        for frm in FALLBACK_WINDOWS_FONTS:
            map_from[norm(frm)] = ["(未读取到 mapping.json)"]
    try:
        with io.open(uos_path, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        for item in data.get("fonts") or data.get("uos_fonts") or []:
            if isinstance(item, str):
                uos_names.add(norm(item))
            elif isinstance(item, dict):
                if item.get("name"):
                    uos_names.add(norm(item["name"]))
                for a in item.get("aliases") or []:
                    if isinstance(a, str) and a.strip():
                        uos_names.add(norm(a))
    except Exception:
        pass
    uos_names |= BUILTIN_UOS_ALIASES | METRIC_COMPAT
    forbidden = {k for k in map_from if k not in uos_names}
    return forbidden, uos_names, map_from


def check_remap(zf, res, slides, orig_path, assets_dir, target_single=""):
    names = ppt_xml_parts(zf)
    forbidden, uos_names, map_from = load_font_data(assets_dir)

    seen = {}
    for part, face in iter_font_refs(zf, names):
        seen.setdefault(norm(face), {"raw": face, "parts": set(), "count": 0})
        seen[norm(face)]["parts"].add(part)
        seen[norm(face)]["count"] += 1

    leftover = {k: v for k, v in seen.items() if k in forbidden}
    if leftover:
        detail = "; ".join("%s×%d（%s）" % (v["raw"], v["count"], part_short(next(iter(v["parts"]))))
                           for k, v in sorted(leftover.items(), key=lambda kv: -kv[1]["count"])[:8])
        res.fail("无 Windows 专有字体残留", "%d 个字体仍是 Windows 字体：%s" % (len(leftover), detail))
    else:
        res.ok("无 Windows 专有字体残留", "扫描 %d 个 XML 部件，未发现映射表中的 Windows 字体" % len(names))

    unknown = {k: v for k, v in seen.items()
               if k not in uos_names and k not in forbidden and k != norm(target_single)
               and not all(p.startswith("ppt/theme/") for p in v["parts"])}
    if unknown:
        detail = "; ".join("%s×%d" % (v["raw"], v["count"]) for k, v in sorted(unknown.items())[:8])
        res.warn("未知字体验证", "以下字体既不是 Windows 常见字体、也不在 UOS 清单中（UOS 上可能被替换）：%s" % detail)

    # 固定行距 a:lnSpc/a:spcPts -> a:spcPct（段落前后间距 spcBef/spcAft 里的 spcPts 属正常，不要求转换）
    pts_ln = count_with_parent(zf, names, "spcPts", "lnSpc")
    if pts_ln:
        total = sum(pts_ln.values())
        res.fail("固定磅值行距已转换（a:spcPts→a:spcPct）",
                 "a:lnSpc 下仍残留 %d 处：%s" % (total, ", ".join("%s×%d" % (part_short(k), v)
                                                                 for k, v in sorted(pts_ln.items())[:6])))
    else:
        res.ok("固定磅值行距已转换（a:spcPts→a:spcPct）", "a:lnSpc 下已无 a:spcPts（段落前后间距的 spcPts 保留属正常）")

    # spAutoFit -> noAutofit（引擎只处理 slide/版式/母版/备注）
    autofit_all = count_local(zf, names, "spAutoFit")
    autofit_like = {k: v for k, v in autofit_all.items() if k.startswith(SLIDE_LIKE_PREFIXES)}
    if autofit_like:
        res.fail("自动调整已锁定（spAutoFit→noAutofit）",
                 "; ".join("%s×%d" % (part_short(k), v) for k, v in sorted(autofit_like.items())[:6]))
    else:
        res.ok("自动调整已锁定（spAutoFit→noAutofit）", "幻灯片/版式/母版/备注中无 a:spAutoFit")
    if autofit_all and not autofit_like:
        others = {k: v for k, v in autofit_all.items() if not k.startswith(SLIDE_LIKE_PREFIXES)}
        res.warn("其它部件 spAutoFit", "; ".join("%s×%d" % (part_short(k), v) for k, v in sorted(others.items())[:6]))

    # 主题字体：majorFont/minorFont 的 ea/cs 不应为空（否则中文走系统 fallback）
    empty_theme = []
    for part in names:
        if not part.startswith("ppt/theme/"):
            continue
        try:
            root = parse_xml(zf.read(part))
        except Exception:
            continue
        for tag in ("majorFont", "minorFont"):
            for f in root.iter():
                if not isinstance(f.tag, str) or etree.QName(f).localname != tag:
                    continue
                for child in f:
                    if not isinstance(child.tag, str):
                        continue
                    local = etree.QName(child).localname
                    if local in ("ea", "cs"):
                        if not (child.get("typeface") or "").strip():
                            empty_theme.append("%s 的 %s/%s typeface 为空" % (part, tag, local))
    if empty_theme:
        res.warn("主题中文字体已补齐", "; ".join(empty_theme[:6]))
    else:
        res.ok("主题中文字体已补齐", "theme 的 majorFont/minorFont ea/cs 都有字体名")

    # 正文内容不应被改动：与原件逐页比对 a:t 文本
    if orig_path:
        try:
            with zipfile.ZipFile(orig_path) as zf0:
                slides0 = get_slide_parts(zf0)
                t0 = slide_texts(zf0, slides0)
            t1 = slide_texts(zf, slides)
            if len(t0) != len(t1):
                res.fail("文字内容未被改动", "页数不同，无法比对")
            else:
                diffs = []
                for i, (a, b) in enumerate(zip(t0, t1), 1):
                    if a != b:
                        diffs.append("第%d页（原 %d 段，现 %d 段）" % (i, len(a), len(b)))
                if diffs:
                    res.fail("文字内容未被改动", "以下页面文本有差异：%s" % "; ".join(diffs[:8]))
                else:
                    total = sum(len(x) for x in t0)
                    res.ok("文字内容未被改动", "%d 页共 %d 段文本与原件完全一致" % (len(t0), total))
        except Exception as e:
            res.warn("文字内容未被改动", "无法读取原件：%s" % e)

    # 替换结果抽查：origin 有 Windows 字体时，产物里应出现 UOS 字体（除非全被白名单覆盖）
    info = {"distinct": len(seen), "refs": sum(v["count"] for v in seen.values()),
            "leftover": len(leftover)}
    if not seen:
        res.warn("字体改写生效", "产物中没有任何显式字体引用")
    elif not leftover:
        res.ok("字体引用可读", "共 %d 种字体名" % len(seen))

    # 与原件逐处比对字体引用，统计被替换的处数（按部件分组、同长度才逐处对齐；
    # remap 会在 presentation.xml 里补 a:ea，导致该部件引用数变化，跳过即可）
    if orig_path:
        try:
            with zipfile.ZipFile(orig_path) as zf0:
                refs0 = list(iter_font_refs(zf0, ppt_xml_parts(zf0)))
            refs1 = list(iter_font_refs(zf, names))
            info["orig_refs"] = len(refs0)
            info["orig_distinct"] = len({norm(f) for _, f in refs0})
            by_part0, by_part1 = {}, {}
            for part, face in refs0:
                by_part0.setdefault(part, []).append(norm(face))
            for part, face in refs1:
                by_part1.setdefault(part, []).append(norm(face))
            changed, aligned = 0, 0
            for part, lst0 in by_part0.items():
                lst1 = by_part1.get(part)
                if lst1 is None or len(lst1) != len(lst0):
                    continue
                aligned += 1
                changed += sum(1 for a, b in zip(lst0, lst1) if a != b)
            info["replaced"] = changed if aligned else None
            info["parts_aligned"] = aligned
            info["parts_total"] = len(by_part0)
        except Exception:
            info["replaced"] = None
    return info


def part_short(part):
    if part.startswith("ppt/slides/"):
        return "slide" + part.split("slide")[-1].replace(".xml", "")
    if part.startswith("ppt/theme/"):
        return part.split("/")[-1]
    return part.split("/")[-1]


# ---------------------------------------------------------------- diagnose 模式

def check_diagnose(path, res):
    if not os.path.isfile(path):
        res.fail("诊断报告存在", "找不到文件：%s" % path)
        return
    size = os.path.getsize(path)
    if size < 500:
        res.fail("诊断报告内容非空", "只有 %d 字节，疑似空报告" % size)
    else:
        res.ok("诊断报告内容非空", "%.1f KB" % (size / 1024.0))
    try:
        with io.open(path, "r", encoding="utf-8-sig") as f:
            text = f.read()
    except UnicodeDecodeError as e:
        res.fail("诊断报告是 UTF-8", "解码失败：%s" % e)
        return
    low = text.lower()
    if "<html" not in low:
        res.fail("诊断报告是 HTML", "没找到 <html> 标签")
    elif "</html>" not in low:
        res.warn("诊断报告是 HTML", "有 <html> 但没有 </html>，可能被截断")
    else:
        res.ok("诊断报告是 HTML", "%d 字符" % len(text))
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    if cjk < 100:
        res.warn("诊断报告是中文", "汉字只有 %d 个" % cjk)
    else:
        res.ok("诊断报告是中文", "%d 个汉字" % cjk)
    hits = [k for k in ("字体", "幻灯片", "UOS", "诊断") if k in text]
    if hits:
        res.ok("诊断报告含关键信息", "包含：%s" % "、".join(hits))
    else:
        res.warn("诊断报告含关键信息", "未找到「字体/幻灯片/UOS/诊断」等关键词")


# ---------------------------------------------------------------- fontpack 模式

def find_bash():
    cands = [os.environ.get("PPTUOS_BASH") or "",
             r"C:\msys64\usr\bin\bash.exe",
             r"C:\Program Files\Git\bin\bash.exe",
             r"C:\Program Files\Git\usr\bin\bash.exe"]
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return shutil.which("bash")


def to_msys_path(p):
    p = os.path.abspath(p).replace("\\", "/")
    if re.match(r"^[A-Za-z]:/", p):
        return "/" + p[0].lower() + p[2:]
    return p


def check_fontpack(path, res):
    if not os.path.isdir(path):
        res.fail("字体包目录存在", "找不到目录：%s" % path)
        return
    required = ["install-fonts.sh", "check-fonts.sh", "fonts.conf", "readme.txt",
                "fontpack.manifest.json"]
    missing = [f for f in required if not os.path.isfile(os.path.join(path, f))]
    if missing:
        res.fail("字体包文件齐全", "缺少：%s" % ", ".join(missing))
    else:
        res.ok("字体包文件齐全", "install-fonts.sh / check-fonts.sh / fonts.conf / readme.txt / manifest")
    fonts_dir = os.path.join(path, "fonts")
    if not os.path.isdir(fonts_dir):
        res.fail("fonts 子目录存在", "缺少 fonts/ 目录")
        font_files = []
    else:
        font_files = [f for f in os.listdir(fonts_dir)
                      if os.path.splitext(f)[1].lower() in (".ttf", ".ttc", ".otf", ".otc")]
        if font_files:
            res.ok("包含字体文件", "%d 个字体文件：%s" % (len(font_files), ", ".join(sorted(font_files)[:5])))
        else:
            res.warn("包含字体文件", "fonts/ 里没有字体文件（可能字体都 UOS 自带，或本机找不到字体）")

    # manifest
    manifest = None
    mp = os.path.join(path, "fontpack.manifest.json")
    if os.path.isfile(mp):
        try:
            with io.open(mp, "r", encoding="utf-8-sig") as f:
                manifest = json.load(f)
            res.ok("manifest 是合法 JSON", "fonts=%d, missing=%d, skipped=%d" % (
                len(manifest.get("fonts") or []), len(manifest.get("missing") or []),
                len(manifest.get("skipped") or [])))
        except Exception as e:
            res.fail("manifest 是合法 JSON", "解析失败：%s" % e)
    if manifest:
        bad = []
        for item in manifest.get("fonts") or []:
            rel = (item or {}).get("file") or ""
            fp = os.path.join(path, rel.replace("/", os.sep)) if rel else ""
            if not rel or not os.path.isfile(fp):
                bad.append("manifest 记录的字体文件不存在：%r" % rel)
            else:
                size = (item or {}).get("size")
                if isinstance(size, int) and size > 0 and os.path.getsize(fp) != size:
                    bad.append("%s 大小不符（manifest %d，实际 %d）" % (rel, size, os.path.getsize(fp)))
        if bad:
            res.fail("manifest 与文件一致", "; ".join(bad[:6]))
        else:
            res.ok("manifest 与文件一致", "所有字体文件都在包里且大小一致")

    # 脚本：UTF-8 无 BOM、LF、无未替换占位符、bash -n
    bash = find_bash()
    for name in ("install-fonts.sh", "check-fonts.sh"):
        fp = os.path.join(path, name)
        if not os.path.isfile(fp):
            continue
        raw = open(fp, "rb").read()
        problems = []
        if raw.startswith(b"\xef\xbb\xbf"):
            problems.append("带 UTF-8 BOM")
        if b"\r\n" in raw:
            problems.append("含 CRLF 换行")
        try:
            text = raw.decode("utf-8")
        except UnicodeDecodeError:
            problems.append("不是 UTF-8")
            text = ""
        if "@@" in text:
            problems.append("仍有未替换的占位符 @@…@@")
        if problems:
            res.fail("%s 格式" % name, "，".join(problems))
        else:
            res.ok("%s 格式" % name, "UTF-8 无 BOM、LF 换行、无占位符")
        if bash and text:
            try:
                proc = subprocess.run([bash, "-n", to_msys_path(fp)], capture_output=True,
                                      text=True, timeout=60)
                if proc.returncode == 0:
                    res.ok("%s 语法（bash -n）" % name, "通过")
                else:
                    res.fail("%s 语法（bash -n）" % name, (proc.stderr or proc.stdout or "").strip()[:600])
            except Exception as e:
                res.warn("%s 语法（bash -n）" % name, "无法执行 bash：%s" % e)

    # fonts.conf
    fcp = os.path.join(path, "fonts.conf")
    if os.path.isfile(fcp):
        try:
            with io.open(fcp, "r", encoding="utf-8-sig") as f:
                fc = f.read()
            if "<fontconfig" in fc and "</fontconfig>" in fc:
                res.ok("fonts.conf 结构", "包含 fontconfig 根元素")
            else:
                res.fail("fonts.conf 结构", "缺少 <fontconfig> 根元素")
        except Exception as e:
            res.fail("fonts.conf 结构", "读取失败：%s" % e)

    # readme
    rp = os.path.join(path, "readme.txt")
    if os.path.isfile(rp):
        try:
            with io.open(rp, "r", encoding="utf-8-sig") as f:
                rd = f.read()
            if len(rd) < 200:
                res.warn("readme.txt 内容", "只有 %d 字符" % len(rd))
            elif "install-fonts.sh" in rd:
                res.ok("readme.txt 内容", "%d 字符，含安装说明" % len(rd))
            else:
                res.warn("readme.txt 内容", "没有提到 install-fonts.sh")
        except Exception as e:
            res.warn("readme.txt 内容", "读取失败：%s" % e)


# ---------------------------------------------------------------- MAD 像素对比

def render_pages(helper, pptx, out_dir, width, height, max_pages=0):
    """调用 test/render_pptx.ps1；成功返回 [(index, path)]，失败抛 RuntimeError。"""
    ps = shutil.which("powershell") or shutil.which("pwsh")
    if not ps:
        raise RuntimeError("找不到 powershell.exe")
    cmd = [ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", helper,
           "-Pptx", pptx, "-OutDir", out_dir,
           "-Width", str(width), "-Height", str(height)]
    if max_pages:
        cmd += ["-MaxPages", str(max_pages)]
    last_msg = ""
    for attempt in range(3):
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                              errors="replace", timeout=600)
        pages = []
        for line in (proc.stdout or "").splitlines():
            if line.startswith("RENDER\t"):
                parts = line.split("\t")
                if len(parts) >= 3 and os.path.isfile(parts[2]):
                    pages.append((int(parts[1]), parts[2]))
        if proc.returncode == 0 and pages:
            pages.sort()
            return pages
        msg = (proc.stderr or proc.stdout or "").strip().splitlines()
        last_msg = msg[-1] if msg else ("render_pptx.ps1 退出码 %d" % proc.returncode)
        # 残留的无窗口 POWERPNT / 上一次 Quit 未完成会让 COM 类工厂短暂不可用：
        # 800706b5 The interface is unknown / 80080005 Server execution failed / RPC_E_*
        if attempt < 2 and any(k in last_msg for k in ("800706b5", "80080005", "80010108", "800706ba", "RENDER-FAIL")):
            time.sleep(3.0 * (attempt + 1))
            continue
        break
    raise RuntimeError(last_msg)


def mad_between(orig_path, out_path, helper, res, threshold=2.0, max_pages=0):
    if Image is None or np is None:
        res.warn("像素对比（MAD）", "缺少 Pillow/numpy，跳过")
        return None
    if not helper or not os.path.isfile(helper):
        res.warn("像素对比（MAD）", "找不到 test/render_pptx.ps1，跳过")
        return None
    with zipfile.ZipFile(orig_path) as z:
        cx, cy = slide_size(z)
    if cx <= 0 or cy <= 0:
        cx, cy = 12192000, 6858000
    # 尽量按固化产物里整页图片的原始像素宽度渲染，避免把 220dpi 的图片缩到 1600px 后
    # 因重采样/抗锯齿差异误判（密集小字页面尤其明显）。
    width = 1600
    try:
        with zipfile.ZipFile(out_path) as z:
            for name in z.namelist():
                if name.startswith("ppt/media/") and posixpath.splitext(name)[1].lower() in (".png", ".jpg", ".jpeg"):
                    if Image is not None:
                        im = Image.open(io.BytesIO(z.read(name)))
                        width = max(width, im.size[0])
    except Exception:
        pass
    width = max(640, min(width, 4096))
    height = max(240, int(round(width * cy / float(cx))))
    tmp = tempfile.mkdtemp(prefix="pptuos_mad_")
    try:
        try:
            p0 = render_pages(helper, orig_path, os.path.join(tmp, "orig"), width, height, max_pages)
            p1 = render_pages(helper, out_path, os.path.join(tmp, "out"), width, height, max_pages)
        except Exception as e:
            res.warn("像素对比（MAD）", "本机无法用 PowerPoint 渲染，已跳过：%s" % e)
            return None
        n = min(len(p0), len(p1))
        if n == 0:
            res.warn("像素对比（MAD）", "没有可比对的页面")
            return None
        diffs, worst, worst_page = [], 0.0, 0
        for (i, a), (j, b) in zip(p0[:n], p1[:n]):
            im0 = Image.open(a).convert("RGB")
            im1 = Image.open(b).convert("RGB")
            if im0.size != im1.size:
                im1 = im1.resize(im0.size, Image.LANCZOS)
            arr0 = np.asarray(im0, dtype=np.int16)
            arr1 = np.asarray(im1, dtype=np.int16)
            d = float(np.mean(np.abs(arr0 - arr1)))
            diffs.append(d)
            if d > worst:
                worst, worst_page = d, i
        mean = sum(diffs) / len(diffs)
        info = {"mean": round(mean, 3), "max": round(worst, 3), "max_page": worst_page,
                "pages": n, "threshold": threshold, "per_page": [round(d, 3) for d in diffs]}
        if mean < threshold:
            res.ok("像素对比（MAD < %.1f）" % threshold,
                   "平均绝对差 %.3f，最大 %.3f（第 %d 页），共 %d 页" % (mean, worst, worst_page, n))
        else:
            res.fail("像素对比（MAD < %.1f）" % threshold,
                     "平均绝对差 %.3f 超过阈值，最大 %.3f（第 %d 页），共 %d 页" % (mean, worst, worst_page, n))
        return info
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------------------------------------------------------- 模式识别

def detect_mode(path):
    if os.path.isdir(path):
        return "fontpack"
    low = path.lower()
    if low.endswith((".html", ".htm")):
        return "diagnose"
    if low.endswith(".pptx"):
        try:
            with zipfile.ZipFile(path) as zf:
                slides = get_slide_parts(zf)
                if not slides:
                    return "remap"
                flat = True
                for part in slides:
                    try:
                        root = parse_xml(zf.read(part))
                    except Exception:
                        flat = False
                        break
                    spTree = root.find(P + "cSld/" + P + "spTree")
                    if spTree is None:
                        flat = False
                        break
                    pics = [c for c in spTree if isinstance(c.tag, str)
                            and etree.QName(c).localname == "pic"]
                    texts = root.findall(".//" + A + "t")
                    others = [c for c in spTree if isinstance(c.tag, str)
                              and etree.QName(c).localname not in ("nvGrpSpPr", "grpSpPr", "pic")]
                    if len(pics) != 1 or texts or others:
                        flat = False
                        break
                return "flatten" if flat else "remap"
        except Exception:
            return None
    return None


# ---------------------------------------------------------------- main

def main(argv):
    setup_console_utf8()
    here = os.path.dirname(os.path.abspath(__file__))
    root = os.path.dirname(here)
    ap = argparse.ArgumentParser(description="PPTUOS 产物校验：pptx / 字体包 / 诊断报告")
    ap.add_argument("--pptx", required=True, help="要校验的产物（pptx 文件、字体包目录或诊断报告 html）")
    ap.add_argument("--orig", help="原始 pptx，用于页数/文本/像素对比")
    ap.add_argument("--mode", choices=["flatten", "remap", "fontpack", "diagnose"],
                    help="不填则按文件类型和内容自动识别")
    ap.add_argument("--report", help="把结果写成 JSON 报告（供 qa.ps1 汇总）")
    ap.add_argument("--assets", default=os.path.join(root, "assets"), help="assets 目录（读 mapping.json）")
    ap.add_argument("--no-com", action="store_true", help="不做 PowerPoint 渲染对比")
    ap.add_argument("--mad", type=float, default=2.0, help="flatten 的 MAD 阈值，默认 2.0")
    ap.add_argument("--mad-pages", type=int, default=0, help="MAD 最多比对几页，0=全部")
    ap.add_argument("--render-ps1", default=os.path.join(here, "render_pptx.ps1"),
                    help="PowerPoint 渲染脚本路径")
    args = ap.parse_args(argv)

    path = os.path.abspath(args.pptx)
    if not os.path.exists(path):
        sys.stderr.write("找不到产物：%s\n" % path)
        return 2
    mode = args.mode or detect_mode(path)
    if not mode:
        sys.stderr.write("无法判断产物类型（不是 pptx/字体包目录/诊断报告）：%s\n" % path)
        return 2
    orig = os.path.abspath(args.orig) if args.orig else None
    if orig and not os.path.isfile(orig):
        sys.stderr.write("找不到原始文件：%s\n" % orig)
        return 2

    res = Result()
    stats = {"mode": mode, "file": path, "orig": orig, "pages": 0, "mad": None}
    label = {"flatten": "排版固化", "remap": "字体映射", "fontpack": "字体随行包",
             "diagnose": "诊断"}[mode]

    if mode == "fontpack":
        check_fontpack(path, res)
    elif mode == "diagnose":
        check_diagnose(path, res)
    else:
        try:
            zf = zipfile.ZipFile(path)
        except Exception as e:
            sys.stderr.write("无法以 zip 打开 %s：%s\n" % (path, e))
            return 2
        with zf:
            check_zip(zf, res)
            slides, pages = check_pages(zf, res, orig)
            stats["pages"] = pages
            check_open_with_python_pptx(path, res, pages)
            size = slide_size(zf)
            stats["slide_size"] = {"cx": size[0], "cy": size[1]}
            if mode == "flatten":
                check_flatten(zf, res, slides, size, orig, args.assets)
            else:
                stats["fonts"] = check_remap(zf, res, slides, orig, args.assets)
            if mode == "flatten" and orig and not args.no_com:
                info = mad_between(orig, path, args.render_ps1, res, args.mad, args.mad_pages)
                stats["mad"] = info
        if mode == "flatten" and not orig:
            res.warn("像素对比（MAD）", "未提供 --orig，跳过渲染对比")

    counts = res.counts()
    print("== PPTUOS 产物校验 ==")
    print("   产物：%s" % path)
    print("   模式：%s（%s）" % (label, "自动识别" if not args.mode else "指定"))
    if orig:
        print("   原件：%s" % orig)
    for c in res.checks:
        mark = {"PASS": "[PASS]", "WARN": "[警告]", "FAIL": "[失败]"}[c["level"]]
        line = "   %s %s" % (mark, c["name"])
        if c["detail"]:
            line += "：" + c["detail"]
        print(line)
    verdict = "PASS" if res.passed else "FAIL"
    print("结果：%s（%d 通过，%d 警告，%d 失败）" % (verdict, counts["PASS"], counts["WARN"], counts["FAIL"]))

    report = {"file": path, "orig": orig, "mode": mode, "pass": res.passed,
              "counts": counts, "pages": stats["pages"], "stats": stats,
              "checks": res.checks}
    if args.report:
        out = os.path.abspath(args.report)
        d = os.path.dirname(out)
        if d:
            os.makedirs(d, exist_ok=True)
        with io.open(out, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        print("   报告：%s" % out)
    return 0 if res.passed else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
