#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPTUOS 资产自检：assets/mapping.json、assets/uos_fonts.json、assets/help.txt
（以及可选的 docs/帮助文本.md）。

检查项：
  1. JSON 能正常解析（UTF-8；允许带 BOM），无重复的 from 键；
  2. mapping.json：每条映射结构合法（from 字符串、to 非空字符串数组、confidence 合法、note 字符串）；
  3. uos_fonts.json：每个字体有 name/aliases/category/availability，category 只能是 黑体/宋体/等宽/西文；
  4. 交叉校验：每条映射的每个候选字体都必须出现在 uos_fonts 的 name 或 aliases 中
     （引擎 FontCatalog 用「规范化后精确匹配」判断字体是否可用，缺一个就会误判为缺字体）；
     mapping.json 里的 uosFonts 规范名清单也必须在 uos_fonts 中出现；
  5. help.txt / 帮助文本.md：≤3KB(3072 字节)、UTF-8 可解码、含中文、不含 Markdown 记号。

用法：
  python test/check_assets.py
  python test/check_assets.py --assets PPTUOS/assets --docs PPTUOS/docs
退出码：0 全部通过（可能有警告）；1 有错误。
"""
import argparse
import io
import json
import os
import sys

MAX_HELP_BYTES = 3072
CONFIDENCE = {"high", "medium", "low"}
CATEGORIES = {"黑体", "宋体", "等宽", "西文"}

ERRORS = []
WARNINGS = []


def setup_console_utf8():
    """Windows 控制台默认 GBK 代码页，中文会乱码；尽量切到 UTF-8，失败则忽略。"""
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


def err(msg):
    ERRORS.append(msg)


def warn(msg):
    WARNINGS.append(msg)


def norm(s):
    """与引擎 FontCatalog.Normalize 对齐：去空白、连续空白压成一个、转小写。"""
    return " ".join(str(s).split()).lower()


def read_json(path, label):
    if not os.path.isfile(path):
        err("%s 不存在：%s" % (label, path))
        return None
    try:
        with io.open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except json.JSONDecodeError as e:
        err("%s 不是合法 JSON：%s（行 %s 列 %s）" % (label, path, e.lineno, e.colno))
        return None
    except UnicodeDecodeError as e:
        err("%s 不是 UTF-8 编码：%s（%s）" % (label, path, e))
        return None


def load_mapping(path):
    data = read_json(path, "mapping.json")
    if data is None:
        return None
    if not isinstance(data, dict):
        err("mapping.json 顶层必须是对象")
        return None
    mappings = data.get("mappings")
    if not isinstance(mappings, list) or not mappings:
        err("mapping.json 缺少非空的 mappings 数组")
        return None
    seen = {}
    entries = []
    for i, item in enumerate(mappings):
        tag = "mappings[%d]" % i
        if not isinstance(item, dict):
            err("%s 必须是对象" % tag)
            continue
        frm = item.get("from") or item.get("windows") or item.get("name")
        to = item.get("to") or item.get("replacement") or item.get("uos")
        if isinstance(to, str):
            to = [p.strip() for p in to.replace(";", ",").split(",") if p.strip()]
        if not isinstance(frm, str) or not frm.strip():
            err("%s 缺少 from" % tag)
            continue
        if not isinstance(to, list) or not to:
            err("%s（%s）to 必须是非空数组/字符串" % (tag, frm))
            continue
        bad = [t for t in to if not isinstance(t, str) or not t.strip()]
        if bad:
            err("%s（%s）to 含非法项：%r" % (tag, frm, bad))
            to = [t for t in to if isinstance(t, str) and t.strip()]
            if not to:
                continue
        conf = str(item.get("confidence") or item.get("risk") or "medium").lower()
        if conf not in CONFIDENCE:
            err("%s（%s）confidence=%r，应为 high/medium/low" % (tag, frm, conf))
        note = item.get("note", "")
        if not isinstance(note, str):
            err("%s（%s）note 不是字符串" % (tag, frm))
            note = ""
        key = norm(frm)
        if key in seen:
            warn("mapping.json 重复的 from：%s（第 %d 条，首条第 %d 条）" % (frm, i, seen[key]))
        else:
            seen[key] = i
        entries.append({"from": frm, "to": [t.strip() for t in to], "confidence": conf})
    return {"raw": data, "entries": entries}


def load_uos_fonts(path):
    data = read_json(path, "uos_fonts.json")
    if data is None:
        return None
    if not isinstance(data, dict):
        err("uos_fonts.json 顶层必须是对象")
        return None
    fonts = data.get("fonts")
    if fonts is None:
        fonts = data.get("uos_fonts")
    if not isinstance(fonts, list) or not fonts:
        err("uos_fonts.json 缺少非空的 fonts 数组")
        return None
    names = []
    alias_set = set()
    for i, item in enumerate(fonts):
        tag = "fonts[%d]" % i
        if isinstance(item, str):
            if not item.strip():
                err("%s 为空字符串" % tag)
                continue
            names.append(item.strip())
            alias_set.add(norm(item))
            continue
        if not isinstance(item, dict):
            err("%s 必须是对象或字符串" % tag)
            continue
        name = item.get("name")
        if not isinstance(name, str) or not name.strip():
            err("%s 缺少 name" % tag)
            continue
        name = name.strip()
        names.append(name)
        alias_set.add(norm(name))
        aliases = item.get("aliases", [])
        if isinstance(aliases, str):
            aliases = [aliases]
        if not isinstance(aliases, list):
            err("%s（%s）aliases 必须是数组" % (tag, name))
            aliases = []
        for a in aliases:
            if isinstance(a, str) and a.strip():
                alias_set.add(norm(a))
            else:
                warn("%s（%s）aliases 含空/非字符串项" % (tag, name))
        cat = item.get("category")
        if cat not in CATEGORIES:
            err("%s（%s）category=%r，应为 黑体/宋体/等宽/西文" % (tag, name, cat))
        if not isinstance(item.get("availability"), str) or not item["availability"].strip():
            warn("%s（%s）缺少 availability（可写 预装/需安装）" % (tag, name))
        notes = item.get("notes")
        if notes is not None and not isinstance(notes, str):
            err("%s（%s）notes 不是字符串" % (tag, name))
    return {"raw": data, "names": names, "known": alias_set}


# 引擎内置的别名（FontCatalog._uosAliases），作为交叉校验的补充允许项
BUILTIN_ALIASES = {
    "source han sans cn": "思源黑体",
    "source han sans sc": "思源黑体",
    "source han serif cn": "思源宋体",
    "source han serif sc": "思源宋体",
    "noto sans cjk sc": "思源黑体",
    "noto serif cjk sc": "思源宋体",
    "wenquanyi micro hei": "文泉驿微米黑",
    "wenquanyi zen hei": "文泉驿正黑",
    "wenquanyi zen hei mono": "文泉驿等宽正黑",
}


def check_cross(mapping, uos):
    known = uos["known"]
    missing = []
    for e in mapping["entries"]:
        for target in e["to"]:
            k = norm(target)
            if k in known:
                continue
            if k in BUILTIN_ALIASES:
                continue
            missing.append((e["from"], target))
    if missing:
        for frm, target in missing:
            err("映射目标不在 UOS 字体清单中：%s -> %s" % (frm, target))
    canon = mapping["raw"].get("uosFonts")
    if canon is not None:
        if not isinstance(canon, list):
            err("mapping.json 的 uosFonts 必须是数组")
        else:
            for name in canon:
                if not isinstance(name, str):
                    err("mapping.json 的 uosFonts 含非字符串项：%r" % (name,))
                elif norm(name) not in known and norm(name) not in BUILTIN_ALIASES:
                    warn("mapping.json uosFonts 中的 %s 未在 uos_fonts.json 出现" % name)


def check_help(path, label):
    if not os.path.isfile(path):
        warn("%s 不存在（GUI 帮助会显示空内容）：%s" % (label, path))
        return None
    size = os.path.getsize(path)
    if size > MAX_HELP_BYTES:
        err("%s 超过 3KB：%d 字节（上限 %d）" % (label, size, MAX_HELP_BYTES))
    elif size == 0:
        err("%s 为空文件" % label)
    try:
        with io.open(path, "r", encoding="utf-8-sig") as f:
            text = f.read()
    except UnicodeDecodeError as e:
        err("%s 不是 UTF-8 编码：%s" % (label, e))
        return None
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    if cjk < 200:
        warn("%s 中文内容偏少（%d 个汉字），请确认是中文帮助" % (label, cjk))
    bad_tokens = ["**", "##", "```", "](", "- [", "| ---", "__", "&nbsp;", "<br"]
    hits = [t for t in bad_tokens if t in text]
    if hits:
        err("%s 含 Markdown/HTML 记号：%s（应为纯文本）" % (label, ", ".join(hits)))
    if "\t" in text:
        warn("%s 含制表符，建议用空格" % label)
    return {"size": size, "cjk": cjk, "lines": text.count("\n") + 1}


def main(argv):
    setup_console_utf8()
    ap = argparse.ArgumentParser(description="PPTUOS 资产自检（映射表/UOS 字体清单/帮助文本）")
    here = os.path.dirname(os.path.abspath(__file__))
    root = os.path.dirname(here)
    ap.add_argument("--assets", default=os.path.join(root, "assets"), help="assets 目录")
    ap.add_argument("--docs", default=os.path.join(root, "docs"), help="docs 目录")
    args = ap.parse_args(argv)

    mapping = load_mapping(os.path.join(args.assets, "mapping.json"))
    uos = load_uos_fonts(os.path.join(args.assets, "uos_fonts.json"))
    if mapping and uos:
        check_cross(mapping, uos)

    help_info = check_help(os.path.join(args.assets, "help.txt"), "help.txt")
    md_info = check_help(os.path.join(args.docs, "帮助文本.md"), "docs/帮助文本.md")

    print("PPTUOS 资产自检")
    print("  assets 目录: %s" % os.path.abspath(args.assets))
    if mapping:
        froms = len(mapping["entries"])
        targets = sorted({t for e in mapping["entries"] for t in e["to"]})
        by_conf = {}
        for e in mapping["entries"]:
            by_conf[e["confidence"]] = by_conf.get(e["confidence"], 0) + 1
        print("  mapping.json : %d 条映射, %d 个不同目标字体 (%s)" % (
            froms, len(targets),
            ", ".join("%s=%d" % (k, by_conf[k]) for k in ("high", "medium", "low") if k in by_conf)))
    if uos:
        print("  uos_fonts.json: %d 个字体条目, %d 个可匹配名称（含别名）" % (
            len(uos["names"]), len(uos["known"])))
    if help_info:
        print("  help.txt     : %d 字节, %d 汉字, %d 行（上限 %d 字节）" % (
            help_info["size"], help_info["cjk"], help_info["lines"], MAX_HELP_BYTES))
    if md_info:
        print("  docs/帮助文本.md: %d 字节, %d 汉字, %d 行（上限 %d 字节）" % (
            md_info["size"], md_info["cjk"], md_info["lines"], MAX_HELP_BYTES))

    for w in WARNINGS:
        print("  [警告] %s" % w)
    if ERRORS:
        for e in ERRORS:
            print("  [错误] %s" % e)
        print("结果：FAIL（%d 个错误，%d 个警告）" % (len(ERRORS), len(WARNINGS)))
        return 1
    print("结果：PASS（%d 个警告）" % len(WARNINGS))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
