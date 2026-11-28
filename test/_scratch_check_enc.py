# -*- coding: utf-8 -*-
"""临时诊断脚本：找出 XML 声明编码与实际字节不符的部件。用完即删。"""
import re
import sys
import zipfile

ENC_RE = re.compile(rb"""^\s*<\?xml[^>]*encoding=["']([^"']+)["']""")


def main(path):
    z = zipfile.ZipFile(path)
    bad = []
    for n in z.namelist():
        if not n.lower().endswith(".xml"):
            continue
        d = z.read(n)
        m = ENC_RE.match(d)
        if not m:
            continue
        enc = m.group(1).decode("ascii", "replace").lower()
        is_wide = d.startswith(b"\xff\xfe") or d.startswith(b"\xfe\xff") or d.lstrip().startswith(b"\x00<")
        if enc in ("utf-16", "utf-16le", "utf-16be", "utf-32") and not is_wide:
            bad.append((n, enc))
    print("mislabeled parts: %d / %d xml" % (len(bad), sum(1 for n in z.namelist() if n.lower().endswith(".xml"))))
    for n, e in bad:
        print("  %s  declared=%s" % (n, e))


if __name__ == "__main__":
    main(sys.argv[1])
