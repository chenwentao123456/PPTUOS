#!/bin/bash
# =====================================================================
#  PPTUOS 字体随行包 —— 本机字体检查脚本
#  用途：列出本机已安装的字体家族，并对照本包提供的字体是否已安装。
#  生成时间：@@GENERATED@@
#  本包字体文件数：@@FONT_COUNT@@
#
#  用法：
#    bash check-fonts.sh
#
#  输出说明：
#    * 以 # 开头的行为注释 / 标题，可忽略；
#    * 【一】中每个非空行是一个字体家族名，可直接另存为 UOS 字体清单，
#      在 PPTUOS 图形界面中用「导入 UOS 字体清单」导入；
#    * 本脚本只读，不修改系统，退出码恒为 0。
# =====================================================================

DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" && pwd)"
GENERATED="@@GENERATED@@"
FONT_COUNT=@@FONT_COUNT@@

FONT_FILES=(
@@FONT_FILES@@
)

FONT_NAMES=(
@@FONT_NAMES@@
)

say() { printf '%s\n' "$*"; }

TARGET=""
if [ -n "${XDG_DATA_HOME:-}" ]; then
    TARGET="${XDG_DATA_HOME%/}/fonts/pptuos"
elif [ -n "${HOME:-}" ]; then
    TARGET="$HOME/.local/share/fonts/pptuos"
fi

say "# ============================================================"
say "#  PPTUOS 字体检查（本机已安装字体 / 本包字体对照）"
say "#  生成时间：$GENERATED"
say "#  本包字体文件数：$FONT_COUNT"
say "#  本包安装目录：$TARGET"
say "# ============================================================"
say ""
say "# 【一】本机已安装字体家族"
say "#   以下每行一个字体家族名（来自 fc-list : family，去重排序），"
say "#   可直接作为「UOS 字体清单」导入 PPTUOS。"
say ""

if command -v fc-list >/dev/null 2>&1; then
    fc-list : family 2>/dev/null \
        | tr ',' '\n' \
        | sed 's/^[[:space:]]*//; s/[[:space:]]*$//' \
        | grep -v '^$' \
        | sort -u
else
    say "# 未找到 fc-list（fontconfig 未安装），以下按字体文件名推断（仅供参考）："
    for d in "${HOME:-/root}/.fonts" /usr/share/fonts /usr/local/share/fonts; do
        [ -d "$d" ] || continue
        find "$d" -maxdepth 4 -type f \( -iname '*.ttf' -o -iname '*.ttc' -o -iname '*.otf' -o -iname '*.otc' \) 2>/dev/null
    done | while read -r f; do
        basename "$f" | sed 's/\.[^.]*$//'
    done | sort -u
fi

say ""
say "# 【二】本包提供的字体是否已安装"
say ""

FC_LIST_DUMP=""
if command -v fc-list >/dev/null 2>&1; then
    FC_LIST_DUMP="$(fc-list 2>/dev/null || true)"
fi

# 判断字体家族名在本机是否可见（fc-list 命中，或 fc-match 解析到本包安装目录）
font_visible() {
    local name="$1"
    if [ -n "$FC_LIST_DUMP" ] && printf '%s\n' "$FC_LIST_DUMP" | grep -qiF -- "$name"; then
        return 0
    fi
    if command -v fc-match >/dev/null 2>&1; then
        local matched
        matched="$(fc-match -f '%{file}' -- "$name" 2>/dev/null || true)"
        if [ -n "$TARGET" ]; then
            case "$matched" in
                "$TARGET"/*) return 0 ;;
            esac
        fi
    fi
    return 1
}

if [ "${#FONT_NAMES[@]}" -eq 0 ]; then
    say "# 本包没有登记任何字体名（生成时未在 Windows 上定位到字体）。"
else
    missing=0
    total=0
    installed=0
    unknown=0
    if [ -z "$FC_LIST_DUMP" ] && ! command -v fc-match >/dev/null 2>&1; then
        for name in "${FONT_NAMES[@]}"; do
            [ -n "$name" ] || continue
            total=$((total + 1))
            say "# [未知]   $name（无 fc-list / fc-match，无法自动校验）"
            unknown=$((unknown + 1))
        done
    else
        for name in "${FONT_NAMES[@]}"; do
            [ -n "$name" ] || continue
            total=$((total + 1))
            if font_visible "$name"; then
                say "# [已安装] $name"
                installed=$((installed + 1))
            else
                say "# [缺失]   $name"
                missing=$((missing + 1))
            fi
        done
    fi
    say ""
    say "# 统计：本包提供 $total 个字体名；已安装 $installed 个；缺失 $missing 个；无法判断 $unknown 个。"
    if [ "$missing" -gt 0 ]; then
        say "# 缺失的字体请在本目录执行：bash install-fonts.sh 安装后重新检查。"
    fi
fi

say ""
say "# 提示：若 WPS / LibreOffice 仍显示替换后的字体，请注销并重新登录后再试。"
exit 0
