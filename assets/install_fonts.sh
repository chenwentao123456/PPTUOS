#!/bin/bash
# =====================================================================
#  PPTUOS 字体随行包 —— 字体安装脚本
#  适用：统信 UOS / deepin / 通用 Linux（fontconfig 桌面环境）
#  生成时间：@@GENERATED@@
#  本包字体文件数：@@FONT_COUNT@@
#
#  用法：
#    bash install-fonts.sh              安装字体（当前用户，无需 root）
#    bash install-fonts.sh --uninstall  卸载本包字体
#    bash install-fonts.sh --help       显示帮助
#
#  说明：字体安装到当前用户的字体目录（默认 ~/.local/share/fonts/pptuos），
#        不影响系统其他用户；安装后自动刷新 fontconfig 缓存。
# =====================================================================

DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" && pwd)"
GENERATED="@@GENERATED@@"
FONT_COUNT=@@FONT_COUNT@@

# 本包提供的字体文件（相对本脚本所在目录，已由 PPTUOS 替换为真实路径）
FONT_FILES=(
@@FONT_FILES@@
)

# 本包提供的字体家族名（用于安装后校验）
FONT_NAMES=(
@@FONT_NAMES@@
)

TARGET=""
COPIED_OK=0
FAILED_COUNT=0
VERIFIED_OK=0
VERIFIED_TOTAL=0
FAILED_ITEMS=()

if [ -t 1 ]; then
    C_BLUE=$'\033[34m'
    C_GREEN=$'\033[32m'
    C_RED=$'\033[31m'
    C_YELLOW=$'\033[33m'
    C_RESET=$'\033[0m'
else
    C_BLUE=""
    C_GREEN=""
    C_RED=""
    C_YELLOW=""
    C_RESET=""
fi

say()  { printf '%s\n' "$*"; }
ok()   { say "  ${C_GREEN}[成功]${C_RESET} $*"; }
warn() { say "  ${C_YELLOW}[提示]${C_RESET} $*"; }
fail() { say "  ${C_RED}[失败]${C_RESET} $*"; }

resolve_target() {
    if [ -n "${XDG_DATA_HOME:-}" ]; then
        TARGET="${XDG_DATA_HOME%/}/fonts/pptuos"
    elif [ -n "${HOME:-}" ]; then
        TARGET="$HOME/.local/share/fonts/pptuos"
    else
        fail "无法确定当前用户主目录（HOME 未设置）。"
        warn "请先设置 HOME 或 XDG_DATA_HOME，例如：export HOME=/home/用户名"
        exit 3
    fi
}

refresh_cache() {
    local target="$1"
    say ""
    say "${C_BLUE}== 刷新字体缓存 ==${C_RESET}"
    if command -v fc-cache >/dev/null 2>&1; then
        if fc-cache -f "$target" 2>/dev/null; then
            ok "字体缓存已刷新（fc-cache -f）。"
        else
            warn "fc-cache 返回非零，字体文件已复制，通常仍可被识别。"
            warn "可稍后手动执行：fc-cache -f \"$target\""
        fi
    else
        warn "未找到 fc-cache（fontconfig 可能未安装），无法自动刷新缓存。"
        warn "请安装 fontconfig：sudo apt install fontconfig（UOS / deepin）"
        warn "或注销后重新登录，让桌面环境重新扫描用户字体目录。"
    fi
}

# 判断某个字体家族名在本机是否可见：
#   1) fc-list 全局输出中包含该名字；
#   2) 或 fc-match 把该名字解析到本包安装目录下的字体文件。
font_visible() {
    local name="$1"
    if [ -n "${FC_LIST_DUMP:-}" ] && printf '%s\n' "$FC_LIST_DUMP" | grep -qiF -- "$name"; then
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

verify_fonts() {
    say ""
    say "${C_BLUE}== 校验字体是否已安装并可见 ==${C_RESET}"

    FC_LIST_DUMP=""
    if command -v fc-list >/dev/null 2>&1; then
        FC_LIST_DUMP="$(fc-list 2>/dev/null || true)"
    fi

    if [ -z "$FC_LIST_DUMP" ]; then
        warn "本机没有可用的 fc-list（fontconfig 未安装），跳过字体家族校验。"
        warn "字体文件已复制到：$TARGET"
        warn "可执行 ls -l \"$TARGET\" 查看；安装 fontconfig 后重新运行本脚本即可校验。"
        return 0
    fi

    local name
    for name in "${FONT_NAMES[@]}"; do
        [ -n "$name" ] || continue
        VERIFIED_TOTAL=$((VERIFIED_TOTAL + 1))
        if font_visible "$name"; then
            ok "字体可见：$name"
            VERIFIED_OK=$((VERIFIED_OK + 1))
        else
            fail "字体不可见：$name"
            FAILED_ITEMS+=("$name（fontconfig 未识别）")
        fi
    done
}

print_summary() {
    say ""
    say "--------------------------------------------------------------------------------"
    say "字体文件复制成功：$COPIED_OK 个"
    say "目标目录：$TARGET"
    if [ "$FAILED_COUNT" -gt 0 ]; then
        say "复制/安装失败：$FAILED_COUNT 个"
    fi
    if [ "$VERIFIED_TOTAL" -gt 0 ]; then
        say "字体家族校验通过：$VERIFIED_OK / $VERIFIED_TOTAL"
    fi

    if [ "$FAILED_COUNT" -eq 0 ] && { [ "$VERIFIED_TOTAL" -eq 0 ] || [ "$VERIFIED_OK" -ge "$VERIFIED_TOTAL" ]; }; then
        say "${C_GREEN}全部成功。请在 WPS Office / LibreOffice 中重新打开 PPT 查看效果。${C_RESET}"
        say "--------------------------------------------------------------------------------"
        return 0
    fi

    say "${C_YELLOW}存在未通过的项目，请按以下顺序排查：${C_RESET}"
    local item
    for item in "${FAILED_ITEMS[@]}"; do
        [ -n "$item" ] && say "  - $item"
    done
    say "  1) 权限：当前用户对 \"$TARGET\" 是否有写权限（ls -ld \"$TARGET\"）"
    say "  2) fontconfig：确认已安装并可用（fc-list --version、fc-cache --version）"
    say "  3) 用户级 / 系统级：字体现装在当前用户目录，只对当前用户生效；"
    say "     如需全系统生效，可由管理员复制 fonts/ 到 /usr/share/fonts/pptuos/ 后执行 sudo fc-cache -f"
    say "  4) 缓存 / 程序：注销并重新登录（或重启），再重新打开 WPS / LibreOffice"
    say "  5) 字体名差异：不同发行版显示的中文名 / 英文名可能不同，"
    say "     可运行 bash check-fonts.sh 查看本机字体对照表"
    say "--------------------------------------------------------------------------------"
    return 1
}

install_fonts() {
    say "================================================================================"
    say " PPTUOS 字体随行包 —— 安装字体"
    say " 生成时间：$GENERATED"
    say " 字体文件数：$FONT_COUNT"
    say " 安装目录：  $TARGET"
    say "================================================================================"
    say ""

    if [ "$FONT_COUNT" -eq 0 ]; then
        warn "本包不包含任何字体文件（生成时未在 Windows 上定位到字体）。"
        warn "请把需要的字体文件（.ttf/.ttc/.otf）手动放入本目录的 fonts/ 内，"
        warn "然后重新运行：bash install-fonts.sh"
        return 1
    fi

    if ! mkdir -p "$TARGET" 2>/dev/null; then
        fail "无法创建安装目录：$TARGET"
        FAILED_COUNT=$((FAILED_COUNT + 1))
        FAILED_ITEMS+=("安装目录无法创建（权限不足？）")
        return 1
    fi

    local f base
    for f in "${FONT_FILES[@]}"; do
        if [ ! -f "$f" ]; then
            fail "找不到字体文件：$f"
            FAILED_COUNT=$((FAILED_COUNT + 1))
            FAILED_ITEMS+=("$(basename "$f")（文件缺失）")
            continue
        fi
        base="$(basename "$f")"
        if cp -f "$f" "$TARGET/$base" 2>/dev/null; then
            chmod 644 "$TARGET/$base" 2>/dev/null || true
            ok "已安装：$base"
            COPIED_OK=$((COPIED_OK + 1))
        else
            fail "复制失败（检查磁盘空间 / 权限）：$base"
            FAILED_COUNT=$((FAILED_COUNT + 1))
            FAILED_ITEMS+=("$base（复制失败）")
        fi
    done

    refresh_cache "$TARGET"
    verify_fonts
}

uninstall_fonts() {
    say "================================================================================"
    say " PPTUOS 字体随行包 —— 卸载字体"
    say " 安装目录：$TARGET"
    say "================================================================================"
    say ""

    if [ ! -d "$TARGET" ]; then
        warn "未发现安装目录：$TARGET（可能尚未安装）。"
        return 0
    fi

    local f base removed=0
    for f in "${FONT_FILES[@]}"; do
        base="$(basename "$f")"
        if [ -f "$TARGET/$base" ]; then
            if rm -f "$TARGET/$base" 2>/dev/null; then
                ok "已删除：$base"
                removed=$((removed + 1))
            else
                fail "删除失败：$base"
            fi
        fi
    done

    rmdir "$TARGET" 2>/dev/null || true
    refresh_cache "$(dirname "$TARGET")"
    say ""
    say "卸载完成：共删除 $removed 个字体文件。"
    say "建议注销并重新登录，确保 WPS / LibreOffice 重新扫描字体列表。"
}

resolve_target

case "${1:-}" in
    --uninstall|-u)
        uninstall_fonts
        exit $?
        ;;
    --help|-h)
        say "用法：bash install-fonts.sh [--uninstall]"
        say "  （无参数）   安装本包字体到当前用户字体目录，并刷新 fontconfig 缓存"
        say "  --uninstall 卸载本包字体"
        exit 0
        ;;
    "")
        ;;
    *)
        warn "未知参数：$1（忽略，按默认安装执行；卸载请用 --uninstall）"
        ;;
esac

install_fonts
rc=$?
print_summary
summary_rc=$?
if [ "$rc" -ne 0 ] || [ "$summary_rc" -ne 0 ]; then
    exit 1
fi
exit 0
