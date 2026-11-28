# PPTUOS · PPT 到统信 UOS 兼容工具

> 🌐 [在线宣传页](https://chenwentao123456.github.io/PPTUOS/) · 📥 [下载最新版](https://github.com/chenwentao123456/PPTUOS/releases/latest)

把 Windows 上做的 PPT（.pptx / .pptm）处理成在**统信 UOS**（WPS / LibreOffice）上
**字体正确、不串行、不错位**的版本。单文件免安装、全程离线、支持批量。

![界面截图](docs/gui.png)

> 典型问题：Windows 上排得整整齐齐的汇报 PPT，拷到 UOS 打开后字体全被替换成别的，
> 文字变宽变高、固定行距撑不住，于是**行距错乱（串行）**、文本框**整体位移（错位）**，
> 甚至整页版式崩掉。

## 根因

| 根因 | 表现 | 处理 |
|---|---|---|
| UOS 没有微软雅黑 / 宋体 / 等线 / Calibri 等字体 | 字体被替换、字宽字高变化、文字溢出 | 字体映射 / 字体随行包 |
| 段落使用「固定值 N 磅」行距 | 换字体后行高不够/过大，文字挤在一起或散开（串行） | 行距改为按比例倍数 |
| 文本框「根据文字调整形状大小」 | 换字体后框被撑大/缩小，位置漂移（错位） | 锁定为不自动调整 |
| 主题字体 / 版式母版里仍引用 Windows 字体 | 打开时弹「字体缺失/替换」提示 | 主题与版式一并重映射 |

## 四种模式

| 模式 | 原理 | 需要 Office | 文件仍可编辑 | 适用场景 |
|---|---|---|---|---|
| **诊断** `diagnose` | 只分析字体缺失、行距、自动调整风险并生成 HTML 报告 | 否 | — | 先摸底、评估风险 |
| **排版固化** `flatten` | 每页用 PowerPoint / WPS 演示导出高清图，重建成「一页一张图」的 pptx | **是** | 否 | 最终汇报、投屏，要求 100% 不跑版 |
| **字体映射** `remap` | 纯 OOXML 改写：字体替换 + 行距比例化 + 锁定自动调整 | 否 | **是** | 还要继续改稿、文件体积敏感 |
| **字体随行包** `fontpack` | 把用到的 Windows 字体和 UOS 安装脚本一起打包带走 | 否 | 是（装字体后） | 内网/离线 UOS 机器，希望保留原字体观感 |

## 快速开始

1. 在 [Releases](https://github.com/chenwentao123456/PPTUOS/releases/latest) 下载 `PPTUOS.exe`（主程序）；
   需要批量处理/自检再下 `PPTUOS-cli.exe`，说明见 `使用说明.md`。
2. 双击 `PPTUOS.exe`。
3. 把 PPT 拖进文件列表（或「添加文件/文件夹」）。
4. 选模式 → 点「开始处理」→ 产物默认与原文件同目录，文件名加 `_UOS`。
5. 把产物拷到 UOS 打开即可；用「字体随行包」时，在 UOS 上执行包里的
   `bash install-fonts.sh` 装字体（需要时 `--uninstall` 卸载）。

> 从聊天工具/网盘客户端里“打开”exe 时，程序可能继承受限权限导致写文件被拒；
> 1.0.1 起会自动改用可写目录并给出提示，但仍建议**把 exe 放到桌面后再用资源管理器双击运行**。

## 命令行（CI / 批量）

```powershell
# 环境检查：本机有没有可用于固化的 PowerPoint / WPS
PPTUOS-cli.exe --check-office

# 诊断（只出报告）
PPTUOS-cli.exe --cli --mode diagnose --out out "D:\ppt\汇报.pptx"

# 字体映射（可编辑）
PPTUOS-cli.exe --cli --mode remap --out out "D:\ppt\汇报.pptx"

# 排版固化（图片版，220 DPI）
PPTUOS-cli.exe --cli --mode flatten --out out --dpi 220 "D:\ppt\汇报.pptx"

# 字体随行包（包含缺失字体）
PPTUOS-cli.exe --cli --mode fontpack --out out "D:\ppt\汇报.pptx"
```

其他参数：`--pdf` 同时导出 PDF、`--jpg` 用 JPG 压缩、`--no-backup` 不保留可编辑副本、
`--suffix` 自定义后缀、`--mapping` 自定义字体映射表、`--uos-fonts` 导入 UOS 字体清单、
`--single-family` 中英文统一字体、`--no-line-fix` / `--no-lock-autofit` 关闭对应修正、
`--selftest` 跑内置自检。

输出协议：进度写 stderr（`PROGRESS\t…`），结果写 stdout（`RESULT\tok|fail\t…`、
`EXTRA\t…`、`WARN\t…`），失败退出码 2。

## 从源码构建

不需要 Visual Studio / .NET SDK，用 Windows 自带的 .NET Framework 编译器：

```powershell
# GUI 版 → out\PPTUOS.exe
powershell -ExecutionPolicy Bypass -File build.ps1

# 控制台版 → out\PPTUOS-cli.exe
powershell -ExecutionPolicy Bypass -File build.ps1 -Cli

# 不依赖真实 Engine 的界面版（UI 开发用）→ out\PPTUOS_gui.exe
powershell -ExecutionPolicy Bypass -File build.ps1 -Gui
```

构建脚本会内嵌 `assets/` 下的映射表、字体包脚本模板、帮助文本与图标。

## 目录结构

```
PPTUOS/
├─ build.ps1                 # csc 构建脚本（GUI / CLI / UI 预览）
├─ src/
│  ├─ CoreApi.cs             # 对外数据契约
│  ├─ Cli.cs / CliEntry.cs   # 命令行入口与协议
│  ├─ Engine.cs              # 引擎门面（模式分派）
│  ├─ AssemblyInfo.cs        # 版本信息 / 发布者
│  ├─ Core/                  # OOXML 包读写、字体扫描、映射、固化、COM 渲染、字体包
│  └─ Gui/                   # WinForms + Fluent 风格界面
├─ assets/                   # 内置映射表、UOS 字体清单、字体包脚本模板、图标
├─ test/                     # 样本生成、QA 脚本、自检工具
└─ docs/                     # 使用说明、技术文档、签名说明、更新记录、截图
```

## WPS 用户

「排版固化」会尝试调用本机 PowerPoint **或 WPS 演示**导出每页图片（自动探测
`KWPP.Application`、`WPP.Application`、`Kingsoft.Presentation` 等），并针对不同版本做
多级导出回退。WPS 各版本渲染细节可能略有差异，建议先拿一页样例试跑；失败时改用
「字体映射」（不依赖任何办公软件）。详见 [使用说明 FAQ](docs/使用说明.md)。

## 数字签名与 Windows 报毒

Release 里的两个 exe 使用**自签名证书**（发布者 `chenwentao123456`）签名，公钥见
`tools/certs/pptuos-dev.cer`。导入到「受信任的根证书颁发机构 / 受信任的发布者」后本机显示为已验证；
其他电脑仍会提示「未知发布者」——这是自签名的固有局限，彻底解决需购买 OV/EV 代码签名证书。
详见 [签名与防误报](docs/签名与防误报.md)。

## 文档

- [使用说明（面向非程序员）](docs/使用说明.md)
- [技术文档 / 实现原理](docs/README.md)
- [签名与防误报](docs/签名与防误报.md)
- [更新记录](docs/更新记录.md)
- [界面帮助文本](docs/帮助文本.md)

## 已知限制

- 「排版固化」依赖 PowerPoint / WPS 的 COM 自动化，渲染时会出现窗口（系统限制，无法完全隐藏）。
- 固化产物每页是图片：不可编辑、不可检索、体积较大（默认 220 DPI）。
- 字体映射的替换字体（思源黑体/宋体、Carlito、Liberation 等）需 UOS 上已安装；
  不确定时用「字体随行包」把字体一起带走。
- 中文字体多为商业授权，字体包仅用于**你有权使用的**内部场景。
- 自动化测试覆盖 Windows 端结构与视觉一致性；UOS 端建议用目标机器抽查一两页。

## 免责声明

本工具只做格式转换与字体替换，不修改原文件（诊断/映射/固化均输出新文件）。
使用前请自行备份重要文件；因字体替换导致的细微版式差异请以实际打开效果为准。

## License

[MIT](LICENSE)
