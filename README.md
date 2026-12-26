<div align="center">

<img src="docs/icon_256.png" width="110" alt="PPTUOS" />

# PPTUOS

<a href="https://github.com/chenwentao123456/PPTUOS">
  <img src="https://readme-typing-svg.demolab.com?font=Segoe+UI&weight=600&size=21&duration=3200&pause=900&color=2F81F7&center=true&vCenter=true&width=780&lines=Make+Windows+PPTs+UOS-ready;Fonts+right+%C2%B7+Layout+intact+%C2%B7+No+re-layout;Single+EXE+%C2%B7+Offline+%C2%B7+MIT" alt="PPTUOS - Make Windows PPTs UOS-ready" />
</a>

**把 Windows 上做的 PPT，原样搬到统信 UOS。**
用 PowerPoint / WPS 渲染或改写 OOXML，一次解决字体错误、串行、错位。

<p>
  <a href="https://github.com/chenwentao123456/PPTUOS/releases/latest"><img src="https://img.shields.io/github/v/release/chenwentao123456/PPTUOS?style=flat-square&color=2f81f7" alt="release" /></a>
  <a href="https://github.com/chenwentao123456/PPTUOS/releases"><img src="https://img.shields.io/github/downloads/chenwentao123456/PPTUOS/total?style=flat-square&color=2ea44f" alt="downloads" /></a>
  <img src="https://img.shields.io/github/stars/chenwentao123456/PPTUOS?style=flat-square&color=e3b341" alt="stars" />
  <img src="https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0078D4?style=flat-square" alt="platform" />
  <img src="https://img.shields.io/badge/.NET%20Framework-4.x-512BD4?style=flat-square" alt=".NET" />
  <img src="https://img.shields.io/badge/WPS-%E5%85%BC%E5%AE%B9-FF6D00?style=flat-square" alt="WPS" />
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-8957e5?style=flat-square" alt="license" /></a>
</p>

<p>
  <a href="https://chenwentao123456.github.io/PPTUOS/">🌐 在线宣传页</a> ·
  <a href="https://github.com/chenwentao123456/PPTUOS/releases/latest">⬇️ 下载 v2.0.0</a> ·
  <a href="docs/使用说明.md">📖 使用说明</a> ·
  <a href="docs/README.md">🧰 技术文档</a> ·
  <a href="README.en.md">🇬🇧 English</a>
</p>

<img src="docs/gui.png" width="860" alt="PPTUOS 界面" />

<sub>瑞士国际主义 · 中文界面 · 单文件免安装 · 全程离线</sub>

</div>

---

## 😵 为什么换台电脑就“变样”

UOS 自带的是思源、文泉驿这类开源字体，没有**微软雅黑 / 宋体 / 等线 / Calibri**。
于是同一份 PPT 到了 UOS 上：字体被替换 → 字宽字高全变 → 再叠加固定磅值行距和“按文字调整形状”，就成了下面四种事故。

| 😵 根因 | 💥 在 UOS 上的表现 | 🛠️ PPTUOS 的处理方式 |
| :-- | :-- | :-- |
| 缺少 Windows 字体（微软雅黑 / 宋体 / 等线 / Calibri…） | 字体被替换，文字变宽、变高、溢出文本框 | 字体映射 / 字体随行包 |
| 段落使用「固定值 N 磅」行距 | 换字体后行高不够或太大，文字挤在一起 / 散开（串行） | 行距改为按比例倍数 |
| 文本框「根据文字调整形状大小」 | 框被撑大或缩小，位置漂移（错位） | 锁定为不自动调整 |
| 主题字体 / 版式母版里仍引用 Windows 字体 | 打开时弹「字体缺失 / 替换」提示 | 主题与版式一并重映射 |

---

## 🧭 五种模式，按需选择

同一份 PPT，五种处理思路：先**诊断**评估风险，再决定是“一页一张图的绝对保真”，还是纯 XML 改写的**可编辑版**；也可以把字体连同安装脚本一起打包带走，或用 PowerPoint 把字体直接写进 PPT。

| | 模式 | 编辑性 | 依赖 | 适合 |
| :--: | :-- | :-- | :-- | :-- |
| 🔍 | **诊断** | 只读 | 无 | 先摸清字体缺失、固定行距、自动调整风险，生成 HTML 报告 |
| 🖼️ | **排版固化** | 不可编辑 | PowerPoint / WPS 演示 | 汇报、投标、讲义等“必须一模一样”的场合 |
| ✏️ | **字体映射** | 可编辑 | 无（纯 OOXML） | 还要在 UOS 上继续改内容 |
| 📦 | **字体随行包** | 可编辑 | 无 | 要把这套字体带去 UOS，保留原字体观感 |
| 🔐 | **字体嵌入** | 可编辑 | PowerPoint（写入字体） | 想让对方不装字体也能显示，同时保留可编辑 |

> [!TIP]
> 拿不准就两种都做：**PDF / 图片版**给汇报用，**映射版**留着自己改。

> [!NOTE]
> **2.0.0 全新界面**：采用瑞士国际主义风格重构——黑色模式导航、直角细线控件、自绘标题栏与窗口边框；五种模式与命令行参数保持不变。

> [!NOTE]
> **1.0.6 新增「字体嵌入」**：用 PowerPoint 把用到的字体写进 PPT（标准 OOXML `p:embeddedFontLst`），对方电脑不装字体也能正确显示，文字仍可编辑。
> PowerPoint 只允许嵌入部分字体（微软雅黑 / 等线 / 黑体 / 楷体 / 仿宋 / Cambria 等），宋体 / Calibri / Arial / Times New Roman 不允许；
> 勾选“无法嵌入的字体自动映射为 UOS 字体”可兜底。UOS 上 WPS / LibreOffice 对嵌入字体支持并不完全，仍缺字时请用「字体随行包」。

> [!NOTE]
> **音频 / 视频 / 超链接 / 切换与动画不会丢**：排版固化会把音频、视频对象留在页面原位置（仍显示原图标，放映时点击播放），
> 把超链接转成原位置的透明点击热区（点击仍可跳转）。1.0.4 起还会保留每页的**切换效果**与**页内动画 / 出场顺序**（1.0.5 修正动画页的字号/位置/样式，改按整页渲染差异裁图，与原版逐像素一致）
> （含动画的页面按“逐形状图片”处理）；只有“文本段落级 / 图表内部的动画”会退回整页图片并给出提示。
> 需要文字可编辑时，用「字体映射」。

---

## 🖼️ 界面

<div align="center">
<table>
<tr>
<td><img src="docs/gui_diagnose.png" width="420" alt="诊断模式" /><br/><sub>🔍 诊断 · 风险报告</sub></td>
<td><img src="docs/gui_fontpack.png" width="420" alt="字体随行包" /><br/><sub>📦 字体随行包 · 导出字体 + 安装脚本</sub></td>
</tr>
</table>
</div>

## 🚀 快速开始

<div align="center">

| ① 下载 | ② 拖入 PPT，选模式 | ③ 拷到 UOS 打开 |
| :--: | :--: | :--: |
| Releases 下载 `PPTUOS.exe`<br/><sub>单文件，可放桌面</sub> | 双击运行，把 `.pptx` 拖进列表<br/><sub>先「诊断」看风险，再映射或固化</sub> | 产物默认与原件同目录<br/><sub>文件名带 `_UOS`，打开即用</sub> |

</div>

> [!IMPORTANT]
> 建议把 exe **放到桌面或文档目录**再双击。如果你是从聊天工具里直接“打开”下载的 exe，它可能继承受限权限、写不了桌面/临时目录——1.0.1 起会自动切换到可写目录并给出提示。

---

## 💻 命令行版

```powershell
# 环境检测：用的是 PowerPoint 还是 WPS
PPTUOS-cli.exe --check-office

# 排版固化（图片版）
PPTUOS-cli.exe --cli --mode flatten --dpi 220 --out D:\输出 报告.pptx
# 保留切换/动画是默认行为；要关掉或追加 MP4 视频时：
PPTUOS-cli.exe --cli --mode flatten --no-transitions --no-animations --video 报告.pptx

# 字体映射（可编辑）
PPTUOS-cli.exe --cli --mode remap --single-family 报告.pptx

# 字体随行包
PPTUOS-cli.exe --cli --mode fontpack --all-fonts 报告.pptx

# 字体嵌入（写进 PPT，可编辑；--embed-remap 兜底映射）
PPTUOS-cli.exe --cli --mode embed --embed-remap 报告.pptx

# 批量 + 诊断
PPTUOS-cli.exe --cli --mode diagnose --out D:\报告  .\ppts\

# 自检（不需要 PPT，检查本机引擎/样本）
PPTUOS-cli.exe --selftest --sample test\samples
```

输出契约：进度写 `stderr`（`PROGRESS`），结果写 `stdout`（`RESULT` / `EXTRA` / `WARN`），失败退出码 `2`。

---

## 🧩 工作原理

<div align="center">

<img src="docs/flow-chart.svg" width="100%" alt="PPTUOS 处理流程：诊断 → 排版固化 / 字体映射 / 字体随行包" />

<sub>诊断 → 排版固化 / 字体映射 / 字体随行包</sub>

</div>

---

## 📦 项目结构

```text
PPTUOS/
├─ src/
│  ├─ CoreApi.cs          # 公共数据契约（FixOptions / FixReport / FontUsage …）
│  ├─ Engine.cs           # 引擎入口：诊断 / 固化 / 映射 / 字体包 分派
│  ├─ Cli.cs, CliEntry.cs # 命令行版
│  ├─ Core/               # MiniJson · Package(OOXML) · Ox(XML) · FontCatalog
│  │                      # FontScanner · OfficeCom(COM) · FlattenFixer · RemapFixer · FontPack
│  └─ Gui/                # 瑞士国际主义界面（MainForm · FluentControls · MappingDialog …）
├─ assets/                # 内嵌资源：映射表 / UOS 字体清单 / 字体包脚本模板 / 图标
├─ test/                  # 样本生成 make_sample.py · verify.py · qa.ps1
├─ tools/                 # make-cert.ps1 · sign.ps1（自签名）
└─ docs/                  # 文档 · 截图 · GitHub Pages 宣传页
```

---

## ✅ 质量与测试

- **24 / 24** —— 6 个样本 × 4 种模式的端到端 QA（自动化脚本 `test/qa.ps1`）
- **MAD < 2.0** —— 排版固化产物与原件逐页重渲染对比（原生分辨率）
- **残留缺失字体 0** —— 固化/映射产物里不再有 Windows 缺失字体名
- **SELFTEST PASS** —— `--selftest` 覆盖 4 个样本的诊断、映射、固化与结构复检
- 产物经 python-pptx / PowerPoint COM 双向打开校验：无修复提示、页数与页面尺寸一致

```powershell
# 跑一遍全套 QA（需要本机有 PowerPoint 才能测固化）
powershell -ExecutionPolicy Bypass -File test\qa.ps1
```

---

## 🛠️ 从源码构建

只依赖 Windows 自带的 **.NET Framework 4.x** 编译器，无需 Visual Studio、无需联网。

```powershell
# 图形界面版 → out\PPTUOS.exe
powershell -ExecutionPolicy Bypass -File build.ps1

# 命令行版 → out\PPTUOS-cli.exe
powershell -ExecutionPolicy Bypass -File build.ps1 -Cli

# 用 StubEngine 快速预览界面（不需要 PowerPoint）
powershell -ExecutionPolicy Bypass -File build.ps1 -Gui
```

> 含中文的 `.ps1` 请保存为 **UTF-8 带 BOM**，否则 Windows PowerShell 5.1 会按 ANSI 解析导致报错。

---

## 🔐 发布者与数字签名

Release 里的两个 exe 都带 **Authenticode 自签名**（证书 CN `chenwentao123456`，公钥见 [`tools/certs/pptuos-dev.cer`](tools/certs/pptuos-dev.cer)）。

- 导入公钥到「受信任的根证书颁发机构」后，自己电脑上会显示**已验证的发布者**；
- 别人的电脑上仍会提示「未知发布者」，这是自签名证书的固有限制；
- 想彻底消除 SmartScreen 提示，需要购买 **OV / EV 代码签名证书**——`tools/sign.ps1` 支持直接换成商业证书。

详见 **[签名与防误报](docs/签名与防误报.md)**。

---

## ❓ FAQ

<details>
<summary><b>「排版固化」需要装 PowerPoint 吗？只用 WPS 行不行？</b></summary>

会依次探测 `KWPP.Application` / `WPP.Application` / `Kingsoft.Presentation` 等 WPS 自动化接口，找到就用 WPS 导出；导出失败时还会自动降级重试。建议先跑 `--check-office`，再用一个小样验证，确认没问题再批量处理。都失败时请改用「字体映射」。
</details>

<details>
<summary><b>固化后的文件还能改吗？</b></summary>

不能。排版固化产物是「一页一张高清图」，视觉 100% 保真但不可编辑；需要继续编辑请用「字体映射」，或保留同目录下自动生成的 `_原始可编辑.pptx`。
</details>

<details>
<summary><b>字体映射之后，UOS 上就能正常显示了吗？</b></summary>

映射会把字体换成 UOS 上普遍存在的等价字体（思源黑体 / 思源宋体 / Carlito / Liberation…），同时把固定行距改成比例倍数、锁定自动调整，所以不会再串行错位。字形会略有差异，这是等价字体的正常现象。
</details>

<details>
<summary><b>会改动原文件吗？会不会上传到网上？</b></summary>

不会改原文件（新文件带 `_UOS` 后缀）；全程本机处理，不联网、不上传，源码可自行编译核对。
</details>

<details>
<summary><b>为什么 Windows 提示「未知发布者」或 SmartScreen 拦截？</b></summary>

exe 用的是自签名证书，未在公共证书链上；导入 `tools/certs/pptuos-dev.cer` 到本机「受信任的根」即可消除。分发给他人的话，彻底方案是 OV / EV 商业证书。
</details>

<details>
<summary><b>可以从源码自己构建吗？</b></summary>

可以，见上方「从源码构建」。只需要 Windows 自带的 .NET Framework 4.x 编译器，`build.ps1` 一条命令出包。
</details>

---

## 📚 相关文档

| 文档 | 内容 |
| :-- | :-- |
| [使用说明](docs/使用说明.md) | 面向非程序员：怎么选模式、怎么拷到 UOS |
| [技术文档](docs/README.md) | 实现原理、CLI 参数、构建与 QA 方法 |
| [签名与防误报](docs/签名与防误报.md) | 自签名 / OV / EV 证书与误报申诉 |
| [更新记录](docs/更新记录.md) | 版本变更历史 |
| [在线宣传页](https://chenwentao123456.github.io/PPTUOS/) | 动效版介绍页 |

---

## ⚠️ 免责声明

本项目按「现状」提供，不附带任何明示或暗示的担保。请在处理重要文件前**保留原件**；因使用本工具造成的任何直接或间接损失，作者不承担责任。

<div align="center">

**[⬆️ 回到顶部](#pptuos)** · 如果它对你有用，欢迎点一个 ⭐

<img src="https://img.shields.io/github/stars/chenwentao123456/PPTUOS?style=social" alt="stars" />

</div>
