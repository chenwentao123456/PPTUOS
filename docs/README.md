# PPTUOS：Windows PPT 到统信 UOS 兼容工具

一个**单文件、免安装、全程离线**的 Windows 程序：把 Windows + Microsoft Office 制作的 `.pptx` / `.pptm`
处理成在统信 UOS 桌面版（WPS 演示 / LibreOffice Impress）上**不串行、不错位、字体正确**的版本。

Windows 上做的 PPT 到了 UOS 上常见三类问题：

| 现象 | 根因 |
| --- | --- |
| 文字串行、行距忽大忽小、段落挤在一起 | 固定磅值行距（`a:spcPts`）在替换字体后按新字体行高重新计算；`spAutoFit` 文本框随字体变化伸缩 |
| 文字被换行、错位、超出文本框 | 微软雅黑/宋体/等线/Calibri 等在 UOS 上不存在，WPS/LibreOffice 用替代字体，字宽与行高不同 |
| 打开就弹“字体缺失/替换”提示 | pptx 里引用了 UOS 上没有的字体名（含主题字体、项目符号字体） |

程序不修改原文件（除了排版固化默认留一份可编辑备份），五种模式对应五类取舍：

| 模式 | 做什么 | 可编辑 | 需要 PowerPoint | 适合 |
| --- | --- | --- | --- | --- |
| **诊断** `diagnose` | 只读扫描，列出字体/缺失字体/固定行距/自动调整/风险，生成 HTML 报告 | 不改文件 | 否 | 先看问题在哪，再决定用哪种模式 |
| **排版固化** `flatten` | 每页用本机 PowerPoint 或 WPS 演示导出整页图片，重建成“一页一张图”的 pptx；1.0.4 起保留切换效果与页内动画 | 否 | **是** | 最终汇报、投屏，要求 100% 不跑版 |
| **字体映射** `remap` | 改 pptx 里的字体名（含主题/项目符号字体），把固定行距换成倍数、锁定自动调整 | 是 | 否 | 对方还要在 UOS 上继续改内容（推荐默认） |
| **字体随行包** `fontpack` | 把缺失字体文件 + UOS 安装脚本 + fontconfig 别名打包 | 是 | 否 | 单位有字体授权，必须保留原字体效果 |
| **字体嵌入** `embed` | 用 PowerPoint 的“嵌入 TrueType 字体”另存：字体写进 `p:embeddedFontLst`，文字保持可编辑；`--embed-remap` 把无法嵌入的字体映射为 UOS 字体 | 是 | **是** | 希望对方不装字体也能看、同时保留可编辑 |

> 最稳的用法：**先诊断，再处理**。只想快速出结果、且不打算再编辑：排版固化；还要编辑：字体映射。

![字体映射模式界面](gui_remap.png)

## 目录结构

```
PPTUOS\
├─ build.ps1              编译脚本（调用 .NET Framework 的 csc.exe，无 NuGet、无网络）
├─ SPEC.md                需求与契约（四种模式的完整行为定义）
├─ src\
│  ├─ CoreApi.cs          公共契约：FixMode / FixOptions / FixReport / FileResult
│  ├─ Engine.cs           引擎入口：Fix / Diagnose / 选择修复器
│  ├─ Cli.cs、CliEntry.cs 命令行入口（--cli）
│  ├─ StubEngine.cs       GUI 开发用的假引擎（build.ps1 -Gui）
│  ├─ Core\               Ox(writer)/RemapFixer/FlattenFixer/FontScanner/FontCatalog/
│  │                      FontPack/OfficeCom/Package/MiniJson/Resources
│  └─ Gui\                WinForms 界面（主窗口、映射表编辑、帮助/关于、日志框）
├─ assets\
│  ├─ mapping.json        内置字体映射表（Windows 字体 → UOS 候选字体，带置信度与理由）
│  ├─ uos_fonts.json      UOS 常见字体清单（名称/别名/分类/可用性）
│  ├─ install_fonts.sh    UOS 端字体安装脚本模板（由 FontPack 填充占位符后打包）
│  ├─ check_fonts.sh      UOS 端字体检查脚本模板（也可输出清单供 GUI 导入）
│  ├─ help.txt            GUI 帮助对话框文本
│  ├─ app.ico、app.manifest
├─ out\                   编译产物（exe）与临时文件
├─ docs\                  本文档、使用说明、界面截图
└─ test\                  QA 资产
   ├─ make_sample.py      生成 4 个测试样本到 test\samples
   ├─ samples\            样本 pptx（basic / dense / 4x3 / big）
   ├─ verify.py           校验单个产物（结构 / 字体 / 行距 / 图片版 / 字体包 / MAD）
   ├─ qa.ps1              4 样本 × 4 模式全流程自动验证，输出 test\report.md
   ├─ render_pptx.ps1     用 PowerPoint COM 渲染 pptx 为 PNG（verify.py 调用）
   └─ check_assets.py     校验 assets 下 JSON/帮助文本的结构与一致性
```

## 构建

需要 **Windows 10/11 + .NET Framework 4.x**（`C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe`）。
排版固化额外需要已安装的 Microsoft PowerPoint（或 WPS 演示）；其他三种模式不需要 Office。

```powershell
# 完整版（GUI + 真实引擎）→ out\PPTUOS.exe
powershell -ExecutionPolicy Bypass -File build.ps1

# 只编命令行版 → out\PPTUOS-cli.exe（QA 脚本默认用它）
powershell -ExecutionPolicy Bypass -File build.ps1 -Cli

# GUI 开发版（用 StubEngine，不链真实引擎）→ out\PPTUOS_gui.exe
powershell -ExecutionPolicy Bypass -File build.ps1 -Gui

# 编译后立即运行
powershell -ExecutionPolicy Bypass -File build.ps1 -Run
```

`build.ps1` 会把 `assets\*.json|*.txt|*.sh` 作为嵌入资源编进 exe，因此 exe 单文件即可分发；
如果拿不到嵌入资源（例如把 exe 单独拷走），程序会退回到 exe 同目录（或其上一级、上两级）的
`assets\` 目录找文件。

自检（不需要人工干预，覆盖诊断、映射、固化、产物结构复检）：

```powershell
out\PPTUOS.exe --selftest --sample test\samples
out\PPTUOS-cli.exe --selftest --sample test\samples --log out\selftest.log
```

成功时最后一行打印 `SELFTEST: PASS`，退出码 0。

## 命令行用法

```powershell
PPTUOS-cli.exe --cli [选项] 文件...     # 或 out\PPTUOS.exe --cli ...
```

常用选项（完整列表见 `--help`）：

```text
--mode flatten|remap|fontpack|diagnose   处理模式（默认 diagnose）
--out DIR          输出目录（默认与源文件相同）
--dpi N            固化渲染 DPI（默认 220，可选 150/220/300/600）
--jpg              固化为 JPG（体积更小，默认 PNG 无损）
--pdf              固化时同时导出 PDF
--no-backup        不保留原始可编辑副本
--all-fonts        字体随行包包含用到的全部字体（默认只含缺失字体）
--single-family N  字体映射时全文统一为某一字体
--mapping FILE     自定义字体映射 JSON
--uos-fonts FILE   自定义 UOS 字体清单
--no-line-fix      不修正固定磅值行距
--no-lock-autofit  不锁定“根据文字调整形状大小”
--suffix TEXT      输出文件名后缀（默认 _UOS）
--check-office     检测本机可用于「排版固化」的演示软件（PowerPoint / WPS 演示）
--no-transitions   不保留页面切换效果（默认保留）
--no-animations    不保留页内动画（默认保留；含动画页会逐形状转图片）
--video            额外导出 MP4 视频（保留切换/动画/音频）
```

示例：

```powershell
# 批量诊断，报告写到 D:\uos\报告
out\PPTUOS-cli.exe --cli --mode diagnose --out D:\uos\报告 汇报.pptx 培训.pptx

# 固化：300 DPI + 同时出 PDF + 不要可编辑备份
out\PPTUOS-cli.exe --cli --mode flatten --dpi 300 --pdf --no-backup --out D:\uos 汇报.pptx

# 映射：全文统一成思源黑体（适合字体混乱的老模板）
out\PPTUOS-cli.exe --cli --mode remap --single-family "思源黑体" --out D:\uos 老模板.pptx

# 字体随行包：包含全部用到的字体
out\PPTUOS-cli.exe --cli --mode fontpack --all-fonts --out D:\uos 汇报.pptx
```

**输出约定**：输出文件为 `原文件名 + 后缀`：

| 模式 | 产物 |
| --- | --- |
| diagnose | `原名_诊断报告.html`（UTF-8） |
| flatten | `原名_UOS.pptx`、`原名_原始可编辑.pptx`（可用 `--no-backup` 关掉）、可选 `原名_UOS.pdf` |
| remap | `原名_UOS.pptx` |
| fontpack | 目录 `原名_UOS字体包\`（含 `fonts\`、`install-fonts.sh`、`check_fonts.sh`、`fonts.conf`、`readme.txt`、`fontpack.manifest.json`） |

**退出码**：0 全部成功；2 至少一个文件失败；3 参数错误（未知模式、没有文件）。
逐文件结果走 stdout（TSV，便于脚本解析）：

```text
RESULT	ok	D:\uos\汇报_UOS.pptx	汇报.pptx	1234ms
EXTRA	D:\uos\汇报_原始可编辑.pptx
WARN	第 3 页渲染失败，已保留原页
RESULT	fail	D:\uos\老模板_UOS.pptx	老模板.pptx	PowerPoint 自动化调用失败：...
```

进度信息走 stderr（`PROGRESS\t序号\t百分比\t消息`），GUI 与命令行共用同一套引擎。

## 四种模式的实现原理

### 1. 诊断（diagnose）

只读遍历 OOXML：`presentation.xml` 的页面尺寸、每页 `a:t`/`a:rPr`/`a:defRPr` 里的 `typeface`、
主题 `majorFont`/`minorFont`、`a:spcPts`（固定行距）、`a:spAutoFit`，结合 `assets\mapping.json`
与 `assets\uos_fonts.json` 判断字体是否 UOS 可用、风险等级，输出 HTML 报告（字体清单、缺失项、
替换建议、行距/自动调整统计、逐页概览）。不改文件，可以放心对重要文件先跑一遍。

### 2. 排版固化（flatten）

1. `OfficeCom` 启动 PowerPoint（`Visible=1` 必须显示，否则 Export 被拒），逐页
   `Slide.Export(png, "PNG", 宽, 高)`，像素尺寸 = 页面英寸 × DPI（默认 220，最小 1280×720 兜底）。
2. `FlattenFixer` 重建每页 slide XML：只保留 `nvGrpSpPr`、`grpSpPr` 和一个铺满页面的
   `p:pic`（`off=(0,0)`，`ext=` 页面尺寸），删除原有形状、动画与切换；图片写
   `ppt\media\pptuos_slideN.png`，slide 的 `.rels` 新增关系，`[Content_Types].xml` 补图片声明。
   同时保留两类交互内容：(a) 音频/视频 `p:pic` 原样留在原位置（仍显示原图标，放映时点击播放）；
   (b) 带超链接的形状按原 `a:xfrm` 生成透明矩形热区（`a:noFill` + 原 `a:hlinkClick`），
   所以放映时点击原文字/图形区域仍能跳转。
3. 对主题/母版/版式再做一遍纯字体重映射（含 `a:buFont`），避免 UOS 打开时弹“字体缺失”。
4. 默认把源文件复制一份 `原名_原始可编辑.pptx` 供后续修改（`--no-backup` 关闭）；
   `--pdf` 时再 `SaveAs(...,32)` 导出 PDF。

取舍：版式与 Windows 上**完全一致**（同一渲染引擎），但每页是图片——不能改字、不能检索、
体积大、需要 Office。音频/视频只保留“点击播放”，自动播放与动画依赖已移除的动画时间轴，
不会保留；组合形状内部的音视频对象也不会保留（会给出警告）。
1.0.4 起：页面 `p:transition` 默认保留；含入场/强调/退出动画的页面改为“把形状转成图层图片”（1.0.5 起改为：隐藏该页待处理形状后再整页渲染得到背景，用整页图与背景图的差异像素包围盒裁出不透明图层，形状的 `xfrm` 按裁图矩形写回，因此字号/行距/换行/位置与原版逐像素一致），
每个顶层形状替换为同 id/同 xfrm 的 `p:pic`，`p:timing` 原样保留（spid 不变 → 出场顺序与动画继续生效）；
只有媒体播放时序（`presetClass="mediacall"`）的页面仍走整页图片，并把媒体 `spid` 重映射后保留时序。
无法逐形状映射（文本段落级/图表内部）的页面退回整页图片并写 warning。需要完整可编辑时用「字体映射」。
渲染失败的页会保留原内容并在报告里给出警告（不会静默丢页）。

**关于 WPS：** 程序也会尝试用本机的 WPS 演示（自动化 ProgID 依次探测 `KWPP.Application`、
`WPP.Application`、`Kingsoft.Presentation` 等）逐页导出图片。WPS 各版本导出能力不一：
`Slide.Export(路径, 格式, 宽, 高)` 不可用时依次退化为 3 参（原始尺寸）和仅路径调用，
PDF 导出也有多套回退。WPS 与 PowerPoint 的渲染结果本身也可能有细微差异（字距、行距），
所以对版式极敏感的文件，固化后建议在 UOS 上用 WPS 抽查一两页。用
`PPTUOS-cli.exe --check-office` 可先确认本机检测到的是哪个宿主；失败时改用「字体映射」模式即可。

### 3. 字体映射（remap）

纯 XML 改写（不需要 Office），用 `Ox` 批量处理 `ppt\**\*.xml` 与 `docProps\*.xml`：

- 替换所有 `a:latin`/`a:ea`/`a:cs`/`a:sym`/`a:font` 的 `typeface`（跳过 `+mn-lt` 这类主题引用），
  包括主题 `majorFont`/`minorFont` 与项目符号字体 `a:buFont`；映射表取每个 Windows 字体的
  第一候选（如 微软雅黑→思源黑体、宋体→思源宋体、Calibri→Carlito、Arial→Liberation Sans）。
- 主题 `ea`/`cs` 为空时补默认中文字体，`presentation.xml` 的 `a:latin` 补兄弟 `a:ea`，
  保证中英文都走已安装字体。
- 固定行距：`a:lnSpc/a:spcPts val=N` → `a:spcPct val=round(N/(maxRunSize×1.2)×100000)`，
  限制在 50%~300%。这样换字体后行高按字体比例缩放，不再“变宽/变窄”。
- `spAutoFit` → `noAutofit`（保留 `normAutofit`），防止文本框随新字体伸缩导致移位。
  `--no-line-fix` / `--no-lock-autofit` 可分别关闭这两项。

取舍：文件仍可编辑、体积小、几秒完成；但字体字形毕竟不同，个别长行可能轻微变宽/换行
（诊断报告会标出高风险字体）。**不要**把 remap 产物与原件做像素对比——字形不同属于预期。

### 4. 字体随行包（fontpack）

从 Windows 字体目录找到文件用到的字体文件（`.ttf/.ttc/.otf/.otc`，保留原文件名），打包：

```
原名_UOS字体包\
├─ fonts\                字体文件
├─ install-fonts.sh      一键安装（拷到 ~/.local/share/fonts 或 ~/.fonts，fc-cache）
├─ check-fonts.sh        检查缺失字体；输出清单可再导入 GUI/--uos-fonts
├─ fonts.conf            fontconfig 别名兜底（把 Windows 字体名映射到已装字体）
├─ readme.txt
└─ fontpack.manifest.json  字体名/文件/大小/来源、缺失与跳过清单
```

脚本为 **UTF-8 无 BOM + LF**，UOS 端 `bash install-fonts.sh` 即可。只导出字体文件、
**不内嵌进 pptx**：字体版权由使用者负责（微软雅黑、宋体、方正等均为商业字体）。

## 验证方法（QA）

### 一键全量验证

```powershell
powershell -ExecutionPolicy Bypass -File test\qa.ps1
```

默认对 `test\samples` 下 4 个样本 × 4 种模式调用 `out\PPTUOS-cli.exe --cli`，
对每个产物运行 `test\verify.py`，生成 `test\report.md`（每项含耗时、产物大小、页数、
字体替换数、verify 通过/警告/失败数、MAD、引擎警告、失败原因）与原始日志 `test\out\_logs\`。

常用参数：

```powershell
test\qa.ps1 -Exe out\PPTUOS-cli.exe          # 指定被测程序（默认就是它）
test\qa.ps1 -Only sample_basic               # 只跑名字含 sample_basic 的样本
test\qa.ps1 -Modes diagnose,remap -SkipCom   # 只跑指定模式，跳过 PowerPoint 渲染对比
test\qa.ps1 -MadPages 0                      # MAD 比对全部页面（默认前 4 页）
test\qa.ps1 -KeepOut                         # 保留上次产物与日志
```

`-Exe` 不存在时打印中文提示并退出码 2；任一验收项 FAIL 时退出码 1。脚本会自动清理
上一次残留的无窗口 PowerShell/PowerPoint 实例；flatten 遇到 PowerPoint COM 瞬时故障
（`0x800706BA` 等）会自动清理并重试一次，并在报告“备注”里记录。

### verify.py 校验项

```powershell
python test\verify.py --pptx 产物.pptx [--orig 原件.pptx] --mode flatten|remap|fontpack|diagnose
python test\verify.py --pptx 产物.pptx --orig 原件.pptx --mode flatten --report out.json --no-com
```

| 模式 | 检查内容 |
| --- | --- |
| 通用 | zip CRC、无重复条目、必需部件、rels/Content_Types 无悬空、**XML 声明编码与字节一致**、页数与原件一致、python-pptx 能重新打开 |
| flatten | 每页 spTree 只有一个整页 `p:pic`、无残留文字/形状、图片存在于 `ppt/media` 且 `r:embed` 可解析、扩展名已在 Content_Types 声明、`off/ext` 铺满页面、主题/母版/版式无 Windows 缺失字体名；**MAD < 2.0** |
| remap | 无映射表里的 Windows 字体残留、`a:lnSpc` 下无 `a:spcPts`、slide-like 部件无 `spAutoFit`、主题 ea/cs 非空、与原件逐页文本完全一致、统计替换处数 |
| fontpack | 目录与 5 个必需文件、`fonts/` 有字体文件或明确警告、manifest 与文件大小一致、`.sh` 为 UTF-8 无 BOM + LF 且通过 `bash -n`、`fonts.conf` 有 fontconfig 根 |
| diagnose | HTML 存在、UTF-8、结构完整、含中文与关键词 |

像素对比（MAD）只在 flatten 使用：用 `test\render_pptx.ps1`（PowerPoint COM）分别把原件与
产物渲染为 PNG，**渲染宽度取产物整页图片的原始像素宽度**（220 DPI 约 2933 px），逐页求
平均绝对差后取平均。固定 1600 px 会把原生图片下采样，密集小字页面因重采样差异出现假失败，
因此不使用固定宽度。阈值 2.0（0~255 灰度差），实测 4 个样本为 0.045~0.355。

### 重新生成样本

```powershell
python test\make_sample.py                    # 4 个样本 → test\samples
python test\make_sample.py --big-slides 20    # 让压力样本有 20 页
```

样本内容经过 PowerPoint 实际打开验证：`sample_basic`（16:9 基础版式）、`sample_dense`
（密集文字、固定 18 pt 行距、`spAutoFit`）、`sample_4x3`（4:3 老模板、主题字体、隐藏页）、
`sample_big`（12 页：表格/图表/图片/组合/旋转文字/40 文本框压力页）。

### 资源文件自检

```powershell
python test\check_assets.py
```

校验 `assets\mapping.json`、`assets\uos_fonts.json` 的 JSON 合法性、映射目标必须在 UOS
字体清单内、置信度取值、`help.txt`/`docs\帮助文本.md` 大小（≤3 KB）与无 Markdown 记号。

## 自定义字体映射

`assets\mapping.json` 是内置映射表（结构见文件内 `_comment`）。想覆盖或追加时，不必改内置
文件，把自定义表放在 **exe 同目录的 `mapping.user.json`**，或用 `--mapping FILE` 指定：

```json
{
  "version": 1,
  "mappings": [
    { "from": "微软雅黑", "to": ["思源黑体", "Noto Sans CJK SC"], "confidence": "high", "note": "无衬线，字重接近" },
    { "from": "仿宋_GB2312", "to": ["方正仿宋", "思源宋体"], "confidence": "medium", "note": "公文字体，优先方正仿宋" }
  ]
}
```

规则：`to` 的第一个候选会被实际使用；`confidence` 仅用于诊断报告的风险提示；
匹配顺序为精确 → 归一化（去空格、大小写、全半角）→ 子串。UOS 字体清单同理，可用
`--uos-fonts FILE` 指定（每行一个字体名，或直接传 `check-fonts.sh` 的输出）。

## 已知限制

- **排版固化必须在本机有 PowerPoint**（或 WPS 演示）的 Windows 上运行，COM 自动化会短暂
  弹出 PowerPoint 窗口；无 Office 时请用字体映射/字体随行包，或先导出 PDF。
- `.ppt`（97-2003 二进制）不支持，请先用 PowerPoint 另存为 `.pptx`。
- 图片版（flatten）不可编辑、不可检索、放大可能模糊（取决于 DPI）、体积约为原件的数倍。
- 可编辑版（remap/fontpack）在 UOS 上的最终排版仍受 WPS/LibreOffice 渲染引擎影响：两者与
  Office 的字距、行高算法不同，个别页面可能仍有细微差异；以图片版作为“绝对不跑版”的兜底。
- 字体版权：字体随行包只复制字体文件、不内嵌进 pptx；微软雅黑、宋体、方正、华文等属商业
  字体，分发与安装前请确认授权。
- MAD 像素对比只反映“Windows 上 PowerPoint 渲染原件 vs 产物”的差异，不代表 UOS 端实际
  效果；UOS 端仍需人工打开确认。
- `test\qa.ps1`、`test\verify.py` 依赖本机 Python 3.8+（python-pptx、Pillow、lxml、numpy）、
  PowerShell 5.1、msys2 bash 与 PowerPoint，仅用于开发/验收，不随 exe 分发。
- PowerPoint COM 偶发瞬时故障（残留实例、RPC 中断）：qa.ps1 会自动清理并重试一次；手工
  命令行使用时若报 `0x800706BA`，结束残留的 `POWERPNT.EXE` 后重试即可。

## 免责声明

本工具会改写 pptx 结构（排版固化为破坏性改写），虽然默认保留 `_原始可编辑` 备份，仍请：
对重要文件先备份、先跑诊断；不要在唯一副本上直接处理；字体随行包的分发/安装须遵守字体
授权；本工具按“现状”提供，作者不对因使用导致的文件损坏、字体侵权或演示事故负责。

## 相关文档

- [使用说明](使用说明.md)：面向非程序员的步骤化教程与常见问题
- [签名与防误报](签名与防误报.md)：发布者（数字签名）设置、自签名/OV/EV 证书对比、杀软误报申诉
- [帮助文本](帮助文本.md)：GUI「帮助」对话框的纯文本内容（`assets\help.txt`）
- [SPEC.md](../SPEC.md)：四种模式的完整需求与实现契约
