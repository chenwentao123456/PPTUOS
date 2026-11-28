# PPTUOS 自动验证报告

- 生成时间：2026-11-28 19:41:13
- 被测程序：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\out\PPTUOS-cli.exe`（194048 字节，2026-11-28 19:32:28）
- 样本目录：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\samples`（6 个样本）
- 输出目录：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out`
- 校验脚本：`test\verify.py`（MAD 阈值 2.0，抽样前 4 页；按产物整页图片的原始分辨率渲染对比；使用 PowerPoint COM 渲染对比）
- 环境：PowerShell 5.1.26100.9818，Python 3.12.14；清理残留自动化 PowerPoint 进程 1 个
- 结论：**全部通过**（共 24 项，PASS 24 / FAIL 0，总耗时 171 秒）

## 汇总

| 样本 | 诊断 | 排版固化 | 字体映射 | 字体随行包 |
| --- | --- | --- | --- | --- |
| sample_4x3.pptx | PASS | PASS | PASS | PASS |
| sample_anim.pptx | PASS | PASS | PASS | PASS |
| sample_basic.pptx | PASS | PASS | PASS | PASS |
| sample_big.pptx | PASS | PASS | PASS | PASS |
| sample_dense.pptx | PASS | PASS | PASS | PASS |
| sample_media.pptx | PASS | PASS | PASS | PASS |

## 明细

### sample_4x3.pptx / 诊断（diagnose）

- 结果：PASS
- CLI 退出码：0，耗时：1023 ms
- 产物：`test\out\diagnose\sample_4x3_诊断报告.html`
- 产物大小：4.2 KB
- verify.py：通过 4 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\diagnose\sample_4x3_诊断报告.html	sample_4x3.pptx	63ms
```

### sample_4x3.pptx / 排版固化（flatten）

- 结果：PASS
- CLI 退出码：0，耗时：8077 ms
- 产物：`test\out\flatten\sample_4x3_UOS.pptx`
- 产物大小：235.2 KB
- 页数：4
- 字体替换：不涉及（每页是整页图片）
- 附加输出：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_4x3_原始可编辑.pptx`
- verify.py：通过 17 / 警告 0 / 失败 0
- 像素对比（MAD）：平均 0.045，最大 0.06（第 4 页），共 4 页，阈值 2.0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_4x3_UOS.pptx	sample_4x3.pptx	7448ms
EXTRA	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_4x3_原始可编辑.pptx
```

### sample_4x3.pptx / 字体映射（remap）

- 结果：PASS
- CLI 退出码：0，耗时：1018 ms
- 产物：`test\out\remap\sample_4x3_UOS.pptx`
- 产物大小：47.6 KB
- 页数：4
- 字体替换：替换 42 处引用（5 个部件逐处对齐；原 37 种 → 现 35 种，残留 Windows 字体 0 处）
- verify.py：通过 16 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\remap\sample_4x3_UOS.pptx	sample_4x3.pptx	118ms
```

### sample_4x3.pptx / 字体随行包（fontpack）

- 结果：PASS
- CLI 退出码：0，耗时：1011 ms
- 产物：`test\out\fontpack\sample_4x3_UOS字体包`
- 产物大小：71.67 MB（12 个文件）
- verify.py：通过 10 / 警告 0 / 失败 0
- 引擎警告：
  - 未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
  - 以下字体在本机找不到字体文件，未能打包：新細明體

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\fontpack\sample_4x3_UOS字体包	sample_4x3.pptx	253ms
WARN	未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
WARN	以下字体在本机找不到字体文件，未能打包：新細明體
```

### sample_anim.pptx / 诊断（diagnose）

- 结果：PASS
- CLI 退出码：0，耗时：1014 ms
- 产物：`test\out\diagnose\sample_anim_诊断报告.html`
- 产物大小：3.3 KB
- verify.py：通过 4 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\diagnose\sample_anim_诊断报告.html	sample_anim.pptx	54ms
```

### sample_anim.pptx / 排版固化（flatten）

- 结果：PASS
- CLI 退出码：0，耗时：14118 ms
- 产物：`test\out\flatten\sample_anim_UOS.pptx`
- 产物大小：41.9 KB
- 页数：2
- 字体替换：不涉及（每页是整页图片）
- 附加输出：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_anim_原始可编辑.pptx`
- verify.py：通过 16 / 警告 0 / 失败 0
- 像素对比（MAD）：平均 1.046，最大 1.342（第 1 页），共 2 页，阈值 2.0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_anim_UOS.pptx	sample_anim.pptx	13227ms
EXTRA	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_anim_原始可编辑.pptx
```

### sample_anim.pptx / 字体映射（remap）

- 结果：PASS
- CLI 退出码：0，耗时：1018 ms
- 产物：`test\out\remap\sample_anim_UOS.pptx`
- 产物大小：34.6 KB
- 页数：2
- 字体替换：现有 42 种字体名、100 处引用（与原件部件结构差异较大，未逐处比对；残留 Windows 字体 0 处）
- verify.py：通过 16 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\remap\sample_anim_UOS.pptx	sample_anim.pptx	107ms
```

### sample_anim.pptx / 字体随行包（fontpack）

- 结果：PASS
- CLI 退出码：0，耗时：1018 ms
- 产物：`test\out\fontpack\sample_anim_UOS字体包`
- 产物大小：30.31 MB（7 个文件）
- verify.py：通过 10 / 警告 0 / 失败 0
- 引擎警告：
  - 未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
  - 以下字体在本机找不到字体文件，未能打包：新細明體

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\fontpack\sample_anim_UOS字体包	sample_anim.pptx	199ms
WARN	未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
WARN	以下字体在本机找不到字体文件，未能打包：新細明體
```

### sample_basic.pptx / 诊断（diagnose）

- 结果：PASS
- CLI 退出码：0，耗时：1019 ms
- 产物：`test\out\diagnose\sample_basic_诊断报告.html`
- 产物大小：3.4 KB
- verify.py：通过 4 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\diagnose\sample_basic_诊断报告.html	sample_basic.pptx	57ms
```

### sample_basic.pptx / 排版固化（flatten）

- 结果：PASS
- CLI 退出码：0，耗时：7077 ms
- 产物：`test\out\flatten\sample_basic_UOS.pptx`
- 产物大小：251.5 KB
- 页数：3
- 字体替换：不涉及（每页是整页图片）
- 附加输出：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_basic_原始可编辑.pptx`
- verify.py：通过 17 / 警告 0 / 失败 0
- 像素对比（MAD）：平均 0.053，最大 0.084（第 2 页），共 3 页，阈值 2.0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_basic_UOS.pptx	sample_basic.pptx	6898ms
EXTRA	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_basic_原始可编辑.pptx
```

### sample_basic.pptx / 字体映射（remap）

- 结果：PASS
- CLI 退出码：0，耗时：1013 ms
- 产物：`test\out\remap\sample_basic_UOS.pptx`
- 产物大小：41.9 KB
- 页数：3
- 字体替换：替换 28 处引用（3 个部件逐处对齐；原 34 种 → 现 33 种，残留 Windows 字体 0 处）
- verify.py：通过 16 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\remap\sample_basic_UOS.pptx	sample_basic.pptx	104ms
```

### sample_basic.pptx / 字体随行包（fontpack）

- 结果：PASS
- CLI 退出码：0，耗时：1020 ms
- 产物：`test\out\fontpack\sample_basic_UOS字体包`
- 产物大小：53.42 MB（9 个文件）
- verify.py：通过 10 / 警告 0 / 失败 0
- 引擎警告：
  - 未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
  - 以下字体在本机找不到字体文件，未能打包：新細明體

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\fontpack\sample_basic_UOS字体包	sample_basic.pptx	167ms
WARN	未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
WARN	以下字体在本机找不到字体文件，未能打包：新細明體
```

### sample_big.pptx / 诊断（diagnose）

- 结果：PASS
- CLI 退出码：0，耗时：1020 ms
- 产物：`test\out\diagnose\sample_big_诊断报告.html`
- 产物大小：4.3 KB
- verify.py：通过 4 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\diagnose\sample_big_诊断报告.html	sample_big.pptx	57ms
```

### sample_big.pptx / 排版固化（flatten）

- 结果：PASS
- CLI 退出码：0，耗时：8084 ms
- 产物：`test\out\flatten\sample_big_UOS.pptx`
- 产物大小：1.00 MB
- 页数：12
- 字体替换：不涉及（每页是整页图片）
- 附加输出：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_big_原始可编辑.pptx`
- verify.py：通过 17 / 警告 0 / 失败 0
- 像素对比（MAD）：平均 0.055，最大 0.116（第 4 页），共 4 页，阈值 2.0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_big_UOS.pptx	sample_big.pptx	7803ms
EXTRA	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_big_原始可编辑.pptx
```

### sample_big.pptx / 字体映射（remap）

- 结果：PASS
- CLI 退出码：0，耗时：1016 ms
- 产物：`test\out\remap\sample_big_UOS.pptx`
- 产物大小：70.2 KB
- 页数：12
- 字体替换：替换 262 处引用（13 个部件逐处对齐；原 38 种 → 现 34 种，残留 Windows 字体 0 处）
- verify.py：通过 16 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\remap\sample_big_UOS.pptx	sample_big.pptx	152ms
```

### sample_big.pptx / 字体随行包（fontpack）

- 结果：PASS
- CLI 退出码：0，耗时：1012 ms
- 产物：`test\out\fontpack\sample_big_UOS字体包`
- 产物大小：88.68 MB（12 个文件）
- verify.py：通过 10 / 警告 0 / 失败 0
- 引擎警告：
  - 未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
  - 以下字体在本机找不到字体文件，未能打包：新細明體

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\fontpack\sample_big_UOS字体包	sample_big.pptx	205ms
WARN	未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
WARN	以下字体在本机找不到字体文件，未能打包：新細明體
```

### sample_dense.pptx / 诊断（diagnose）

- 结果：PASS
- CLI 退出码：0，耗时：1016 ms
- 产物：`test\out\diagnose\sample_dense_诊断报告.html`
- 产物大小：3.4 KB
- verify.py：通过 4 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\diagnose\sample_dense_诊断报告.html	sample_dense.pptx	55ms
```

### sample_dense.pptx / 排版固化（flatten）

- 结果：PASS
- CLI 退出码：0，耗时：8070 ms
- 产物：`test\out\flatten\sample_dense_UOS.pptx`
- 产物大小：683.6 KB
- 页数：4
- 字体替换：不涉及（每页是整页图片）
- 附加输出：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_dense_原始可编辑.pptx`
- verify.py：通过 17 / 警告 0 / 失败 0
- 像素对比（MAD）：平均 0.355，最大 1.111（第 2 页），共 4 页，阈值 2.0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_dense_UOS.pptx	sample_dense.pptx	7140ms
EXTRA	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_dense_原始可编辑.pptx
```

### sample_dense.pptx / 字体映射（remap）

- 结果：PASS
- CLI 退出码：0，耗时：1021 ms
- 产物：`test\out\remap\sample_dense_UOS.pptx`
- 产物大小：50.3 KB
- 页数：4
- 字体替换：替换 111 处引用（5 个部件逐处对齐；原 34 种 → 现 33 种，残留 Windows 字体 0 处）
- verify.py：通过 16 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\remap\sample_dense_UOS.pptx	sample_dense.pptx	109ms
```

### sample_dense.pptx / 字体随行包（fontpack）

- 结果：PASS
- CLI 退出码：0，耗时：1015 ms
- 产物：`test\out\fontpack\sample_dense_UOS字体包`
- 产物大小：53.42 MB（9 个文件）
- verify.py：通过 10 / 警告 0 / 失败 0
- 引擎警告：
  - 未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
  - 以下字体在本机找不到字体文件，未能打包：新細明體

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\fontpack\sample_dense_UOS字体包	sample_dense.pptx	180ms
WARN	未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
WARN	以下字体在本机找不到字体文件，未能打包：新細明體
```

### sample_media.pptx / 诊断（diagnose）

- 结果：PASS
- CLI 退出码：0，耗时：1020 ms
- 产物：`test\out\diagnose\sample_media_诊断报告.html`
- 产物大小：3.3 KB
- verify.py：通过 4 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\diagnose\sample_media_诊断报告.html	sample_media.pptx	54ms
```

### sample_media.pptx / 排版固化（flatten）

- 结果：PASS
- CLI 退出码：0，耗时：7082 ms
- 产物：`test\out\flatten\sample_media_UOS.pptx`
- 产物大小：179.0 KB
- 页数：1
- 字体替换：不涉及（每页是整页图片）
- 附加输出：`C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_media_原始可编辑.pptx`
- verify.py：通过 17 / 警告 0 / 失败 0
- 像素对比（MAD）：平均 0.479，最大 0.479（第 1 页），共 1 页，阈值 2.0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_media_UOS.pptx	sample_media.pptx	6666ms
EXTRA	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\flatten\sample_media_原始可编辑.pptx
```

### sample_media.pptx / 字体映射（remap）

- 结果：PASS
- CLI 退出码：0，耗时：1010 ms
- 产物：`test\out\remap\sample_media_UOS.pptx`
- 产物大小：59.6 KB
- 页数：1
- 字体替换：现有 42 种字体名、200 处引用（与原件部件结构差异较大，未逐处比对；残留 Windows 字体 0 处）
- verify.py：通过 16 / 警告 0 / 失败 0

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\remap\sample_media_UOS.pptx	sample_media.pptx	106ms
```

### sample_media.pptx / 字体随行包（fontpack）

- 结果：PASS
- CLI 退出码：0，耗时：1015 ms
- 产物：`test\out\fontpack\sample_media_UOS字体包`
- 产物大小：30.31 MB（7 个文件）
- verify.py：通过 10 / 警告 0 / 失败 0
- 引擎警告：
  - 未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
  - 以下字体在本机找不到字体文件，未能打包：新細明體

- CLI 输出（前 6 行）：

```
RESULT	ok	C:\Users\tian1\Documents\deepseek-harness\default-workspace\PPTUOS\test\out\fontpack\sample_media_UOS字体包	sample_media.pptx	164ms
WARN	未在 Windows 上找到字体文件：新細明體（可能未安装，或属于 Office 云端/嵌入字体；可手动把字体文件放入 fonts/ 目录）
WARN	以下字体在本机找不到字体文件，未能打包：新細明體
```


## UOS 脚本语法检查（bash -n，只读）

| 脚本 | 结果 | 说明 |
| --- | --- | --- |
| assets\check_fonts.sh | PASS |  |
| assets\install_fonts.sh | PASS |  |

## 说明

- `verify.py` 的检查项：zip 完整性、XML 声明编码与实际字节一致、rels/Content_Types 无悬空、页数与原件一致、python-pptx 可重新打开；flatten 还检查每页只有一张整页图片、无残留文字、图片铺满页面、图片扩展名已声明、主题/母版/版式无 Windows 缺失字体名，并用 PowerPoint 渲染原件与产物算 MAD（渲染宽度取产物整页图片的原始像素宽度，避免重采样误差；< 2.0 视为版式一致）；remap 检查 Windows 专有字体残留、固定磅值行距（a:spcPts）、spAutoFit、主题中文字体，并与原件逐页比对文本；fontpack 检查字体包 5 个必需文件、manifest 与字体文件一致、`.sh` 为 UTF-8 无 BOM + LF 且通过 `bash -n`。
- 本报告只反映本机（Windows + Microsoft PowerPoint）实测结果；UOS 端 WPS/LibreOffice 的最终效果仍需在 UOS 上人工打开确认。
- 原始日志（CLI stdout/stderr、verify.py 输出）在 `test\out\_logs`。