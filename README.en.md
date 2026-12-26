<div align="center">

<img src="docs/icon_256.png" width="110" alt="PPTUOS" />

# PPTUOS

<a href="https://github.com/chenwentao123456/PPTUOS">
  <img src="https://readme-typing-svg.demolab.com?font=Segoe+UI&weight=600&size=21&duration=3200&pause=900&color=2F81F7&center=true&vCenter=true&width=780&lines=Make+Windows+PPTs+UOS-ready;Fonts+right+%C2%B7+Layout+intact+%C2%B7+No+re-layout;Single+EXE+%C2%B7+Offline+%C2%B7+MIT" alt="PPTUOS - Make Windows PPTs UOS-ready" />
</a>

**Take a PowerPoint made on Windows to UnionTech UOS — pixel for pixel.**
Render with PowerPoint / WPS or rewrite the OOXML: fixes wrong fonts, broken line spacing and shifted text boxes in one go.

<p>
  <a href="https://github.com/chenwentao123456/PPTUOS/releases/latest"><img src="https://img.shields.io/github/v/release/chenwentao123456/PPTUOS?style=flat-square&color=2f81f7" alt="release" /></a>
  <a href="https://github.com/chenwentao123456/PPTUOS/releases"><img src="https://img.shields.io/github/downloads/chenwentao123456/PPTUOS/total?style=flat-square&color=2ea44f" alt="downloads" /></a>
  <img src="https://img.shields.io/github/stars/chenwentao123456/PPTUOS?style=flat-square&color=e3b341" alt="stars" />
  <img src="https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0078D4?style=flat-square" alt="platform" />
  <img src="https://img.shields.io/badge/.NET%20Framework-4.x-512BD4?style=flat-square" alt=".NET" />
  <img src="https://img.shields.io/badge/WPS-compatible-FF6D00?style=flat-square" alt="WPS" />
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-8957e5?style=flat-square" alt="license" /></a>
</p>

<p>
  <a href="https://chenwentao123456.github.io/PPTUOS/">🌐 Landing Page</a> ·
  <a href="https://github.com/chenwentao123456/PPTUOS/releases/latest">⬇️ Download v2.0.0</a> ·
  <a href="docs/使用说明.md">📖 User Guide (中文)</a> ·
  <a href="docs/README.md">🧰 Technical Docs</a> ·
  <a href="README.md">🇨🇳 中文</a>
</p>

<img src="docs/gui.png" width="860" alt="PPTUOS UI" />

<sub>Swiss International Style · Chinese UI · Single EXE · Fully offline</sub>

</div>

---

## 😵 Why does it look different on another machine?

UOS ships open-source fonts — Source Han Sans/Serif, WenQuanYi — but **not Microsoft YaHei, SimSun, DengXian or Calibri**.
So when the same deck is opened on UOS: fonts get substituted → glyph widths and heights change → then fixed-point line spacing and "resize shape to fit text" make it worse.

| 😵 Root cause | 💥 Symptom on UOS | 🛠️ How PPTUOS fixes it |
| :-- | :-- | :-- |
| Missing Windows fonts (YaHei / SimSun / DengXian / Calibri…) | Text re-flows, grows, overflows its box | Font remap / Font pack |
| Paragraphs use fixed line spacing (N pt) | Lines overlap or spread apart ("串行") | Line spacing converted to proportional |
| Text boxes use "resize shape to fit text" | Boxes grow/shrink, positions drift ("错位") | Locked to no-autofit |
| Theme fonts / layouts still reference Windows fonts | "Missing font" prompt when opening | Theme and layout remapped too |

---

## 🧭 Five modes

One deck, five strategies: **Diagnose** first, then choose between pixel-perfect (one image per slide, not editable) and pure-XML rewrites that stay editable — or ship the actual font files with an install script.

| | Mode | Editable | Requires | Best for |
| :--: | :-- | :-- | :-- | :-- |
| 🔍 | **Diagnose** | Read-only | none | See font / spacing / autofit risks in an HTML report |
| 🖼️ | **Flatten** | No | PowerPoint / WPS Presentation | Reports, bids, handouts — must look identical |
| ✏️ | **Remap** | Yes | none (pure OOXML) | You still need to edit on UOS |
| 📦 | **Font pack** | Yes | none | Bring the fonts along and keep the original look |
| 🔐 | **Font embed** | Yes | PowerPoint (writes fonts in) | Show it on a machine without the fonts, still editable |

> [!TIP]
> When in doubt, do both: an image-based version for presenting and a remapped version for editing.

> [!NOTE]
> **New in 1.0.6 — Font embed**: PowerPoint writes the used fonts into the deck (standard OOXML `p:embeddedFontLst`), so it displays correctly without installing them, and text stays editable.
> PowerPoint only allows a subset of fonts (Segoe/YaHei/DengXian/Cambria…); SimSun, Calibri, Arial and Times New Roman are refused. Enable the fallback to remap those to UOS fonts.
> WPS / LibreOffice on UOS support embedded fonts only partially — if glyphs are still missing, use **Font pack**.

> [!NOTE]
> **Audio, video, hyperlinks, transitions and animations survive**: Flatten keeps audio/video objects in place
> (original icon, click to play), turns hyperlinks into invisible click hotspots at the same positions, and since
> v1.0.4 also keeps each slide's **transition** and **in-slide animations / build order**; v1.0.5 fixes the animated-shape images (PowerPoint-rendered diff layers, pixel-identical size/position/style). Note that animated slides are
> flattened shape-by-shape into images). Only text-paragraph-level / chart-internal animations fall back to a
> full-slide image (with a warning). Use **Remap** if you need editable text.

---

## 🖼️ Screenshots

<div align="center">
<table>
<tr>
<td><img src="docs/gui_diagnose.png" width="420" alt="Diagnose mode" /><br/><sub>🔍 Diagnose · risk report</sub></td>
<td><img src="docs/gui_fontpack.png" width="420" alt="Font pack mode" /><br/><sub>📦 Font pack · fonts + install script</sub></td>
</tr>
</table>
</div>

## 🚀 Quick start

<div align="center">

| ① Download | ② Drop in your deck, pick a mode | ③ Open it on UOS |
| :--: | :--: | :--: |
| Get `PPTUOS.exe` from Releases<br/><sub>single file, put it on the Desktop</sub> | Double-click, drag `.pptx` in<br/><sub>Diagnose first, then remap or flatten</sub> | Output sits next to the source<br/><sub>filename ends with `_UOS`</sub> |

</div>

> [!IMPORTANT]
> Put the exe in a **normal writable folder (Desktop / Documents)** and launch it by double-clicking. If you open a downloaded exe from a chat client, it may inherit restricted permissions and fail to write to Desktop or `%TEMP%` — since v1.0.1 PPTUOS automatically falls back to a writable folder and tells you.

---

## 💻 Command line

```powershell
# Which automation host is available: PowerPoint or WPS?
PPTUOS-cli.exe --check-office

# Flatten (image based)
PPTUOS-cli.exe --cli --mode flatten --dpi 220 --out D:\output deck.pptx

# Remap fonts (keeps it editable)
PPTUOS-cli.exe --cli --mode remap --single-family deck.pptx

# Font pack
PPTUOS-cli.exe --cli --mode fontpack --all-fonts deck.pptx

# Font embed (writes fonts into the pptx; --embed-remap for the rest)
PPTUOS-cli.exe --cli --mode embed --embed-remap deck.pptx

# Batch + diagnose
PPTUOS-cli.exe --cli --mode diagnose --out D:\reports .\decks\

# Self test (no PPT needed)
PPTUOS-cli.exe --selftest --sample test\samples
```

Contract: progress on `stderr` (`PROGRESS`), results on `stdout` (`RESULT` / `EXTRA` / `WARN`), exit code `2` on failure.

---

## 🧩 How it works

<div align="center">

<img src="docs/flow-chart.svg" width="100%" alt="PPTUOS pipeline: diagnose → flatten / remap / font pack" />

<sub>Diagnose → Flatten / Remap / Font pack</sub>

</div>

---

## 📦 Project layout

```text
PPTUOS/
├─ src/
│  ├─ CoreApi.cs          # shared data contracts (FixOptions / FixReport / FontUsage …)
│  ├─ Engine.cs           # engine entry: diagnose / flatten / remap / fontpack dispatch
│  ├─ Cli.cs, CliEntry.cs # command-line build
│  ├─ Core/               # MiniJson · Package(OOXML) · Ox(XML) · FontCatalog
│  │                      # FontScanner · OfficeCom(COM) · FlattenFixer · RemapFixer · FontPack
│  └─ Gui/                # Swiss International Style UI (MainForm · FluentControls · MappingDialog …)
├─ assets/                # embedded resources: mapping table / UOS font list / templates / icon
├─ test/                  # sample generator make_sample.py · verify.py · qa.ps1
├─ tools/                 # make-cert.ps1 · sign.ps1 (self-signed Authenticode)
└─ docs/                  # docs · screenshots · GitHub Pages landing page
```

---

## ✅ Quality & testing

- **24 / 24** — end-to-end QA: 6 sample decks × 4 modes (`test/qa.ps1`, automated)
- **MAD < 2.0** — flattened output re-rendered and diffed against the original, page by page (native resolution)
- **0 leftover missing fonts** — flattened / remapped outputs contain no missing Windows font names
- **SELFTEST PASS** — `--selftest` covers diagnose, remap, flatten and structural re-validation on 4 samples
- Outputs verified with both python-pptx and PowerPoint COM: no repair prompt, identical slide count and slide size

```powershell
# Run the whole QA suite (PowerPoint required for the flatten part)
powershell -ExecutionPolicy Bypass -File test\qa.ps1
```

---

## 🛠️ Build from source

Only needs the **.NET Framework 4.x** compiler that ships with Windows — no Visual Studio, no network.

```powershell
# GUI build → out\PPTUOS.exe
powershell -ExecutionPolicy Bypass -File build.ps1

# CLI build → out\PPTUOS-cli.exe
powershell -ExecutionPolicy Bypass -File build.ps1 -Cli

# UI preview with a stub engine (no PowerPoint needed)
powershell -ExecutionPolicy Bypass -File build.ps1 -Gui
```

> Save `.ps1` files that contain Chinese as **UTF-8 with BOM** — Windows PowerShell 5.1 otherwise reads them as ANSI and fails.

---

## 🔐 Publisher & code signing

Both exes in Releases carry an **Authenticode self-signed signature** (cert CN `chenwentao123456`; public key: [`tools/certs/pptuos-dev.cer`](tools/certs/pptuos-dev.cer)).

- Import the `.cer` into "Trusted Root Certification Authorities" and your own machine will show a **verified publisher**;
- Other machines will still warn "Unknown publisher" — an inherent limitation of self-signed certificates;
- To fully remove SmartScreen prompts you need a commercial **OV / EV code signing certificate** — `tools/sign.ps1` accepts one directly.

See **[Signing & false positives](docs/签名与防误报.md)** (Chinese).

---

## ❓ FAQ

<details>
<summary><b>Does Flatten need PowerPoint? What if I only have WPS?</b></summary>

PPTUOS probes WPS automation interfaces (`KWPP.Application` / `WPP.Application` / `Kingsoft.Presentation` …) and uses them when found; export failures fall back through several attempts. Run `--check-office`, validate with one small deck, then batch. If neither host works, use Font Remap instead.
</details>

<details>
<summary><b>Can I still edit a flattened deck?</b></summary>

No. Flatten replaces every slide with one high-resolution image — pixel-perfect, but not editable. Use Font Remap if you need to edit, or keep the automatically produced `_original editable_.pptx` next to it.
</details>

<details>
<summary><b>After remapping, will it look right on UOS?</b></summary>

Remapping switches fonts to equivalents commonly available on UOS (Source Han / Carlito / Liberation …), converts fixed line spacing to proportional and locks auto-fit — so no more overlap or drift. Glyph shapes differ slightly, which is expected.
</details>

<details>
<summary><b>Does it modify my original file? Does it upload anything?</b></summary>

Your source is untouched (new files get a `_UOS` suffix). Everything runs locally — no network, no uploads; the source is here to verify.
</details>

<details>
<summary><b>Why "Unknown publisher" or a SmartScreen warning?</b></summary>

The exe is self-signed, not on the public certificate chain. Import `tools/certs/pptuos-dev.cer` into your local Trusted Root to silence it. For distribution to others, use a commercial OV / EV certificate.
</details>

<details>
<summary><b>Can I build it myself?</b></summary>

Yes — see "Build from source". Only the Windows-bundled .NET Framework 4.x compiler is required; one `build.ps1` command produces the exe.
</details>

---

## 📚 Docs

| Doc | Contents |
| :-- | :-- |
| [User guide](docs/使用说明.md) | For non-programmers: choosing a mode, moving files to UOS |
| [Technical docs](docs/README.md) | Implementation, CLI reference, build & QA |
| [Signing & false positives](docs/签名与防误报.md) | Self-signed / OV / EV certificates, AV appeals |
| [Changelog](docs/更新记录.md) | Version history |
| [Landing page](https://chenwentao123456.github.io/PPTUOS/) | Animated introduction |

---

## ⚠️ Disclaimer

Provided "as is", without warranty of any kind. **Keep a copy of your originals** before processing important files; the author is not liable for any direct or indirect damages arising from use of this tool.

<div align="center">

**[⬆️ Back to top](#pptuos)** · If it helps, drop a ⭐

<img src="https://img.shields.io/github/stars/chenwentao123456/PPTUOS?style=social" alt="stars" />

</div>
