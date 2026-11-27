# longimg2pdf

把**长截图**（微信/QQ 聊天记录、网页长截图、账单流水等）自动切分成**标准 A4 多页 PDF**，每一页都是精确的物理尺寸（210×297 mm），直接打印即可，无需在打印对话框里手动缩放。

> 纯 PowerShell + ImageMagick，无第三方依赖，换电脑改个 `config.ini` 就能用。

## ✨ 功能特性

- **修复“PDF 高度特别高”的经典坑**：强制写入 `-units PixelsPerInch -density`，保证页面是真实 A4 而不是被放大 2.5 倍的巨页（原理见下方）
- 读取独立 `config.ini`，换电脑只改配置、不改代码
- 自动分页 + 相邻页**重叠**（默认 60px），避免文字/气泡被切断
- 支持纸张：`a4 / a3 / a5 / letter / legal / b5`
- 支持方向：`portrait 竖版 / landscape 横版 / auto 按图片宽高比自动判断`
- 可配置**页边距**（mm）与**末页是否补白**
- 可选 **JPEG（体积小）** 或 **PNG（无损、文字最锐）** 内页编码
- ImageMagick 路径**自动探测**（PATH → 同级便携版 → 注册表 → 常见目录），找不到时交互式输入并**自动写回 config.ini**
- 输出后自动解析 PDF `/MediaBox` 校验每页真实尺寸，不符会告警
- 批量处理、自动清理临时文件、非交互环境（CI/重定向）自动降级

## 📋 前置依赖

- **ImageMagick 7**（`magick.exe`）— 下载：<https://imagemagick.org/>（Windows 可选 Portable 便携版，解压即用）
- **Windows PowerShell 5.1+**（系统自带）或 PowerShell 7

## 🚀 快速开始

1. 把 `longimg2pdf.ps1`、`config.ini`、`run.bat` 放在同一目录
2. 把要处理的长截图（`.png/.jpg/...`）放到该目录
3. 双击 **`run.bat`**
4. 按提示选方向（竖/横/自动），不选则 5 秒后走默认
5. 同目录得到同名 `.pdf`，每页都是标准 A4

## ⚙️ 配置说明 `config.ini`

```ini
[ToolPath]
; magick.exe 路径；已加 PATH 填 magick，否则填完整路径；留空则自动搜索
magickExePath=magick

[Image]
; 识别的图片后缀，逗号分隔
imgExtensions=.png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff

[Page]
paper=a4            ; a4 / a3 / a5 / letter / legal / b5
orientation=auto    ; portrait / landscape / auto（interactive=false 时生效）
dpi=300             ; 300 适合打印；150 文件更小
marginMm=0          ; 四边白边（毫米），打印机一般有 ~5mm 不可打印区
overlap=60          ; 相邻页重叠像素，防止切断文字
padLastPage=true    ; true=末页补白成完整 A4；false=末页保留实际高度

[Encode]
useJpeg=true        ; true=JPEG 体积小；false=PNG 无损文字更锐
jpegQuality=85

[Output]
outputDir=          ; 留空=与源图同目录；可填子目录名（自动创建）

[Runtime]
interactive=true    ; true=运行前弹出方向选择并倒计时
timeoutSec=5        ; 倒计时秒数，超时用默认
defaultSelect=3     ; 1=竖版 2=横版 3=自动
```

> **换电脑不想改 `config.ini`？** 在同目录新建 `config.local.ini`，只写需要覆盖的项即可，例如：
> ```ini
> [ToolPath]
> magickExePath=E:\Tools\ImageMagick\magick.exe
> [Page]
> dpi=150
> ```
> 该文件优先级更高，且已被 `.gitignore` 忽略，不会污染仓库。
> 若两处都没填有效路径，脚本会自动搜索 PATH / 注册表 / 常见目录，找不到时交互式询问并**自动写回配置**。

### 常用组合

| 场景 | 建议配置 |
| :--- | :--- |
| 微信/QQ 聊天长截图打印 | `paper=a4` `orientation=auto` `dpi=300` `useJpeg=true` `padLastPage=true` |
| 追求文字最清晰（打印小字） | `useJpeg=false`（PNG 无损）、`dpi=300` |
| 省空间/快速预览 | `dpi=150` `useJpeg=true` |
| 需要留装订边 | `marginMm=5` |

## 🧠 为什么之前“高度特别高”（原理）

ImageMagick 把图片转 PDF 时，**页面物理尺寸由图片的 density 元数据（数值 + 单位）决定，而不是像素数**：

- 源截图常自带 `units=PixelsPerCentimeter`
- 若只写 `-density 300` 而不写 `-units PixelsPerInch`，`300` 会被当成 **300 px/cm**（= 762 px/inch）
- 若单位彻底丢失，则回退默认 **96 dpi**

两种情况都会让 `2480×3508 px` 的页面被写成 `1860×2631 pt`（≈ **655×928 mm**），于是“一页顶好几页 A4、高度爆表”。

本脚本对**每张分页**和**最终 PDF**都强制：

```
-units PixelsPerInch -density <dpi>
```

并在缩放前清掉源图继承的 px/cm 密度，`-crop` 后加 `+repage` 消除页面偏移，从根本上保证每页 = 精确 A4。

> 校验时若系统未装 Ghostscript，`magick identify` 只会报告 PDF 首页，因此脚本改为直接解析 PDF 内部 `/MediaBox` 来核对每一页。

## ⚠️ 注意事项

1. **编码**：`longimg2pdf.ps1` 必须保存为 **UTF-8 with BOM**，否则 Windows PowerShell 5.1 会把中文按 GBK 解析而报错。
2. **打印**：用对应纸张、缩放选 **100% / “实际大小”**，不要选“适应页面”，否则又被重新缩放。
3. **超清小字**：把 `useJpeg=false` 切成 PNG；聊天截图默认 JPEG 85 + 4:4:4 采样已足够清晰且体积小很多。
4. **重叠**：`overlap` 越大越不容易切断文字，但相邻页重复内容越多。
5. 临时目录 `tmp_split/` 处理完自动删除。

## 📄 文件清单

```
longimg2pdf/
├── README.md
├── config.ini          # 配置（换电脑只改这里）
├── longimg2pdf.ps1     # 主脚本（UTF-8 with BOM）
├── run.bat             # 双击入口（纯 ASCII，含 BOM 自愈）
├── LICENSE             # MIT
├── examples/           # 示例图目录（.gitignore 已放行，可放演示截图）
└── .gitignore          # 默认忽略个人图片/PDF/config.local.ini
```

## ☁️ 上传到 GitHub

本目录可能位于某个更大的本地仓库里，建议为它单独建仓库：

```bat
cd longimg2pdf
git init
git add README.md config.ini longimg2pdf.ps1 run.bat LICENSE .gitignore
git commit -m "init: long screenshot to A4 PDF"
git branch -M main
git remote add origin https://github.com/<你的用户名>/longimg2pdf.git
git push -u origin main
```

> `.gitignore` 已默认忽略 `*.png/*.pdf` 等个人素材，不会把聊天记录截图传上去。
> 想附带示例图，放到 `examples/` 目录即可（已在 `.gitignore` 中放行）。

## 📜 License

MIT
