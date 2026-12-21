# Watermarker-Air

**Watermarker-Air**（当前版本：`V1.6.0`）是一款高性能、事务安全的 [Sigil](https://www.google.com/search?q=https%3A%2F%2Fsigil-ebook.com%2F) EPUB 电子书图片批量水印插件。支持通过多维度黑名单精准排除封面、图标等无需加水印的图片，内置图形化配置编辑器与双阶段确认流程，并具备跨格式转换、色彩管理、动画保护与高位深图片降采样警告等生产级特性。

## 🌟 核心特性

- **多格式读取与跨格式转换**：支持处理 `JPG`、`JPEG`、`PNG`、`WebP` 图片，输出格式可设为 `keep`（保持原格式）或统一转换为 `jpeg` / `png` / `webp`。
- **事务安全与全书引用自动同步（Fail-Closed）**：
  - 所有渲染结果先暂存至临时目录，整批处理零报错后再原子化提交；任一环节出错或中途关闭窗口均自动放弃修改，保护原电子书不被半提交破坏。
  - 跨格式转换前执行严格预检，提交时自动迁移 EPUB 3 Manifest 属性（`properties`、`fallback`、`media-overlay` 并做环检测）、更新 OPF 封面元数据，并通过词法级扫描器同步重写全书 XHTML、SVG（含 `<svg:image xlink:href>`）、`srcset`、内联 `style`、`<style>` 及外部 CSS 的 `url(...)` 引用（不误改注释与普通字符串）。
- **位图与 SVG 矢量水印**：支持 PNG/WebP/JPG 等位图水印以及 SVG 矢量水印（通过按需加载的 `resvg-py` 渲染；百分比模式下遇高分辨率大图会自动按目标宽度矢量重绘，避免位图放大模糊）。
- **专业画质保障与高位深警告**：
  - **高位深图片检测与安全降采样**：自动识别 16 位 PNG、12 位 JPEG、高位深 TIFF 及 `I;16*`/`I`/`F` 模式图片，对 16 位灰度及 32 位图像执行线性缩放（保留 `tRNS` 透明通道）而非直接截断变白；处理完成后会在弹窗中新增 `⚠️ 高位深图片已降采样为 8 位输出` 警告提示（自动切换为警告弹窗），并在控制台列出详细名单。
  - **EXIF 方向校正与 ICC 色彩管理**：自动按 EXIF Orientation 执行像素级旋转并将标记重置为 `1`；无损保留匹配的 RGB ICC，通过 LittleCMS 将 CMYK/灰度/LAB ICC 转换至 sRGB，对不匹配或损坏的 ICC 安全剥离并提示。
  - **动画图片自动跳过**：自动识别多帧 GIF / APNG / 动画 WebP 并跳过处理，防止丢帧。
- **上下文智能过滤**：基于轻量级 `HTMLParser` 追踪标签栈（支持 `svg:image` 等命名空间标签），可按排除章节（`exclude_html`）、排除图片文件名（`exclude_images`）、排除 CSS 类名（`exclude_classes`）与排除 HTML 标签（`exclude_tags`）精准拦截。
- **双阶段 GUI 与可视化配置单**：
  - **第一阶段（章节选择）**：列出全书 HTML 章节并默认全选，支持 `Ctrl` / `Shift` 多选与 `Ctrl+A` 全选；内置 **⚙️ 唤起配置单** 图形编辑器，支持参数校验与保存后热重载。
  - **第二阶段（图片二次确认，可选）**：勾选「🔍 图片二次确认」后，展示通过黑名单过滤的待处理图片清单，支持逐张微调。
- **高性能并发管线**：采用 `ThreadPoolExecutor`（支持 1–32 线程，默认 4 线程）与基于零解码图片头探测的内存背压控制，配合无旋转零拷贝快路径、线程局部 `ImageCms` 变换缓存、水印缩放 LRU 缓存以及纯文本章节/无 `url(` 样式快速剪枝，大幅缩短大图册处理耗时。
- **PNG 智能体积优化**：当输出包含 PNG 且质量 `< 100` 时，自动调用可选组件 `imagequant` 执行高质量颜色量化；若未安装则温和提示并自动降级为 Pillow 标准无损压缩。

## 📦 环境依赖

- **核心必选依赖**：
  - `Pillow >= 8.0.0`（需包含 JPEG 与 PNG/zlib 编解码支持）
- **按需可选依赖**（无需预装，缺失时插件会弹出带一键复制安装命令的引导窗口）：
  - `resvg-py`：仅在使用 `.svg` 矢量水印时需要。
  - `imagequant`：仅在需要 PNG 有损量化压缩（`quality < 100`）时需要；缺失时自动降级为 Pillow 无损压缩。

> 若依赖未安装在 Sigil 的 Python 环境中，可按插件引导弹窗的命令安装至插件目录的 `vendor/` 文件夹中：
> ```bash
> "<Sigil Python 路径>" -m pip install Pillow --target="<插件目录>/vendor"
> ```

## 🚀 安装指南

1. 打开 Sigil，依次点击顶部菜单栏 `插件` → `管理插件` → `添加插件`，选择本插件压缩包导入。
2. 插件默认安装至 Sigil 插件目录（Windows 通常位于 `%LOCALAPPDATA%\sigil-ebook\sigil\plugins`）。
3. 在顶部 `插件` → `编辑` 菜单中即可启动 **Watermarker-Air**。

## ⚙️ 配置说明

插件采用 JSON 格式持久化配置，默认保存在 Sigil 官方 `plugins_prefs/<插件名>/<插件名>.json` 目录中（首次运行自动生成）。推荐直接在插件主界面点击 **⚙️ 唤起配置单** 进行可视化编辑，也可点击其中的「外部编辑 JSON」手动修改。

### 默认配置结构

```json
{
  "threads": 4,
  "filter": {
    "exclude_html": ["cover.xhtml", "nav.xhtml"],
    "exclude_images": ["logo.png"],
    "exclude_classes": ["no-watermark"],
    "exclude_tags": ["p"]
  },
  "process": {
    "target_formats": ["jpg", "jpeg", "png", "webp"],
    "output_format": "keep",
    "quality": 95
  },
  "watermark": {
    "image_filename": "watermark.png",
    "width": {
      "unit_is_px_or_percent": "percent",
      "width_value": 10
    },
    "x_margin": {
      "begin_from_left_or_right": "right",
      "unit_is_px_or_percent": "percent",
      "margin_value": 5
    },
    "y_margin": {
      "begin_from_top_or_bottom": "bottom",
      "unit_is_px_or_percent": "percent",
      "margin_value": 5
    },
    "opacity": 0.5,
    "rotation": 0
  }
}
```

### 主要参数说明

| 配置项 | 可选值 / 范围 | 说明 |
| :--- | :--- | :--- |
| `threads` | 整数 `1–32` | 并发渲染线程数（默认 `4`） |
| `filter.*` | 字符串数组 | 分别按章节文件名、图片文件名、CSS 类名、HTML 标签名排除图片 |
| `process.target_formats` | `jpg` / `jpeg` / `png` / `webp` | 参与处理的源图片格式白名单 |
| `process.output_format` | `keep` / `jpg` / `jpeg` / `png` / `webp` | `keep` 保持原格式；选择其他格式将触发事务安全跨格式转换与引用同步 |
| `process.quality` | 整数 `1–100` | 输出压缩质量（PNG 且 `< 100` 时优先调用 `imagequant`） |
| `watermark.image_filename` | 相对插件目录路径或绝对路径 | 水印图片文件（支持 PNG / SVG / WebP / JPG / JPEG） |
| `watermark.width` | `percent` (`1–100`) 或 `px` (`1–10000`) | 水印宽度（按比例保持原始宽高比） |
| `watermark.x_margin` / `y_margin` | `left`/`right`、`top`/`bottom`，`percent` 或 `px` | 水印锚定角落与边距 |
| `watermark.opacity` | 浮点数 `0.0–1.0` | 水印不透明度 |
| `watermark.rotation` | 浮点数 `-360.0–360.0` | 水印逆时针旋转角度 |

## 💡 使用流程

1. 在 Sigil 中打开待处理的 EPUB 电子书，从 `插件` 菜单启动 **Watermarker-Air**。
2. 首次使用或需要调整规则时，点击左下角 **⚙️ 唤起配置单** 选择水印图片、输出格式与黑名单规则，点击「保存并生效」。
3. 在章节列表中选择要扫描配图的 HTML 章节（默认全选）；如需人工复核具体图片，勾选 **🔍 图片二次确认**。
4. 点击 **🚀 扫描并处理**（启用二次确认时在第二阶段核对图片后点击 **✅ 确认并执行**）。
5. 处理完成后，弹窗将汇总成功、跳过、跨格式同步、动画跳过、ICC 提醒以及高位深图片降采样警告；完整文件清单可在 Sigil **插件控制台** 中查看。
