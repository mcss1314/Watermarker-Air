# Watermarker-Air

**Watermarker-Air** is a high-performance, transaction-safe Sigil plugin for batch-watermarking images inside EPUB e-books. It supports context-aware blacklist filtering, a built-in visual configuration editor, an optional two-stage confirmation workflow, cross-format conversion with full reference synchronization, color management, animation protection, and high bit-depth downsampling warnings.

## 🌟 Key Features

- **Multi-Format Support & Cross-Format Conversion**: Reads and processes `JPG`, `JPEG`, `PNG`, and `WebP` images. Output can preserve the original format (`keep`) or convert uniformly to `jpeg`, `png`, or `webp`.
- **Fail-Closed Transaction Safety & Full Reference Sync**:
  - All processed images are staged in a temporary directory and committed atomically only after the entire batch succeeds. Any error or mid-run cancellation discards changes so the source EPUB is never left half-modified.
  - Cross-format conversions run strict preflight checks, migrate EPUB 3 Manifest attributes (`properties`, `fallback`, `media-overlay` with cycle detection), update OPF cover metadata, and rewrite references across all XHTML, SVG (including `<svg:image xlink:href>`), `srcset`, inline `style`, `<style>`, and external CSS `url(...)` declarations using a lexer-grade parser (leaving comments and normal string literals untouched).
- **Raster & SVG Vector Watermarks**: Supports standard raster images (PNG/WebP/JPG) as well as SVG vector watermarks rendered on demand via `resvg-py` (automatically re-rasterizing at exact target width for high-resolution illustrations when percentage sizing exceeds the initial raster width).
- **Production Image Quality & High Bit-Depth Warnings**:
  - **High Bit-Depth Detection & Safe Downsampling**: Detects 16-bit PNGs (IHDR), 12-bit JPEGs (SOF), high bit-depth TIFFs, and Pillow `I;16*`/`I`/`F` modes. Linearly scales 16-bit grayscale and 32-bit images down to 8-bit (preserving `tRNS` transparency) instead of clipping to white. When high bit-depth images are processed, the completion dialog elevates to a warning dialog with a dedicated `⚠️` downsampling notice and lists affected files in the Sigil console report.
  - **EXIF Orientation & ICC Color Management**: Applies pixel-level EXIF orientation transposition (with a zero-copy fast path when orientation is `1`/absent) and resets the Orientation tag to `1`. Preserves matching RGB ICC profiles, converts CMYK/Gray/LAB ICC profiles to sRGB via thread-local cached LittleCMS transforms, and safely strips mismatched or corrupted ICC profiles with explicit warnings.
  - **Animated Image Protection**: Automatically detects and skips multi-frame GIF, APNG, and animated WebP files to prevent frame loss.
- **Context-Aware Blacklist Filtering**: Uses a lightweight `HTMLParser` stack tracker (supporting namespaced tags like `<svg:image>`) to exclude images by HTML chapter filename (`exclude_html`), image filename (`exclude_images`), ancestor/element CSS class (`exclude_classes`), or HTML tag (`exclude_tags`).
- **Two-Stage GUI & Visual Config Editor**:
  - **Stage 1 (Chapter Selection)**: Lists all spine HTML chapters (all selected by default, supporting `Ctrl`/`Shift` multi-select and `Ctrl+A`/`Cmd+A`), with an integrated visual configuration editor that validates and hot-reloads settings without restarting Sigil.
  - **Stage 2 (Optional Image Confirmation)**: When enabled, displays every image that passed blacklist filtering so you can include or exclude individual files before processing.
- **High-Throughput Concurrent Pipeline**: Powered by `ThreadPoolExecutor` (1–32 threads, default `4`) with memory backpressure driven by zero-decode binary header probing, LRU scaled-watermark caching, thread-local CMS transform caching, and fast pruning for text-only chapters and non-`url()` HTML/CSS nodes.
- **Smart PNG Compression**: When outputting PNGs with `quality < 100`, automatically uses the optional `imagequant` library for high-quality lossy quantization, falling back gracefully to Pillow lossless PNG compression if unavailable.

## 📦 Dependencies

- **Required Core Dependency**:
  - `Pillow >= 8.0.0` (with JPEG and PNG/zlib codec support)
- **Optional On-Demand Dependencies** (not required upfront; if needed and missing, the plugin opens a guided dialog with a one-click copyable install command):
  - `resvg-py`: Only required when using an `.svg` watermark.
  - `imagequant`: Only used for lossy PNG quantization when `quality < 100`; automatically falls back to standard Pillow lossless PNG compression if absent.

> If a dependency is not installed in Sigil's Python environment, you can install it directly into the plugin's `vendor/` directory:
> ```bash
> "<Sigil Python Path>" -m pip install Pillow --target="<Plugin Dir>/vendor"
> ```

## 🚀 Installation

1. Open Sigil and go to `Plugins` → `Manage Plugins` → `Add Plugin`, then select the plugin `.zip` package.
2. Sigil installs plugins into its official plugin folder (on Windows, typically `%LOCALAPPDATA%\sigil-ebook\sigil\plugins`).
3. Launch **Watermarker-Air** from `Plugins` → `Edit` in the menu bar.

## ⚙️ Configuration

Settings are stored as JSON in Sigil's official `plugins_prefs/<plugin_name>/<plugin_name>.json` path (auto-generated on first run). You can edit all options directly through the built-in **Config Editor** dialog in the plugin window, or open the JSON file externally.

### Default Configuration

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

### Key Options

| Option | Allowed Values / Range | Description |
| :--- | :--- | :--- |
| `threads` | Integer `1–32` | Number of concurrent worker threads (default `4`) |
| `filter.*` | Array of strings | Exclude images by chapter filename, image filename, CSS class, or HTML tag |
| `process.target_formats` | `jpg` / `jpeg` / `png` / `webp` | Source image formats eligible for watermarking |
| `process.output_format` | `keep` / `jpg` / `jpeg` / `png` / `webp` | `keep` retains original formats; other values trigger transaction-safe conversion and reference rewriting |
| `process.quality` | Integer `1–100` | Output compression quality (triggers `imagequant` for PNGs when `< 100`) |
| `watermark.image_filename` | Relative to plugin dir or absolute path | Watermark source image (PNG, SVG, WebP, JPG, or JPEG) |
| `watermark.width` | `percent` (`1–100`) or `px` (`1–10000`) | Watermark width (aspect ratio preserved) |
| `watermark.x_margin` / `y_margin` | `left`/`right`, `top`/`bottom`; `percent` or `px` | Corner anchor and horizontal/vertical margin |
| `watermark.opacity` | Float `0.0–1.0` | Watermark opacity |
| `watermark.rotation` | Float `-360.0–360.0` | Counter-clockwise rotation angle in degrees |

## 💡 Usage

1. Open your EPUB in Sigil and launch **Watermarker-Air** from the `Plugins` menu.
2. Click **Open Config** (bottom-left) to select your watermark image, output format, and blacklist rules, then save to hot-reload immediately.
3. Select the HTML chapters to scan (all selected by default). Check **Image Secondary Confirmation** if you want to review individual matched images before processing.
4. Click **Scan & Process** (or confirm your final image selection in Stage 2).
5. When finished, the summary dialog reports processed counts, skipped files, cross-format sync stats, skipped animations, ICC notices, and any high bit-depth downsampling warnings. Full per-file details are printed in Sigil's **Plugin Runner Console**.
