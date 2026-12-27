# slidegen-mcp

![PyPI](https://img.shields.io/pypi/v/slidegen-mcp)
![Python](https://img.shields.io/badge/python-3.11%2B-blue)
![OOXML](https://img.shields.io/badge/OOXML-pure%20ECMA--376-purple)
![MCP](https://img.shields.io/badge/MCP-catalog%20mode-green)
![Ruff](https://img.shields.io/badge/code%20style-ruff-261230)
![License](https://img.shields.io/badge/license-MIT-yellow)

A cross-platform, **pure-OOXML** PowerPoint MCP server with real font-metrics QA, high-level semantic slide builders, atomic saves, direct ECMA-376 XML features, bundled design guides, and pluggable visual rendering.

**Designed for macOS, Windows, and Linux — zero Microsoft PowerPoint or Excel installation required.**

---

## Architecture

```text
MCP Client (Claude · Cursor · VS Code · Antigravity)
    │  ppt_describe / ppt_run / ppt_run_steps
    ▼
ToolCatalog (73 Tools · Catalog / Full Mode)
    ▼
Builders & OOXML (Semantic · Charts · Effects · Comments)
    ├── In-Memory Deck Store (Per-Deck Locks · Undo/Redo)
    ├── QA & Auto-Fix (fontTools Metrics · Contrast · Overlap)
    ├── Atomic Writer (ZIP/OOXML Check · fsync · os.replace)
    └── Pluggable Renderers (Win COM → Mac AE → LibreOffice → SVG)
```

---

## Key Features

- **No Office dependency:** No Apple Events, no COM `RPC_E_CALL_REJECTED`, no Full Disk Access / TCC prompts, no clipboard hijacking, and no VBA add-in injection.
- **Fast & concurrent:** In-memory store with per-deck locking and batched `ppt_run_steps` (`$prev` / `$N` references).
- **Atomic & crash-safe saves:** Validates ZIP/OOXML integrity and Markup Compatibility `Requires` prefixes, auto-repairs `python-pptx`'s missing `notesMasterIdLst` (for macOS Quick Look & Keynote compatibility), and replaces files atomically (`temp → fsync → os.replace`).
- **Deep OOXML parity:** Multi-stop gradients, outer/inner shadows, glows, reflections, soft edges, all 10 transitions (including Morph with fade fallback), 8 `p:timing` animations, comments with **exact XY coordinates on Mac & Windows**, custom shape tags, hyperlinks, sections, and native editable charts without Excel.
- **Mac ↔ Windows font guard:** Warns (or auto-substitutes) single-OS fonts like `SF Pro` or `Helvetica Neue` so decks don't drift across operating systems.
- **Real font-metrics QA + Auto-Fix:** Cached `fontTools` glyph advance tables check overflow, overlap, off-slide shapes, WCAG contrast (including dark gradients), widows, small text, and sample text.
- **Pluggable visual renderers:** Auto-selects `Windows PowerPoint COM` → `macOS PowerPoint AE (no VBA)` → `LibreOffice + PyMuPDF` → `zero-dependency wireframe SVG`.
- **Token-efficient catalog mode (default):** Exposes 3 compact meta-tools (`ppt_describe`, `ppt_run`, `ppt_run_steps`) instead of dumping 70+ tool schemas into every prompt.

---

## Tool Categories

In default catalog mode, use `ppt_describe` to inspect any tool's parameters and `ppt_run` / `ppt_run_steps` to execute them (73 tools total):

| Area | Categories | Highlights |
| --- | --- | --- |
| **Deck & Slides** | `deck` (8), `slides` (9), `edit` (2), `theme` (2) | Create/open/save/close, undo/redo, slide CRUD, theme presets |
| **Semantic Builders** | `semantic` (8) | Hero, KPI, cards, two-column, timeline, chart, table, quote slides |
| **Content & Layout** | `shapes` (7), `tables` (3), `charts` (2), `text` (3), `layout` (4), `icons` (2) | Native shapes, tables, editable charts, alignment, Material Symbols |
| **OOXML Features** | `effects` (1), `animation` (3), `comments` (3), `hyperlinks` (3), `sections` (2), `tags` (1) | Gradients/shadows/glows, transitions, animations, XY comments, sections |
| **QA & Rendering** | `qa` (3), `render` (5), `skills` (1), `system` (1) | Font-metrics QA, auto-fix, auto renderer, bundled design guides |

---

## Quick Start

### Prerequisites

- **Python 3.11+**
- **[uv](https://docs.astral.sh/uv/)** (recommended)

### 1. Install or run with `uvx` (recommended)

No repo clone required — run directly from [PyPI](https://pypi.org/project/slidegen-mcp/):

```bash
uvx slidegen-mcp
```

Or install with `pip`:

```bash
pip install slidegen-mcp
```

For optional extras:

```bash
# Crisp SVG icon rasterization + PDF-to-PNG splitting
pip install "slidegen-mcp[svg,render]"

# Native PowerPoint export (platform-specific, no VBA)
pip install "slidegen-mcp[native-mac]"   # macOS only
pip install "slidegen-mcp[native-win]"   # Windows only

# All runtime extras for the current platform
pip install "slidegen-mcp[all]"
```

### 2. Configure your MCP client

**Claude Desktop / Cursor / Antigravity / `.mcp.json`:**

```json
{
  "mcpServers": {
    "slidegen": {
      "command": "uvx",
      "args": ["slidegen-mcp"]
    }
  }
}
```

**Claude Code:**

```bash
claude mcp add --scope user slidegen uvx slidegen-mcp
```

**VS Code:**

```bash
code --add-mcp '{"name":"slidegen","command":"uvx","args":["slidegen-mcp"]}'
```

*(For running from a local clone instead, see [CONTRIBUTING.md](https://github.com/sujinskrn/slidegen-mcp/blob/main/CONTRIBUTING.md) and pass `["--directory", "/path/to/slidegen-mcp", "run", "slidegen-mcp"]` to `uv`.)*

### 3. Batch example (`ppt_run_steps`)

```json
{
  "defaults": { "deck_id": "demo" },
  "steps": [
    {
      "tool": "ppt_create_presentation",
      "params": { "theme": "corporate_blue", "title": "Quarterly Review" }
    },
    {
      "tool": "ppt_build_hero_slide",
      "params": { "title": "Q4 Review", "subtitle": "Highlights & Roadmap", "dark": true }
    },
    {
      "tool": "ppt_check_layout",
      "params": {}
    },
    {
      "tool": "ppt_save_presentation",
      "params": { "path": "/path/to/q4-review.pptx" }
    }
  ]
}
```

---

## Configuration Reference

| Variable | Default | Purpose |
| --- | --- | --- |
| `SLIDEGEN_TOOL_MODE` | `catalog` | `catalog` (3 meta-tools) or `full` (expose every tool individually) |
| `SLIDEGEN_RENDERER` | `auto` | `auto`, `mac_powerpoint`, `windows_powerpoint`, `libreoffice`, `wireframe_svg` |
| `SLIDEGEN_LAYOUT_CHECKS` | `on` | Enable/disable layout QA checks |
| `SLIDEGEN_FONT_WARNINGS` | `on` | Warn on non-portable Mac/Windows fonts |
| `SLIDEGEN_AUTO_FONT_SUB` | `off` | Auto-substitute OS-specific fonts to safe equivalents |
| `SLIDEGEN_MAX_UNDO` | `20` | Max in-memory undo snapshots per deck |
| `SLIDEGEN_SKILLS` | `on` | Enable/disable bundled `slide-design` & `deck-storytelling` guides |

### Optional Extras

| Extra | Package | Purpose |
| --- | --- | --- |
| `svg` | `cairosvg` | Vector rasterization of Material Symbols icons |
| `render` | `pymupdf` | Splitting PDFs into per-slide PNGs (with LibreOffice or Mac PowerPoint) |
| `native-mac` | `appscript` | Native macOS PowerPoint export (no VBA) |
| `native-win` | `pywin32` | Native Windows PowerPoint export |
| `dev` | `pytest`, `pytest-asyncio`, `ruff` | Testing, linting, and formatting |

---

## Project Structure

```text
.
├── .github/
│   └── pull_request_template.md
├── pyproject.toml              # Package metadata, extras, pytest & ruff config
├── src/slidegen_mcp/
│   ├── server.py               # MCP entrypoint & 73-tool catalog registration
│   ├── catalog.py              # Token-efficient catalog mode (ppt_describe / run / run_steps)
│   ├── config.py               # Environment variable configuration
│   ├── builders/               # Semantic slide builders, charts, tables, shapes, layout, text
│   ├── core/                   # Deck store, atomic writer, colors, fonts, units, errors
│   ├── ooxml/                  # Direct ECMA-376 XML (effects, animations, comments, tags, sections)
│   ├── qa/                     # fontTools glyph metrics, layout checks, auto-fix
│   ├── render/                 # Pluggable renderers (Win COM, Mac AE, LibreOffice, wireframe SVG)
│   └── skills/                 # Bundled slide-design & deck-storytelling guides
└── tests/
    ├── builders/               # Builder & semantic slide tests
    ├── core/                   # Atomic writer, color, font, unit & store tests
    ├── integration/            # End-to-end showcase, speed, OOXML & Quick Look tests
    ├── ooxml/                  # Direct OOXML feature tests
    ├── qa/                     # Layout QA & auto-fix tests
    └── render/                 # Renderer capability & wireframe SVG tests
```

---

## Running Tests & Checks

```bash
uv run ruff check .
uv run ruff format --check .
uv run pytest -v
```

---

## Contributing

See [CONTRIBUTING.md](https://github.com/sujinskrn/slidegen-mcp/blob/main/CONTRIBUTING.md) for development setup and pull request guidelines.

---

## License

This project is licensed under the [MIT License](https://github.com/sujinskrn/slidegen-mcp/blob/main/LICENSE).
