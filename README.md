# libreoffice-mcp

[![LibreOffice MCP server](https://mcprush.com/badge/libreoffice-mcp/card.svg)](https://mcprush.com/to/libreoffice-mcp?ref=badge)

[![CI](https://github.com/YashkumarNavadiya/libreoffice-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/YashkumarNavadiya/libreoffice-mcp/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)

A token-efficient, zero-dependency **Model Context Protocol (MCP)** server for **LibreOffice** — headless conversion (PDF, DOCX, XLSX, PPTX, HTML, PNG), document/spreadsheet creation, and OOXML inspection.

## Highlights
- **5 Compact Grouped Tools:** `libreoffice_status`, `libreoffice_convert`, `libreoffice_document`, `libreoffice_batch`, and `libreoffice_launch_gui`.
- **Isolated Headless Profiles:** Uses temporary `-env:UserInstallation` profiles so conversions never conflict with open LibreOffice GUI windows.
- **MCP Prompts & Resources:** Exposes `libreoffice://formats` and workflow prompts (`convert_to_pdf`, `create_report_docx`).
- **Optional Directory Sandboxing:** Restrict file access with `LIBREOFFICE_MCP_ALLOWED_ROOTS`.

## Prerequisites
- **Python 3.10+**
- **LibreOffice (`soffice` / `libreoffice`)**

## Installation & Quick Setup

### Option 1: Zero-Install with `uvx` (Recommended)
```json
{
  "mcpServers": {
    "libreoffice": {
      "command": "uvx",
      "args": ["libreoffice-studio-mcp"]
    }
  }
}
```

### Option 2: Install with `pip`
```bash
pip install libreoffice-studio-mcp
```

## Environment Variables
| Variable | Description |
| :--- | :--- |
| `LIBREOFFICE_MCP_ALLOWED_ROOTS` | Optional `:` (or `;` on Windows) separated list of allowed directories |
| `LIBREOFFICE_MCP_BIN` | Custom path to `soffice` or `libreoffice` binary |
| `LOG_LEVEL` | Diagnostic logging to `stderr` (`DEBUG`, `INFO`, `WARNING`) |

## License
MIT — see [LICENSE](LICENSE).

---

*Independent community MCP server; not affiliated with The Document Foundation.*

<!-- mcp-name: io.github.YashkumarNavadiya/libreoffice-mcp -->
