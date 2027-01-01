# libreoffice-mcp

[![Libreoffice MCP server](https://mcprush.com/badge/libreoffice-mcp/card.svg)](https://mcprush.com/to/libreoffice-mcp?ref=badge)

[![PyPI](https://img.shields.io/pypi/v/libreoffice-studio-mcp.svg)](https://pypi.org/project/libreoffice-studio-mcp/) [![CI](https://github.com/YashkumarNavadiya/libreoffice-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/YashkumarNavadiya/libreoffice-mcp/actions/workflows/ci.yml) [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE) [![MCP Registry](https://img.shields.io/badge/MCP_Registry-Published-38bdf8.svg)](https://registry.modelcontextprotocol.io/)

Token-efficient Model Context Protocol (MCP) server for LibreOffice headless conversion, document creation, and OOXML inspection

## Highlights

- **Zero runtime dependencies** — pure Python standard library (`urllib`, `json`, `subprocess`, `ssl`), minimal supply-chain footprint.
- **Token-efficient output** — compact structured JSON responses designed to conserve LLM context.
- **Dual transport** — `stdio` (default for desktop clients) and `--http` (Streamable HTTP on `127.0.0.1:8000/mcp`).

## Quickstart & Client Configuration

### Claude Desktop / Cursor / VS Code (`uvx`)

```json
{
  "mcpServers": {
    "libreoffice": {
      "command": "uvx",
      "args": [
        "libreoffice-studio-mcp"
      ],
      "env": {
        "LIBREOFFICE_MCP_ALLOWED_ROOTS": "your-libreoffice-mcp-allowed-roots",
        "LIBREOFFICE_MCP_BIN": "your-libreoffice-mcp-bin"
      }
    }
  }
}
```

### CLI Usage (`pip` / `pipx`)

```bash
pip install libreoffice-studio-mcp
libreoffice-studio-mcp           # stdio (default)
libreoffice-studio-mcp --http    # Streamable HTTP on 127.0.0.1:8000/mcp
```

## Tools (5)

| Tool | Description | Parameters |
|---|---|---|
| `libreoffice_status` | Check LibreOffice (soffice/libreoffice) availability and version | — |
| `libreoffice_convert` | Headless conversion: to_pdf, to_docx, to_odt, to_xlsx, to_ods, to_pptx, to_html, to_png, to_txt | `action`*, `params` |
| `libreoffice_document` | Create & inspect docs: create_document, create_spreadsheet_csv, inspect_ooxml | `action`*, `params` |
| `libreoffice_batch` | Execute multiple libreoffice_convert or libreoffice_document steps in one MCP call | `steps`* |
| `libreoffice_launch_gui` | Open a document, spreadsheet, or presentation in LibreOffice GUI | `file_path`* |

*Parameters marked with `*` are required.*

## Environment Variables

| Variable | Required | Secret | Description |
|---|---|---|---|
| `LIBREOFFICE_MCP_ALLOWED_ROOTS` | No | No | Configuration value for LIBREOFFICE_MCP_ALLOWED_ROOTS |
| `LIBREOFFICE_MCP_BIN` | No | No | Configuration value for LIBREOFFICE_MCP_BIN |

## Security & License

- Scanned with `bandit` and tested with `pytest` on every commit via GitHub Actions CI.
- Dependabot vulnerability alerts and automated security updates enabled.
- **License:** MIT — see [LICENSE](LICENSE).

<!-- mcp-name: io.github.YashkumarNavadiya/libreoffice-mcp -->
