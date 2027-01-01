from __future__ import annotations

import csv
import html
import argparse
import json
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from libreoffice_mcp.http_transport import serve_http

logger = logging.getLogger("libreoffice_mcp")

CONVERT_FORMATS = {
    "to_pdf": "pdf",
    "to_docx": "docx",
    "to_odt": "odt",
    "to_xlsx": "xlsx",
    "to_ods": "ods",
    "to_pptx": "pptx",
    "to_html": "html",
    "to_png": "png",
    "to_txt": "txt",
}


TOOLS: list[dict[str, Any]] = [
    {
        "name": "libreoffice_status",
        "description": "Check LibreOffice (soffice/libreoffice) availability and version",
        "inputSchema": {
            "type": "object",
            "properties": {}
        }
    },
    {
        "name": "libreoffice_convert",
        "description": "Headless conversion: to_pdf, to_docx, to_odt, to_xlsx, to_ods, to_pptx, to_html, to_png, to_txt",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": [
                        "to_pdf",
                        "to_docx",
                        "to_odt",
                        "to_xlsx",
                        "to_ods",
                        "to_pptx",
                        "to_html",
                        "to_png",
                        "to_txt"
                    ]
                },
                "params": {
                    "type": "object",
                    "default": {}
                }
            },
            "required": [
                "action"
            ]
        }
    },
    {
        "name": "libreoffice_document",
        "description": "Create & inspect docs: create_document, create_spreadsheet_csv, inspect_ooxml",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": [
                        "create_document",
                        "create_spreadsheet_csv",
                        "inspect_ooxml"
                    ]
                },
                "params": {
                    "type": "object",
                    "default": {}
                }
            },
            "required": [
                "action"
            ]
        }
    },
    {
        "name": "libreoffice_batch",
        "description": "Execute multiple libreoffice_convert or libreoffice_document steps in one MCP call",
        "inputSchema": {
            "type": "object",
            "properties": {
                "steps": {
                    "type": "array",
                    "items": {
                        "type": "object"
                    }
                }
            },
            "required": [
                "steps"
            ]
        }
    },
    {
        "name": "libreoffice_launch_gui",
        "description": "Open a document, spreadsheet, or presentation in LibreOffice GUI",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string"
                }
            },
            "required": [
                "file_path"
            ]
        }
    }
]

PROMPTS: list[dict[str, Any]] = [
    {
        "name": "convert_to_pdf",
        "description": "Convert a DOCX, XLSX, PPTX, ODT, or HTML file to PDF headlessly",
        "arguments": [
            {"name": "input_path", "description": "Input document path", "required": True},
            {"name": "output_dir", "description": "Output directory", "required": False},
        ],
    },
    {
        "name": "create_report_docx",
        "description": "Generate a formatted report document and export both DOCX and PDF",
        "arguments": [
            {"name": "output_docx", "description": "Output .docx path", "required": True},
            {"name": "title", "description": "Report title", "required": True},
        ],
    },
]

RESOURCES: list[dict[str, Any]] = [
    {
        "uri": "libreoffice://formats",
        "name": "LibreOffice Supported Formats",
        "description": "Supported headless conversion targets and document tools",
        "mimeType": "application/json",
    }
]


def _check_allowed_path(path: str) -> Path:
    resolved = Path(path).expanduser().resolve()
    roots_raw = os.environ.get("LIBREOFFICE_MCP_ALLOWED_ROOTS", "").strip()
    if not roots_raw:
        return resolved
    roots = [Path(r).expanduser().resolve() for r in roots_raw.split(os.pathsep) if r.strip()]
    for root in roots:
        if resolved == root or root in resolved.parents:
            return resolved
    raise PermissionError(f"Path '{resolved}' is outside LIBREOFFICE_MCP_ALLOWED_ROOTS")


def _soffice_bin() -> str:
    override = os.environ.get("LIBREOFFICE_MCP_BIN")
    if override and (Path(override).exists() or shutil.which(override)):
        return override
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    raise RuntimeError("LibreOffice ('soffice' or 'libreoffice') not found in PATH")


def _run_soffice_convert(input_path: Path, fmt: str, out_dir: Path) -> Path:
    soffice = _soffice_bin()
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile_dir:
        cmd = [
            soffice,
            f"-env:UserInstallation={Path(profile_dir).as_uri()}",
            "--headless",
            "--norestore",
            "--convert-to",
            fmt,
            "--outdir",
            str(out_dir),
            str(input_path),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)  # nosec B603 - validated list without shell=True
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice conversion failed ({proc.returncode}): {proc.stderr.strip()}")
    expected = out_dir / f"{input_path.stem}.{fmt}"
    if not expected.is_file():
        raise FileNotFoundError(f"Expected converted file not found: {expected}")
    return expected


def _handle_convert(action: str, params: dict[str, Any]) -> dict[str, Any]:
    if action not in CONVERT_FORMATS:
        raise ValueError(f"Unknown convert action: {action}")
    inp = _check_allowed_path(params["input_path"])
    if not inp.is_file():
        raise FileNotFoundError(f"Input file not found: {inp}")
    fmt = CONVERT_FORMATS[action]
    out_dir = _check_allowed_path(params["output_dir"]) if "output_dir" in params else inp.parent
    out_file = _run_soffice_convert(inp, fmt, out_dir)
    if "output_path" in params:
        desired = _check_allowed_path(params["output_path"])
        desired.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(out_file), str(desired))
        out_file = desired
    return {"output_path": str(out_file), "format": fmt, "size_bytes": out_file.stat().st_size}


def _write_minimal_docx(out_docx: Path, title: str, body: str) -> None:
    paras = [f"<w:p><w:r><w:rPr><w:b/><w:sz w:val=\"32\"/></w:rPr><w:t>{html.escape(title)}</w:t></w:r></w:p>"]
    for line in body.splitlines():
        if line.strip():
            paras.append(f"<w:p><w:r><w:t>{html.escape(line)}</w:t></w:r></w:p>")
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{''.join(paras)}<w:sectPr/></w:body></w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_docx, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", doc_xml)


def _handle_document(action: str, params: dict[str, Any]) -> dict[str, Any]:
    if action == "create_document":
        out_path = _check_allowed_path(params["output_path"])
        title = str(params.get("title", "Document"))
        body = str(params.get("body", ""))
        ext = out_path.suffix.lower().lstrip(".") or "docx"
        if ext == "docx":
            _write_minimal_docx(out_path, title, body)
        else:
            with tempfile.TemporaryDirectory() as tmp_dir:
                tmp_docx = Path(tmp_dir) / f"{out_path.stem}.docx"
                _write_minimal_docx(tmp_docx, title, body)
                converted = _run_soffice_convert(tmp_docx, ext, out_path.parent)
                if converted != out_path:
                    shutil.move(str(converted), str(out_path))
        return {"output_path": str(out_path), "title": title, "format": ext}

    if action == "create_spreadsheet_csv":
        out_path = _check_allowed_path(params["output_path"])
        rows: list[list[Any]] = params.get("rows", [])
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_csv = Path(tmp_dir) / f"{out_path.stem}.csv"
            with open(tmp_csv, "w", newline="", encoding="utf-8") as fh:
                writer = csv.writer(fh)
                for row in rows:
                    writer.writerow(row)
            ext = out_path.suffix.lower().lstrip(".") or "xlsx"
            if ext == "csv":
                out_path.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(tmp_csv, out_path)
            else:
                converted = _run_soffice_convert(tmp_csv, ext, out_path.parent)
                if converted != out_path:
                    shutil.move(str(converted), str(out_path))
        return {"output_path": str(out_path), "rows": len(rows), "format": ext}

    if action == "inspect_ooxml":
        inp = _check_allowed_path(params["input_path"])
        if not inp.is_file():
            raise FileNotFoundError(f"File not found: {inp}")
        with zipfile.ZipFile(inp, "r") as zf:
            names = zf.namelist()
        slides = [n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
        sheets = [n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")]
        return {
            "path": str(inp),
            "size_bytes": inp.stat().st_size,
            "entries": len(names),
            "is_docx": "word/document.xml" in names,
            "slide_count": len(slides),
            "sheet_count": len(sheets),
        }

    raise ValueError(f"Unknown document action: {action}")


def _dispatch_tool(name: str, args: dict[str, Any]) -> Any:
    if name == "libreoffice_status":
        bin_path = shutil.which("soffice") or shutil.which("libreoffice")
        version = None
        if bin_path:
            proc = subprocess.run([bin_path, "--version"], capture_output=True, text=True, check=False)  # nosec B603
            version = proc.stdout.strip() or proc.stderr.strip()
        return {"soffice": bin_path, "version": version}
    if name == "libreoffice_convert":
        return _handle_convert(args["action"], args.get("params", {}))
    if name == "libreoffice_document":
        return _handle_document(args["action"], args.get("params", {}))
    if name == "libreoffice_batch":
        results = []
        for idx, step in enumerate(args.get("steps", [])):
            tname = step.get("tool", "")
            if tname == "libreoffice_batch":
                raise ValueError("Nested libreoffice_batch calls are not allowed")
            results.append({"step": idx, "tool": tname, "result": _dispatch_tool(tname, step.get("args", {}))})
        return {"completed": len(results), "results": results}
    if name == "libreoffice_launch_gui":
        fp = str(_check_allowed_path(args["file_path"]))
        soffice = _soffice_bin()
        proc = subprocess.Popen([soffice, fp], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, start_new_session=True)  # nosec B603
        return {"launched": True, "pid": proc.pid, "file_path": fp}
    raise ValueError(f"Unknown tool: {name}")


def handle_rpc_request(req: dict[str, Any]) -> dict[str, Any] | None:
    req_id = req.get("id")
    method = req.get("method")
    if method == "notifications/initialized":
        return None
    if method == "ping":
        return {"jsonrpc": "2.0", "id": req_id, "result": {}}
    if method == "initialize":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": "2024-11-05",
                "capabilities": {"tools": {}, "prompts": {}, "resources": {}},
                "serverInfo": {"name": "libreoffice-mcp", "version": "0.2.0"},
            },
        }
    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOLS}}
    if method == "prompts/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"prompts": PROMPTS}}
    if method == "prompts/get":
        params = req.get("params", {})
        pname = str(params.get("name") or "")
        pargs = params.get("arguments") or {}
        if pname == "convert_to_pdf":
            msg = f"Use libreoffice_convert (to_pdf) on {pargs.get('input_path', 'document.docx')}."
            return {"jsonrpc": "2.0", "id": req_id, "result": {"messages": [{"role": "user", "content": {"type": "text", "text": msg}}]}}
        if pname == "create_report_docx":
            msg = f"Use libreoffice_batch to create {pargs.get('output_docx', 'report.docx')} titled '{pargs.get('title', 'Report')}' and convert to_pdf."
            return {"jsonrpc": "2.0", "id": req_id, "result": {"messages": [{"role": "user", "content": {"type": "text", "text": msg}}]}}
        return {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32602, "message": f"Unknown prompt: {pname}"}}
    if method == "resources/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"resources": RESOURCES}}
    if method == "resources/read":
        uri = str((req.get("params") or {}).get("uri") or "")
        if uri == "libreoffice://formats":
            payload = {"convert_actions": list(CONVERT_FORMATS.keys()), "document_actions": ["create_document", "create_spreadsheet_csv", "inspect_ooxml"]}
            return {"jsonrpc": "2.0", "id": req_id, "result": {"contents": [{"uri": uri, "mimeType": "application/json", "text": json.dumps(payload, indent=2)}]}}
        return {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32602, "message": f"Unknown resource: {uri}"}}
    if method == "tools/call":
        params = req.get("params", {})
        name = params.get("name", "")
        args = params.get("arguments", {})
        try:
            res = _dispatch_tool(name, args)
            return {"jsonrpc": "2.0", "id": req_id, "result": {"content": [{"type": "text", "text": json.dumps(res, indent=2)}]}}
        except Exception as exc:
            logger.exception("Tool call failed: %s", name)
            return {"jsonrpc": "2.0", "id": req_id, "result": {"isError": True, "content": [{"type": "text", "text": f"{type(exc).__name__}: {exc}"}]}}
    return {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32601, "message": f"Method not found: {method}"}}


def main() -> None:
    parser = argparse.ArgumentParser(add_help=True)
    parser.add_argument("--http", action="store_true", help="Run Streamable HTTP transport instead of stdio")
    parser.add_argument("--host", default=os.environ.get("MCP_HTTP_HOST", "127.0.0.1"))
    parser.add_argument("--port", type=int, default=int(os.environ.get("MCP_HTTP_PORT", "8000")))
    args, _ = parser.parse_known_args()
    if args.http or os.environ.get("MCP_TRANSPORT", "").strip().lower() == "http":
        serve_http(server_name="libreoffice-mcp", tools_count=len(TOOLS), rpc_handler=handle_rpc_request, host=args.host, port=args.port)
        return
    level_name = os.environ.get("LOG_LEVEL", "WARNING").upper()
    if "--log-level" in sys.argv:
        idx = sys.argv.index("--log-level")
        if idx + 1 < len(sys.argv):
            level_name = sys.argv[idx + 1].upper()
    logging.basicConfig(stream=sys.stderr, level=getattr(logging, level_name, logging.WARNING), format="%(levelname)s:%(name)s:%(message)s")
    logger.info("Starting libreoffice-mcp stdio server")
    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        try:
            req = json.loads(raw)
        except json.JSONDecodeError as exc:
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": str(exc)}}) + "\n")
            sys.stdout.flush()
            continue
        resp = handle_rpc_request(req)
        if resp is not None:
            sys.stdout.write(json.dumps(resp) + "\n")
            sys.stdout.flush()


if __name__ == "__main__":
    main()
