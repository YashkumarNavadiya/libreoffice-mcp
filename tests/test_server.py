import json
import os
from pathlib import Path
from libreoffice_mcp.server import TOOLS, handle_rpc_request


def _call(name: str, arguments: dict) -> dict:
    resp = handle_rpc_request({"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {"name": name, "arguments": arguments}})
    assert resp is not None
    res = resp["result"]
    assert not res.get("isError"), res["content"][0]["text"]
    return json.loads(res["content"][0]["text"])


def test_initialize_tools_prompts_resources():
    init = handle_rpc_request({"jsonrpc": "2.0", "id": 1, "method": "initialize"})
    assert init["result"]["serverInfo"]["name"] == "libreoffice-mcp"
    tl = handle_rpc_request({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
    assert len(tl["result"]["tools"]) == len(TOOLS) == 5
    pl = handle_rpc_request({"jsonrpc": "2.0", "id": 3, "method": "prompts/list"})
    assert len(pl["result"]["prompts"]) == 2
    rr = handle_rpc_request({"jsonrpc": "2.0", "id": 4, "method": "resources/read", "params": {"uri": "libreoffice://formats"}})
    assert "to_pdf" in rr["result"]["contents"][0]["text"]


def test_libreoffice_document_and_convert(tmp_path: Path):
    status = _call("libreoffice_status", {})
    assert status["soffice"] is not None

    docx = str(tmp_path / "report.docx")
    pdf = str(tmp_path / "report.pdf")
    xlsx = str(tmp_path / "data.xlsx")

    batch = _call("libreoffice_batch", {
        "steps": [
            {"tool": "libreoffice_document", "args": {"action": "create_document", "params": {"output_path": docx, "title": "Quarterly Report", "body": "Line one.\nLine two."}}},
            {"tool": "libreoffice_convert", "args": {"action": "to_pdf", "params": {"input_path": docx, "output_path": pdf}}},
            {"tool": "libreoffice_document", "args": {"action": "create_spreadsheet_csv", "params": {"output_path": xlsx, "rows": [["Item", "Value"], ["GPU", 95]]}}},
        ]
    })
    assert batch["completed"] == 3
    assert Path(pdf).is_file() and Path(pdf).stat().st_size > 0
    info = _call("libreoffice_document", {"action": "inspect_ooxml", "params": {"input_path": docx}})
    assert info["is_docx"] is True

    old = os.environ.get("LIBREOFFICE_MCP_ALLOWED_ROOTS")
    try:
        os.environ["LIBREOFFICE_MCP_ALLOWED_ROOTS"] = str(tmp_path)
        blocked = handle_rpc_request({"jsonrpc": "2.0", "id": 9, "method": "tools/call", "params": {"name": "libreoffice_document", "arguments": {"action": "inspect_ooxml", "params": {"input_path": "/etc/passwd"}}}})
        assert blocked["result"]["isError"] is True
        assert "PermissionError" in blocked["result"]["content"][0]["text"]
    finally:
        if old is None:
            os.environ.pop("LIBREOFFICE_MCP_ALLOWED_ROOTS", None)
        else:
            os.environ["LIBREOFFICE_MCP_ALLOWED_ROOTS"] = old
