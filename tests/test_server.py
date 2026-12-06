"""Automated unit tests for the 24-tool Engineering & Office MCP Server."""

import asyncio
import json
import os
import sys
from unittest.mock import MagicMock, patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import server  # noqa: E402


EXPECTED_TOOLS = {
    "desktop_context_check",
    "focus_window",
    "labview_status",
    "labview_open_vi",
    "labview_list_controls",
    "labview_get_control",
    "labview_set_control",
    "labview_run_vi",
    "labview_abort_vi",
    "labview_capture_vi_window",
    "labview_cli_op",
    "labview_quickdrop_sequence",
    "autocad_status",
    "autocad_send_command",
    "office_live_status",
    "excel_live_write",
    "word_live_insert",
    "solidworks_status",
    "solidworks_new_part",
    "matlab_eval",
    "extract_pdf_text",
    "read_word_document",
    "read_excel_spreadsheet",
    "read_powerpoint_presentation",
}


def test_all_24_tools_registered() -> None:
    tools = asyncio.run(server.mcp.list_tools())
    names = {t.name for t in tools}
    assert len(tools) == 24
    assert names == EXPECTED_TOOLS


def test_missing_dep_helper() -> None:
    assert server._missing_dep(object(), "pkg") is None
    msg = server._missing_dep(None, "PyMuPDF")
    assert msg is not None and "PyMuPDF" in msg


def test_parse_json_value() -> None:
    assert server._parse_json_value("42") == 42
    assert server._parse_json_value('{"a": 1}') == {"a": 1}
    assert server._parse_json_value("plain_text") == "plain_text"
    assert server._parse_json_value("   ") == ""


def test_offline_parsers_missing_file_guard() -> None:
    missing = "__nonexistent_test_file_12345__.pdf"
    if server.fitz is not None:
        assert "not found" in server.extract_pdf_text(missing).lower()
    if server.docx is not None:
        assert "not found" in server.read_word_document(missing).lower()
    if server.pd is not None:
        assert "not found" in server.read_excel_spreadsheet(missing).lower()
    if server.Presentation is not None:
        assert "not found" in server.read_powerpoint_presentation(missing).lower()


def test_mocked_labview_and_autocad_status() -> None:
    mock_lv = MagicMock()
    mock_lv.AppName = "LabVIEW"
    mock_lv.Version = "18.0"
    mock_lv.VersionYear = "2018"
    mock_lv.VIServerPort = 3363
    mock_lv.ExportedVIs = ["Demo.vi"]
    mock_lv.AllVIsInMemory = ["Demo.vi"]

    with patch.object(server, "_get_labview", return_value=(mock_lv, None)):
        res = json.loads(server.labview_status(launch_if_closed=False))
        assert res["app_name"] == "LabVIEW"
        assert res["vi_server_port"] == 3363

    mock_acad = MagicMock()
    mock_acad.Name = "AutoCAD"
    mock_acad.Version = "25.0"
    mock_acad.ActiveDocument.Name = "Drawing1.dwg"
    mock_acad.Documents.Count = 1
    mock_acad.ActiveDocument.ModelSpace.Count = 12

    with patch.object(server, "_com_connect", return_value=(mock_acad, None)):
        res = json.loads(server.autocad_status(launch_if_closed=False))
        assert res["active_document"] == "Drawing1.dwg"
        assert res["model_space_entities"] == 12
