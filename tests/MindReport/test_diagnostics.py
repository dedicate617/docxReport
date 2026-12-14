import subprocess
from pathlib import Path
from unittest.mock import patch

import pytest

from src.MindReport import main as m
from src.MindReport.runner_launcher import RunnerError
from src.MindReport.pdf_router import PdfRouter


def test_mask_dspara_redacts_credentials():
    s = "DSName=LYO1;DBType=1;ServerName=h;User=sa;Password=Secret123;DBName=db"
    out = m.mask_dspara(s)
    assert "Secret123" not in out and "sa" not in out.replace("DSName", "")
    assert "Password=******" in out and "User=******" in out
    assert "DSName=LYO1" in out and "DBType=1" in out


def test_md_log_written_with_masked_dspara(tmp_path):
    log = m.setup_logging(tmp_path)
    log.info("dspara=%s", m.mask_dspara("DSName=X;Password=TopSecret"))
    for h in log.handlers:
        h.flush()
    text = (tmp_path / "md.log").read_text(encoding="utf-8")
    assert "TopSecret" not in text and "Password=******" in text


def _dsdef(tmp_path):
    p = tmp_path / "t.dsdef"
    p.write_text("<Report><Tables></Tables></Report>")
    return str(p)


def test_exit_code_dsdef_missing(tmp_path):
    assert m.run_report_pipeline(tmp_path, "x.docx", str(tmp_path / "nope.dsdef"), "", "") == 2


def test_exit_code_runner_connection(tmp_path):
    with patch.object(m.RunnerLauncher, "execute_and_stream", side_effect=RunnerError(3, "conn")):
        assert m.run_report_pipeline(tmp_path, "x.docx", _dsdef(tmp_path), "", "") == 3


def test_exit_code_render_error(tmp_path):
    with patch.object(m.RunnerLauncher, "execute_and_stream", return_value={"Tables": {}, "Variables": {}}), \
         patch.object(m.DocxRenderer, "render", side_effect=ValueError("bad tpl")):
        assert m.run_report_pipeline(tmp_path, "x.docx", _dsdef(tmp_path), "", "") == 5


def test_exit_code_no_pdf_engine(tmp_path):
    with patch.object(m.RunnerLauncher, "execute_and_stream", return_value={"Tables": {}, "Variables": {}}), \
         patch.object(m.DocxRenderer, "render"), \
         patch.object(m.PdfRouter, "detect_engine", return_value=None), \
         patch.object(m.PdfRouter, "convert_docx_to_pdf", return_value=False):
        assert m.run_report_pipeline(tmp_path, "x.docx", _dsdef(tmp_path), "", "", str(tmp_path / "o.pdf")) == 6


def _fake_run_factory(fail_first):
    calls = {"n": 0}

    def run(cmd, **kw):
        calls["n"] += 1
        if fail_first and calls["n"] == 1:
            return subprocess.CompletedProcess(cmd, 0)
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        stem = Path(cmd[-1]).stem
        (outdir / (stem + ".pdf")).write_bytes(b"%PDF-1.4 fake")
        return subprocess.CompletedProcess(cmd, 0)

    return run, calls


def test_lo_conversion_uses_unique_profile(tmp_path):
    docx = tmp_path / "r.docx"
    docx.write_bytes(b"docx")
    run, calls = _fake_run_factory(False)
    with patch.object(PdfRouter, "find_libreoffice_bin", return_value="/fake/soffice"), \
         patch("src.MindReport.pdf_router.subprocess.run", side_effect=run):
        ok = PdfRouter._try_libreoffice_convert(docx, tmp_path / "out.pdf")
    assert ok and calls["n"] == 1


def test_lo_conversion_retries_and_uses_profile(tmp_path):
    docx = tmp_path / "r.docx"
    docx.write_bytes(b"docx")
    run, calls = _fake_run_factory(True)
    captured = []

    def spy(cmd, **kw):
        captured.append(cmd)
        return run(cmd, **kw)

    with patch.object(PdfRouter, "find_libreoffice_bin", return_value="/fake/soffice"), \
         patch("src.MindReport.pdf_router.subprocess.run", side_effect=spy):
        ok = PdfRouter._try_libreoffice_convert(docx, tmp_path / "out.pdf")
    assert ok and calls["n"] == 2
    assert all(any(a.startswith("-env:UserInstallation=") for a in c) for c in captured)
    profiles = [a.split("=", 1)[1] for c in captured for a in c if a.startswith("-env:UserInstallation=")]
    assert profiles[0] != profiles[1]