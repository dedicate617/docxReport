import argparse
import logging
import re
import sys
import os
from pathlib import Path

repo_root = Path(__file__).resolve().parent.parent.parent
if str(repo_root) not in sys.path:
    sys.path.insert(0, str(repo_root))

from src.MindReport.runner_launcher import RunnerLauncher, RunnerError
from src.MindReport.context_builder import ContextBuilder
from src.MindReport.docx_renderer import DocxRenderer
from src.MindReport.pdf_router import PdfRouter

_SENSITIVE_RE = re.compile(r'(?i)\b(password|passwd|pwd|user|userid|uid)\s*=\s*[^;]*')


def mask_dspara(dspara: str) -> str:
    """Redact credential fields before logging connection strings (spec 6.2)."""
    return _SENSITIVE_RE.sub(lambda m: m.group(1) + "=******", dspara or "")


def setup_logging(base_dir: Path) -> logging.Logger:
    """Audit log to md.log plus stderr (spec 6.2)."""
    logger = logging.getLogger("mindreport")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
        fh = logging.FileHandler(Path(base_dir) / "md.log", encoding="utf-8")
        fh.setFormatter(fmt)
        sh = logging.StreamHandler(sys.stderr)
        sh.setFormatter(fmt)
        logger.addHandler(fh)
        logger.addHandler(sh)
    return logger


def run_report_pipeline(base_dir: Path, docxtpl: str, dsdef: str, dspara: str, vpara: str, pdfpath: str = "") -> int:
    log = setup_logging(base_dir)
    log.info("dspara=%s", mask_dspara(dspara))

    if not Path(dsdef).exists():
        log.error("dsdef file not found: %s", dsdef)
        return 2

    try:
        print("[MindReport] Launching CrossReportRunner...")
        payload = RunnerLauncher.execute_and_stream(base_dir, dsdef, dspara, vpara)
    except RunnerError as ex:
        log.error("runner failed (code %s): %s", ex.code, ex)
        return ex.code if ex.code in (2, 3, 4) else 1
    except Exception as ex:
        log.error("pipeline failed: %s", ex)
        print(f"[MindReport Error] Pipeline failed: {ex}", file=sys.stderr)
        return 1

    try:
        context = ContextBuilder.build_template_context(payload)
        autogen_docx = Path(docxtpl).with_name(Path(docxtpl).stem + "_autogen.docx")
        print(f"[MindReport] Rendering Word template to {autogen_docx}...")
        DocxRenderer.render(docxtpl, context, str(autogen_docx), raw_payload=payload)
        print(f"[MindReport] Word report successfully generated: {autogen_docx}")
        log.info("Word report generated: %s", autogen_docx)
    except Exception as ex:
        log.error("render failed: %s", ex)
        print(f"[MindReport Error] Render failed: {ex}", file=sys.stderr)
        return 5

    if pdfpath:
        engine = PdfRouter.detect_engine()
        print(f"[MindReport] Detected PDF rendering engine: {engine or 'none'} (Priority: office > libreoffice > chrome)")
        log.info("PDF engine: %s", engine or "none")
        print(f"[MindReport] Converting to PDF {pdfpath}...")
        success = PdfRouter.convert_docx_to_pdf(autogen_docx, Path(pdfpath))
        if not success:
            log.warning("no PDF engine produced output; Word intact at %s", autogen_docx)
            print(f"[MindReport Notice] Current machine has no available PDF rendering engine (Office/LibreOffice/Chrome).")
            print(f"[MindReport Notice] The Word report is intact and fully populated at: {autogen_docx}")
            print(f"[MindReport Notice] To enable PDF export on office-free machines, install Chrome, Edge, or LibreOffice.")
            return 6
        print(f"[MindReport] PDF successfully generated at: {pdfpath}")
        log.info("PDF generated: %s", pdfpath)

    print("[MindReport] Report generation finished successfully.")
    log.info("report generation finished")
    return 0


class _Parser(argparse.ArgumentParser):
    def error(self, message):
        self.print_usage(sys.stderr)
        sys.stderr.write(f"{self.prog}: error: {message}\n")
        sys.exit(1)


def main():
    parser = _Parser(description="MindReport 2.0 Cross-Platform Runner")
    parser.add_argument("-p", "--prjpath", default="", help="Project path")
    parser.add_argument("-d", "--docxtpl", required=True, help="Word Jinja template path")
    parser.add_argument("-s", "--dsdef", required=True, help="Data query definition path")
    parser.add_argument("-a", "--dspara", default="", help="Database connection parameters")
    parser.add_argument("-r", "--vpara", default="", help="Runtime variable parameters")
    parser.add_argument("-f", "--pdfpath", default="", help="Output PDF destination path (optional)")

    args = parser.parse_args()
    if args.prjpath:
        base_dir = Path(args.prjpath).resolve()
    elif getattr(sys, "frozen", False) or hasattr(sys, "__compiled__"):
        base_dir = Path(sys.executable).resolve().parent
    else:
        base_dir = Path(__file__).resolve().parent.parent.parent

    code = run_report_pipeline(
        base_dir=base_dir,
        docxtpl=args.docxtpl,
        dsdef=args.dsdef,
        dspara=args.dspara,
        vpara=args.vpara,
        pdfpath=args.pdfpath
    )
    sys.exit(code)


if __name__ == "__main__":
    main()