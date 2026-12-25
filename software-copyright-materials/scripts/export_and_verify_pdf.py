#!/usr/bin/env python3
"""Export DOCX copyright materials to PDF and run strict CPCC compliance audits.

Solves real-world Chinese Software Copyright (CPCC R11) rejection traps:
1. Strips stray blue heading colors from word/styles.xml -> 100% pure #000000 text.
2. Exports front-30 & back-30 code DOCX via native Word COM (or LibreOffice) and
   merges them into a single 60-page PDF (<SoftwareName>-源程序鉴别材料(60页).pdf).
3. Verifies exact 60 pages, sequential page headers (第 1 页 .. 第 60 页) with
   version match, AND >= 50 non-empty code lines on EVERY page 1..59 (catching the
   classic Page-30 < 50 lines rejection trap when Word fits 56 lines/page).
4. Exports the operation manual DOCX to PDF and verifies 0 blank pages, 0 leftover
   placeholders, 100% pure black text, and 0 leaked secrets/API keys.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any

STRAY_BLUE_HEX_RE = re.compile(
    r'w:val="(?:2F5496|1F3763|2f5496|1f3763|4472C4|4472c4|5B9BD5|5b9bd5|0563C1|0563c1)"'
)
THEME_ACCENT_RE = re.compile(r'\s+w:themeColor="(?:accent\d+|hyperlink|followedHyperlink)"')
THEME_SHADE_RE = re.compile(r'\s+w:themeShade="[0-9A-Fa-f]+"')

DEFAULT_FORBIDDEN_KEYWORDS = (
    "STOP_FOR_USER",
    "NEXT_ACTION",
    "截图预留",
    "待用户确认",
    "页面页面",
)

DEFAULT_SECRET_PATTERNS = (
    re.compile(r"sk-[A-Za-z0-9]{20,}"),
    re.compile(r"gh[pousr]_[A-Za-z0-9]{20,}"),
    re.compile(r"-----BEGIN (?:RSA |OPENSSH |EC )?PRIVATE KEY-----"),
)


def clean_style_heading_colors(docx_path: Path) -> bool:
    """Replace stray Word blue heading/theme accent colors in word/styles.xml with pure #000000."""
    changed = False
    tmp = docx_path.with_suffix(".clean_tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/styles.xml":
                orig = data.decode("utf-8")
                updated = STRAY_BLUE_HEX_RE.sub('w:val="000000"', orig)
                updated = THEME_ACCENT_RE.sub("", updated)
                updated = THEME_SHADE_RE.sub("", updated)
                if updated != orig:
                    changed = True
                    data = updated.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, docx_path)
    return changed


def export_docx_to_pdf_word(pairs: list[tuple[Path, Path]]) -> None:
    """Export one or more DOCX files to PDF using native Microsoft Word COM (Windows)."""
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        for src, dst in pairs:
            dst.parent.mkdir(parents=True, exist_ok=True)
            doc = word.Documents.Open(str(src.resolve()), ReadOnly=True)
            try:
                doc.ExportAsFixedFormat(str(dst.resolve()), 17)
            finally:
                doc.Close(False)
    finally:
        word.Quit()


def export_docx_to_pdf_soffice(pairs: list[tuple[Path, Path]]) -> None:
    """Fallback export using LibreOffice headless."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("Neither Microsoft Word COM nor LibreOffice (soffice) is available for PDF export.")
    for src, dst in pairs:
        dst.parent.mkdir(parents=True, exist_ok=True)
        res = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(dst.parent), str(src)],
            capture_output=True,
            text=True,
        )
        if res.returncode != 0:
            raise RuntimeError(f"LibreOffice export failed for {src}: {res.stderr}")
        converted = dst.parent / f"{src.stem}.pdf"
        if converted.resolve() != dst.resolve():
            shutil.move(converted, dst)


def export_docx_batch(pairs: list[tuple[Path, Path]], engine: str = "auto") -> str:
    if engine in {"auto", "word"} and sys.platform == "win32":
        try:
            export_docx_to_pdf_word(pairs)
            return "word"
        except ImportError:
            if engine == "word":
                raise RuntimeError("pywin32 (win32com.client) is not installed; use --engine libreoffice.")
    export_docx_to_pdf_soffice(pairs)
    return "libreoffice"


def merge_pdfs(inputs: list[Path], output: Path) -> None:
    from pypdf import PdfReader, PdfWriter  # type: ignore

    writer = PdfWriter()
    for src in inputs:
        reader = PdfReader(str(src))
        for page in reader.pages:
            writer.add_page(page)
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("wb") as handle:
        writer.write(handle)


def _page_colors(page: Any) -> set[str]:
    colors: set[str] = set()
    for block in page.get_text("dict").get("blocks", []):
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                if span.get("text", "").strip():
                    colors.add(f"{int(span['color']):06x}")
    return colors


def _scan_secrets(text: str, forbidden_literals: list[str]) -> list[str]:
    hits: list[str] = []
    for literal in forbidden_literals:
        if literal and literal in text:
            hits.append(f"literal:{literal[:6]}...")
    for pat in DEFAULT_SECRET_PATTERNS:
        if pat.search(text):
            hits.append(f"pattern:{pat.pattern[:24]}")
    return hits


def audit_code_pdf(
    pdf_path: Path,
    *,
    version: str = "",
    expected_pages: int = 60,
    min_lines_non_final: int = 50,
    forbidden_secrets: list[str] | None = None,
) -> dict[str, Any]:
    import fitz  # type: ignore

    secrets = forbidden_secrets or []
    doc = fitz.open(str(pdf_path))
    issues: list[str] = []
    colors: set[str] = set()
    min_non_final = 999
    p30_lines = 0
    p_last_lines = 0
    try:
        n_pages = len(doc)
        if expected_pages and n_pages != expected_pages:
            issues.append(f"expected {expected_pages} pages, got {n_pages}")
        for idx, page in enumerate(doc):
            pno = idx + 1
            text = page.get_text()
            sec = _scan_secrets(text, secrets)
            if sec:
                issues.append(f"secret hit on page {pno}: {sec}")
            lines = [ln for ln in text.splitlines() if ln.strip()]
            top2 = " ".join(lines[:2])
            if version and version not in top2:
                issues.append(f"page {pno} header missing version '{version}': {top2}")
            if f"第 {pno} 页" not in top2 and f"第{pno}页" not in top2:
                issues.append(f"page {pno} header missing page number: {top2}")
            body_lines = max(0, len(lines) - 2)
            if pno == 30:
                p30_lines = body_lines
            if pno == n_pages:
                p_last_lines = body_lines
            else:
                min_non_final = min(min_non_final, body_lines)
                if body_lines < min_lines_non_final:
                    issues.append(f"page {pno} has only {body_lines} lines (< {min_lines_non_final})")
            colors.update(_page_colors(page))
        if colors and colors != {"000000"}:
            issues.append(f"non-black text colors detected: {sorted(colors)}")
    finally:
        doc.close()

    return {
        "path": str(pdf_path),
        "pages": n_pages,
        "min_lines_non_final": 0 if min_non_final == 999 else min_non_final,
        "page_30_lines": p30_lines,
        "last_page_lines": p_last_lines,
        "colors": sorted(colors),
        "issues": issues,
        "passed": len(issues) == 0,
    }


def audit_manual_pdf(
    pdf_path: Path,
    *,
    version: str = "",
    forbidden_keywords: tuple[str, ...] = DEFAULT_FORBIDDEN_KEYWORDS,
    forbidden_secrets: list[str] | None = None,
) -> dict[str, Any]:
    import fitz  # type: ignore

    secrets = forbidden_secrets or []
    doc = fitz.open(str(pdf_path))
    issues: list[str] = []
    colors: set[str] = set()
    total_images = 0
    blank_pages: list[int] = []
    try:
        n_pages = len(doc)
        for idx, page in enumerate(doc):
            pno = idx + 1
            text = page.get_text()
            sec = _scan_secrets(text, secrets)
            if sec:
                issues.append(f"secret hit on page {pno}: {sec}")
            lines = [ln for ln in text.splitlines() if ln.strip()]
            imgs = page.get_images()
            total_images += len(imgs)
            if len(lines) <= 2 and len(imgs) == 0:
                blank_pages.append(pno)
            top2 = " ".join(lines[:2])
            if version and version not in top2:
                issues.append(f"page {pno} header missing version '{version}': {top2}")
            if f"第 {pno} 页" not in top2 and f"第{pno}页" not in top2:
                issues.append(f"page {pno} header missing page number: {top2}")
            for kw in forbidden_keywords:
                if kw in text:
                    issues.append(f"page {pno} contains forbidden token '{kw}'")
            colors.update(_page_colors(page))
        if blank_pages:
            issues.append(f"blank pages detected: {blank_pages}")
        if colors and colors != {"000000"}:
            issues.append(f"non-black text colors detected: {sorted(colors)}")
    finally:
        doc.close()

    return {
        "path": str(pdf_path),
        "pages": n_pages,
        "images": total_images,
        "blank_pages": blank_pages,
        "colors": sorted(colors),
        "issues": issues,
        "passed": len(issues) == 0,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--front-docx", type=Path, help="Front 30-page code DOCX")
    parser.add_argument("--back-docx", type=Path, help="Back 30-page code DOCX")
    parser.add_argument("--manual-docx", type=Path, help="Operation manual DOCX")
    parser.add_argument("--out-dir", type=Path, required=True, help="Output directory for final PDFs")
    parser.add_argument("--software-name", required=True, help="Official full software name")
    parser.add_argument("--version", required=True, help="Software version string (e.g. V1.0)")
    parser.add_argument("--engine", choices=["auto", "word", "libreoffice"], default="auto")
    parser.add_argument("--clean-colors", action="store_true", default=True, help="Purge stray blue heading colors before export")
    parser.add_argument("--forbid-secret", action="append", default=[], help="Literal secret string forbidden in exported PDFs")
    parser.add_argument("--report-json", type=Path, help="Optional path to write JSON audit report")
    args = parser.parse_args()

    out_dir: Path = args.out_dir
    out_dir.mkdir(parents=True, exist_ok=True)
    export_pairs: list[tuple[Path, Path]] = []
    tmp_dir = out_dir / ".tmp_pdf_export"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    code_pdf_out: Path | None = None
    manual_pdf_out: Path | None = None
    f_tmp: Path | None = None
    b_tmp: Path | None = None

    if args.front_docx and args.back_docx:
        if args.clean_colors:
            clean_style_heading_colors(args.front_docx)
            clean_style_heading_colors(args.back_docx)
        f_tmp = tmp_dir / "front30.pdf"
        b_tmp = tmp_dir / "back30.pdf"
        export_pairs.extend([(args.front_docx, f_tmp), (args.back_docx, b_tmp)])
        code_pdf_out = out_dir / f"{args.software_name}-源程序鉴别材料(60页).pdf"

    if args.manual_docx:
        if args.clean_colors:
            clean_style_heading_colors(args.manual_docx)
        manual_pdf_out = out_dir / f"{args.software_name}_操作手册.pdf"
        export_pairs.append((args.manual_docx, manual_pdf_out))

    if not export_pairs:
        print("Nothing to export: pass --manual-docx and/or (--front-docx & --back-docx).", file=sys.stderr)
        return 2

    used_engine = export_docx_batch(export_pairs, engine=args.engine)
    report: dict[str, Any] = {"engine": used_engine, "software_name": args.software_name, "version": args.version}

    try:
        if f_tmp and b_tmp and code_pdf_out:
            merge_pdfs([f_tmp, b_tmp], code_pdf_out)
            report["code_pdf"] = audit_code_pdf(
                code_pdf_out,
                version=args.version,
                forbidden_secrets=args.forbid_secret,
            )
        if manual_pdf_out:
            report["manual_pdf"] = audit_manual_pdf(
                manual_pdf_out,
                version=args.version,
                forbidden_secrets=args.forbid_secret,
            )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    if args.report_json:
        args.report_json.parent.mkdir(parents=True, exist_ok=True)
        args.report_json.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(report, ensure_ascii=False, indent=2))
    all_ok = all(section.get("passed", True) for key, section in report.items() if isinstance(section, dict))
    return 0 if all_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
