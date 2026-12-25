#!/usr/bin/env python3
"""Generate university internal software copyright approval docs (软件著作权申请说明)
with exact single black underlines on key fields, rename CPCC signing pages (-签章页.pdf),
organize per-project folders, clean stale duplicates, and pack a UTF-8 CRC-verified ZIP.

All personal/institutional data is supplied via an external JSON config (never hardcoded).
See templates/approval_batch.example.json for the schema.
"""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def _add_run(
    p_el: Any,
    text: str,
    *,
    size_half_pt: int = 24,
    bold: bool = False,
    underline: bool = False,
    east_asia_font: str = "宋体",
    ascii_font: str = "Times New Roman",
) -> None:
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_asia_font)
    rPr.append(rFonts)

    b = OxmlElement("w:b")
    b.set(qn("w:val"), "1" if bold else "0")
    rPr.append(b)

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "000000")
    rPr.append(color)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(size_half_pt))
    rPr.append(sz)

    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(size_half_pt))
    rPr.append(szCs)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single" if underline else "none")
    rPr.append(u)

    r.append(rPr)
    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    p_el.append(r)


def build_university_approval_docx(
    out_path: Path,
    *,
    software_name: str,
    supervisor_name: str,
    supervisor_id: str,
    applicant_name: str,
    applicant_id: str,
    developers: list[dict[str, str]],
    include_version: str = "",
    commitment_text: str = "本人及全体软件开发人员承诺：该软件真实有效，不存在科研失信行为。",
    college_stamp_label: str = "学院盖章",
    university_stamp_label: str = "学校盖章",
) -> Path:
    """Create a 1-page pure-black university 软件著作权申请说明.docx with underlined key fields."""
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
        sec.left_margin = Cm(3.18)
        sec.right_margin = Cm(3.18)

    # P0: Title (22pt bold centered)
    p0 = doc.add_paragraph()
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(18)
    p0.paragraph_format.space_after = Pt(30)
    _add_run(p0._p, "软件著作权申请说明", size_half_pt=44, bold=True, underline=False)

    # P1: Main approval paragraph (12pt, 1.5x line spacing, 2-char first-line indent)
    p1 = doc.add_paragraph()
    p1.paragraph_format.first_line_indent = Pt(24)
    p1.paragraph_format.line_spacing = 1.5
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(0)

    segments: list[tuple[str, bool]] = [
        ("本人", False),
        (supervisor_name, True),
        ("（教工号：", False),
        (supervisor_id, True),
        ("）指导并同意", False),
        (applicant_name, True),
        ("（学号：", False),
        (applicant_id, True),
        ("）申请软件著作权《", False),
        (software_name, True),
    ]
    if include_version:
        segments.extend([("》（版本号 ", False), (include_version, True), ("）。该软件的开发人员为：", False)])
    else:
        segments.append(("》。该软件的开发人员为：", False))

    for idx, dev in enumerate(developers):
        if idx > 0:
            segments.append(("、", False))
        segments.extend([
            (dev["name"], True),
            ("（学号：", False),
            (dev["student_id"], True),
            ("）", False),
        ])
    segments.append(("。", False))

    for txt, ul in segments:
        _add_run(p1._p, txt, size_half_pt=24, bold=False, underline=ul)

    # P2: Academic integrity commitment
    p2 = doc.add_paragraph()
    p2.paragraph_format.first_line_indent = Pt(24)
    p2.paragraph_format.line_spacing = 1.5
    p2.paragraph_format.space_before = Pt(15)
    _add_run(p2._p, commitment_text, size_half_pt=24)

    # P3: Signature line
    p3 = doc.add_paragraph()
    p3.paragraph_format.line_spacing = 1.5
    p3.paragraph_format.space_before = Pt(30)
    _add_run(p3._p, "签字：", size_half_pt=24)

    for _ in range(3):
        doc.add_paragraph()

    # College stamp block
    p_c1 = doc.add_paragraph()
    p_c1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_c1.paragraph_format.line_spacing = 1.5
    _add_run(p_c1._p, college_stamp_label, size_half_pt=24)

    p_c2 = doc.add_paragraph()
    p_c2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_c2.paragraph_format.line_spacing = 1.5
    _add_run(p_c2._p, "年    月    日", size_half_pt=24)

    for _ in range(2):
        doc.add_paragraph()

    # University stamp block
    p_u1 = doc.add_paragraph()
    p_u1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_u1.paragraph_format.line_spacing = 1.5
    _add_run(p_u1._p, university_stamp_label, size_half_pt=24)

    p_u2 = doc.add_paragraph()
    p_u2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_u2.paragraph_format.line_spacing = 1.5
    _add_run(p_u2._p, "年    月    日", size_half_pt=24)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def process_batch(config: dict[str, Any], *, make_zip: bool = True, clean_old: bool = True) -> dict[str, Any]:
    root = Path(config["workspace_root"]).resolve()
    default_applicant = config["applicant"]
    default_devs = config.get("default_developers") or [default_applicant]
    source_subdir_hint = config.get("source_subdir_name", "签章页与软件申请说明")
    zip_name = config.get("zip_name", "软件著作权申请说明与签章页.zip")
    processed_folders: list[Path] = []
    records: list[dict[str, Any]] = []

    for item in config["projects"]:
        seq = str(item["seq"])
        proj_dir = root / item["project_dir"]
        sw_name = item["software_name"]
        teacher = item["supervisor_name"]
        teacher_id = item["supervisor_id"]
        applicant = item.get("applicant") or default_applicant
        developers = item.get("developers") or default_devs
        include_ver = item.get("include_version", "")

        target_folder_name = f"{seq}-{sw_name}-{teacher}-软件著作权申请说明与签章页"
        target_folder = proj_dir / target_folder_name
        legacy_folder = proj_dir / source_subdir_hint

        if legacy_folder.exists() and legacy_folder != target_folder:
            if target_folder.exists():
                raise RuntimeError(f"Both legacy folder {legacy_folder} and {target_folder} exist.")
            legacy_folder.rename(target_folder)
        target_folder.mkdir(parents=True, exist_ok=True)

        # Rename signing page PDF if present
        target_pdf = target_folder / f"{sw_name}-{teacher}-签章页.pdf"
        pdfs = list(target_folder.glob("*.pdf"))
        if len(pdfs) == 1 and pdfs[0] != target_pdf:
            pdfs[0].rename(target_pdf)

        # Build canonical underlined approval DOCX
        target_docx = target_folder / f"{sw_name}-{teacher}-软件著作权申请说明.docx"
        if clean_old and target_docx.exists():
            target_docx.unlink()
        build_university_approval_docx(
            target_docx,
            software_name=sw_name,
            supervisor_name=teacher,
            supervisor_id=teacher_id,
            applicant_name=applicant["name"],
            applicant_id=applicant["student_id"],
            developers=developers,
            include_version=include_ver,
        )

        # Remove outdated root-level approval copy so only one canonical file remains
        if clean_old:
            stale = proj_dir / "软件著作权申请说明.docx"
            if stale.exists():
                stale.unlink()

        processed_folders.append(target_folder)
        records.append({
            "seq": seq,
            "folder": str(target_folder),
            "docx": str(target_docx),
            "signing_pdf": str(target_pdf) if target_pdf.exists() else None,
            "developers": developers,
        })

    zip_path: Path | None = None
    if make_zip:
        zip_path = root / zip_name
        if clean_old and zip_path.exists():
            zip_path.unlink()
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            for folder in processed_folders:
                for f in sorted(p for p in folder.rglob("*") if p.is_file()):
                    zf.write(f, arcname=f"{folder.name}/{f.relative_to(folder).as_posix()}")
        with zipfile.ZipFile(zip_path, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                raise RuntimeError(f"ZIP CRC verification failed on entry: {bad}")

    return {"projects": records, "zip_path": str(zip_path) if zip_path else None}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, required=True, help="Path to local approval batch JSON config")
    parser.add_argument("--no-zip", action="store_true", help="Skip generating the consolidated ZIP archive")
    parser.add_argument("--keep-old", action="store_true", help="Do not delete legacy root 软件著作权申请说明.docx")
    args = parser.parse_args()

    cfg = json.loads(args.config.read_text(encoding="utf-8"))
    summary = process_batch(cfg, make_zip=not args.no_zip, clean_old=not args.keep_old)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
