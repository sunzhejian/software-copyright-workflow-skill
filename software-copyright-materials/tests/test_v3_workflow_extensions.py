"""Unit tests for v3.0 institutional workflow extensions."""

from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import export_and_verify_pdf as exp
import generate_cpcc_submission_guide as guide
import package_approval_and_signature as pkg


class V3WorkflowExtensionTests(unittest.TestCase):
    def test_clean_style_heading_colors_removes_blue_and_accent_theme(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            docx_path = Path(tmp) / "sample.docx"
            with zipfile.ZipFile(docx_path, "w") as zf:
                zf.writestr(
                    "word/styles.xml",
                    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:color w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"/>'
                    '<w:color w:val="1F3763"/>'
                    "</w:styles>",
                )
            changed = exp.clean_style_heading_colors(docx_path)
            self.assertTrue(changed)
            with zipfile.ZipFile(docx_path, "r") as zf:
                xml = zf.read("word/styles.xml").decode("utf-8")
            self.assertNotIn("2F5496", xml)
            self.assertNotIn("1F3763", xml)
            self.assertNotIn("themeColor", xml)
            self.assertIn('w:val="000000"', xml)

    def test_package_approval_and_signature_generates_underlines_and_utf8_zip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            p1 = root / "01_Demo_Water"
            legacy_sub = p1 / "签章页与软件申请说明"
            legacy_sub.mkdir(parents=True)
            (legacy_sub / "示例水务系统-张老师.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
            (p1 / "软件著作权申请说明.docx").write_bytes(b"stale-old-doc")

            cfg = {
                "workspace_root": str(root),
                "applicant": {"name": "李明", "student_id": "A20240001"},
                "projects": [
                    {
                        "seq": "01",
                        "project_dir": "01_Demo_Water",
                        "software_name": "示例水务系统",
                        "supervisor_name": "张老师",
                        "supervisor_id": "Z10001",
                        "developers": [
                            {"name": "李明", "student_id": "A20240001"},
                            {"name": "王芳", "student_id": "S2501000001"},
                        ],
                    }
                ],
            }
            summary = pkg.process_batch(cfg, make_zip=True, clean_old=True)
            self.assertFalse((p1 / "软件著作权申请说明.docx").exists())
            expected_folder = p1 / "01-示例水务系统-张老师-软件著作权申请说明与签章页"
            self.assertTrue(expected_folder.is_dir())
            expected_pdf = expected_folder / "示例水务系统-张老师-签章页.pdf"
            expected_docx = expected_folder / "示例水务系统-张老师-软件著作权申请说明.docx"
            self.assertTrue(expected_pdf.is_file())
            self.assertTrue(expected_docx.is_file())

            # Inspect document.xml for underlined key values & absence of version string
            with zipfile.ZipFile(expected_docx, "r") as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
            self.assertIn("张老师", doc_xml)
            self.assertIn("Z10001", doc_xml)
            self.assertIn("示例水务系统", doc_xml)
            self.assertIn("王芳", doc_xml)
            self.assertIn('w:u w:val="single"', doc_xml)
            self.assertNotIn("版本号", doc_xml)

            zip_path = Path(summary["zip_path"])
            self.assertTrue(zip_path.is_file())
            with zipfile.ZipFile(zip_path, "r") as zf:
                self.assertIsNone(zf.testzip())
                names = zf.namelist()
                self.assertEqual(len(names), 2)
                for info in zf.infolist():
                    self.assertTrue(info.flag_bits & 0x800)

    def test_cpcc_guide_splits_languages_and_enforces_guardrails(self) -> None:
        presets, customs = guide.split_languages("TypeScript、Python、HTML、CSS、Shell")
        self.assertEqual(presets, ["Python", "HTML"])
        self.assertEqual(customs, ["TypeScript", "CSS", "Shell"])

        tags, body = guide.split_tech_characteristics("大数据软件、人工智能软件；采用多层校验机制。")
        self.assertEqual(tags, ["大数据软件", "人工智能软件"])
        self.assertEqual(body, "采用多层校验机制。")

        with tempfile.TemporaryDirectory() as tmp:
            pdir = Path(tmp) / "01_Demo"
            pdir.mkdir()
            long_fn = "本系统面向水利行业调度业务提供全流程辅助决策。" * 28  # > 500 chars
            (pdir / "申请表信息.txt").write_text(
                "\n".join([
                    "➤软件全称：示例数字孪生水利系统",
                    "➤软件简称：",
                    "➤版本号：V1.0",
                    "➤软件分类：应用软件",
                    "➤开发完成日期：2026-12-20",
                    "➤开发方式：单独开发",
                    "➤软件说明：原创",
                    "➤发表状态：未发表",
                    "➤著作权人：XX大学",
                    "➤权利范围：全部权利",
                    "➤权利取得方式：原始取得",
                    "➤开发的硬件环境：64位PC",
                    "➤运行的硬件环境：64位PC",
                    "➤开发该软件的操作系统：Windows 11 64位",
                    "➤软件开发环境 / 开发工具：VS Code 1.88, Git",
                    "➤该软件的运行平台 / 操作系统：Windows 11",
                    "➤软件运行支撑环境 / 支持软件：Python 3.11、Chrome",
                    "➤编程语言：Python、TypeScript、HTML、CSS",
                    "➤源程序量：12000",
                    "➤开发目的：用于水资源调度辅助决策",
                    "➤面向领域 / 行业：水利行业",
                    f"➤软件的主要功能：{long_fn}",
                    "➤软件的技术特点：大数据软件、人工智能软件；支持物理约束校验与轨迹留痕。",
                ]),
                encoding="utf-8",
            )
            rec = guide.collect_project_record(pdir, 1)
            draft_prompt = guide.render_ai_prompt([rec], mode="draft")
            submit_prompt = guide.render_ai_prompt([rec], mode="submit")
            self.assertIn("严禁点击最终提交", draft_prompt)
            self.assertIn("逐项核对无误后再正式提交", submit_prompt)
            self.assertIn("本提示词不包含任何登录密码", draft_prompt)
            self.assertIn("（留空）", draft_prompt)


if __name__ == "__main__":
    unittest.main()
