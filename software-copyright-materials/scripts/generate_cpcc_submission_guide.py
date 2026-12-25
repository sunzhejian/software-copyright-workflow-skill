#!/usr/bin/env python3
"""Generate CPCC R11 field-by-field submission guides and safe AI browser prompts.

Reads finalized `申请表信息.txt` files across one or more project directories, validates
CPCC portal field length limits, separates CPCC preset language checkboxes from custom
language inputs, and emits:
  - 总览清单.md
  - 网报逐项填报指南.md
  - AI网报执行提示词.md (supports --mode draft | submit; NEVER embeds credentials)
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Any

CPCC_PRESET_LANGUAGES = {
    "Assembly",
    "C",
    "C#",
    "C++",
    "Go",
    "HTML",
    "Java",
    "JavaScript",
    "Kotlin",
    "MATLAB",
    "Objective-C",
    "PHP",
    "Python",
    "R",
    "Ruby",
    "SQL",
    "Swift",
    "VB",
}

CPCC_FIELD_LIMITS = {
    "开发的硬件环境": 50,
    "运行的硬件环境": 50,
    "开发该软件的操作系统": 50,
    "软件开发环境 / 开发工具": 50,
    "该软件的运行平台 / 操作系统": 50,
    "软件运行支撑环境 / 支持软件": 50,
    "开发目的": 50,
    "面向领域 / 行业": 50,
    "软件的主要功能": 1300,
}

CPCC_TECH_TAGS = {
    "APP",
    "游戏软件",
    "教育软件",
    "金融软件",
    "医疗软件",
    "地理信息软件",
    "云计算软件",
    "信息安全软件",
    "大数据软件",
    "人工智能软件",
    "VR软件",
    "5G软件",
    "小程序",
    "物联网软件",
    "智慧城市软件",
}


def parse_application_txt(txt_path: Path) -> dict[str, str]:
    fields: dict[str, str] = {}
    for line in txt_path.read_text(encoding="utf-8").splitlines():
        s = line.strip()
        if s.startswith("➤") and "：" in s:
            key, _, val = s[1:].partition("：")
            fields[key.strip()] = val.strip()
    return fields


def split_languages(lang_field: str) -> tuple[list[str], list[str]]:
    tokens = [tok.strip() for tok in re.split(r"[、,，/；;\s]+", lang_field) if tok.strip()]
    presets: list[str] = []
    customs: list[str] = []
    preset_lookup = {name.lower(): name for name in CPCC_PRESET_LANGUAGES}
    for tok in tokens:
        canonical = preset_lookup.get(tok.lower())
        if canonical and canonical not in presets:
            presets.append(canonical)
        elif not canonical and tok not in customs:
            customs.append(tok)
    return presets, customs


def split_tech_characteristics(raw_field: str) -> tuple[list[str], str]:
    tags: list[str] = []
    body = raw_field.strip()
    if "；" in body:
        head, _, tail = body.partition("；")
        head_parts = [p.strip() for p in re.split(r"[、,，]+", head) if p.strip()]
        if head_parts and all(p in CPCC_TECH_TAGS for p in head_parts):
            tags = head_parts
            body = tail.strip()
    return tags, body


def validate_fields(fields: dict[str, str], label: str) -> list[str]:
    issues: list[str] = []
    for key, max_len in CPCC_FIELD_LIMITS.items():
        val = fields.get(key, "")
        if len(val) > max_len:
            issues.append(f"{label}: '{key}' exceeds CPCC limit ({len(val)}/{max_len})")
    main_fn = fields.get("软件的主要功能", "")
    if len(main_fn) < 500:
        issues.append(f"{label}: '软件的主要功能' is shorter than 500 chars ({len(main_fn)})")
    _, tech_text = split_tech_characteristics(fields.get("软件的技术特点", ""))
    if len(tech_text) > 100:
        issues.append(f"{label}: '软件的技术特点' text exceeds 100 chars ({len(tech_text)}/100)")
    return issues


def collect_project_record(project_dir: Path, idx: int) -> dict[str, Any]:
    txt_path = project_dir / "申请表信息.txt"
    if not txt_path.exists():
        alt = project_dir / "软件著作权申请资料" / "正式资料" / "申请表信息.txt"
        if alt.exists():
            txt_path = alt
        else:
            raise FileNotFoundError(f"Missing 申请表信息.txt under {project_dir}")

    fields = parse_application_txt(txt_path)
    issues = validate_fields(fields, project_dir.name)
    if issues:
        raise ValueError("; ".join(issues))

    sw_name = fields["软件全称"]
    pdf_root = txt_path.parent
    code_pdf = pdf_root / f"{sw_name}-源程序鉴别材料(60页).pdf"
    manual_pdf = pdf_root / f"{sw_name}_操作手册.pdf"
    presets, customs = split_languages(fields.get("编程语言", ""))
    tech_tags, tech_text = split_tech_characteristics(fields.get("软件的技术特点", ""))

    return {
        "idx": idx,
        "dir": project_dir,
        "fields": fields,
        "preset_langs": presets,
        "custom_langs": customs,
        "tech_tags": tech_tags,
        "tech_text": tech_text,
        "code_pdf": code_pdf,
        "manual_pdf": manual_pdf,
    }


def render_ai_prompt(records: list[dict[str, Any]], *, mode: str = "draft") -> str:
    submit_mode = mode == "submit"
    action_title = "核对确认页无误后【正式提交申请】" if submit_mode else "上传材料并【仅保存为草稿】"
    rule_1 = (
        "1. 逐项核对无误后再正式提交：进入第 5 步“信息确认页”后，必须先核对软件全称、软件简称（留空项必须为空）、"
        "版本号、著作权人、发表状态、源程序量及两份 PDF 文件名 100% 一致，再点击最终提交按钮（确认提交/提交申请）。"
        if submit_mode
        else "1. 严禁点击最终提交：全过程只允许填写表单、上传两份 PDF、进入确认页保存草稿，绝对禁止点击“提交申请”“确认提交”“正式提交”等终审提交按钮。"
    )
    report_tail = (
        "全部项目提交完成后，打开「我的登记 -> 软件登记 -> 全部」核对，按表汇报：序号、软件全称、版本号、正式流水号、当前状态及签章页下载路径。"
        if submit_mode
        else "全部项目保存为草稿后，打开「我的登记 -> 软件登记 -> 草稿箱」核对，按表汇报：序号、软件全称、版本号、草稿状态、两份 PDF 上传状态，并明确确认未点击任何最终提交按钮。"
    )

    lines = [
        f"你现在的任务是帮我在已打开并登录的「中国版权保护中心（https://register.ccopyright.com.cn）」网页中，将以下 {len(records)} 个软件著作权（R11 计算机软件著作权登记申请）逐一完成表单填写、本地 PDF 上传并{action_title}。",
        "",
        "## 一、安全红线与执行纪律",
        rule_1,
        "2. 严禁修改或删除账号中已有的历史申请记录。",
        "3. 开工前先打开 https://register.ccopyright.com.cn/account.html?current=soft_register 检查「全部」与「草稿箱」，避免重复建单或重复提交。",
        "4. 本提示词不包含任何登录密码；若会话失效跳回登录页、弹出图形/滑块/短信验证码，或提示实名证件过期，必须立即暂停向我汇报，不得自行猜测密码或绕过验证。",
        "5. 所有软件全称、版本号、源程序量、软件的主要功能与技术特点必须严格逐字粘贴，不得改写或缩写。",
        "",
        "## 二、逐项填报清单与本地 PDF 绝对路径",
        "",
    ]

    for rec in records:
        f = rec["fields"]
        short_name = f.get("软件简称") or "（留空）"
        preset_str = "、".join(rec["preset_langs"]) or "（按实际勾选）"
        custom_str = "、".join(rec["custom_langs"]) or "（无）"
        tech_tag_str = "、".join(rec["tech_tags"]) or "（按实际勾选）"
        lines.extend([
            f"### 项目 {rec['idx']}：{f['软件全称']}",
            f"- 软件全称：{f['软件全称']}",
            f"- 软件简称：{short_name}",
            f"- 版本号：{f['版本号']}",
            f"- 软件分类 / 说明 / 开发方式：{f.get('软件分类', '应用软件')} / {f.get('软件说明', '原创')} / {f.get('开发方式', '单独开发')}",
            f"- 开发完成日期 / 发表状态：{f.get('开发完成日期', '')} / {f.get('发表状态', '未发表')}",
            f"- 著作权人 / 权利取得方式 / 权利范围：{f.get('著作权人', '')} / {f.get('权利取得方式', '原始取得')} / {f.get('权利范围', '全部权利')}",
            f"- 开发的硬件环境：{f.get('开发的硬件环境', '')}",
            f"- 运行的硬件环境：{f.get('运行的硬件环境', '')}",
            f"- 开发该软件的操作系统：{f.get('开发该软件的操作系统', '')}",
            f"- 软件开发环境 / 开发工具：{f.get('软件开发环境 / 开发工具', '')}",
            f"- 该软件的运行平台 / 操作系统：{f.get('该软件的运行平台 / 操作系统', '')}",
            f"- 软件运行支撑环境 / 支持软件：{f.get('软件运行支撑环境 / 支持软件', '')}",
            f"- 编程语言：预设勾选 {preset_str}；自定义输入框填 {custom_str}",
            f"- 源程序量：{f.get('源程序量', '')}",
            f"- 开发目的：{f.get('开发目的', '')}",
            f"- 面向领域 / 行业：{f.get('面向领域 / 行业', '')}",
            f"- 软件的主要功能：{f.get('软件的主要功能', '')}",
            f"- 软件的技术特点：勾选 {tech_tag_str}；文本框填：{rec['tech_text']}",
            f"- 程序鉴别材料（一般交存）：{rec['code_pdf']}",
            f"- 文档鉴别材料（一般交存）：{rec['manual_pdf']}",
            "",
        ])

    lines.extend(["## 三、完成后汇报要求", report_tail, ""])
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--project-dir", type=Path, action="append", required=True, help="One or more finalized project directories")
    parser.add_argument("--out-dir", type=Path, required=True, help="Directory to write generated Markdown guides")
    parser.add_argument("--mode", choices=["draft", "submit"], default="draft", help="Whether AI browser prompt should save drafts or submit")
    args = parser.parse_args()

    records = [collect_project_record(p.resolve(), i) for i, p in enumerate(args.project_dir, start=1)]
    args.out_dir.mkdir(parents=True, exist_ok=True)
    prompt_path = args.out_dir / "AI网报执行提示词.md"
    prompt_path.write_text(render_ai_prompt(records, mode=args.mode), encoding="utf-8")
    print(f"WROTE {prompt_path} ({len(records)} projects, mode={args.mode})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
