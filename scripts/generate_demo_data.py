#!/usr/bin/env python3
"""Generate synthetic, realistic demo data files for software tutorial recordings.

The tutorial skill must never ask the user for sample data or sample files.
This script creates a self-contained demo_data folder with domain-appropriate
Excel/CSV/DOCX/PDF/Markdown/PNG files, deliberately including cleanable
anomalies (duplicates, missing values, outliers, inconsistent formats) so that
data-cleaning and batch-processing demonstrations have real work to do.

Pure Python standard library (+ optional Pillow for PNG demo images).
Every generated file is clearly marked as simulated demonstration data.

Usage:
    python scripts/generate_demo_data.py --domain research  --out demo_data
    python scripts/generate_demo_data.py --domain agriculture --out demo_data --seed 7
    python scripts/generate_demo_data.py --domain generic --scenario excel --out demo_data

Output: prints one JSON line with the generated file list and a manifest.json
inside --out containing exact paths and suggested prompt snippets.
"""

import argparse
import csv
import json
import random
import sys
import zipfile
from datetime import date, timedelta
from pathlib import Path
from xml.sax.saxutils import escape

# --------------------------------------------------------------------------- #
# Domain profiles
# --------------------------------------------------------------------------- #

DOMAINS = {
    "research": {
        "label": "科研",
        "excel_name": "实验数据台账_演示.xlsx",
        "csv_name": "样本检测记录_演示.csv",
        "sheet": "实验记录",
        "headers": ["样本编号", "实验日期", "处理组", "温度_C", "浓度_mgL", "吸光度", "重复次数", "备注", "数据来源"],
        "groups": ["对照组", "低剂量", "中剂量", "高剂量"],
        "doc_topics": [
            ("年度研究进展报告_演示.docx", "年度研究进展报告（演示数据）", [
                "一、研究目标：围绕目标蛋白的表达稳定性开展条件优化与验证。",
                "二、完成情况：已完成 3 批平行实验，累计采集 48 组演示样本记录。",
                "三、阶段性成果：初步确定温度与浓度对吸光度的影响区间。",
                "四、下一年计划：扩大样本量、补充重复验证并整理投稿材料。",
                "说明：本文为随机生成的演示样例，所有数值与结论均为虚构。",
            ]),
            ("组会汇报提纲_演示.md", "组会汇报提纲（演示数据）", [
                "## 1. 研究背景", "## 2. 实验方法", "## 3. 主要结果", "## 4. 下一步计划",
                "> 本文件为随机生成的演示样例，不代表真实实验结果。",
            ]),
        ],
        "batch_stem": "论文",
        "batch_names": [
            "Zhang_2024_Protein_Folding_Demo.pdf",
            "Li_2025_Model_Benchmark_Demo.pdf",
            "Wang_2026_Dataset_Review_Demo.pdf",
            "Chen_2025_Evaluation_Notes_Demo.docx",
            "实验记录_批次A_演示.md",
            "实验记录_批次B_演示.csv",
        ],
        "excel_value_ranges": {"温度_C": (20.0, 30.0), "浓度_mgL": (10.0, 15.0), "吸光度": (0.20, 0.85)},
    },
    "agriculture": {
        "label": "农业管理",
        "excel_name": "田间墒情与产量台账_演示.xlsx",
        "csv_name": "巡田记录_演示.csv",
        "sheet": "田间台账",
        "headers": ["地块编号", "记录日期", "作物", "土壤含水率_%", "亩产_kg", "施药量_mL", "巡田人", "备注", "数据来源"],
        "groups": ["一号田", "二号田", "三号田", "四号田"],
        "doc_topics": [
            ("小麦病虫害防控工作通知_演示.docx", "小麦病虫害防控工作通知（演示数据）", [
                "一、监测时间：本周三至周五，覆盖全部示范地块。",
                "二、重点地块：一号田、三号田（演示编号）。",
                "三、防治措施：按绿色防控规范核对用药剂量，避开高温时段作业。",
                "四、责任分工与上报：各作业组每日 17:00 前上报巡田记录。",
                "说明：本文为随机生成的演示样例，地块与数值均为虚构。",
            ]),
            ("合作社例会汇报提纲_演示.md", "合作社例会汇报提纲（演示数据）", [
                "## 1. 墒情概览", "## 2. 病虫害风险", "## 3. 灌溉与用药建议", "## 4. 成本测算",
                "> 本文件为随机生成的演示样例，不代表真实田间数据。",
            ]),
        ],
        "batch_stem": "巡田",
        "batch_names": [
            "地块A01_2026-12-20_巡田记录_演示.docx",
            "地块A02_2026-12-21_巡田记录_演示.md",
            "地块B01_2026-12-22_墒情记录_演示.csv",
            "地块B02_2026-12-23_用药记录_演示.txt",
            "地块C01_2026-12-24_巡田照片说明_演示.md",
        ],
        "excel_value_ranges": {"土壤含水率_%": (18.0, 32.0), "亩产_kg": (380.0, 560.0), "施药量_mL": (20.0, 45.0)},
    },
    "generic": {
        "label": "通用",
        "excel_name": "业务明细台账_演示.xlsx",
        "csv_name": "明细记录_演示.csv",
        "sheet": "明细",
        "headers": ["记录编号", "日期", "类别", "数量", "单价_元", "金额_元", "负责人", "备注", "数据来源"],
        "groups": ["A类", "B类", "C类", "D类"],
        "doc_topics": [
            ("工作情况说明_演示.docx", "工作情况说明（演示数据）", [
                "一、背景：本次样例用于演示文档整理与写作流程。",
                "二、主要工作：完成数据汇总、问题核对与结果复核。",
                "三、下一步：按确认后的清单执行后续处理。",
                "说明：本文为随机生成的演示样例，内容均为虚构。",
            ]),
            ("会议纪要提纲_演示.md", "会议纪要提纲（演示数据）", [
                "## 议题一", "## 议题二", "## 待办事项", "> 本文件为随机生成的演示样例。",
            ]),
        ],
        "batch_stem": "资料",
        "batch_names": [
            "资料_批次01_演示.docx", "资料_批次02_演示.md", "资料_批次03_演示.csv",
            "资料_批次04_演示.txt", "资料_批次05_演示.pdf",
        ],
        "excel_value_ranges": {"数量": (10, 90), "单价_元": (5.0, 60.0), "金额_元": (50.0, 3000.0)},
    },
}

FIELDS = ("温度_C", "浓度_mgL", "吸光度", "土壤含水率_%", "亩产_kg", "施药量_mL", "数量", "单价_元", "金额_元")


# --------------------------------------------------------------------------- #
# Pure-stdlib OOXML writers
# --------------------------------------------------------------------------- #

def col_letter(idx):
    s = ""
    idx += 1
    while idx:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def write_xlsx(path, sheet_name, rows):
    """Write a minimal but fully valid .xlsx with a bold first row."""
    def cell_xml(ref, value, style=0):
        if value is None or value == "":
            return ""
        if isinstance(value, (int, float)):
            return f'<c r="{ref}" s="{style}"><v>{value}</v></c>'
        return f'<c r="{ref}" t="inlineStr" s="{style}"><is><t>{escape(str(value))}</t></is></c>'

    sheet_rows = []
    for r, row in enumerate(rows, start=1):
        cells = "".join(cell_xml(f"{col_letter(c)}{r}", val, 1 if r == 1 else 0)
                        for c, val in enumerate(row))
        sheet_rows.append(f'<row r="{r}">{cells}</row>')
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(sheet_rows)}</sheetData></worksheet>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def write_docx(path, title, paragraphs):
    """Write a minimal valid .docx with a bold title and body paragraphs."""
    def p(text, bold=False):
        rpr = "<w:rPr><w:b/></w:rPr>" if bold else ""
        return f'<w:p><w:r>{rpr}<w:t>{escape(text)}</w:t></w:r></w:p>'

    body = p(title, True) + "".join(p(line) for line in paragraphs)
    doc = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'<w:body>{body}</w:body></w:document>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("word/document.xml", doc)


def write_pdf(path, title, lines):
    """Write a minimal ASCII PDF (Helvetica), useful for batch-file demos."""
    def esc(s):
        return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    text_lines = [title] + list(lines)
    stream = "BT /F1 14 Tf 60 760 Td 18 TL\n"
    stream += "\n".join(f"({esc(s)}) Tj T*" for s in text_lines)
    stream += "\nET"
    objs = [
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        f"<< /Length {len(stream.encode('latin-1', 'replace'))} >>\nstream\n{stream}\nendstream",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for i, obj in enumerate(objs, start=1):
        offsets.append(len(out))
        out.extend(f"{i} 0 obj\n{obj}\nendobj\n".encode("latin-1", "replace"))
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs)+1}\n0000000000 65535 f \n".encode())
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode())
    out.extend(f"trailer\n<< /Size {len(objs)+1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode())
    Path(path).write_bytes(out)


def write_png(path, rng, label):
    """Write a synthetic 'field/specimen photo' style PNG with a DEMO watermark."""
    try:
        from PIL import Image, ImageDraw
    except ImportError:
        return False
    w, h = 640, 400
    im = Image.new("RGB", (w, h), (235, 240, 232))
    d = ImageDraw.Draw(im)
    # Random layered shapes suggesting plots / sample trays
    for _ in range(28):
        x, y = rng.randint(0, w), rng.randint(0, h)
        r = rng.randint(18, 90)
        color = (rng.randint(120, 190), rng.randint(150, 210), rng.randint(100, 160))
        d.ellipse((x - r, y - r // 2, x + r, y + r // 2), fill=color)
    for _ in range(12):
        x, y = rng.randint(0, w), rng.randint(180, h)
        d.line((x, y, x + rng.randint(-30, 30), y - rng.randint(30, 110)),
               fill=(60, 110, 60), width=3)
    d.rectangle((0, h - 44, w, h), fill=(40, 50, 45))
    d.text((16, h - 30), f"DEMO / 演示样例 - {label}", fill=(255, 255, 255))
    im.save(str(path))
    return True


# --------------------------------------------------------------------------- #
# Data generation
# --------------------------------------------------------------------------- #

def make_table(profile, rng, count=24):
    headers = profile["headers"]
    numeric = profile["excel_value_ranges"]
    start = date(2026, 11, 20)
    rows = [headers]
    for i in range(1, count + 1):
        group = rng.choice(profile["groups"])
        row = []
        for h in headers:
            if h == headers[0]:
                row.append(f"{profile['label']}-S{i:03d}")
            elif h == "实验日期" or h == "记录日期" or h == "日期":
                row.append((start + timedelta(days=rng.randint(0, 25))).isoformat())
            elif h == "处理组" or h == "作物" or h == "类别":
                row.append(group)
            elif h == "巡田人" or h == "负责人":
                row.append(rng.choice(["张演示", "李演示", "王演示"]))
            elif h == "备注":
                row.append(rng.choice(["正常", "需复核", "已记录", ""]))
            elif h == "数据来源":
                row.append("模拟演示数据")
            elif h in numeric:
                lo, hi = numeric[h]
                row.append(round(rng.uniform(lo, hi), 2))
            else:
                row.append("")
        rows.append(row)

    # Deliberate cleanable anomalies for data-cleaning tutorials.
    dup = list(rows[3])
    rows.append(dup)                       # duplicate row
    miss = list(rows[5])
    miss[headers.index("备注")] = ""
    for h in numeric:
        if h in headers:
            miss[headers.index(h)] = None  # missing numeric value
            break
    rows.append(miss)                      # missing values
    out = list(rows[2:6])                  # inconsistent date format + outlier
    for r in out:
        r[headers.index("实验日期" if "实验日期" in headers else ("记录日期" if "记录日期" in headers else "日期"))] = "2026/12/01"
    outlier = list(rows[7])
    for h, (lo, hi) in numeric.items():
        if h in headers:
            outlier[headers.index(h)] = round(hi * 3.5, 2)
            break
    rows.append(outlier)                   # obvious outlier
    return rows


def generate(domain, scenario, out_dir, seed):
    rng = random.Random(seed)
    profile = DOMAINS[domain]
    out_dir.mkdir(parents=True, exist_ok=True)
    files = []

    def register(path, purpose):
        files.append({"path": str(path.resolve()), "name": path.name, "purpose": purpose})

    if scenario in ("excel", "all"):
        rows = make_table(profile, rng)
        xlsx = out_dir / profile["excel_name"]
        write_xlsx(xlsx, profile["sheet"], rows)
        register(xlsx, "含重复行、缺失值与异常值的演示台账，用于 Excel 清洗演示")

        csv_path = out_dir / profile["csv_name"]
        with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows(rows)
        register(csv_path, "CSV 格式的同源演示数据，用于批量处理与格式转换演示")

    if scenario in ("docs", "all"):
        for filename, title, paras in profile["doc_topics"]:
            p = out_dir / filename
            if p.suffix == ".docx":
                write_docx(p, title, paras)
            else:
                p.write_text("# " + title + "\n\n" + "\n\n".join(paras) + "\n", encoding="utf-8")
            register(p, "演示公文 / 提纲文档，用于写作与文档整理演示")

    if scenario in ("batch", "all"):
        for name in profile["batch_names"]:
            p = out_dir / name
            stem = Path(name).stem
            if p.suffix == ".docx":
                write_docx(p, stem + "（演示数据）", [
                    "内容为随机生成的演示样例，用于批量重命名与归档演示。",
                    f"演示编号：{rng.randint(1000, 9999)}；生成日期：{date.today().isoformat()}。",
                ])
            elif p.suffix == ".csv":
                with p.open("w", encoding="utf-8-sig", newline="") as f:
                    w = csv.writer(f)
                    w.writerow(["项目", "数值", "说明"])
                    for j in range(6):
                        w.writerow([f"演示项{j+1}", round(rng.uniform(1, 99), 2), "模拟演示数据"])
            elif p.suffix == ".pdf":
                write_pdf(p, "DEMO Documentation - Synthetic Sample", [
                    "This is a randomly generated synthetic PDF for tutorial demos.",
                    f"Demo ID: {rng.randint(10000, 99999)}",
                    "No real research or field data is contained in this file.",
                ])
            else:
                p.write_text(f"# {stem}（演示数据）\n\n随机生成的演示样例，用于批量处理流程演示。\n"
                             f"演示编号：{rng.randint(1000, 9999)}\n", encoding="utf-8")
            register(p, "批量文件演示样例，用于批量重命名 / 分类 / 汇总")

        img = out_dir / f"{profile['batch_stem']}照片_演示01.png"
        if write_png(img, rng, profile["label"]):
            register(img, "合成的演示图片，用于图片批量归档 / 识别演示")

    readme = out_dir / "README_演示数据说明.txt"
    readme.write_text(
        "本目录由 software-tutorial-ppt skill 的 generate_demo_data.py 自动生成。\n"
        "全部文件均为随机生成的模拟演示数据，不含真实科研、生产或个人资料。\n"
        "Excel/CSV 中刻意包含重复行、缺失值与异常值，供数据清洗演示使用。\n"
        f"域：{profile['label']} | 随机种子：{seed}\n",
        encoding="utf-8",
    )
    register(readme, "演示数据来源说明，建议在教程中注明数据为模拟样例")

    manifest = {
        "domain": domain,
        "scenario": scenario,
        "seed": seed,
        "synthetic": True,
        "note": "全部为随机生成的模拟演示数据，无需向用户索取任何数据或文件",
        "files": files,
        "suggested_prompt": (
            f"请读取 {out_dir.resolve()} 目录下的演示文件，"
            "先预览清单与异常项，再按要求处理并输出结果；注意这些是模拟演示数据。"
        ),
    }
    (out_dir / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def main():
    if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="Generate synthetic demo data files for tutorials")
    parser.add_argument("--domain", choices=list(DOMAINS), default="generic")
    parser.add_argument("--scenario", choices=["excel", "docs", "batch", "all"], default="all")
    parser.add_argument("--out", default="demo_data")
    parser.add_argument("--seed", type=int, default=42)
    args = parser.parse_args()
    manifest = generate(args.domain, args.scenario, Path(args.out), args.seed)
    print(json.dumps({
        "ok": True,
        "domain": args.domain,
        "count": len(manifest["files"]),
        "dir": str(Path(args.out).resolve()),
        "manifest": str((Path(args.out) / "manifest.json").resolve()),
        "suggested_prompt": manifest["suggested_prompt"],
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
