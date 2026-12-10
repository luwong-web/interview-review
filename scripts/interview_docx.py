"""Extract interview transcripts and render formatted reviews with Python 3.9+."""

import argparse
import json
import re
import sys
from datetime import date
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile


WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ET.register_namespace("w", WORD_NS)

NAVY = "1F3864"
BLUE = "2E75B6"
PALE_BLUE = "EBF3FB"
ORANGE = "C55A11"
PALE_ORANGE = "FCE4D6"
GREEN = "375623"
PALE_GREEN = "E2EFDA"
PALE_GRAY = "F2F2F2"
WHITE = "FFFFFF"
INK = "202A36"
PRIORITY_COLORS = {"P0": "BF2128", "P1": ORANGE, "P2": "876300"}

CONTENT_TYPES = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
PACKAGE_RELS = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""


def w(name):
    return f"{{{WORD_NS}}}{name}"


def child(parent, name, **attrs):
    return ET.SubElement(parent, w(name), {w(key): str(value) for key, value in attrs.items()})


def extract(path):
    with ZipFile(path) as archive:
        document = ET.fromstring(archive.read("word/document.xml"))
    body = document.find(w("body"))
    if body is None:
        raise ValueError("Word document has no body")

    markers = {w("tab"): "\t", w("br"): "\n", w("cr"): "\n"}
    paragraphs = []
    def inline_text(element):
        for node in element:
            if node.tag == w("t"):
                yield node.text or ""
            elif node.tag in markers:
                yield markers[node.tag]
            elif node.tag != w("p"):
                yield from inline_text(node)

    for paragraph in body.iter(w("p")):
        line = "".join(inline_text(paragraph))
        if line.strip():
            paragraphs.append(line)
    return "\n".join(paragraphs)


def paragraph(parent, text, *, color=INK, fill=None, size=22, bold=False, level=None,
              before=0, after=90, keep_next=False):
    p = child(parent, "p")
    properties = child(p, "pPr")
    if keep_next or level is not None:
        child(properties, "keepNext")
    if fill:
        child(properties, "shd", val="clear", color="auto", fill=fill)
    child(properties, "spacing", before=before, after=after, line=300, lineRule="auto")
    if fill and parent.tag != w("tc"):
        child(properties, "ind", left=120, right=120)
    if level is not None:
        child(properties, "outlineLvl", val=level)

    run = child(p, "r")
    run_properties = child(run, "rPr")
    child(run_properties, "rFonts", ascii="Calibri", hAnsi="Calibri", eastAsia="Microsoft YaHei")
    if bold:
        child(run_properties, "b")
    child(run_properties, "color", val=color)
    child(run_properties, "sz", val=size)
    lines = text.splitlines() or [""]
    for index, line in enumerate(lines):
        if index:
            child(run, "br")
        node = child(run, "t")
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        node.text = re.sub(r"[^\u0009\u0020-\uD7FF\uE000-\uFFFD\U00010000-\U0010FFFF]", " ", line)


def heading(parent, text, level=0):
    color, size = (NAVY, 32) if level == 0 else (BLUE, 25)
    paragraph(parent, text, color=color, size=size, bold=True, level=level, before=240)


def block(parent, label, text, *, color=INK, fill):
    paragraph(parent, label, color=color, fill=fill, bold=True, before=90, after=0, keep_next=True)
    for line in text.splitlines() or [""]:
        paragraph(parent, line, color=color, fill=fill, after=35)


def issue_table(body, issues):
    columns = (850, 1490, 2240, 2120, 2500)
    table = child(body, "tbl")
    properties = child(table, "tblPr")
    child(properties, "tblW", w=sum(columns), type="dxa")
    child(properties, "tblLayout", type="fixed")
    margins = child(properties, "tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        child(margins, side, w=95, type="dxa")
    grid = child(table, "tblGrid")
    for width in columns:
        child(grid, "gridCol", w=width)

    rows = [("优先级", "问题名称", "具体表现", "根本原因", "接下来怎么改")]
    ordered = sorted(issues, key=lambda issue: tuple(PRIORITY_COLORS).index(issue["priority"]))
    rows.extend(tuple(issue[key] for key in ("priority", "name", "example", "cause", "action"))
                for issue in ordered)
    for index, values in enumerate(rows):
        row = child(table, "tr")
        header = index == 0
        if header:
            child(child(row, "trPr"), "tblHeader")
        fill = NAVY if header else (PALE_BLUE if index % 2 else WHITE)
        for column, (value, width) in enumerate(zip(values, columns)):
            cell = child(row, "tc")
            cell_properties = child(cell, "tcPr")
            child(cell_properties, "tcW", w=width, type="dxa")
            child(cell_properties, "shd", val="clear", color="auto", fill=fill)
            color = WHITE if header else INK
            if not header and column <= 1:
                color = PRIORITY_COLORS[value] if column == 0 else ORANGE
            paragraph(cell, value, color=color, size=20, bold=header or column == 0)


def build_document(data, company, role):
    document = ET.Element(w("document"))
    body = child(document, "body")
    paragraph(body, "面试复盘", color=NAVY, size=46, bold=True, keep_next=True)
    paragraph(body, f"{company}　/　{role}　/　{data['date']}", color=BLUE, size=24)
    paragraph(body, data["context"])

    heading(body, "第一部分　完整 QA 实录 · 理想回答 · 回答框架")
    for index, item in enumerate(data["questions"], start=1):
        rating = item["rating"]
        if rating is None:
            stars = "资料不足，暂不评级"
        elif type(rating) is int and 1 <= rating <= 5:
            stars = "★" * rating + "☆" * (5 - rating)
        else:
            raise ValueError(f"Q{index} rating must be an integer from 1 to 5 or null")
        heading(body, f"Q{index}　{item['question']} · {stars}", level=1)
        block(body, "实际回答", item["actual"], fill=PALE_GRAY)
        block(body, "点评", item["review"], color=ORANGE, fill=PALE_ORANGE)
        ideal = f"{item['ideal']}\n依据｜{item['evidence']}" if item["evidence"] else item["ideal"]
        block(body, "理想回答", ideal, color=GREEN, fill=PALE_GREEN)
        steps = "\n".join(f"{step}. {text}" for step, text in enumerate(item["framework"], 1))
        block(body, "回答框架", steps, color=WHITE, fill=BLUE)
    if not data["questions"]:
        paragraph(body, "现有材料无法提取可复盘的问答。")

    heading(body, "第二部分　发挥亮点")
    for item in data["highlights"]:
        heading(body, item["title"], level=1)
        paragraph(body, f"实录｜{item['quote']}")
        paragraph(body, f"面试官视角｜{item['value']}")
        paragraph(body, f"加分原因｜{item['rarity']}")
    if not data["highlights"]:
        paragraph(body, "现有材料中暂无证据充分的加分时刻。")

    heading(body, "第三部分　失分点与修复方案")
    issue_table(body, data["issues"])
    if not data["issues"]:
        paragraph(body, "现有材料中暂无可确认的失分点。")

    heading(body, "第四部分　反问阶段面试官回复 · 核心信息提取")
    for item in data["interviewer_replies"]:
        heading(body, item["title"], level=1)
        if item.get("candidate_question"):
            paragraph(body, f"候选人反问｜{item['candidate_question']}")
        paragraph(body, f"面试官原话｜{item['quote']}")
        for point in item["points"]:
            paragraph(body, f"• {point}")
        paragraph(body, f"二面／下一步准备｜{item['preparation']}")
    if data["replies_note"] or not data["interviewer_replies"]:
        paragraph(body, data["replies_note"] or "现有稿件未记录可提取的反问信息。")

    section = child(body, "sectPr")
    child(section, "pgSz", w=11906, h=16838)
    child(section, "pgMar", top=1300, right=1353, bottom=1300, left=1353,
          header=600, footer=600, gutter=0)
    return ET.tostring(document, encoding="utf-8", xml_declaration=True)


def render(source, output):
    data = json.loads(source.read_text(encoding="utf-8-sig"))
    if date.fromisoformat(data["date"]).isoformat() != data["date"]:
        raise ValueError("date must use YYYY-MM-DD")
    company = data["company"].strip() or "公司待确认"
    role = data["role"].strip() or "岗位待确认"
    prefix = re.sub(r'[<>:"/\\|?*\x00-\x1F]', "-", company + role)
    path = output / f"{prefix}-面试复盘-{data['date']}.docx"

    package = BytesIO()
    with ZipFile(package, "w", ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", CONTENT_TYPES)
        archive.writestr("_rels/.rels", PACKAGE_RELS)
        archive.writestr("word/document.xml", build_document(data, company, role))
    output.mkdir(parents=True, exist_ok=True)
    with path.open("xb") as report:
        report.write(package.getvalue())
    return path.resolve()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    extract_command = commands.add_parser("extract", help="read Word body text in order")
    extract_command.add_argument("source", type=Path)
    render_command = commands.add_parser("render", help="turn review JSON into Word")
    render_command.add_argument("source", type=Path)
    render_command.add_argument("output", type=Path)
    args = parser.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        if args.command == "extract":
            print(extract(args.source))
        else:
            print(render(args.source, args.output))
    except (OSError, ValueError, KeyError, TypeError, AttributeError, ET.ParseError, BadZipFile) as error:
        parser.exit(1, f"{parser.prog}: {error}\n")


if __name__ == "__main__":
    main()
