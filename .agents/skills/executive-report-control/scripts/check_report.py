# -*- coding: utf-8 -*-
"""经营汇报总控：只读检查 DOCX/PPTX，输出 PASS/WARN/FAIL。"""

import argparse
import json
import os
import re
import sys

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

MIN_FONT = {
    "pptx_body": 16,
    "pptx_table": 11,
    "docx_body": 10.5,
    "docx_table": 9,
    "decor": 9,
}
PAGE_LIMIT = {"week": 8, "month": 12}

PROCESS_WORDS = {
    "推进": "补具体节点和交付物",
    "跟进": "补对方回复或完成时间",
    "对接": "写对接后拿到什么",
    "统筹": "写对象、责任和期限",
    "已提交": "提交不证明审批或可用",
    "已提报": "提交不证明审批或可用",
    "已报送": "提交不证明审批或可用",
    "已沟通": "沟通不是结果",
    "已完成会审": "补会审结论与执行节点",
    "推动": "写谁在何时完成什么决定或动作",
    "研究": "补产出物",
    "研讨": "补产出物",
    "优化": "补基线、目标和期限",
    "提升": "补基线、目标和期限",
    "加强": "补对象和标准",
    "强化": "补对象和标准",
    "落实": "补主体和验收标准",
    "协同": "补参与方和共同交付物",
    "配合": "补具体单位和事项",
    "持续": "补起止时间",
    "做好": "补可核对的交付物",
    "抓好": "补可核对的交付物",
    "拟": "补确定时间",
    "力争": "补承诺和验收口径",
    "高度重视": "态度不是动作",
}

AI_WORDS = {
    "赋能": "补谁获得什么能力",
    "闭环": "补环节如何回到结果",
    "抓手": "补具体载体",
    "颗粒度": "直接写具体层级",
    "生态": "补参与方、资源和关系",
    "布局": "补区域、渠道、产品和目标",
    "矩阵": "补具体分类与用途",
    "打法": "直接写动作",
    "底层逻辑": "直接写因果或原则",
    "顶层设计": "直接写目标、架构和责任",
    "组合拳": "修辞不能代替信息",
    "护城河": "直接写可持续能力",
    "破局": "直接写解决的问题",
    "锚定": "直接写目标",
    "深耕": "直接写范围和动作",
    "势能": "直接写可验证结果",
    "综上所述": "直接写结论",
    "总而言之": "直接写结论",
    "值得注意的是": "直接写事实",
    "不难看出": "直接写判断依据",
    "首先": "避免机械三段式",
    "其次": "避免机械三段式",
    "最后": "避免机械三段式",
    "必将": "预测需要依据",
    "至关重要": "删除空洞强调",
}

BASE_REQUIRED = {
    "预算": "没有预算口径，完成率无从核对",
    "完成率": "预算完成指标缺失",
    "同比": "同比缺失",
    "责任人": "动作无法落实到人",
    "验收": "任务没有判定标准",
}
HOTEL_REQUIRED = {"RGI": "酒店竞对指标缺失（也可写 STR）"}

FORBIDDEN_PHRASES = {
    "汇报完毕": "周月会应以任务和回看安排收尾",
    "稳中有升": "用数字代替形容词",
    "整体平稳": "用数字代替形容词",
    "市场竞争激烈": "不是完整归因",
    "大环境影响": "不是完整归因",
    "有待提升": "补目标和标准",
    "按照领导要求": "写具体要求和动作",
}

PLACEHOLDER_PATTERNS = [
    ("X/问号加单位", re.compile(
        r"(?<![A-Za-z0-9])(?:[XxＸ]{1,3}|[?？]{1,3})(?:万元|亿元|千元|元|%|％|份|人|家|间|项|个|条|次|场|万|亿)")),
    ("独立XX", re.compile(r"(?<![A-Za-z0-9])[XxＸ]{2,}(?![A-Za-z0-9])")),
    ("待补/TBD", re.compile(r"待补(?:充|齐)?|待填写|待定|TBD|TODO", re.IGNORECASE)),
]
SOURCE_MARKERS = ("来源", "统计范围", "统计口径", "数据口径", "数据截止", "数据截至", "截至")
ANNUAL_REFLECTION = ("问题", "不足", "短板", "差距", "危机", "挑战", "提升空间", "未达", "下降", "亏损")
ANNUAL_FORWARD = ("明年", "来年", "下一年", "未来", "下一步", "年度目标", "工作目标",
                  "重点任务", "工作部署", "工作计划", "行动计划", "举措", "展望")


def norm_ws(text):
    return re.sub(r"\s+", "", text or "")


def is_page_number(text):
    return bool(re.fullmatch(r"[\d\s/\.\-—–:：]+", text or ""))


def is_decor(text):
    text = (text or "").strip()
    if not text:
        return False
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    if cjk:
        return cjk <= 1 and len(text) <= 14
    letters = re.findall(r"[A-Za-z]", text)
    if not letters:
        return True
    upper = sum(1 for char in letters if char.isupper())
    return upper / float(len(letters)) >= 0.8 and len(text) <= 40


def is_note(text):
    return bool(re.match(
        r"^(?:注\s*[:：]|注[（(]|数据来源\s*[:：]|资料来源\s*[:：]|来源\s*[:：]|"
        r"数据截止|数据截至|统计口径\s*[:：]|统计范围\s*[:：]|数据口径\s*[:：])",
        (text or "").strip()))


def has_source_note(text):
    return any(marker in (text or "") for marker in SOURCE_MARKERS)


class Unit:
    def __init__(self, idx, label):
        self.idx = idx
        self.label = label
        self.texts = []
        self.is_toc = False
        self.has_chart = False

    @property
    def text(self):
        return "\n".join(self.texts)


def read_pptx(path):
    from pptx import Presentation
    prs = Presentation(path)
    units, fonts = [], []
    for i, slide in enumerate(prs.slides, 1):
        unit = Unit(i, "第%d页" % i)
        footer_line = prs.slide_height * 0.88
        for shape in slide.shapes:
            if getattr(shape, "has_chart", False):
                unit.has_chart = True
            at_bottom = shape.top is not None and shape.top >= footer_line
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    line = "".join(run.text for run in para.runs)
                    if not line.strip():
                        continue
                    if "目录" in line or "CONTENTS" in line.upper():
                        unit.is_toc = True
                    unit.texts.append(line.strip())
                    for run in para.runs:
                        text = (run.text or "").strip()
                        if not text or is_page_number(text):
                            continue
                        size = run.font.size or para.font.size
                        if size is None:
                            continue
                        kind = "decor" if (at_bottom or is_decor(text) or is_note(line)) else "body"
                        fonts.append((round(size.pt, 1), unit.label, text[:24], kind))
            if getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    cells = []
                    for cell in row.cells:
                        text = cell.text.strip()
                        if text:
                            cells.append(text)
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                value = (run.text or "").strip()
                                if not value or is_page_number(value):
                                    continue
                                size = run.font.size or para.font.size
                                if size is not None:
                                    fonts.append((round(size.pt, 1), unit.label + "·表格", value[:24], "table"))
                    if cells:
                        unit.texts.append(" | ".join(cells))
        units.append(unit)
    return units, fonts, "pptx"


def read_docx(path):
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    doc = Document(path)
    units, fonts = [], []
    index = 0
    for child in doc.element.body.iterchildren():
        if child.tag.endswith("}p"):
            index += 1
            para = Paragraph(child, doc)
            text = para.text.strip()
            if not text:
                continue
            unit = Unit(index, "第%d段" % index)
            unit.texts.append(text)
            units.append(unit)
            for run in para.runs:
                value = (run.text or "").strip()
                if not value or is_page_number(value):
                    continue
                size = run.font.size
                if size is None:
                    size = para.style.font.size
                if size is not None:
                    kind = "decor" if is_note(text) else "body"
                    fonts.append((round(size.pt, 1), unit.label, value[:24], kind))
        elif child.tag.endswith("}tbl"):
            index += 1
            table = Table(child, doc)
            unit = Unit(index, "第%d块·表格" % index)
            for row in table.rows:
                cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if cells:
                    unit.texts.append(" | ".join(cells))
                for cell in row.cells:
                    for para in cell.paragraphs:
                        for run in para.runs:
                            value = (run.text or "").strip()
                            if not value or is_page_number(value):
                                continue
                            size = run.font.size
                            if size is None:
                                size = para.style.font.size
                            if size is not None:
                                fonts.append((round(size.pt, 1), unit.label, value[:24], "table"))
            units.append(unit)
    return units, fonts, "docx"


def count_hits(text, words):
    return {word: text.count(word) for word in words if text.count(word)}


def find_placeholders(units):
    hits = []
    for unit in units:
        occupied = []
        for label, pattern in PLACEHOLDER_PATTERNS:
            for match in pattern.finditer(unit.text):
                span = match.span()
                if any(not (span[1] <= start or span[0] >= end) for start, end in occupied):
                    continue
                occupied.append(span)
                hits.append({"where": unit.label, "text": match.group(0), "kind": label})
    return hits


def annual_evidence_count(text):
    return len(re.findall(
        r"\d+(?:\.\d+)?(?:%|％|万元|亿元|千元|元|万|亿|家|间夜|间|场|项|人|次|条|个|份)", text))


def run_checks(path, kind=None, profile="general", skip=None):
    skip = skip or set()
    if kind not in (None, "week", "month", "annual"):
        raise ValueError("未知材料类型：%s" % kind)
    if profile not in ("general", "hotel"):
        raise ValueError("未知行业配置：%s" % profile)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pptx":
        units, fonts, ftype = read_pptx(path)
    elif ext == ".docx":
        units, fonts, ftype = read_docx(path)
    else:
        raise ValueError("只支持 .pptx 与 .docx，收到：%s" % ext)

    full = "\n".join(unit.text for unit in units)
    compact = norm_ws(full)
    result = {
        "file": path,
        "type": ftype,
        "kind": kind or "general",
        "profile": profile,
        "units": len([unit for unit in units if unit.text.strip()]),
        "chars": len(compact),
        "fails": [], "warns": [], "passes": [],
        "font_min": None, "font_offenders": [], "font_decor": [],
        "process": {}, "ai": {}, "required_missing": [], "forbidden": {},
        "placeholders": [], "chart_source_missing": [], "annual": {},
    }

    body_key = "pptx_body" if ftype == "pptx" else "docx_body"
    table_key = "pptx_table" if ftype == "pptx" else "docx_table"
    floor = {"body": MIN_FONT[body_key], "table": MIN_FONT[table_key], "decor": MIN_FONT["decor"]}
    if fonts:
        result["font_min"] = min(item[0] for item in fonts)
        seen = set()
        for pt, where, snippet, bucket in fonts:
            if pt >= floor[bucket]:
                continue
            key = (pt, where, bucket)
            if key in seen:
                continue
            seen.add(key)
            item = {"pt": pt, "where": where, "text": snippet, "kind": bucket}
            result["font_decor" if bucket == "decor" else "font_offenders"].append(item)
        if result["font_offenders"]:
            result["fails"].append("正文或表格字号过小 %d 处，最小 %.1fpt" % (
                len(result["font_offenders"]), min(item["pt"] for item in result["font_offenders"])))
        if result["font_decor"]:
            result["warns"].append("装饰或注释小字 %d 处，需确认投影可读" % len(result["font_decor"]))
        if not result["font_offenders"] and not result["font_decor"]:
            result["passes"].append("字号合规，全篇最小 %.1fpt" % result["font_min"])
    else:
        result["warns"].append("没有显式字号或继承母版，需人工检查可读性")

    result["process"] = {} if "process" in skip else count_hits(compact, PROCESS_WORDS)
    process_total = sum(result["process"].values())
    if process_total:
        level = "warns" if kind == "annual" else ("fails" if process_total >= 10 else "warns")
        message = "过程词 %d 处（%s）" % (process_total, "、".join(
            "%s×%d" % (word, count) for word, count in sorted(
                result["process"].items(), key=lambda item: -item[1])[:6]))
        if kind == "annual":
            message += "；年度模式请核对是否有对象、案例、数字和结果托底"
        result[level].append(message)
    elif "process" not in skip:
        result["passes"].append("过程词为 0")

    result["ai"] = {} if "ai" in skip else count_hits(compact, AI_WORDS)
    ai_total = sum(result["ai"].values())
    if ai_total:
        level = "warns" if kind == "annual" else ("fails" if ai_total >= 6 else "warns")
        message = "抽象或模板化表达 %d 处（%s）" % (ai_total, "、".join(
            "%s×%d" % (word, count) for word, count in sorted(
                result["ai"].items(), key=lambda item: -item[1])[:6]))
        if kind == "annual":
            message += "；补出实指，补不出再删"
        result[level].append(message)
    elif "ai" not in skip:
        result["passes"].append("抽象或模板化表达为 0")

    required = dict(BASE_REQUIRED)
    if profile == "hotel":
        required.update(HOTEL_REQUIRED)
    if kind not in ("week", "month") or "required" in skip:
        required = {}
    for term, why in required.items():
        if term not in compact:
            if term == "RGI" and "STR" in compact:
                continue
            result["required_missing"].append("%s（%s）" % (term, why))
    if result["required_missing"]:
        result["fails"].append("缺少必备字段：" + "；".join(result["required_missing"]))
    elif required:
        result["passes"].append("周月会必备字段齐全")

    result["forbidden"] = {} if "forbidden" in skip else count_hits(compact, FORBIDDEN_PHRASES)
    if kind == "annual" and "汇报完毕" in result["forbidden"]:
        closing_body = re.sub(r"汇报完毕|谢谢大家|谢谢", "", compact)
        if len(closing_body) >= 200 and any(word in closing_body for word in ANNUAL_FORWARD):
            del result["forbidden"]["汇报完毕"]
            result["passes"].append("年度发言有实质内容，结束语不作为硬伤")
    if result["forbidden"]:
        result["fails"].append("出现禁忌写法：" + "、".join(
            "%s×%d（%s）" % (word, count, FORBIDDEN_PHRASES[word])
            for word, count in result["forbidden"].items()))

    if kind == "annual":
        evidence = annual_evidence_count(compact)
        reflection = any(word in compact for word in ANNUAL_REFLECTION)
        forward = any(word in compact for word in ANNUAL_FORWARD)
        result["annual"] = {"numeric_evidence": evidence, "has_reflection": reflection, "has_forward": forward}
        if evidence < 3:
            result["warns"].append("年度数字证据仅 %d 处，重点成果需用案例和数字托底" % evidence)
        else:
            result["passes"].append("年度数字证据 %d 处" % evidence)
        if not reflection:
            result["warns"].append("未识别到问题、不足、短板或风险")
        else:
            result["passes"].append("有问题、不足或风险研判")
        if not forward:
            result["warns"].append("未识别到来年目标、下一步或重点部署")
        else:
            result["passes"].append("有来年目标或下一步部署")
    elif "结论" not in compact:
        result["warns"].append("没有显式结论句，需确认不是数据罗列")
    else:
        result["passes"].append("识别到结论句")

    result["placeholders"] = [] if "placeholders" in skip else find_placeholders(units)
    if result["placeholders"]:
        preview = "；".join("%s「%s」" % (hit["where"], hit["text"]) for hit in result["placeholders"][:5])
        result["fails"].append("最终稿存在占位符或未完成数据 %d 处：%s" % (len(result["placeholders"]), preview))
    elif "placeholders" not in skip:
        result["passes"].append("未发现常见占位符")

    if ftype == "pptx":
        for unit in units:
            if not unit.is_toc and unit.has_chart and not has_source_note(unit.text):
                result["chart_source_missing"].append(unit.label)
                result["warns"].append("%s 有图表但未识别到来源、统计范围或截止日期" % unit.label)
        if kind in PAGE_LIMIT:
            cap = PAGE_LIMIT[kind]
            if len(units) > cap:
                result["warns"].append("共 %d 页，超过建议上限 %d 页" % (len(units), cap))
            else:
                result["passes"].append("页数 %d，在建议上限 %d 内" % (len(units), cap))

    if kind != "annual" and "责任" not in compact and "时限" not in compact:
        result["warns"].append("没有责任人或时限字段，动作可能无法落实")

    result["verdict"] = "FAIL" if result["fails"] else ("WARN" if result["warns"] else "PASS")
    return result


def render(result, limit=8):
    lines = ["=" * 66, "经营汇报总控 · 材料自检", "=" * 66]
    lines.append("文件：%s" % os.path.basename(result["file"]))
    lines.append("类型：%s／%s／%s　单元：%d　正文：%d 字" % (
        result["type"].upper(), result["kind"], result["profile"], result["units"], result["chars"]))
    lines.append("")
    if result["font_min"] is not None:
        lines.append("最小字号：%.1fpt" % result["font_min"])
    for item in result["font_offenders"][:limit]:
        lines.append("  小字：%.1fpt %s「%s」" % (item["pt"], item["where"], item["text"]))
    if result["annual"]:
        lines.append("年度结构：数字证据 %d 处；不足=%s；部署=%s" % (
            result["annual"]["numeric_evidence"], result["annual"]["has_reflection"], result["annual"]["has_forward"]))
    if result["placeholders"]:
        lines.append("占位符：")
        for hit in result["placeholders"][:limit]:
            lines.append("  %s「%s」" % (hit["where"], hit["text"]))
    lines.extend(["-" * 66, "结论：%s" % result["verdict"]])
    lines.extend("  ✗ " + message for message in result["fails"])
    lines.extend("  ! " + message for message in result["warns"])
    lines.extend("  ✓ " + message for message in result["passes"])
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="经营汇报总控 · DOCX/PPTX 材料自检")
    parser.add_argument("path")
    parser.add_argument("--kind", choices=["week", "month", "annual"], default=None,
                        help="week=周会、month=月会、annual=年度材料")
    parser.add_argument("--profile", choices=["general", "hotel"], default="general",
                        help="general=通用经营；hotel=酒店经营（周月会额外检查 RGI/STR）")
    parser.add_argument("--json", action="store_true", help="输出 JSON")
    parser.add_argument("--limit", type=int, default=8, help="每类最多列出几条")
    parser.add_argument("--skip", default="", help="跳过检查，逗号分隔：process,ai,required,forbidden,placeholders")
    args = parser.parse_args()
    if not os.path.isfile(args.path):
        parser.error("找不到文件：%s" % args.path)
    try:
        result = run_checks(args.path, args.kind, args.profile,
                            set(item.strip() for item in args.skip.split(",") if item.strip()))
    except Exception as exc:
        sys.stderr.write("读取失败：%s: %s\n" % (type(exc).__name__, exc))
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2) if args.json else render(result, args.limit))
    return 1 if result["verdict"] == "FAIL" else 0


if __name__ == "__main__":
    sys.exit(main())
