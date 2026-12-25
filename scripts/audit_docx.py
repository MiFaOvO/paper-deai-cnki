#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
paper-deai-cnki 本地离线学术论文降 AI 与抗查重硬审计脚本
支持模式：
  1. audit   <file> [--out-md report.md] [--out-json report.json] [--top 15]
  2. compare <orig> <rev> [--min-ratio 0.92]
  3. scrub   <in.docx> <out.docx> [--author ""]

支持格式：.docx / .md / .txt（读取 .docx 支持 python-docx 或零依赖标准库 XML 兜底）
所有分析完全在本地离线完成，不发起任何网络请求。
"""

import argparse
import datetime
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

try:
    import docx  # type: ignore
    HAS_PYTHON_DOCX = True
except ImportError:
    HAS_PYTHON_DOCX = False

# -------------------- 检测规则词库与正则 --------------------

INVISIBLE_CHARS = {
    "\u200b": "ZWSP(零宽空格)",
    "\u200c": "ZWNJ(零宽非连接符)",
    "\u200d": "ZWJ(零宽连接符)",
    "\ufeff": "BOM(字节序标记)",
    "\u00ad": "SHY(软连字符)",
    "\u2060": "WJ(词连接符)",
    "\u200e": "LRM",
    "\u200f": "RLM",
}

AI_IMPLICIT_WORDS = [
    "赋能", "抓手", "痛点", "短板", "闭环", "凸显", "亟待", "亟需",
    "范式", "协同", "贯通", "精准", "剖析", "印证", "着力", "日益",
    "愈发", "合力", "导向下", "旨在", "依托", "契合", "脉络", "触点",
    "瓶颈", "格局", "落地", "实景", "必然", "借此", "深远影响",
    "前所未有", "多措并举", "不言而喻", "显著提升", "底层逻辑",
    "全方位", "全维度", "有力支撑", "坚实基础", "高质量发展", "蓬勃发展",
    "深入剖析", "深刻揭示", "系统梳理", "有机结合", "深度融合",
]

A1_PAT = re.compile(r"([\u4e00-\u9fa5]{1,3}了)")
A1_SAFE_PREFIX = {"为了", "除了", "了解", "明了", "了然", "了如", "不了解", "有了"}
A1_SAFE_FOLLOW = {"解", "然", "如", "结", "断", "当"}

A2_PAT = re.compile(
    r"(?:[\u4e00-\u9fa5]{1,10}的[\u4e00-\u9fa5]{1,10}[与和及][\u4e00-\u9fa5]{1,10}的)"
    r"|(?:[\u4e00-\u9fa5]{1,8}的[\u4e00-\u9fa5]{1,8}的[\u4e00-\u9fa5]{1,8}的)"
)
A3_PAT = re.compile(r"[^，。；！？\n]*(?:、[^，。；！？\n]*){3,}")
A4_PAT = re.compile(
    r"不是[^。；！？\n]{1,35}而是|并非[^。；！？\n]{1,35}而是"
    r"|不仅[^。；！？\n]{1,40}而且|不但[^。；！？\n]{1,40}(?:而且|还)"
)
A6_PAT = re.compile(
    r"^(?:本章|本节|首先|其次|再次|最后|此外|另外|综上所述|总而言之|总体来看|"
    r"值得注意的是|需要指出的是|由此可见|显而易见|不可否认|据此|"
    r"从理论层面看|从实践层面看|从宏观层面看)[，,：:]?"
)
A9_PAT = re.compile(
    r"对[^，。；！？\n]{1,14}进行|将[^，。；！？\n]{1,12}予以"
    r"|围绕[^，。；！？\n]{1,14}展开|在此基础上|具体来看|与之相对"
)
A10_PAT = re.compile(r"^(?:基于|在)[^，。；！？\n]{2,18}(?:理论|视角|框架|背景下)[，,]")
A11_PAT = re.compile(
    r"随着[^，。；！？\n]{2,22}(?:快速发展|不断加快|持续推进|日益完善|蓬勃发展|深入推进|不断深化)"
)
A12_PAT = re.compile(
    r"具有(?:极其|十分)?重要的(?:理论|现实|实践|战略)?(?:与|和)?(?:现实|实践|理论)?意义"
    r"|具有广阔的(?:应用|发展)?前景|奠定了坚实(?:的)?基础|提供了有力(?:的)?(?:理论|实践)?支撑"
)
A13_PAT = re.compile(
    r"(?:既有|已有|相关|众多|大量|国内外)?(?:研究|学者|专家|文献|实践)(?:普遍)?(?:表明|指出|认为|证明|发现)(?!\s*\[\d)"
)
A14_PAT = re.compile(
    r"由(?:图|表)\s*[0-9A-Za-z\-—.]+\s*(?:可以)?看出"
    r"|如(?:图|表)\s*[0-9A-Za-z\-—.]+\s*所示[^。！？\n]{0,30}(?:显著差异|明显差异|充分说明)"
    r"|这充分说明了?"
)
MD_RESIDUE_PAT = re.compile(r"\*\*[^*\n]{1,40}\*\*|^#{1,6}\s+", re.MULTILINE)

HEADING_CN_PAT = re.compile(
    r"^(?:第[一二三四五六七八九十\d]+章(?:\s+.*)?|[1-9]\s+[\u4e00-\u9fa5]{2,24}|"
    r"摘\s*要|Abstract|ABSTRACT|目\s*录|参考文献|致\s*谢|附\s*录(?:\s*.*)?)$"
)
SUBHEADING_PAT = re.compile(r"^\d+\.\d+(?:\.\d+)?\s+\S+")
CAPTION_PAT = re.compile(r"^(?:图|表|附表|附图)\s*[0-9A-Za-z\-—.]+\s+\S+")
REF_LINE_PAT = re.compile(r"^\[\d+\]\s*")
CIT_PAT = re.compile(r"\[(\d+(?:[-–,，]\s*\d+)*)\]")
EQ_NUM_PAT = re.compile(r"[（(](\d+-\d+)[）)]")
YEAR_PAT = re.compile(r"(?<!\d)(19[89]\d|20[0-3]\d)(?!\d)")
CN_CHAR_PAT = re.compile(r"[\u4e00-\u9fa5]")
NUM_TOKEN_PAT = re.compile(
    r"(?<![A-Za-z0-9.\-])(?:\d+\.\d+%?|\d+%|(?<=N=)\d+|(?<=n=)\d+|\d{2,}(?:万|亿|个|份|人|元|分钟|小时|秒|km|m|%|次|条|座|辆))"
)


# -------------------- 文档读取（支持 docx/md/txt） --------------------

def read_docx_fallback_xml(path):
    """不依赖 python-docx 的标准库 .docx 读取兜底。"""
    paras = []
    tables_text = []
    meta = {}
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" in zf.namelist():
            root = ET.fromstring(zf.read("word/document.xml"))
            body = root.find(f"{w_ns}body")
            if body is not None:
                for child in body:
                    if child.tag == f"{w_ns}p":
                        style = ""
                        pPr = child.find(f"{w_ns}pPr")
                        if pPr is not None:
                            pStyle = pPr.find(f"{w_ns}pStyle")
                            if pStyle is not None:
                                style = pStyle.attrib.get(f"{w_ns}val", "")
                        txt = "".join(t.text or "" for t in child.iter(f"{w_ns}t"))
                        if txt.strip():
                            paras.append({"text": txt.strip(), "style": style})
                    elif child.tag == f"{w_ns}tbl":
                        rows = []
                        for tr in child.findall(f"{w_ns}tr"):
                            cells = []
                            for tc in tr.findall(f"{w_ns}tc"):
                                ct = "".join(t.text or "" for t in tc.iter(f"{w_ns}t")).strip()
                                cells.append(ct)
                            if any(cells):
                                rows.append(cells)
                        if rows:
                            tables_text.append(rows)
        if "docProps/core.xml" in zf.namelist():
            croot = ET.fromstring(zf.read("docProps/core.xml"))
            for elem in croot:
                tag = elem.tag.split("}")[-1]
                if elem.text and elem.text.strip():
                    meta[tag] = elem.text.strip()
        if "docProps/app.xml" in zf.namelist():
            aroot = ET.fromstring(zf.read("docProps/app.xml"))
            for elem in aroot:
                tag = elem.tag.split("}")[-1]
                if tag in ("Application", "AppVersion", "Company") and elem.text and elem.text.strip():
                    meta[f"app_{tag}"] = elem.text.strip()
    return paras, tables_text, meta


def load_document(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        if HAS_PYTHON_DOCX:
            doc = docx.Document(path)
            paras = []
            for p in doc.paragraphs:
                if p.text.strip():
                    st = p.style.name if p.style else ""
                    paras.append({"text": p.text.strip(), "style": st})
            tables_text = []
            for tbl in doc.tables:
                rows = []
                for row in tbl.rows:
                    cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                    if any(cells):
                        rows.append(cells)
                if rows:
                    tables_text.append(rows)
            cp = doc.core_properties
            meta = {}
            for k in ("author", "last_modified_by", "comments", "title", "subject", "keywords", "category"):
                v = getattr(cp, k, None)
                if v:
                    meta[k] = str(v).strip()
            # 补充读取 app.xml 中的 Application
            try:
                with zipfile.ZipFile(path, "r") as zf:
                    if "docProps/app.xml" in zf.namelist():
                        aroot = ET.fromstring(zf.read("docProps/app.xml"))
                        for elem in aroot:
                            tag = elem.tag.split("}")[-1]
                            if tag in ("Application", "Company") and elem.text and elem.text.strip():
                                meta[f"app_{tag}"] = elem.text.strip()
            except Exception:
                pass
            return paras, tables_text, meta
        return read_docx_fallback_xml(path)

    # .md / .txt
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        raw = f.read()
    paras = []
    for line in raw.splitlines():
        s = line.strip()
        if not s:
            continue
        style = ""
        if s.startswith("# "):
            style = "Heading 1"
            s = s[2:].strip()
        elif s.startswith("## "):
            style = "Heading 2"
            s = s[3:].strip()
        elif s.startswith("### "):
            style = "Heading 3"
            s = s[4:].strip()
        paras.append({"text": s, "style": style})
    return paras, [], {}


# -------------------- 章节识别与单段扫描 --------------------

def classify_section_role(sec_name):
    s = re.sub(r"\s+", "", sec_name)
    if "参考文献" in s:
        return "references"
    if "Abstract" in sec_name or "ABSTRACT" in sec_name:
        return "abstract_en"
    if "目录" in s:
        return "toc"
    if "附录" in s:
        return "appendix"
    if "致谢" in s:
        return "ack"
    if "摘要" in s:
        return "abstract_cn"
    if "封面" in s or "前页" in s:
        return "front"
    return "body"


def split_sections(paras):
    sections = []
    cur_name = "封面与前页"
    cur_items = []
    for idx, p in enumerate(paras, 1):
        txt = p["text"]
        st = p.get("style", "")
        is_h1 = (
            st in ("Heading 1", "Heading1", "1", "标题 1")
            or bool(HEADING_CN_PAT.match(txt))
        )
        # 防止目录项被误判为 H1（带页码尾巴如 "...\t3" 或末尾数字）
        if is_h1 and ("\t" in txt or re.search(r"\.{3,}\s*\d+$", txt)):
            is_h1 = False
        if is_h1 and len(txt) <= 40:
            if cur_items:
                sections.append({"name": cur_name, "role": classify_section_role(cur_name), "items": cur_items})
            cur_name = txt
            cur_items = []
            continue
        cur_items.append({"idx": idx, "text": txt, "style": st})
    if cur_items:
        sections.append({"name": cur_name, "role": classify_section_role(cur_name), "items": cur_items})
    return sections


def count_cn(text):
    return len(CN_CHAR_PAT.findall(text))


def find_a1(text):
    hits = []
    for m in A1_PAT.finditer(text):
        w = m.group(1)
        if w in A1_SAFE_PREFIX or any(w.endswith(p) for p in ("为了", "除了")):
            continue
        nxt = text[m.end():m.end() + 1]
        if nxt in A1_SAFE_FOLLOW:
            continue
        hits.append(w)
    return hits


def scan_paragraph(text):
    """扫描单个中文正文段落的 A1–A16 特征。"""
    hits = defaultdict(list)

    # A1 动宾+了
    a1 = find_a1(text)
    if len(a1) >= 2:
        hits["A1_动宾了密集"] = a1
    elif len(a1) == 1:
        hits["A1_动宾了单次"] = a1

    # A2 多层定语堆叠
    a2 = A2_PAT.findall(text)
    if a2:
        hits["A2_圈层定语堆叠"] = a2

    # A3 长串顿号并列
    a3 = A3_PAT.findall(text)
    if a3:
        hits["A3_长串并列"] = [x[:32] for x in a3]

    # A4 对举句式
    a4 = A4_PAT.findall(text)
    if a4:
        hits["A4_对举句式"] = a4

    # A5 句长与分句（按句号/问号/感叹号计整句，同时避免用大量分号连成百字长串）
    sents = [s.strip() for s in re.split(r"[。！？]", text) if s.strip()]
    sent_lens = [len(s) for s in sents]
    # 超过 85 字的整句（若内部无分号则 >75 字即报超长句；有分号且整句 >120 字亦报）
    long_sents = [
        s for s in sents
        if (len(s) > 75 and "；" not in s) or (len(s) > 120)
    ]
    if long_sents:
        hits["A5_超长句"] = [f"{len(s)}字:{s[:24]}..." for s in long_sents]

    # A6 段首套话
    a6 = A6_PAT.findall(text)
    if a6:
        hits["A6_段首套话"] = a6

    # A7 同构句群（相邻句同前缀 3 字，或连续 3 句长度极接近）
    iso = []
    for i in range(len(sents) - 1):
        if len(sents[i]) >= 8 and len(sents[i + 1]) >= 8 and sents[i][:3] == sents[i + 1][:3]:
            iso.append(f"同头[{sents[i][:3]}]")
    if len(sent_lens) >= 3:
        for i in range(len(sent_lens) - 2):
            tri = sent_lens[i:i + 3]
            if min(tri) >= 20 and (max(tri) - min(tri)) <= 4:
                iso.append(f"等长三句{tri}")
                break
    if iso:
        hits["A7_同构句群"] = iso

    # A8 隐性 AI 词
    a8 = [w for w in AI_IMPLICIT_WORDS if w in text]
    if a8:
        hits["A8_隐性AI词"] = a8

    # A9 二次降AI过时套壳
    a9 = A9_PAT.findall(text)
    if a9:
        hits["A9_二次降AI套壳"] = a9

    # A10 理论依据式起笔
    a10 = A10_PAT.findall(text)
    if a10:
        hits["A10_理论起笔"] = a10

    # A11 模板问题引入
    a11 = A11_PAT.findall(text)
    if a11:
        hits["A11_模板引入"] = a11

    # A12 泛化拔高结尾
    a12 = A12_PAT.findall(text)
    if a12:
        hits["A12_泛化拔高结尾"] = a12

    # A13 模糊归因
    a13 = A13_PAT.findall(text)
    if a13:
        hits["A13_模糊归因"] = a13

    # A14 模板图表解读
    a14 = A14_PAT.findall(text)
    if a14:
        hits["A14_模板图表解读"] = a14

    # A16 隐形字符 & Markdown 残留
    inv = [f"{name}x{text.count(ch)}" for ch, name in INVISIBLE_CHARS.items() if ch in text]
    if inv:
        hits["A16_隐形字符"] = inv
    md_res = MD_RESIDUE_PAT.findall(text)
    if md_res:
        hits["A16_Markdown残留"] = md_res[:5]

    # 段落综合风险分（0-100 参考权重）
    weights = {
        "A1_动宾了密集": 14,
        "A1_动宾了单次": 3,
        "A2_圈层定语堆叠": 12,
        "A3_长串并列": 8,
        "A4_对举句式": 16,
        "A5_超长句": 10,
        "A6_段首套话": 14,
        "A7_同构句群": 12,
        "A8_隐性AI词": 12,
        "A9_二次降AI套壳": 15,
        "A10_理论起笔": 14,
        "A11_模板引入": 16,
        "A12_泛化拔高结尾": 18,
        "A13_模糊归因": 10,
        "A14_模板图表解读": 15,
        "A16_隐形字符": 20,
        "A16_Markdown残留": 20,
    }
    score = 0
    for k, vals in hits.items():
        w = weights.get(k, 8)
        score += w * min(len(vals), 3)
    score = min(100, score)

    return dict(hits), sent_lens, score


def extract_citations(text):
    nums = set()
    for m in CIT_PAT.findall(text):
        for part in re.split(r"[,，]", m):
            part = part.strip()
            if not part:
                continue
            if "-" in part or "–" in part:
                ab = re.split(r"[-–]", part)
                if len(ab) == 2 and ab[0].strip().isdigit() and ab[1].strip().isdigit():
                    a, b = int(ab[0].strip()), int(ab[1].strip())
                    if 1 <= a <= b <= 500:
                        nums.update(range(a, b + 1))
            elif part.isdigit():
                val = int(part)
                if 1 <= val <= 500:
                    nums.add(val)
    return nums


def extract_numeric_anchors(text):
    """提取用于 compare 锁死校验的数值锚点（保留顺序频次）。"""
    return Counter(NUM_TOKEN_PAT.findall(text))


def calc_burstiness(sent_lens):
    if len(sent_lens) < 2:
        return 0.0, 0.0, 0.0
    mean = sum(sent_lens) / len(sent_lens)
    var = sum((x - mean) ** 2 for x in sent_lens) / len(sent_lens)
    std = math.sqrt(var)
    cv = std / mean if mean > 0 else 0.0
    return round(mean, 1), round(std, 1), round(cv, 3)


# -------------------- 核心审计流程 --------------------

def run_audit(path):
    paras, tables_text, meta = load_document(path)
    sections = split_sections(paras)

    cur_year = datetime.date.today().year
    recent_floor = cur_year - 2  # 近3年（含当年）

    total_body_cn = 0
    all_sent_lens = []
    agg_counts = Counter()
    section_reports = []
    flagged_paras = []
    cited_nums = set()
    eq_nums = set()
    ref_years = []
    ref_count = 0
    body_text_all = []
    table_warnings = []

    for sec in sections:
        role = sec["role"]
        sec_cn = 0
        sec_sents = []
        sec_scores = []
        sec_counts = Counter()

        for item in sec["items"]:
            txt = item["text"]
            st = item.get("style", "")

            if role == "references":
                if REF_LINE_PAT.match(txt) or len(txt) > 15:
                    ref_count += 1
                    yrs = [int(y) for y in YEAR_PAT.findall(txt) if 1970 <= int(y) <= cur_year + 1]
                    if yrs:
                        ref_years.append(max(yrs))
                continue

            if role in ("abstract_en", "toc", "front"):
                continue

            # 跳过小标题与纯图/表题注
            is_heading = (
                st.startswith("Heading") or st.startswith("标题")
                or bool(SUBHEADING_PAT.match(txt))
                or bool(CAPTION_PAT.match(txt))
            )
            if is_heading or count_cn(txt) < 12:
                # 仍收集公式编号与隐形字符
                eq_nums.update(EQ_NUM_PAT.findall(txt))
                continue

            cn = count_cn(txt)
            if role in ("body", "abstract_cn"):
                total_body_cn += cn
                body_text_all.append(txt)
            sec_cn += cn
            cited_nums.update(extract_citations(txt))
            eq_nums.update(EQ_NUM_PAT.findall(txt))

            hits, slens, score = scan_paragraph(txt)
            sec_sents.extend(slens)
            if role in ("body", "abstract_cn"):
                all_sent_lens.extend(slens)
            sec_scores.append(score)

            for k, v in hits.items():
                sec_counts[k] += len(v)
                if role in ("body", "abstract_cn"):
                    agg_counts[k] += len(v)

            if score >= 14 and role in ("body", "abstract_cn", "ack"):
                flagged_paras.append({
                    "section": sec["name"],
                    "para_idx": item["idx"],
                    "score": score,
                    "cn_chars": cn,
                    "hits": hits,
                    "preview": txt[:95] + ("..." if len(txt) > 95 else ""),
                })

        if role in ("body", "abstract_cn", "ack") and sec_cn > 0:
            mean_l, std_l, cv = calc_burstiness(sec_sents)
            avg_score = round(sum(sec_scores) / len(sec_scores), 1) if sec_scores else 0.0
            section_reports.append({
                "name": sec["name"],
                "role": role,
                "cn_chars": sec_cn,
                "para_count": len(sec_scores),
                "avg_sent_len": mean_l,
                "sent_cv": cv,
                "avg_risk": avg_score,
                "hits": dict(sec_counts),
            })

    # 扫描表格内文本（知网 2026 全覆盖表格与公式编号）
    table_cn = 0
    for t_idx, rows in enumerate(tables_text, 1):
        for r_idx, cells in enumerate(rows):
            for c_txt in cells:
                eq_nums.update(EQ_NUM_PAT.findall(c_txt))
                table_cn += count_cn(c_txt)
                if count_cn(c_txt) >= 18:
                    aw = [w for w in AI_IMPLICIT_WORDS if w in c_txt]
                    inv = [name for ch, name in INVISIBLE_CHARS.items() if ch in c_txt]
                    if aw or inv:
                        table_warnings.append({
                            "table": t_idx,
                            "row": r_idx + 1,
                            "ai_words": aw,
                            "invisible": inv,
                            "preview": c_txt[:60],
                        })

    mean_l, std_l, cv = calc_burstiness(all_sent_lens)
    max_sent = max(all_sent_lens) if all_sent_lens else 0

    # 参考文献年代统计
    recent_refs = [y for y in ref_years if y >= recent_floor]
    recent_ratio = round(len(recent_refs) / len(ref_years) * 100, 1) if ref_years else 0.0
    missing_cits = sorted(set(range(1, ref_count + 1)) - cited_nums) if ref_count > 0 else []

    # 元数据风险检测
    meta_flags = []
    suspicious_tools = ("python-docx", "pandoc", "chatgpt", "openai", "deepseek", "claude", "libreoffice")
    for k, v in meta.items():
        if any(s in v.lower() for s in suspicious_tools):
            meta_flags.append(f"{k}={v}")

    # 总体参考风险分（0-100，仅作本地相对体检基准）
    high_risk_cnt = sum(1 for p in flagged_paras if p["score"] >= 28)
    para_total = max(1, sum(s["para_count"] for s in section_reports))
    density_penalty = (
        agg_counts["A1_动宾了密集"] * 2.5
        + agg_counts["A2_圈层定语堆叠"] * 2.0
        + agg_counts["A3_长串并列"] * 0.8
        + agg_counts["A4_对举句式"] * 3.0
        + agg_counts["A5_超长句"] * 0.6
        + agg_counts["A6_段首套话"] * 2.0
        + agg_counts["A8_隐性AI词"] * 2.2
        + agg_counts["A9_二次降AI套壳"] * 2.8
        + agg_counts["A10_理论起笔"] * 2.5
        + agg_counts["A11_模板引入"] * 3.0
        + agg_counts["A12_泛化拔高结尾"] * 3.5
        + agg_counts["A13_模糊归因"] * 1.8
        + agg_counts["A14_模板图表解读"] * 2.5
        + agg_counts["A16_隐形字符"] * 4.0
        + agg_counts["A16_Markdown残留"] * 4.0
        + len(meta_flags) * 2.0
        + len(table_warnings) * 1.5
    )
    cv_penalty = 12 if (all_sent_lens and cv < 0.30) else (5 if (all_sent_lens and cv < 0.35) else 0)
    overall_score = min(100, round((density_penalty / max(1.0, total_body_cn / 1000.0)) * 2.2 + cv_penalty, 1))

    flagged_paras.sort(key=lambda x: (-x["score"], x["para_idx"]))

    return {
        "file": os.path.abspath(path),
        "summary": {
            "body_cn_chars": total_body_cn,
            "table_cn_chars": table_cn,
            "total_cn_incl_tables": total_body_cn + table_cn,
            "sentence_count": len(all_sent_lens),
            "avg_sent_len": mean_l,
            "sent_std": std_l,
            "sent_cv_burstiness": cv,
            "max_sent_len": max_sent,
            "overall_risk_score": overall_score,
            "high_risk_para_count": high_risk_cnt,
            "flagged_para_count": len(flagged_paras),
        },
        "feature_counts": dict(sorted(agg_counts.items())),
        "references": {
            "ref_entries": ref_count,
            "cited_in_text": len(cited_nums),
            "missing_citations": missing_cits[:20],
            "recent_3yr_floor": recent_floor,
            "recent_3yr_count": len(recent_refs),
            "recent_3yr_ratio_pct": recent_ratio,
        },
        "equations_found": sorted(eq_nums),
        "metadata": meta,
        "metadata_warnings": meta_flags,
        "table_warnings": table_warnings[:15],
        "sections": section_reports,
        "top_flagged_paras": flagged_paras,
        "_body_joined": "\n".join(body_text_all),
        "_cited_set": sorted(cited_nums),
    }


def format_markdown_report(res, top_n=12):
    s = res["summary"]
    r = res["references"]
    lines = [
        f"# 论文降 AIGC 与抗查重本地体检报告",
        "",
        f"- **检测文件**：`{res['file']}`",
        f"- **正文中文字符**：`{s['body_cn_chars']}` 字（表格内 `{s['table_cn_chars']}` 字，合计 `{s['total_cn_incl_tables']}` 字）",
        f"- **句长与节奏（Burstiness）**：共 `{s['sentence_count']}` 句，均长 `{s['avg_sent_len']}` 字，标准差 `{s['sent_std']}`，**变异系数 CV = `{s['sent_cv_burstiness']}`**（建议 >= 0.35），最长句 `{s['max_sent_len']}` 字",
        f"- **综合本地风险参考分**：**`{s['overall_risk_score']} / 100`**（低风险 < 15，中风险 15–35，高风险 > 35）",
        f"- **高风险段落数（>=28分）**：`{s['high_risk_para_count']}` 段（总标出 `{s['flagged_para_count']}` 段）",
        "",
        "## 一、特征命中汇总（A1–A16）",
        "",
    ]
    if not res["feature_counts"]:
        lines.append("- 核心正文与摘要各项 AI 规则命中均为 **0**。")
    else:
        lines.append("| 特征项 | 命中次数 |")
        lines.append("|---|---:|")
        for k, v in res["feature_counts"].items():
            lines.append(f"| {k} | {v} |")

    lines += [
        "",
        "## 二、分章节概览",
        "",
        "| 章节 | 中文字数 | 均句长 | 句长CV | 平均风险分 |",
        "|---|---:|---:|---:|---:|",
    ]
    for sec in res["sections"]:
        lines.append(
            f"| {sec['name']} | {sec['cn_chars']} | {sec['avg_sent_len']} | {sec['sent_cv']} | {sec['avg_risk']} |"
        )

    lines += [
        "",
        "## 三、参考文献与文档溯源检查",
        "",
        f"- **参考文献条目**：`{r['ref_entries']}` 条；正文引用覆盖 `{r['cited_in_text']}` 个角标"
        + (f"；未引用编号：`{r['missing_citations']}`" if r["missing_citations"] else "（全覆盖）"),
        f"- **近三年文献（>= {r['recent_3yr_floor']} 年）**：`{r['recent_3yr_count']}` 条（占可识别年份文献的 `{r['recent_3yr_ratio_pct']}%`）",
        f"- **公式编号识别**：`{len(res['equations_found'])}` 个 {res['equations_found']}",
        f"- **Word 文档属性元数据提示**："
        + (", ".join(res["metadata_warnings"]) if res["metadata_warnings"] else "未发现明显生成工具残留"),
        f"- **表格长文本风险提示**：`{len(res['table_warnings'])}` 处",
    ]
    if res["table_warnings"]:
        for tw in res["table_warnings"][:8]:
            lines.append(f"  - 表 {tw['table']} 第 {tw['row']} 行：词={tw['ai_words']} 隐形={tw['invisible']} | `{tw['preview']}`")

    lines += ["", f"## 四、高风险优先修改段落（TOP {top_n}）", ""]
    if not res["top_flagged_paras"]:
        lines.append("- 未检出高风险段落。")
    else:
        for p in res["top_flagged_paras"][:top_n]:
            hit_str = "; ".join(f"{k}:{v}" for k, v in p["hits"].items())
            lines.append(f"- **[风险 {p['score']}] {p['section']}（段 #{p['para_idx']}，{p['cn_chars']}字）**")
            lines.append(f"  - 命中：{hit_str}")
            lines.append(f"  - 摘录：{p['preview']}")
    return "\n".join(lines)


# -------------------- 改前/改后硬锁死比对 --------------------

def run_compare(orig_path, rev_path, min_ratio=0.92):
    r1 = run_audit(orig_path)
    r2 = run_audit(rev_path)

    c1 = r1["summary"]["body_cn_chars"]
    c2 = r2["summary"]["body_cn_chars"]
    ratio = (c2 / c1) if c1 > 0 else 1.0

    # 数值锚点锁死比对
    n1 = extract_numeric_anchors(r1["_body_joined"])
    n2 = extract_numeric_anchors(r2["_body_joined"])
    lost_nums = {k: n1[k] - n2[k] for k in n1 if n1[k] > n2[k]}
    added_nums = {k: n2[k] - n1[k] for k in n2 if n2[k] > n1[k]}

    # 引用角标与公式编号比对
    cit1, cit2 = set(r1["_cited_set"]), set(r2["_cited_set"])
    eq1, eq2 = set(r1["equations_found"]), set(r2["equations_found"])

    checks = {
        "字数保量": (ratio >= min_ratio, f"{c1} -> {c2} ({ratio*100:.1f}%, 红线 >= {min_ratio*100:.0f}%)"),
        "数值锁死": (len(lost_nums) == 0, "全部保留" if not lost_nums else f"缺失数值: {lost_nums}"),
        "无擅自新增数据": (len(added_nums) == 0, "无异常新增" if not added_nums else f"新增数值(请核实是否客观差值): {added_nums}"),
        "引用角标一致": (cit1 == cit2, "一致" if cit1 == cit2 else f"丢失={sorted(cit1-cit2)}, 新增={sorted(cit2-cit1)}"),
        "公式编号一致": (eq1 == eq2, "一致" if eq1 == eq2 else f"丢失={sorted(eq1-eq2)}, 新增={sorted(eq2-eq1)}"),
    }

    print("=== 改前 / 改后硬锁死比对报告 ===")
    hard_fail = False
    for name, (ok, msg) in checks.items():
        tag = "PASS" if ok else ("WARN" if name == "无擅自新增数据" else "FAIL")
        if tag == "FAIL":
            hard_fail = True
        print(f"[{tag}] {name}: {msg}")

    print("\n--- 降 AI 指标变化 ---")
    print(f"综合风险参考分 : {r1['summary']['overall_risk_score']} -> {r2['summary']['overall_risk_score']}")
    print(f"句长变异系数CV : {r1['summary']['sent_cv_burstiness']} -> {r2['summary']['sent_cv_burstiness']} (目标 >= 0.35)")
    print(f"高风险段落数   : {r1['summary']['high_risk_para_count']} -> {r2['summary']['high_risk_para_count']}")
    all_keys = sorted(set(r1["feature_counts"]) | set(r2["feature_counts"]))
    for k in all_keys:
        v1, v2 = r1["feature_counts"].get(k, 0), r2["feature_counts"].get(k, 0)
        if v1 or v2:
            print(f"  {k:<16}: {v1} -> {v2}")

    return 1 if hard_fail else 0


# -------------------- .docx 隐形字符与元数据安全清洗 --------------------

def clean_text_invisible(s):
    removed = 0
    out = s
    for ch in INVISIBLE_CHARS:
        if ch in out:
            removed += out.count(ch)
            out = out.replace(ch, "")
    # 将异常不间断空格替换为普通空格
    if "\u00a0" in out:
        removed += out.count("\u00a0")
        out = out.replace("\u00a0", " ")
    return out, removed


def run_scrub(in_path, out_path, author=""):
    if not in_path.lower().endswith(".docx"):
        print("ERROR: scrub 模式仅支持 .docx 文件。", file=sys.stderr)
        return 2
    if not HAS_PYTHON_DOCX:
        print("ERROR: 执行 scrub 写回 .docx 需要安装 python-docx（pip install python-docx）。", file=sys.stderr)
        return 2

    doc = docx.Document(in_path)
    total_removed = 0

    def scrub_paragraph(p):
        nonlocal total_removed
        for run in p.runs:
            if run.text:
                cleaned, cnt = clean_text_invisible(run.text)
                if cnt > 0:
                    run.text = cleaned
                    total_removed += cnt

    for p in doc.paragraphs:
        scrub_paragraph(p)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    scrub_paragraph(p)

    # 清洗文档核心元数据痕迹
    cp = doc.core_properties
    cp.author = author
    cp.last_modified_by = author
    cp.comments = ""
    cp.keywords = ""
    cp.category = ""
    cp.content_status = ""

    doc.save(out_path)
    print(f"SCRUB DONE: {out_path}")
    print(f"  - 已清理隐形/异常字符数: {total_removed}")
    print(f"  - 已重置文档属性 author/last_modified_by='{author}', comments/keywords 已清空")
    return 0


# -------------------- CLI 入口 --------------------

def main():
    parser = argparse.ArgumentParser(description="中文学术论文降 AIGC 与抗查重本地硬审计工具")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_aud = sub.add_parser("audit", help="扫描 .docx/.md/.txt 生成分章风险报告")
    p_aud.add_argument("file", help="待扫描论文路径")
    p_aud.add_argument("--out-md", help="导出 Markdown 报告路径")
    p_aud.add_argument("--out-json", help="导出 JSON 数据路径")
    p_aud.add_argument("--top", type=int, default=12, help="输出高风险段落数（默认 12）")

    p_cmp = sub.add_parser("compare", help="改前/改后数值、角标、公式与字数硬锁死比对")
    p_cmp.add_argument("orig", help="原稿路径")
    p_cmp.add_argument("rev", help="改稿路径")
    p_cmp.add_argument("--min-ratio", type=float, default=0.92, help="字数保量最低比例（默认 0.92）")

    p_sc = sub.add_parser("scrub", help="清理 .docx 隐形字符与异常元数据")
    p_sc.add_argument("inp", help="输入 .docx 路径")
    p_sc.add_argument("out", help="输出 .docx 路径")
    p_sc.add_argument("--author", default="", help="重置作者字段（默认留空）")

    args = parser.parse_args()

    if args.cmd == "audit":
        res = run_audit(args.file)
        md = format_markdown_report(res, top_n=args.top)
        print(md)
        if args.out_md:
            with open(args.out_md, "w", encoding="utf-8") as f:
                f.write(md)
            print(f"\n[已导出 Markdown 报告] {os.path.abspath(args.out_md)}")
        if args.out_json:
            export = {k: v for k, v in res.items() if not k.startswith("_")}
            with open(args.out_json, "w", encoding="utf-8") as f:
                json.dump(export, f, ensure_ascii=False, indent=2)
            print(f"[已导出 JSON 报告] {os.path.abspath(args.out_json)}")
        return 0

    if args.cmd == "compare":
        return run_compare(args.orig, args.rev, min_ratio=args.min_ratio)

    if args.cmd == "scrub":
        return run_scrub(args.inp, args.out, author=args.author)

    return 0


if __name__ == "__main__":
    sys.exit(main())
