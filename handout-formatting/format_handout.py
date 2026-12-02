#!/usr/bin/env python3
"""讲义排版工具:把菁优网导出的讲义 Word 按试卷规范排版。只改格式,绝不改动题目文字。
用法: python3 format_handout.py 输入.docx [-o 输出.docx] [--blanks blanks.json] [--no-header]
依赖: python-docx (pip install python-docx)"""
import re, copy, unicodedata, argparse, json, os, sys
from docx import Document
from docx.shared import Pt, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.text.paragraph import Paragraph

_ap = argparse.ArgumentParser(description="讲义格式排版:菁优网导出 docx -> 试卷规范(只改格式,不改内容)")
_ap.add_argument("input", help="输入的 docx 文件(菁优网原始导出)")
_ap.add_argument("-o", "--output", help="输出文件(默认:原文件名+(已排版).docx)")
_ap.add_argument("--blanks", help='作答留白映射 JSON 文件,如 {"8": 5, "9": 7}(题号:行数);不提供则自动判断')
_ap.add_argument("--no-header", action="store_true", help="不添加页眉(新希望教育文字+水印 logo)")
_args = _ap.parse_args()
SRC = _args.input
DST = _args.output or (os.path.splitext(SRC)[0] + "(已排版).docx")
EXPLICIT_BLANKS = None
if _args.blanks:
    with open(_args.blanks, encoding="utf-8") as _f:
        EXPLICIT_BLANKS = {str(k).replace("．", ""): int(v) for k, v in json.load(_f).items()}

doc = Document(SRC)
body = doc.element.body
W = qn("w:p")  # placeholder to keep flake quiet

def ptext(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))

def paras():
    return [c for c in body if c.tag == qn("w:p")]

def has_drawing(p):
    return p.find(f".//{qn('w:drawing')}") is not None or p.find(f".//{qn('w:pict')}") is not None

def has_math(p):
    return p.find(f".//{qn('m:oMath')}") is not None

def is_solution_start(p):
    t = ptext(p).lstrip()
    return t.startswith("【解答】") or t.startswith("【分析】")

def is_block_boundary(p):
    t = ptext(p).strip()
    if re.match(r"^(（多选）|（单选）)?\d+．", t):
        return True
    if re.match(r"^[一二三四五六七八九十]．", t):
        return True
    if t == "参考答案与试题解析":
        return True
    if t.endswith("步骤书写"):
        return True
    return False

log = []

# 1. remove hidden declaration paragraph
for p in list(paras()):
    t = ptext(p)
    if t.startswith("声明：") and "菁优网" in t:
        body.remove(p)
        log.append("removed hidden declaration paragraph")

# locate answer part (repeated title right before the subtitle)
ps = paras()
ans_start = None
for i, p in enumerate(ps):
    if ptext(p).strip() == "参考答案与试题解析":
        ans_start = i - 1
        break
assert ans_start is not None, "answer part not found"
log.append(f"answer part starts at para {ans_start}")

# 2. merge step paragraphs inside solution blocks
merged = 0
idx = ans_start
while idx < len(paras()):
    p = paras()[idx]
    if is_solution_start(p):
        j = idx + 1
        prev = p
        while j < len(paras()):
            cur = paras()[j]
            if is_block_boundary(cur) or is_solution_start(cur):
                break
            t = ptext(cur).strip()
            mergeable = t.startswith("＝") or (t == "" and has_math(cur) and not has_drawing(cur))
            if mergeable:
                for child in list(cur):
                    if child.tag != qn("w:pPr"):
                        prev.append(child)
                body.remove(cur)
                merged += 1
            else:
                prev = cur
                j += 1
        idx = j
    else:
        idx += 1
log.append(f"merged {merged} step paragraphs")

# 3. insert writing-space blanks (part 1 only)
ps = paras()

def _auto_blanks():
    """Decide writing-space lines per question.
    Explicit map (--blanks) wins. Otherwise: 计算 section -> 5 lines, 应用 section -> 7;
    choice questions -> 0; experiment/drawing questions -> 0;
    multi-part or long-form questions asking 求/证明 -> 7; 计算+求 in text -> 5; else 0.
    Question text includes any table that belongs to the question (素材/任务表)."""
    if EXPLICIT_BLANKS is not None:
        return {f"{k}．": v for k, v in EXPLICIT_BLANKS.items() if v > 0}
    result = {}
    section = ""
    cur = None
    buf = []
    def flush():
        if cur is None:
            return
        text = "".join(buf)
        n = 0
        if len(re.findall(r"_{3,}|＿{2,}", text)) >= 2 and len(text) < 300:
            n = 0
        elif "计算" in section:
            n = 5
        elif "应用" in section:
            n = 7
        elif "作图" in section or "实验" in section:
            n = 0
        elif all(m in text for m in ("A．", "B．", "C．", "D．")):
            n = 0
        elif any(k in text for k in ("实验", "作图", "示意图", "连接电路")):
            n = 0
        elif "（1）" in text and ("求" in text or "证明" in text):
            n = 7
        elif re.search(r"任务\s*\d", text):
            n = 7
        elif len(text) >= 120 and "求" in text:
            n = 7
        elif "计算" in text and "求" in text:
            n = 5
        if n:
            result[cur] = n
    _pcount = 0
    for _child in body:
        if _child.tag == qn("w:tbl"):
            if cur is not None:
                buf.append(ptext(_child))
            continue
        if _child.tag != qn("w:p"):
            continue
        if _pcount >= ans_start:
            break
        _pcount += 1
        t = ptext(_child).strip()
        if re.match(r"^[一二三四五六七八九十]．", t):
            flush(); cur = None; buf = []; section = t
            continue
        m = re.match(r"^(（多选）|（单选）)?(\d+)．", t)
        if m:
            flush(); cur = f"{m.group(2)}．"; buf = [t]
            continue
        if cur is not None:
            buf.append(t)
    flush()
    return result

BLANKS = _auto_blanks()
log.append(f"blanks map: {BLANKS}")
for i, p in enumerate(ps):
    if i >= ans_start:
        break
    t = ptext(p).strip()
    for qhead, n in BLANKS.items():
        if t.startswith(qhead):
            j = i + 1
            while j < len(ps):
                if j >= ans_start or is_block_boundary(ps[j]):
                    break
                j += 1
            anchor = ps[j - 1]
            sib = anchor.getnext()
            while sib is not None and sib.tag == qn("w:tbl"):
                anchor = sib
                sib = anchor.getnext()
            for _ in range(n):
                newp = parse_xml(f"<w:p {nsdecls('w')}></w:p>")
                anchor.addnext(newp)
                anchor = newp
            log.append(f"inserted {n} blanks after {qhead} block")

# 4. single line spacing everywhere
count_ls = 0
for p in paras():
    Paragraph(p, None).paragraph_format.line_spacing = 1.0
    count_ls += 1
log.append(f"line spacing single on {count_ls} paragraphs")

# 5. titles 15pt -> 12pt
titles = 0
for p in paras():
    for r in p.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            continue
        sz = rPr.find(qn("w:sz"))
        if sz is not None and sz.get(qn("w:val")) == "30":
            sz.set(qn("w:val"), "24")
            szcs = rPr.find(qn("w:szCs"))
            if szcs is not None and szcs.get(qn("w:val")) == "30":
                szcs.set(qn("w:val"), "24")
            titles += 1
log.append(f"title runs resized: {titles}")

# 6. shade solution blocks
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
             "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
             "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
             "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
             "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
             "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr"]

def insert_ppr_child(p, elem, tagname):
    pPr = p.find(qn("w:pPr"))
    if pPr is None:
        pPr = parse_xml(f"<w:pPr {nsdecls('w')}></w:pPr>")
        p.insert(0, pPr)
    old = pPr.find(qn("w:" + tagname))
    if old is not None:
        pPr.remove(old)
    pos = PPR_ORDER.index(tagname)
    done = False
    for child in pPr:
        tag = child.tag.split("}")[-1]
        if tag in PPR_ORDER and PPR_ORDER.index(tag) > pos:
            child.addprevious(elem)
            done = True
            break
    if not done:
        pPr.append(elem)
    return pPr

def add_shading(p):
    shd = parse_xml(f"<w:shd {nsdecls('w')} w:val=\"clear\" w:color=\"auto\" w:fill=\"D9D9D9\"/>")
    insert_ppr_child(p, shd, "shd")

ps = paras()
ans_start = next(i for i, p in enumerate(ps) if ptext(p).strip() == "参考答案与试题解析") - 1
solution_elems = set()
shaded = 0
idx = ans_start
while idx < len(ps):
    p = ps[idx]
    if is_solution_start(p):
        j = idx
        while j < len(ps):
            cur = ps[j]
            if j > idx and (is_block_boundary(cur) or is_solution_start(cur)):
                break
            solution_elems.add(cur)
            add_shading(cur)
            shaded += 1
            j += 1
        idx = j
    else:
        idx += 1
log.append(f"shaded {shaded} solution paragraphs")

# 7. options layout engine -------------------------------------------------
COL_W_PT = (21.0 - 0.8 - 0.8 - 0.75) / 2 * 28.3465  # one column width in pt (~264)
MARKERS = ["A", "B", "C", "D", "E"]
MARK_RE = re.compile(r"([A-E])．")

def text_w(s, base=10.5):
    w = 0.0
    for ch in s:
        if ch == " ":
            w += 2.6
        elif unicodedata.east_asian_width(ch) in ("W", "F"):
            w += base
        elif ch.isupper():
            w += base * 0.64
        elif ch in "mw":
            w += base * 0.83
        elif ch in "ilj.,:;!|'":
            w += base * 0.28
        else:
            w += base * 0.5
    return w

def elem_w(el):
    ext = el.find(f".//{qn('wp:extent')}")
    if ext is not None and ext.get("cx"):
        return int(ext.get("cx")) / 12700.0
    ext2 = el.find(f".//{qn('a:ext')}")
    if ext2 is not None and ext2.get("cx"):
        return int(ext2.get("cx")) / 12700.0
    if el.tag == qn("m:oMath"):
        txt = "".join(t.text or "" for t in el.iter(qn("m:t")))
        return text_w(txt) * 0.95 + 2
    return 0.0

def avail_w(p):
    """Available line width for this paragraph: column width minus first-line indent."""
    ind_pt = 0.0
    pPr = p.find(qn("w:pPr"))
    if pPr is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None and ind.get(qn("w:firstLine")):
            ind_pt = int(ind.get(qn("w:firstLine"))) / 20.0
    return COL_W_PT - ind_pt

class Atom:
    __slots__ = ("kind", "el", "rPr", "text", "marker")
    def __init__(self, kind, el=None, rPr=None, text=None, marker=None):
        self.kind, self.el, self.rPr, self.text, self.marker = kind, el, rPr, text, marker

def split_run_text(r):
    """Yield atoms for one w:r element."""
    rPr = r.find(qn("w:rPr"))
    out = []
    for child in r:
        if child.tag == qn("w:rPr"):
            continue
        if child.tag == qn("w:t"):
            txt = child.text or ""
            pos = 0
            for m in MARK_RE.finditer(txt):
                if m.start() > pos:
                    out.append(Atom("text", rPr=rPr, text=txt[pos:m.start()]))
                out.append(Atom("marker", rPr=rPr, text=m.group(0), marker=m.group(1)))
                pos = m.end()
            if pos < len(txt):
                out.append(Atom("text", rPr=rPr, text=txt[pos:]))
        elif child.tag in (qn("w:tab"), qn("w:br"), qn("w:cr")):
            continue  # old separators are dropped; layout is rebuilt
        else:
            nr = parse_xml(f"<w:r {nsdecls('w')}></w:r>")
            if rPr is not None:
                nr.append(copy.deepcopy(rPr))
            nr.append(copy.deepcopy(child))
            out.append(Atom("elem", el=nr))
    return out

def parse_options(p):
    """Return list of segments (each a list of atoms) or None if not an options paragraph."""
    t = ptext(p).lstrip()
    if not re.match(r"^[A-E]．", t):
        return None
    pPr = p.find(qn("w:pPr"))
    if pPr is not None:
        jc = pPr.find(qn("w:jc"))
        if jc is not None and jc.get(qn("w:val")) in ("center", "right"):
            return None
    atoms = []
    for child in p:
        if child.tag == qn("w:pPr"):
            continue
        if child.tag == qn("w:r"):
            atoms.extend(split_run_text(child))
        elif child.tag == qn("m:oMath"):
            atoms.append(Atom("elem", el=child))
        elif child.tag == qn("w:hyperlink"):
            return None  # safety: do not touch hyperlinks
        else:
            atoms.append(Atom("elem", el=child))
    # segment by expected marker sequence (first marker may be A, B or C...)
    segs = []
    cur = None
    expect = None
    for a in atoms:
        is_next = a.kind == "marker" and (
            expect is None or (expect < len(MARKERS) and a.marker == MARKERS[expect]))
        if is_next:
            if expect is None:
                expect = MARKERS.index(a.marker)
            cur = [a]
            segs.append(cur)
            expect += 1
        else:
            if cur is None:
                if a.kind == "text" and (a.text or "").strip() == "":
                    continue
                return None  # content before first marker: not a clean options para
            if a.kind == "marker":
                a.kind = "text"  # unexpected marker letter: treat as plain text
            cur.append(a)
    if len(segs) < 1:
        return None
    return segs

def seg_width(seg):
    w = 0.0
    for a in seg:
        if a.kind in ("text", "marker"):
            w += text_w(a.text or "")
        else:
            w += elem_w(a.el)
    return w

def tab_run(rPr):
    r = parse_xml(f"<w:r {nsdecls('w')}></w:r>")
    if rPr is not None:
        r.append(copy.deepcopy(rPr))
    r.append(parse_xml(f"<w:tab {nsdecls('w')}/>"))
    return r

def br_run(rPr):
    r = parse_xml(f"<w:r {nsdecls('w')}></w:r>")
    if rPr is not None:
        r.append(copy.deepcopy(rPr))
    r.append(parse_xml(f"<w:br {nsdecls('w')}/>"))
    return r

def set_tab_stops(p, stops_pt):
    tabs = parse_xml(f"<w:tabs {nsdecls('w')}></w:tabs>")
    for s in stops_pt:
        tab = parse_xml(f"<w:tab {nsdecls('w')} w:val=\"left\" w:pos=\"{int(s * 20)}\"/>")
        tabs.append(tab)
    insert_ppr_child(p, tabs, "tabs")

def rebuild(p, items):
    """items: list of ('seg', seg) | ('tab',) | ('br',)"""
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)
    # zero the first-line indent so wrapped/2nd rows start at the same left edge as row 1
    pPr = p.find(qn("w:pPr"))
    if pPr is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            ind.set(qn("w:firstLine"), "0")
            if ind.get(qn("w:firstLineChars")) is not None:
                ind.set(qn("w:firstLineChars"), "0")
    base_rPr = None
    for item in items:
        if item[0] == "seg":
            for a in item[1]:
                if a.rPr is not None:
                    base_rPr = a.rPr
                    break
        if base_rPr is not None:
            break
    for item in items:
        if item[0] == "seg":
            for a in item[1]:
                if a.kind in ("text", "marker"):
                    if a.text:
                        r = parse_xml(f"<w:r {nsdecls('w')}></w:r>")
                        if a.rPr is not None:
                            r.append(copy.deepcopy(a.rPr))
                        t = parse_xml(f"<w:t {nsdecls('w')} xml:space=\"preserve\"></w:t>")
                        t.text = a.text
                        r.append(t)
                        p.append(r)
                else:
                    p.append(a.el)
        elif item[0] == "tab":
            p.append(tab_run(base_rPr))
        elif item[0] == "br":
            p.append(br_run(base_rPr))

def join_items(segs, seps):
    items = []
    for k, s in enumerate(segs):
        if k:
            items.append(seps[k - 1])
        items.append(("seg", s))
    return items

# collect option groups: consecutive options paragraphs continuing the marker sequence
all_paras = paras()
parsed = {}
for p in all_paras:
    if p in solution_elems:
        continue
    segs = parse_options(p)
    if segs:
        parsed[p] = segs

groups = []
i = 0
while i < len(all_paras):
    p = all_paras[i]
    if p in parsed and parsed[p][0][0].marker == "A":
        grp = [p]
        expect = MARKERS[len(parsed[p])] if len(parsed[p]) < 5 else None
        j = i + 1
        while j < len(all_paras) and expect is not None:
            q = all_paras[j]
            if q in parsed and parsed[q][0][0].marker == expect:
                grp.append(q)
                nseg = len(parsed[q])
                expect = MARKERS[MARKERS.index(expect) + nseg] if MARKERS.index(expect) + nseg < 5 else None
                j += 1
            else:
                break
        groups.append(grp)
        i = j
    else:
        i += 1

layout_count = {"one_line_tab": 0, "tab_single": 0, "tab_pair": 0, "grid": 0, "stacked": 0, "skipped": 0}
HALF = COL_W_PT / 2
for grp in groups:
    multi = [p for p in grp if len(parsed[p]) >= 2]
    if not multi:
        segs = []
        ok = all(len(parsed[p]) == 1 for p in grp)
        if ok:
            for p in grp:
                segs.extend(parsed[p])
        if ok and len(segs) == 4:
            widths = [seg_width(s) for s in segs]
            av = avail_w(grp[0])
            stop = None
            if max(widths[0], widths[2]) <= HALF - 12 and HALF + max(widths[1], widths[3]) <= av:
                stop = HALF
            elif max(widths[0], widths[2]) + 12 + max(widths[1], widths[3]) <= av:
                stop = max(widths[0], widths[2]) + 12
            if stop is not None:
                p0 = grp[0]
                set_tab_stops(p0, [stop])
                rebuild(p0, join_items(segs, [("tab",), ("br",), ("tab",)]))
                for p in grp[1:]:
                    body.remove(p)
                layout_count["grid"] += 1
                continue
        layout_count["skipped"] += 1
        continue
    if len(grp) == 1:
        p = grp[0]
        segs = parsed[p]
        widths = [seg_width(s) for s in segs]
        n = len(segs)
        av = avail_w(p)
        if n == 4:
            if max(widths) <= COL_W_PT / 4 - 6 and sum(widths) <= av * 0.55:
                set_tab_stops(p, [COL_W_PT / 4, COL_W_PT / 2, 3 * COL_W_PT / 4])
                rebuild(p, join_items(segs, [("tab",)] * 3))
                layout_count["one_line_tab"] += 1
            elif max(widths[0], widths[2]) <= HALF - 12 and HALF + max(widths[1], widths[3]) <= av:
                set_tab_stops(p, [HALF])
                rebuild(p, join_items(segs, [("tab",), ("br",), ("tab",)]))
                layout_count["grid"] += 1
            elif max(widths[0], widths[2]) + 12 + max(widths[1], widths[3]) <= av:
                stop = max(widths[0], widths[2]) + 12
                set_tab_stops(p, [stop])
                rebuild(p, join_items(segs, [("tab",), ("br",), ("tab",)]))
                layout_count["grid"] += 1
            else:
                rebuild(p, join_items(segs, [("br",)] * 3))
                layout_count["stacked"] += 1
        elif n == 3:
            if max(widths) <= COL_W_PT / 3 - 6 and sum(widths) <= av * 0.55:
                set_tab_stops(p, [COL_W_PT / 3, 2 * COL_W_PT / 3])
                rebuild(p, join_items(segs, [("tab",)] * 2))
                layout_count["one_line_tab"] += 1
            elif widths[0] + 14 + widths[1] <= av:
                set_tab_stops(p, [widths[0] + 14])
                rebuild(p, join_items(segs, [("tab",), ("br",)]))
                layout_count["grid"] += 1
            else:
                rebuild(p, join_items(segs, [("br",)] * 2))
                layout_count["stacked"] += 1
        elif n == 2:
            if widths[0] + 14 + widths[1] <= av:
                set_tab_stops(p, [widths[0] + 14])
                rebuild(p, join_items(segs, [("tab",)]))
                layout_count["tab_single"] += 1
            else:
                rebuild(p, join_items(segs, [("br",)]))
                layout_count["stacked"] += 1
        else:
            layout_count["skipped"] += 1
    else:
        # multi-paragraph group: one shared tab stop (half column) so B/D align across rows
        first_w = max(seg_width(parsed[p][0]) for p in multi)
        second_w = max(seg_width(parsed[p][1]) for p in multi if len(parsed[p]) >= 2)
        av = min(avail_w(p) for p in grp)
        if first_w <= HALF - 14 and HALF + second_w <= av:
            stop = HALF
        elif first_w + 12 + second_w <= av:
            stop = first_w + 12
        else:
            stop = None
        for p in grp:
            segs = parsed[p]
            if len(segs) == 2:
                if stop is not None:
                    set_tab_stops(p, [stop])
                    rebuild(p, join_items(segs, [("tab",)]))
                    layout_count["tab_pair"] += 1
                else:
                    rebuild(p, join_items(segs, [("br",)]))
                    layout_count["stacked"] += 1
            elif len(segs) > 2:
                widths = [seg_width(s) for s in segs]
                if max(widths) <= COL_W_PT / 4 - 6 and sum(widths) <= avail_w(p):
                    set_tab_stops(p, [COL_W_PT / 4, COL_W_PT / 2, 3 * COL_W_PT / 4])
                    rebuild(p, join_items(segs, [("tab",)] * (len(segs) - 1)))
                    layout_count["one_line_tab"] += 1
                else:
                    layout_count["skipped"] += 1
            else:
                layout_count["skipped"] += 1
log.append(f"options layout: {layout_count}")

# 7.6 questions get NO indent at all (left 0, no first-line indent) ---------
def strip_ind(p):
    pPr = p.find(qn("w:pPr"))
    if pPr is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            pPr.remove(ind)
            return 1
    return 0

qcount = 0
scount = 0
in_q = False
for p in paras():
    if p in solution_elems or is_solution_start(p):
        scount += strip_ind(p)
        in_q = False
        continue
    t = ptext(p).strip()
    if re.match(r"^(（多选）|（单选）)?\d+．", t):
        in_q = True
    elif is_block_boundary(p):
        in_q = False
    if in_q:
        qcount += strip_ind(p)
log.append(f"removed indent on {qcount} question + {scount} solution paragraphs")

# 7.5 shrink ALL images to ~73.1% (user's example: 8.77->6.41 cm wide, 5.62->4.11 cm high),
# then scale down any that still exceed the column width -------------------
GLOBAL_IMG_SCALE = 6.41 / 8.77
n_img = 0
for dr in doc.element.iter(qn("w:drawing")):
        ext = dr.find(f".//{qn('wp:extent')}")
        if ext is not None and ext.get("cx"):
            ncx = int(int(ext.get("cx")) * GLOBAL_IMG_SCALE)
            ncy = int(int(ext.get("cy")) * GLOBAL_IMG_SCALE)
            ext.set("cx", str(ncx))
            ext.set("cy", str(ncy))
            aext = dr.find(f".//{qn('a:ext')}")
            if aext is not None:
                aext.set("cx", str(ncx))
                aext.set("cy", str(ncy))
            n_img += 1
log.append(f"globally shrank {n_img} images to {GLOBAL_IMG_SCALE:.1%}")

COL_EMU = int(COL_W_PT * 12700)
scaled = 0
for p in paras():
    exts = []
    for dr in p.iter(qn("w:drawing")):
        ext = dr.find(f".//{qn('wp:extent')}")
        if ext is not None and ext.get("cx"):
            exts.append((dr, ext))
    if not exts:
        continue
    total_cx = sum(int(e.get("cx")) for _, e in exts)
    other_emu = int(text_w(ptext(p)) * 12700)
    av_emu = int(avail_w(p) * 12700)
    if total_cx + other_emu > av_emu and total_cx > 0:
        factor = max(0.1, (av_emu - other_emu) / total_cx)
        if factor < 1:
            for dr, ext in exts:
                ncx = int(int(ext.get("cx")) * factor)
                ncy = int(int(ext.get("cy")) * factor)
                ext.set("cx", str(ncx))
                ext.set("cy", str(ncy))
                aext = dr.find(f".//{qn('a:ext')}")
                if aext is not None:
                    aext.set("cx", str(ncx))
                    aext.set("cy", str(ncy))
            scaled += 1
log.append(f"scaled oversized images in {scaled} paragraphs")

# 7.7 pin tables to the column width (autofit tables overflow narrow columns) --
import math
COL_TWIPS = int(COL_W_PT * 20)
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
               "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
               "shd", "tblLayout", "tblCellMar", "tblHeader", "tblPrChange"]

def tblpr_insert(tblPr, elem, tagname):
    old = tblPr.find(qn("w:" + tagname))
    if old is not None:
        tblPr.remove(old)
    pos = TBLPR_ORDER.index(tagname)
    for child in tblPr:
        tag = child.tag.split("}")[-1]
        if tag in TBLPR_ORDER and TBLPR_ORDER.index(tag) > pos:
            child.addprevious(elem)
            return
    tblPr.append(elem)

ntab = 0
for tbl in doc.element.iter(qn("w:tbl")):
    rows = tbl.findall(qn("w:tr"))
    if not rows:
        continue
    ncols = 0
    for tr in rows:
        n = 0
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            gs = tcPr.find(qn("w:gridSpan")) if tcPr is not None else None
            n += int(gs.get(qn("w:val"))) if gs is not None else 1
        ncols = max(ncols, n)
    if ncols == 0:
        continue
    maxlen = [0] * ncols
    hasimg = [False] * ncols
    for tr in rows:
        ci = 0
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            gs = tcPr.find(qn("w:gridSpan")) if tcPr is not None else None
            span = int(gs.get(qn("w:val"))) if gs is not None else 1
            if span == 1:
                maxlen[ci] = max(maxlen[ci], len(ptext(tc)))
                if tc.find(f".//{qn('w:drawing')}") is not None:
                    hasimg[ci] = True
            ci += span
    if all(hasimg):
        shares = [1.0 / ncols] * ncols
    else:
        raw = [math.sqrt(ml + 1) for ml in maxlen]
        tot = sum(raw)
        shares = [r / tot for r in raw]
        shares = [min(0.85, max(0.15, s)) for s in shares]
        tot = sum(shares)
        shares = [s / tot for s in shares]
    widths = [max(200, int(COL_TWIPS * s)) for s in shares]
    widths[-1] += COL_TWIPS - sum(widths)
    tblPr = tbl.find(qn("w:tblPr"))
    tblpr_insert(tblPr, parse_xml(f"<w:tblW {nsdecls('w')} w:w=\"{COL_TWIPS}\" w:type=\"dxa\"/>"), "tblW")
    tblpr_insert(tblPr, parse_xml(f"<w:tblLayout {nsdecls('w')} w:type=\"fixed\"/>"), "tblLayout")
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        tbl.remove(grid)
    grid = parse_xml(f"<w:tblGrid {nsdecls('w')}>" + "".join(
        f"<w:gridCol w:w=\"{w}\"/>" for w in widths) + "</w:tblGrid>")
    tblPr.addnext(grid)
    for tr in rows:
        ci = 0
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = parse_xml(f"<w:tcPr {nsdecls('w')}></w:tcPr>")
                tc.insert(0, tcPr)
            gs = tcPr.find(qn("w:gridSpan"))
            span = int(gs.get(qn("w:val"))) if gs is not None else 1
            cw = sum(widths[ci:ci + span])
            old = tcPr.find(qn("w:tcW"))
            if old is not None:
                tcPr.remove(old)
            tcW = parse_xml(f"<w:tcW {nsdecls('w')} w:w=\"{cw}\" w:type=\"dxa\"/>")
            cnf = tcPr.find(qn("w:cnfStyle"))
            if cnf is not None:
                cnf.addnext(tcW)
            else:
                tcPr.insert(0, tcW)
            cell_w_emu = int(cw / 20 * 12700) - 100000
            for pp in tc.iter(qn("w:p")):
                Paragraph(pp, None).paragraph_format.line_spacing = 1.0
                for dr in pp.iter(qn("w:drawing")):
                    ext = dr.find(f".//{qn('wp:extent')}")
                    if ext is not None and ext.get("cx") and int(ext.get("cx")) > cell_w_emu:
                        f = cell_w_emu / int(ext.get("cx"))
                        ncx = int(int(ext.get("cx")) * f)
                        ncy = int(int(ext.get("cy")) * f)
                        ext.set("cx", str(ncx))
                        ext.set("cy", str(ncy))
                        aext = dr.find(f".//{qn('a:ext')}")
                        if aext is not None:
                            aext.set("cx", str(ncx))
                            aext.set("cy", str(ncy))
            ci += span
    ntab += 1
log.append(f"pinned {ntab} tables to column width")

# 8. section setup
section = doc.sections[0]
section.top_margin = Twips(567)
section.bottom_margin = Twips(567)
section.left_margin = Twips(454)
section.right_margin = Twips(454)
section.header_distance = Twips(340)
section.footer_distance = Twips(283)
sectPr = section._sectPr
cols = sectPr.find(qn("w:cols"))
if cols is None:
    cols = parse_xml(f"<w:cols {nsdecls('w')}/>")
    sectPr.find(qn("w:pgMar")).addnext(cols)
cols.set(qn("w:num"), "2")
cols.set(qn("w:space"), "427")
cols.set(qn("w:sep"), "1")
log.append("section: margins + 2 columns with separator")

# 9. footer rebuild
footer = section.footer
fpara = footer.paragraphs[0]
for child in list(fpara._p):
    if child.tag != qn("w:pPr"):
        fpara._p.remove(child)
fpara.alignment = WD_ALIGN_PARAGRAPH.CENTER
fpara.paragraph_format.line_spacing = 1.0

def add_run(text=None, bold=False, size=None, field=None):
    r = parse_xml(f"<w:r {nsdecls('w')}></w:r>")
    rPr = parse_xml(f"<w:rPr {nsdecls('w')}></w:rPr>")
    if bold:
        rPr.append(parse_xml(f"<w:b {nsdecls('w')}/>"))
        rPr.append(parse_xml(f"<w:bCs {nsdecls('w')}/>"))
    if size:
        rPr.append(parse_xml(f"<w:sz {nsdecls('w')} w:val=\"{int(size * 2)}\"/>"))
        rPr.append(parse_xml(f"<w:szCs {nsdecls('w')} w:val=\"{int(size * 2)}\"/>"))
    r.append(rPr)
    if field == "begin":
        r.append(parse_xml(f"<w:fldChar {nsdecls('w')} w:fldCharType=\"begin\"/>"))
    elif field == "separate":
        r.append(parse_xml(f"<w:fldChar {nsdecls('w')} w:fldCharType=\"separate\"/>"))
    elif field == "end":
        r.append(parse_xml(f"<w:fldChar {nsdecls('w')} w:fldCharType=\"end\"/>"))
    elif field == "instr":
        r.append(parse_xml(f"<w:instrText {nsdecls('w')} xml:space=\"preserve\">PAGE</w:instrText>"))
    elif text is not None:
        r.append(parse_xml(f"<w:t {nsdecls('w')}>{text}</w:t>"))
    fpara._p.append(r)

add_run(text="第")
add_run(bold=True, size=12, field="begin")
add_run(bold=True, field="instr")
add_run(bold=True, size=12, field="separate")
add_run(text="1", bold=True, size=12)
add_run(bold=True, size=12, field="end")
add_run(text="页")
log.append("footer rebuilt")

doc.save(DST)
print("\n".join(log))
print("saved", DST)

# 10. inject header (新希望教育 + watermark logo) from bundled assets --------
if _args.no_header:
    print("header skipped (--no-header)")
else:
    import zipfile, shutil
    _dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
    try:
        _hx = open(os.path.join(_dir, "header1.xml"), encoding="utf-8").read()
        _hr = open(os.path.join(_dir, "header1.xml.rels"), "rb").read()
        _img = open(os.path.join(_dir, "logo.jpeg"), "rb").read()
    except OSError as _e:
        print("header assets missing, skipped:", _e)
        _hx = None
    if _hx is not None:
        _hx = _hx.replace('<w:pStyle w:val="5"/>', '<w:pStyle w:val="a3"/>')
        _zt = zipfile.ZipFile(DST)
        _names = _zt.namelist()
        _zt.close()
        if "word/header1.xml" in _names:
            print("header already present, skipped")
        else:
            _logo = "word/media/image1.jpeg"
            if _logo in _names:
                _logo = "word/media/handout_logo.jpeg"
                _hr = _hr.decode("utf-8").replace("media/image1.jpeg", "media/handout_logo.jpeg").encode("utf-8")
            _zin = zipfile.ZipFile(DST)
            _ct = _zin.read("[Content_Types].xml").decode("utf-8")
            if 'PartName="/word/header1.xml"' not in _ct:
                _ct = _ct.replace("</Types>", '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>')
            if 'Extension="jpeg"' not in _ct and 'Extension="jpg"' not in _ct:
                _ct = _ct.replace("</Types>", '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>')
            _rels = _zin.read("word/_rels/document.xml.rels").decode("utf-8")
            _ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', _rels)]
            _nid = f"rId{max(_ids) + 1}" if _ids else "rId1"
            _rels = _rels.replace("</Relationships>",
                f'<Relationship Id="{_nid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>')
            _doc = _zin.read("word/document.xml").decode("utf-8")
            _m = re.search(r"<w:sectPr[^>]*>", _doc)
            _doc = _doc[:_m.end()] + f'<w:headerReference w:type="default" r:id="{_nid}"/>' + _doc[_m.end():]
            _tmp = DST + ".tmp.docx"
            _zout = zipfile.ZipFile(_tmp, "w", zipfile.ZIP_DEFLATED)
            for _item in _zin.infolist():
                _data = _zin.read(_item.filename)
                if _item.filename == "[Content_Types].xml":
                    _data = _ct.encode("utf-8")
                elif _item.filename == "word/_rels/document.xml.rels":
                    _data = _rels.encode("utf-8")
                elif _item.filename == "word/document.xml":
                    _data = _doc.encode("utf-8")
                _zout.writestr(_item, _data)
            _zout.writestr("word/header1.xml", _hx.encode("utf-8"))
            _zout.writestr("word/_rels/header1.xml.rels", _hr)
            _zout.writestr(_logo, _img)
            _zout.close(); _zin.close()
            shutil.move(_tmp, DST)
            print("header injected")
