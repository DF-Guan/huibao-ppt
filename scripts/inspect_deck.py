# -*- coding: utf-8 -*-
"""inspect_deck — 渲染后读回校验(第三道闸的前半):不信"我写了",只看"文件里到底有什么"。

用法:
    python inspect_deck.py <成品.pptx> [--spec <deck-spec.json>] [--strict]

为什么需要它:spec 写对了 ≠ 页面上有。渲染器可能漏字段、被异常吞掉、或版式不显示某个值。
本脚本把成品 PPTX 反向读成文字清单,和 spec 逐字段对账。

检查项:
  E 结构损坏:OOXML 子元素顺序错乱(我们会直接注入 XML:描边/渐变/单元格边框)、
            <a:t> 首尾空格缺 xml:space="preserve"、幻灯片部件缺失、整页无文字
  M 内容缺失:spec 里写了、页面上找不到的字段(--strict 时计为 E)
  W 提醒    :整册无口播备注 / 有页无备注
退出码:有 E 为 1;只有 M/W 为 0(--strict 下 M 也计 1)。
"""
import json
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

from pptx import Presentation

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

PLACEHOLDER = re.compile(r"lorem|TODO|TBD|XXX|占位|待补|placeholder", re.I)

# DrawingML 子元素必须按 schema 顺序出现,乱序 PowerPoint 会报"需要修复"。
ORDER = {
    "rPr": ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
            "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill",
            "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"],
    "pPr": ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts",
            "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "tabLst", "defRPr", "extLst"],
    "tcPr": ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill",
             "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"],
}
# 互斥组:同一父元素下只能出现一个
EXCLUSIVE = [
    {"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"},
    {"effectLst", "effectDag"},
    {"uLnTx", "uLn"}, {"uFillTx", "uFill"},
    {"buClrTx", "buClr"}, {"buSzTx", "buSzPct", "buSzPts"}, {"buFontTx", "buFont"},
    {"buNone", "buAutoNum", "buChar"},
]

SKIP_KEYS = {"type", "style", "image", "path", "bg_image", "color", "accent", "font",
             "align", "layout", "transition", "theme", "interactive", "notes", "icon",
             "note"}  # note 进备注栏,单独核


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _norm(s):
    """对账用归一化:去空白、统一小写。中文标点差异不处理(宁可少报不误报)。"""
    return re.sub(r"\s+", "", str(s)).casefold()


def _slide_text(slide):
    """一页的全部可见文字,含表格、组合形状。"""
    out = []

    def walk(shapes):
        for sh in shapes:
            if hasattr(sh, "shapes"):          # 组合
                walk(sh.shapes)
                continue
            if getattr(sh, "has_table", False):
                for row in sh.table.rows:
                    out.extend(c.text for c in row.cells if c.text)
            elif sh.has_text_frame:
                t = sh.text_frame.text.replace("\v", "\n")
                if t.strip():
                    out.append(t)

    walk(slide.shapes)
    return "\n".join(out)


def _notes(slide):
    try:
        if slide.has_notes_slide:
            return slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        pass
    return ""


def _spec_strings(sd, path="", acc=None):
    """收集一页 spec 里的内容字符串(跳过素材路径/样式键)。"""
    acc = [] if acc is None else acc
    if isinstance(sd, dict):
        for k, v in sd.items():
            if k in SKIP_KEYS:
                continue
            _spec_strings(v, f"{path}.{k}" if path else k, acc)
    elif isinstance(sd, list):
        for i, v in enumerate(sd):
            _spec_strings(v, f"{path}[{i}]", acc)
    elif isinstance(sd, str):
        n = _norm(sd)
        if len(n) >= 2 and n not in {".", "-", "—"}:
            acc.append((path, sd, n))
    return acc


def check_structure(pptx):
    """结构闸:注入的 XML 有没有把文件弄坏。"""
    errs = []
    with zipfile.ZipFile(pptx) as z:
        names = z.namelist()
        slides = sorted(n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n))
        if "ppt/presentation.xml" not in names:
            errs.append("ZIP 里没有 ppt/presentation.xml,文件不是合法 PPTX")
            return errs, 0
        pres = z.read("ppt/presentation.xml").decode("utf-8", "replace")
        listed = len(re.findall(r"<p:sldId ", pres))
        if listed != len(slides):
            errs.append(f"presentation.xml 登记 {listed} 页,但只找到 {len(slides)} 个幻灯片部件")
        for name in slides:
            raw = z.read(name)
            try:
                root = ET.fromstring(raw)
            except ET.ParseError as e:
                errs.append(f"{name}: XML 解析失败({e})")
                continue
            page = name.split("slide")[-1].split(".")[0]
            for el in root.iter():
                ln = _local(el.tag)
                if ln in ORDER:
                    kids = [_local(k.tag) for k in el]
                    seq = ORDER[ln]
                    idx, last, bad = [], -1, []
                    for kid in kids:
                        if kid in seq:
                            i = seq.index(kid)
                            if i < last:
                                bad.append(kid)
                            last = max(last, i)
                            idx.append(kid)
                    if bad:
                        errs.append(f"page{page}: <a:{ln}> 子元素顺序错位({bad[0]}),PowerPoint 会提示修复")
                    for grp in EXCLUSIVE:
                        dup = [k for k in kids if k in grp]
                        if len(dup) > 1:
                            errs.append(f"page{page}: <a:{ln}> 同时出现 {dup},互斥元素只能有一个")
                elif ln == "t":
                    txt = el.text or ""
                    if txt != txt.strip() and el.get(
                            "{http://www.w3.org/XML/1998/namespace}space") != "preserve":
                        errs.append(f"page{page}: <a:t> 首尾空格缺 xml:space=\"preserve\": {txt!r}")
    # 去重,避免同类问题刷屏
    seen, uniq = set(), []
    for e in errs:
        if e not in seen:
            seen.add(e)
            uniq.append(e)
    return uniq[:15], len(slides)


def main():
    argv = sys.argv[1:]
    strict = "--strict" in argv
    if strict:
        argv.remove("--strict")
    spec_path = None
    if "--spec" in argv:
        i = argv.index("--spec")
        spec_path = argv[i + 1]
        argv = argv[:i] + argv[i + 2:]
    if len(argv) != 1:
        print(__doc__)
        sys.exit(1)
    pptx = argv[0]
    if not os.path.exists(pptx):
        print(f"文件不存在: {pptx}")
        sys.exit(1)

    struct_errs, n_slides = check_structure(pptx)
    prs = Presentation(pptx)
    pages = list(prs.slides)
    texts = [_slide_text(s) for s in pages]
    notes = [_notes(s) for s in pages]

    spec = None
    if spec_path:
        with open(spec_path, encoding="utf-8") as f:
            spec = json.load(f)
        if len(spec.get("slides") or []) != len(pages):
            struct_errs.append(
                f"spec 有 {len(spec['slides'])} 页,成品有 {len(pages)} 页 —— 页数不匹配,无法逐页对账")
            spec = None

    print(f"== 读回:{os.path.basename(pptx)} | {len(pages)} 页 ==")
    errs, misses, warns = list(struct_errs), [], []
    for i, txt in enumerate(texts, 1):
        if not txt.strip():
            errs.append(f"page{i}: 整页没有任何文字")
        if spec:
            sd = spec["slides"][i - 1]
            stype = sd.get("type", "?")
            head = f"page{i} [{stype}]"
            flat = _norm(txt)
            for field, val, nval in _spec_strings(sd):
                if nval not in flat:
                    misses.append(f"{head} 未落到页面:{field} = {val!r}")
            if sd.get("note") and _norm(sd["note"]) not in _norm(notes[i - 1]):
                misses.append(f"{head} 备注没进备注栏:{sd['note'][:24]!r}…")
            if PLACEHOLDER.search(txt):
                errs.append(f"{head} 页面上有占位文本")
            if not notes[i - 1] and sd.get("type") not in ("section", "big_quote", "ed_cover"):
                warns.append(f"{head} 备注栏是空的")
        print(f"  page{i}  文字 {len(txt.splitlines()):>2} 段  备注 {'有' if notes[i-1] else '无'}"
              f"  首行:「{txt.splitlines()[0][:34] if txt.strip() else '(空)'}」")

    if spec and not any(notes):
        warns.append("整册没有一条口播备注 —— 汇报人打开备注栏会全空")

    for e in errs:
        print("E:", e)
    for m in misses:
        print("M:", m)
    for w in warns:
        print("W:", w)

    print(f"\n结构 E {len(errs)} / 内容 M {len(misses)} / 提醒 W {len(warns)}")
    if errs or (strict and misses):
        print("未通过。E 必须修渲染器;M 逐条确认——要么渲染器丢了字段,要么有意合并(那就改 spec)。")
        sys.exit(1)
    if misses:
        print("结构通过;但上面 M 条内容没落到页面,逐条确认后再交付。")
        return
    print("读回校验通过。")


if __name__ == "__main__":
    main()
