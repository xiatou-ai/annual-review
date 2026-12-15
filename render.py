"""用同一份清单套用二十四种年终汇报版式，支持 16 种固定版式与 AI 风格自适应自由矢量绘图。Python 3.8+，纯标准库，不联网。"""
import argparse
import json
import math
import posixpath
import re
import sys
import unicodedata
import zipfile
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET

HOME = Path(__file__).resolve().parent
if str(HOME) not in sys.path:
    sys.path.insert(0, str(HOME))
import visual_engine as ve

THEMES = dict(zip(
    "ABCDEFGHIJKLMNOPQRSTUVWX",
    (
        "刻度", "上坡", "折页", "极光", "远岫", "静奢",
        "蓝图", "陶土", "钛金", "棱镜",
        "金融", "红绸", "极简", "海洋", "赛博", "星云", "晶格",
        "绯樱", "抹茶", "丹宁", "熔岩", "湖蓝", "鎏金", "晨曦",
    ),
))
LAYOUTS = (
    "cover result work case trend compare lesson plan brief "
    "donut rank flow arch pillars matrix canvas"
).split()
VISUAL_LAYOUTS = set(ve.VISUAL_RENDERERS.keys())
FIELDS = {
    "no", "year", "label", "topic", "by", "title",
    "tag1", "tag2", "series", "body", "action",
    "line1", "line2", "left", "right", "delta", "big",
}
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
for prefix, uri in zip("apcrx", (A, P, C, R, X)):
    ET.register_namespace(prefix, uri[1:-1])


def xml(tree):
    if tree.tag.endswith(("Relationships", "Types")):
        ET.register_namespace("", tree.tag[1:].split("}")[0])
    return ET.tostring(tree, encoding="utf-8", xml_declaration=True)


def clean(value, key, limit=64):
    if not isinstance(value, str) or not value.strip() or len(value) > limit or re.search(r'[\x00-\x1f]', value):
        raise ValueError(f"{key} 需填写 1 到 {limit} 个字，不能换行")
    return value.strip()


def width(text):
    def units(c):
        if unicodedata.east_asian_width(c) in "WF":
            return 1.02
        if c in " .:,，il'!":
            return .34
        if c.isdigit():
            return .62
        return .94 if c in 'WM%@' else .72
    return sum(units(c) for c in text)


def lines_for(text, count):
    if count == 1:
        return [text]
    candidates = []
    if count > 2:
        for j in range(1, len(text) - 1):
            if text[j] in '，。！？、：”）】％%,.;' or (text[j - 1].isascii() and text[j].isascii()):
                continue
            lines = [text[:j]] + lines_for(text[j:], count - 1)
            candidates.append((max(map(width, lines)), lines))
        return min(candidates)[1] if candidates else [text]
    for j in range(1, len(text)):
        a, b = text[:j].rstrip(), text[j:].lstrip()
        if not a or not b or b[0] in '，。！？、：”）】％%,.;' or a[-1] in '“（【':
            continue
        if re.search(r'[a-zA-Z0-9.]$', a) and re.match(r'[a-zA-Z0-9.]', b):
            continue
        cost = max(width(a), width(b)) - (2.5 if a[-1] in '，。？！、：' else 0)
        candidates.append((cost, [a, b]))
    return min(candidates)[1] if candidates else [text]


def fill_box(shape, page, page_no, style):
    meta = shape.find(".//" + P + "cNvPr")
    if meta is None:
        return
    field = meta.get("name")
    if field not in FIELDS:
        return
    title_lim = 30 if page["layout"] in VISUAL_LAYOUTS else 24
    limits = dict(
        year=4, label=15, topic=7, by=28, title=title_lim, tag1=14, tag2=14, series=18,
        body=60, action=44, line1=48, line2=48, left=9, right=9, delta=9, big=9,
    )
    text = f"{page_no:02}" if field == "no" else clean(page.get(field), field, limits[field])
    if page["layout"] == "brief" and field == "body" and width(text) > 45:
        raise ValueError("brief 的 body 请缩到 44 字以内")
    if field == "year" and not re.fullmatch(r'[0-9]{4}', text):
        raise ValueError("year 用四位数字字符串")
    body = shape.find(P + "txBody")
    if body is None:
        return
    ps = body.findall(A + "p")
    if not ps:
        return
    for extra in ps[0].findall(A + "r")[1:]:
        ps[0].remove(extra)
    template = ps[0]
    for para in ps:
        body.remove(para)
    extent = shape.find(P + "spPr/" + A + "xfrm/" + A + "ext")
    w, h = (int(extent.get(k)) / 9525 for k in ("cx", "cy"))
    props = template.find(A + "r/" + A + "rPr")
    descr = meta.get("descr", "")
    m_sz = re.search(r"字号\s*(\d+)", descr)
    base = int(m_sz.group(1)) if m_sz else int(props.get("sz"))
    meta.set("descr", "字号 " + str(base))
    maximum = base / 75
    latin = props.find(A + "latin")
    if latin is not None and latin.get("typeface") in ("Arial Black", "Avenir Next Heavy"):
        w *= .88
    multi = (
        field in ("line1", "line2", "body", "action")
        or (field == "title" and page["layout"] in ("case", "lesson", "plan", "result"))
    )
    unit = re.fullmatch(r'([+−-]?[0-9.,]+) *([^0-9., ]+)', text) if field in ("big", "delta", "left", "right") else None
    if unit:
        text = unit[1]
        suf_ratio = .42 if unit[2] == "%" else .40
        pad = .06 if unit[2] == "%" else .16
        w *= width(text) / (width(text) + suf_ratio * width(unit[2]) + pad)
    vertical = style == "E" and page["layout"] == "cover" and field in ("topic", "title")
    options = []
    max_lines = 4 if multi and h >= 110 and len(text) > 28 else (3 if multi else 2)
    for n in range(1, max_lines):
        lines = lines_for(text, n)
        size = min(maximum, w * .96 / max(map(width, lines)), h / (1.36 * len(lines)) if len(lines) > 1 else maximum)
        options.append((size - 2.2 * (n - 1), size, lines))
    _, size, lines = max(options)
    if vertical:
        lines = list(text.replace(" ", ""))
        size = min(maximum, h / (len(lines) * 1.28))
    if size < min(16, maximum * .72):
        raise ValueError(field + " 太长，请保留要点或拆页")
    for para_text in lines:
        para = deepcopy(template)
        para.find(A + "r/" + A + "t").text = para_text
        body.append(para)
    for kind in ("rPr", "defRPr", "endParaRPr"):
        for el in body.iter(A + kind):
            el.set("sz", str(int(round(size * 75))))
    if unit:
        start = para.find(A + "r")
        suffix = deepcopy(start)
        rpr = suffix.find(A + "rPr")
        suf_sz = max(18, size * (.44 if unit[2] == "%" else .38))
        rpr.set("sz", str(int(round(suf_sz * 75))))
        if unit[2] == "%":
            rpr.set("b", "1")
            rpr.set("i", "0")
            rpr.set("spc", "0")
            suffix.find(A + "t").text = "%"
        else:
            rpr.set("b", "0")
            rpr.set("i", "0")
            rpr.set("spc", "0")
            suffix.find(A + "t").text = " " + unit[2]
        para.insert(list(para).index(start) + 1, suffix)


def fill_table(table, rows):
    if not isinstance(rows, list) or not 1 <= len(rows) <= 4:
        raise ValueError("rows 需要 1 至 4 条工作")
    header, proto, *extra = table.findall(A + "tr")
    for row in [proto] + extra:
        table.remove(row)
    for values in rows:
        if not isinstance(values, list) or len(values) != 3:
            raise ValueError("每行依次填写时间、本人行动和结果")
        row = deepcopy(proto)
        row.set("h", str(int(9525 * min(135, 360 / len(rows)))))
        for j, (cell, v) in enumerate(zip(row.findall(A + "tc"), values)):
            clean(v, "rows", (6, 32, 29)[j])
            if j == 0 and width(v) > 5.2:
                raise ValueError("时间列请缩写为月份或季度")
            cell.find(".//" + A + "t").text = v
        table.append(row)


def set_chart(chart, book, data):
    cats, vals = data["categories"], data["values"]
    if not isinstance(cats, list) or not isinstance(vals, list) or len(vals) != len(cats) or not 2 <= len(vals) <= 12:
        raise ValueError("categories 和 values 要一一对应，支持 2 至 12 期")
    for v in vals:
        if type(v) not in (float, int) or not math.isfinite(v) or not 0 <= v < 1000000:
            raise ValueError("values 应为非负数，较大的数请换算单位")
    for item in cats:
        clean(item, "categories", 3 if len(vals) > 6 else 6)
    if len(set(cats)) != len(cats):
        raise ValueError("同一组数据里分类或日期有重复")
    if len(vals) > 6:
        if any(width(v) > 2.45 for v in cats) or any(len(str(v)) > 4 for v in vals):
            raise ValueError("七期以上请用短期名和最多四位的数值，可换单位或分两页")
    doc = ET.fromstring(chart)
    if len(vals) > 6:
        for tag in ("catAx", "dLbls"):
            node = doc.find(".//" + C + tag)
            if node is not None:
                for el in node.iter(A + "defRPr"):
                    el.set("sz", "1050")
    ser = doc.find(".//" + C + "ser")
    tx_v = ser.find(C + "tx/" + C + "v")
    if tx_v is None:
        tx_v = ser.find(".//" + C + "tx//" + C + "v")
    if tx_v is not None:
        tx_v.text = data["series"]
    sheet_ref = "Sheet1"
    with zipfile.ZipFile(BytesIO(book)) as src_book:
        if "xl/workbook.xml" in src_book.namelist():
            wb_el = ET.fromstring(src_book.read("xl/workbook.xml"))
            sh_el = wb_el.find(".//" + X + "sheet")
            if sh_el is not None and sh_el.get("name"):
                nm = sh_el.get("name")
                sheet_ref = f"'{nm}'" if " " in nm else nm
    for tag, col, values in [("cat", "A", cats), ("val", "B", vals)]:
        ref = ser.find(C + tag)[0]
        ref.find(C + "f").text = f"{sheet_ref}!${col}$2:${col}${len(vals) + 1}"
        cache = ref[1]
        cache.find(C + "ptCount").set("val", str(len(vals)))
        for pt in cache.findall(C + "pt"):
            cache.remove(pt)
        for i, v in enumerate(values):
            pt = ET.SubElement(cache, C + "pt", idx=str(i))
            ET.SubElement(pt, C + "v").text = str(v)
    points = ser.findall(C + "dPt")
    if points:
        pos = list(ser).index(points[0])
        for pt in points:
            ser.remove(pt)
        palette = [pt.find(".//" + A + "srgbClr").get("val") for pt in points]
        regular = max(palette, key=palette.count)
        bright = next((pt for pt, c in zip(points, palette) if c != regular), points[-1])
        plain = points[palette.index(regular)]
        focus = data.get("focus", len(vals))
        if type(focus) is not int or not 1 <= focus <= len(vals):
            raise ValueError("focus 按 1 起算，不能超出图表的期数")
        for i in range(len(vals)):
            pt = deepcopy(bright if i == focus - 1 else plain)
            pt.find(C + "idx").set("val", str(i))
            ser.insert(pos + i, pt)
    stream = BytesIO()
    with zipfile.ZipFile(BytesIO(book)) as source, zipfile.ZipFile(stream, "w", zipfile.ZIP_DEFLATED) as out:
        for name in source.namelist():
            raw = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                sheet = ET.fromstring(raw)
                dim = sheet.find(X + "dimension")
                if dim is not None:
                    dim.set("ref", f"A1:B{len(vals) + 1}")
                rows = sheet.find(X + "sheetData")
                rows.clear()
                for i, (label, value) in enumerate([("期间", data["series"])] + list(zip(cats, vals)), 1):
                    row = ET.SubElement(rows, X + "row", r=str(i))
                    for col, v in [("A", label), ("B", value)]:
                        cell = ET.SubElement(row, X + "c", r=col + str(i))
                        if isinstance(v, str):
                            cell.set("t", "inlineStr")
                            ET.SubElement(ET.SubElement(cell, X + "is"), X + "t").text = v
                        else:
                            ET.SubElement(cell, X + "v").text = str(v)
                raw = xml(sheet)
            out.writestr(name, raw)
    return xml(doc), stream.getvalue()


def _rebuild_visual_slide(doc, layout, page, style):
    """Strip template demo vector shapes and rebuild native theme-locked vector diagram."""
    sp_tree = doc.find(".//" + P + "spTree")
    if sp_tree is None:
        return
    # Optional custom section label override on masthead (first deco text box)
    custom_sec = page.get("section")
    sec_updated = False
    for child in list(sp_tree):
        if child.tag != P + "sp":
            continue
        meta = child.find(".//" + P + "cNvPr")
        nm = meta.get("name", "") if meta is not None else ""
        if nm.startswith(("viz", "donut_", "funnel_", "line_area", "lseg_")):
            sp_tree.remove(child)
        elif custom_sec and not sec_updated and nm == "deco":
            t_el = child.find(".//" + A + "t")
            if t_el is not None and t_el.text and not t_el.text.startswith("·") and "//" not in t_el.text:
                t_el.text = clean(str(custom_sec), "section", 10)
                sec_updated = True
    tok = ve.THEME_TOKENS[style]
    cb = ve.CanvasBuilder(sp_tree, tok, start_id=6000)
    ve.VISUAL_RENDERERS[layout](cb, page)


def resolve_part(base_part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def relname(path):
    parent, stem = path.rsplit("/", 1)
    return parent + "/_rels/" + stem + ".rels"


def export(data, output, directory=None):
    style = data["theme"].upper()
    if not isinstance(data.get("slides"), list):
        raise ValueError("slides 应为页面列表")
    if style not in THEMES or not data.get("slides") or output.suffix.lower() != ".pptx":
        raise ValueError("请填写 A 至 X 之一和 slides，输出文件名用 .pptx 结尾")
    folder = directory or HOME / "templates"
    with zipfile.ZipFile(next(folder.glob(style + "*.pptx"))) as z:
        src = {name: z.read(name) for name in z.namelist()}
    out = {
        k: v for k, v in src.items()
        if not k.startswith(("ppt/slides/", "ppt/notesSlides/", "ppt/charts/", "ppt/embeddings/", "ppt/media/"))
    }
    pres, rel, ct = "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels", "[Content_Types].xml"
    deck, links, types = [ET.fromstring(src[k]) for k in (pres, rel, ct)]
    sz = deck.find(P + "sldSz")
    if sz is not None and "type" in sz.attrib:
        del sz.attrib["type"]
    nm_rid = next((e.get("Id") for e in links if e.get("Type", "").endswith("/notesMaster")), None)
    if nm_rid and deck.find(P + "notesMasterIdLst") is None:
        nml = ET.Element(P + "notesMasterIdLst")
        ET.SubElement(nml, P + "notesMasterId", {R + "id": nm_rid})
        sm = deck.find(P + "sldMasterIdLst")
        deck.insert(list(deck).index(sm) + 1 if sm is not None else 0, nml)
    ids = deck.find(P + "sldIdLst")
    ids.clear()
    prototype = next(e for e in links if e.get("Type").endswith("/slide"))
    for e in list(links):
        if e.get("Type").endswith("/slide"):
            links.remove(e)
    overrides = {e.get("PartName")[1:]: e for e in types if e.get("PartName")}
    for k, e in overrides.items():
        if k not in out:
            types.remove(e)

    def put(old, new, raw):
        if new not in out and old in overrides:
            entry = deepcopy(overrides[old])
            entry.set("PartName", "/" + new)
            types.append(entry)
        out[new] = raw

    for i, page in enumerate(data["slides"], 1):
        try:
            layout = page["layout"]
            idx = LAYOUTS.index(layout) + 1
            slide = f"ppt/slides/slide{idx}.xml"
            dest = f"ppt/slides/slide{i}.xml"
            note = f"ppt/notesSlides/notesSlide{idx}.xml"
            target = f"ppt/notesSlides/notesSlide{i}.xml"
            doc = ET.fromstring(src[slide])
            if layout in VISUAL_LAYOUTS:
                _rebuild_visual_slide(doc, layout, page, style)
            for shape in doc.iter(P + "sp"):
                fill_box(shape, page, i, style)
            if layout == "work":
                fill_table(doc.find(".//" + A + "tbl"), page["rows"])
            notes = ET.fromstring(src[note])
            note_t = notes.find(".//" + A + "t")
            if note_t is not None:
                note_t.text = clean(page.get("source"), "source", 480)
            put(slide, dest, xml(doc))
            put(note, target, xml(notes))
            for start, end in [(slide, dest), (note, target)]:
                refs = ET.fromstring(src[relname(start)])
                for ref in refs:
                    role = ref.get("Type").split("/")[-1]
                    path = resolve_part(start, ref.get("Target"))
                    if role == "image":
                        put(path, path, src[path])
                        ref.set("Target", "../media/" + posixpath.basename(path))
                    elif role == "slide":
                        ref.set("Target", "../slides/" + posixpath.basename(dest))
                    elif role == "notesSlide":
                        ref.set("Target", "../notesSlides/" + posixpath.basename(target))
                    elif role == "chart":
                        c_rels_raw = src[relname(path)]
                        c_rels = ET.fromstring(c_rels_raw)
                        book_rel = next(e for e in c_rels if "package" in e.get("Type", "") or "xlsx" in e.get("Target", ""))
                        book = resolve_part(path, book_rel.get("Target"))
                        chartpath = f"ppt/charts/chart{i}.xml"
                        chart, workbook = set_chart(src[path], src[book], page)
                        put(path, chartpath, chart)
                        put(book, f"ppt/embeddings/data{i}.xlsx", workbook)
                        book_rel.set("Target", f"../embeddings/data{i}.xlsx")
                        out[relname(chartpath)] = xml(c_rels)
                        ref.set("Target", f"../charts/chart{i}.xml")
                out[relname(end)] = xml(refs)
            link = deepcopy(prototype)
            link.attrib.update(Id=f"rPage{i}", Target=f"slides/slide{i}.xml")
            links.append(link)
            ET.SubElement(ids, P + "sldId", {"id": str(255 + i), R + "id": f"rPage{i}"})
        except (KeyError, TypeError, ValueError, AttributeError) as exc:
            raise ValueError(f"第 {i} 页请检查字段和版式，{exc}") from exc
    out[pres], out[rel], out[ct] = xml(deck), xml(links), xml(types)
    if "docProps/app.xml" in out:
        for tag in ["Slides", "Notes"]:
            out["docProps/app.xml"] = re.sub(
                fr"(<ap:{tag}>)\d+".encode(),
                lambda m: m[1] + str(len(data["slides"])).encode(),
                out["docProps/app.xml"],
            )
    with zipfile.ZipFile(output, "x", zipfile.ZIP_DEFLATED) as z:
        for key, raw in out.items():
            z.writestr(key, raw)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--theme", choices=THEMES)
    args = parser.parse_args()
    payload = json.loads(args.input.read_text(encoding="utf-8-sig"))
    if args.theme:
        payload["theme"] = args.theme
    export(payload, args.output)
    print(args.output.resolve())
