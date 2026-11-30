"""A locked scene is shared by the image proof and native Office writer."""
import math
import os
import re
import uuid
from copy import deepcopy
from functools import lru_cache
from pathlib import Path
from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE,MSO_CONNECTOR
from pptx.enum.chart import XL_CHART_TYPE,XL_LABEL_POSITION
from pptx.enum.text import MSO_ANCHOR,MSO_AUTO_SIZE,PP_ALIGN
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from pptx.opc.package import Part, _Relationship
from pptx.opc.packuri import PackURI
from pptx.opc.constants import RELATIONSHIP_TYPE as RT, RELATIONSHIP_TARGET_MODE as RTM
from pptx_ingest import MC

W,H=1280,720
ASPECT_RATIOS={
    "16:9":("16:9 宽屏 (1280×720)",1280,720),
    "4:3":("4:3 标准 (1024×768)",1024,768),
    "16:10":("16:10 宽屏 (1280×800)",1280,800),
}
def canvas(ratio="16:9"):
    _,cw,ch=ASPECT_RATIOS.get(ratio,ASPECT_RATIOS["16:9"])
    return cw,ch
PALETTES=[("F8F7F1","163E37","BF5233","E3EBDE"),("F7F8FB","23364E","426C9C","E2E9F1")]
PALETTE_NAMES=("暖白 / 墨绿 / 朱红","冷白 / 深蓝 / 蓝色")
STYLE_PRESETS={
    "academic":("学术科研汇报","继承学术汇报视觉系统：白底或暖白底，克制专业，青蓝/墨绿为主色，绿色表示模型与适应，橙色表示事件与待验证；版面开阔，图形保持平面，保留充足留白。"),
    "business":("商业与产品路演","干净现代商务视觉，强视觉焦点与清晰层级，对比色突出核心卖点、用户痛点与转化路径，克制留白。"),
    "briefing":("工作总结与管理简报","高对比清晰版面，结论前置，重点数据与行动项一目了然，适合投影与快速决策阅读。"),
    "tutorial":("技术分享与方法教程","分步图解与架构关系清晰，概念对比直观，配色清爽易读，避免无意义装饰。"),
    "custom":("自定义风格","按用户在汇报目标、制作要求或公共提示词中指定的视觉风格执行。"),
}
FONTNAME=os.getenv("STUDIO_FONT_FAMILY","Microsoft YaHei")


@lru_cache(maxsize=128)
def font(sz,bold=False):
    selected = FONTNAME if FONTNAME != "Microsoft YaHei" else ""
    for path in (os.getenv("STUDIO_FONT_"+("BOLD" if bold else "REGULAR"),""),
                 selected,
                 "C:/Windows/Fonts/"+("msyhbd.ttc" if bold else "msyh.ttc"),
                 "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc","DejaVuSans.ttf"):
        if path:
            try: return ImageFont.truetype(path,sz)
            except OSError: pass
    raise ValueError("缺少渲染字体，请指定 STUDIO_FONT_REGULAR")


def wrap(txt,w,size,bold):
    f=font(size,bold); lines=[""]
    for c in txt:
        if c=="\n": lines.append("");continue
        if lines[-1] and f.getlength(lines[-1]+c)>w: lines.append("")
        lines[-1]+=c
    return lines


def scene(s,i,total,variant,image,refs=None,ratio="16:9",*,reconstructing=False):
    cw,ch=canvas(ratio);sx,sy=cw/W,ch/H
    def rx(v):return round(v*sx)
    def ry(v):return round(v*sy)
    bg,ink,accent,pale=PALETTES[variant]
    nodes=[]
    def box(t,x,y,w,h,**kw):
        nodes.append(dict(type=t,x=rx(x),y=ry(y),w=rx(w),h=ry(h),**kw))
    def text(txt,x,y,w,h,size,color=ink,bold=False,kind="text"):
        sw,sh=rx(w),ry(h);sz=max(14,round(size*min(sx,sy)))
        while sz>=14:
            lines=wrap(txt,sw-4,sz,bold); step=int(sz*1.38)
            if len(lines)*step<=sh: break
            sz-=1
        else: raise ValueError(f"第 {i} 页文本超出版面，请精简："+txt[:25])
        box(kind,x,y,w,h,text="\n".join(lines),source_text=txt,size=sz,step=step,color=color,bold=bold)
    text({"cover":"学习路线","chart":"数据","content":"要点","flow":"步骤","divider":"章节"}[s["kind"]],64,42,600,38,19,accent,True)
    box("rule",64,92,1152,2,color=ink)
    structured=s["kind"] in ("flow","chart")
    if structured:
        text(s["title"],64,118,1152,88,43,bold=True)
        if s["kind"]=="chart": box("chart",90,218,1092,245,data=s["chart"],color=accent,ink=ink)
        else: box("flow",66,234,1148,185,steps=s["steps"],color=ink,pale=pale)
        text("\n".join(s["copy"]),64,440,1152,112,21)
        text(s["conclusion"],64,556,1152,80,32,bold=True)
    else:
        wide=s["layout"]=="wide"
        right=(s["layout"]=="right")^(variant==1)
        tx,tw=(64,1152) if wide else ((678,528) if right else (64,538))
        ix,iy,iw,ih=(64,350,1152,278) if wide else ((64 if right else 638),124,568,490)
        text(s["title"],tx,112 if wide else 165,tw,80 if wide else 150,49 if s["kind"]=="cover" else 42,bold=True)
        text(s["conclusion"],tx,195 if wide else 333,tw,75 if wide else 108,27)
        if image:
            text("\n".join(s["copy"]),tx,269 if wide else 455,tw,235 if reconstructing else 78 if wide else 171,21)
            box("image",ix,iy,iw,ih,file=image)
        elif wide:
            text("\n".join(s["copy"]),64,300,1152,300,26)
        else:
            text("\n".join(s["copy"]),tx,455,tw,171,26)
    box("rule",64,645,1152,2,color=ink)
    refs=refs or {}
    ids=list(dict.fromkeys(c["source"] for c in s["claims"]))
    cite="  ·  ".join((k+" "+refs.get(k,"")).strip() for k in ids)
    text(cite if len(cite)<=62 else "来源："+"、".join(ids)+"（详见备注）",64,658,1020,38,17)
    text(str(i),1160,657,52,38,20,accent,True,"number")
    return dict(width=cw,height=ch,bg=bg,nodes=nodes,notes="\n".join(c["source"]+" "+refs.get(c["source"],"")+"："+c["quote"] for c in s["claims"]))


def demo_art(path,i,v):
    bg,line,pending,surface=("#"+c for c in PALETTES[v])
    im=Image.new("RGB",(900,660),bg);d=ImageDraw.Draw(im)
    for j in range(-30,65):
        pts=[(x,int(j*18+90*math.sin(x/168+i*.36)+34*math.sin(x/83+j*.18))) for x in range(-5,910,5)]
        d.line(pts,fill=surface,width=2)
    pts=[(x,int(289+113*math.sin(x/165+i*.36)+36*math.sin(x/73))) for x in range(-10,915,3)]
    d.line(pts,fill=bg,width=68);d.line(pts,fill=line,width=59)
    for x,y in pts[45::83]:
        d.ellipse((x-8,y-8,x+8,y+8),fill=pending,outline=bg,width=3)
    im.save(path)


def placement(n,path,*,pixels=True):
    if n.get("crop_to_fill"):
        x, y, w, h = (n[k] for k in ("x", "y", "w", "h"))
        return (round(x), round(y), max(1, round(w)), max(1, round(h))) if pixels else (x, y, w, h)
    if "aspect_ratio" in n:
        w,h=n["aspect_ratio"],1
    else:
        with Image.open(path) as im: w,h=im.size
    k=min(n["w"]/w,n["h"]/h)
    if not pixels:
        a,b=w*k,h*k
        return n["x"]+(n["w"]-a)/2,n["y"]+(n["h"]-b)/2,a,b
    a,b=max(1,round(w*k)),max(1,round(h*k))
    return round(n["x"]+(n["w"]-a)/2),round(n["y"]+(n["h"]-b)/2),a,b


def geometry(n):
    x,y,w,h=(n[k] for k in ("x","y","w","h"))
    gap=40; count=len(n["steps"]); width=(w-gap*(count-1))/count
    return [(round(x+j*(width+gap)),y+35,round(width),h-70,t) for j,t in enumerate(n["steps"])]


def graph_ports(first,second):
    def point(n,side):
        x,y,w,h=(n[k] for k in ("x","y","w","h"))
        return [(x+w/2,y),(x,y+h/2),(x+w/2,y+h),(x+w,y+h/2)][side]
    first_center=(first["x"]+first["w"]/2,first["y"]+first["h"]/2)
    second_center=(second["x"]+second["w"]/2,second["y"]+second["h"]/2)
    dx=second_center[0]-first_center[0]
    dy=second_center[1]-first_center[1]
    a,b=((3,1) if dx>=0 else (1,3)) if abs(dx)>=abs(dy) else ((2,0) if dy>=0 else (0,2))
    return a,b,point(first,a),point(second,b)


def text_area(n):
    diagram=n["type"]=="diagram_box"
    px=n.get("pad_x",8 if diagram else 0)
    py=n.get("pad_y",2 if diagram else 0)
    height=len(n["text"].split("\n"))*n["step"]
    extra=n["h"]-2*py-height
    valign=n.get("valign","middle" if diagram else "top")
    offset={"top":0,"middle":extra/2,"bottom":extra}[valign]
    return dict(x=n["x"]+px,y=n["y"]+py+offset,w=n["w"]-2*px,h=height)


def run_lines(n):
    lines=[[]]
    for r in n["runs"]:
        parts=r["text"].split("\n")
        for idx,part in enumerate(parts):
            if idx:
                lines.append([])
            if part:
                lines[-1].append(dict(
                    text=part,
                    size=r.get("size",n["size"]),
                    bold=r.get("bold",n["bold"]),
                    color=r.get("color",n["color"]),
                ))
    return lines


def draw_text(d,n):
    area=text_area(n)
    align=n.get("align","center" if n["type"]=="diagram_box" else "left")
    if n.get("runs"):
        for j,line_runs in enumerate(run_lines(n)):
            if not line_runs:
                continue
            fonts=[font(r["size"],r["bold"]) for r in line_runs]
            line_w=sum(f.getlength(r["text"]) for r,f in zip(line_runs,fonts))
            x=area["x"] if align=="left" else (area["x"]+(area["w"]-line_w)/2 if align=="center" else area["x"]+area["w"]-line_w)
            top=min(f.getbbox(r["text"],anchor="ls")[1] for r,f in zip(line_runs,fonts))
            baseline=area["y"]+j*n["step"]-top
            for r,f in zip(line_runs,fonts):
                d.text((x,baseline),r["text"],font=f,fill="#"+r["color"],anchor="ls")
                x+=f.getlength(r["text"])
        return
    offset,anchor={"left":(0,"lt"),"center":(.5,"mt"),"right":(1,"rt")}[align]
    x=area["x"]+offset*area["w"]
    for j,line in enumerate(n["text"].split("\n")):
        d.text((x,area["y"]+j*n["step"]),line,font=font(n["size"],n["bold"]),fill="#"+n["color"],anchor=anchor)


def graph_edges(sc):
    links=sc.get("diagram_links",[])
    styles=sc.get("diagram_edge_styles") or [{"color":"32659B","width":3}]*len(links)
    for (a,b),style in zip(links,styles,strict=True):
        yield a,b,style


def marker_bounds(point):
    x,y=point
    return x-4,y-4,x+4,y+4


def table_metrics(n):
    cells = n["cells"]
    rows, columns = len(cells), len(cells[0])
    editorial = n.get("editorial", False)
    weights = [max(3, min(52 if editorial else 35, max(font(15).getlength(line) / 10
                                  for row in cells for line in row[j].split("\n"))))
               for j in range(columns)]
    widths = [n["w"] * weight / sum(weights) for weight in weights]
    spans = {(r, c): (rh, cw) for r, c, rh, cw in n.get("merges", [])}
    hidden = {(i, j) for (r, c), (rh, cw) in spans.items()
              for i in range(r, r + rh) for j in range(c, c + cw)} - spans.keys()
    padding = n.get("cell_padding", 5 if editorial else 10)
    maximum = n.get("size", 18 if editorial else 21)
    for size in range(maximum, 0, -1):
        sizes = [size] * rows
        if editorial:
            sizes[0] = size + 3
        pad = min(padding, size * .2 if editorial else padding, n["h"] / rows / 10, min(widths) / 8)
        steps = [v * (1.16 if editorial else 1.35) for v in sizes]
        heights = [step + 2 * pad for step in steps]
        labels = {}
        for i, row in enumerate(cells):
            for j, label in enumerate(row):
                if (i, j) in hidden:
                    continue
                rh, cw = spans.get((i, j), (1, 1))
                width = sum(widths[j:j + cw])
                lines = []
                for k, logical_line in enumerate(label.replace("\v", "\n").split("\n")):
                    ink, bold = table_line_style(n, i, j, k)
                    lines.extend((line, ink, bold) for line in
                                 wrap(logical_line, max(1, (width - 2 * pad - 3) * .94), sizes[i], bold))
                labels[i, j] = lines
                needed = len(lines) * steps[i] + 2 * pad
                extra = max(0, needed - sum(heights[i:i + rh])) / rh
                for r in range(i, i + rh):
                    heights[r] += extra
        if sum(heights) <= n["h"]:
            break
    else:
        raise ValueError("表格密度超过版面容量，请调整源稿版面")
    bonus = (n["h"] - sum(heights)) / rows
    if not n.get("editorial") and not n.get("source_shape"):
        bonus = min(steps[-1] * .7, bonus)
    return sizes, steps, pad, widths, [h + bonus for h in heights], labels, spans


def table_cell_style(node, row, column):
    if "palette" in node:
        colors = node["palette"]
        return (colors["header_fill"] if row == 0 else
                (colors.get("stripe_fill", colors["body_fill"]) if row % 2 == 0 else colors["body_fill"]),
                colors["header_color"] if row == 0 else colors["body_color"], row == 0)
    if node.get("editorial"):
        modern = node.get("modern", False)
        if row == 0:
            return ("EEF4FF", "0F172A", True) if modern else ("14362D", "FFFFFF", True)
        cells = node["cells"]
        value = cells[row][column].strip()
        result = any(word in cells[0][column].casefold()
                     for word in ("结果", "实测", "实际", "result", "actual"))
        highlight = bool(re.match(r"^(?:[≤≥<>]\s*[-+−]?\d|[-+−]?\d+[.,]\d+\s*$)", value))
        highlight |= result and bool(re.fullmatch(r"[-+−]?\d+(?:\.\d+)?(?:\s*[%％℃°A-Za-z组次]+)?", value))
        if modern:
            return ("FFFFFF" if row % 2 else "F8FAFC"), ("1D5BFF" if highlight else "334155"), highlight
        return ("FFFFFF" if row % 2 else "F3F7F4"), ("C84B31" if highlight else "14362D"), highlight
    if row == 0:
        return "183C39", "FFFFFF", True
    return ("FFFFFF" if row % 2 else "EEF3F0"), "193734", False


def table_line_style(node, row, column, line):
    _, ink, bold = table_cell_style(node, row, column)
    if row and node.get("editorial"):
        value = re.split(r"[\n\v]", node["cells"][row][column], maxsplit=1)[0].lstrip()
        if re.match(r"^(?:完成\s*[:：]|[✓✔]|达标\s*[:：]|超额完成|已达标|关键达标项)", value):
            return ("1D5BFF", True) if line == 0 else (ink, False)
    return ink, bold


def center_table_index(node, column):
    return node.get("editorial") and column == 0 and node["cells"][0][0].strip() in ("序号", "编号", "No.")


def table_border(node, side, row, end_row):
    if "palette" in node:
        color = node["palette"]["rule_color"]
        if side == "lnT" and row == 0:
            return color, 2
        if side == "lnB" and end_row == len(node["cells"]):
            return color, 2
        if side == "lnB" and row == 0:
            return "E2E8F0", 1
        return None, 0
    if not node.get("editorial"):
        return "B7CAC2", 2 / 3
    if node.get("modern"):
        if side == "lnT" and row == 0:
            return "0F172A", 2
        if side == "lnB":
            if end_row == len(node["cells"]):
                return "0F172A", 2
            if row == 0:
                return "E2E8F0", 1
        return None, 0
    return ("DCE3DC", 2 / 3) if side == "lnB" else (None, 0)


def draw_table(draw, node):
    sizes, steps, pad, widths, heights, labels, spans = table_metrics(node)
    for (i, j), lines in labels.items():
        rows, columns = spans.get((i, j), (1, 1))
        x = node["x"] + sum(widths[:j])
        y = node["y"] + sum(heights[:i])
        width, height = sum(widths[j:j + columns]), sum(heights[i:i + rows])
        fill, _, _ = table_cell_style(node, i, j)
        step = steps[i]
        editorial = node.get("editorial")
        draw.rectangle((x, y, x + width, y + height), fill="#" + fill,
                       outline=None if editorial else "#B7CAC2")
        if editorial:
            for side, edge in (("lnT", y), ("lnB", y + height - 1)):
                color, weight = table_border(node, side, i, i + rows)
                if color:
                    draw.line((x, edge, x + width, edge), fill="#" + color, width=max(1, round(weight)))
        top = y + (height - len(lines) * step) / 2
        centered = center_table_index(node, j)
        for k, (line, ink, bold) in enumerate(lines):
            draw.text((x + (width / 2 if centered else pad), top + k * step),
                      line, font=font(sizes[i], bold), fill="#" + ink, anchor="mt" if centered else "lt")


def chart_reference(chart, width, height, path):
    """Render a planning reference from chart caches. Missing values stay missing."""
    colors = ("#1D5BBA", "#B34B26", "#168066", "#7651A5", "#9D6811", "#2D748C")
    im = Image.new("RGB", (width, height), "white")
    d = ImageDraw.Draw(im)
    title_font, label_font = font(max(16, height // 21), True), font(max(12, height // 34))
    ink, grid = "#0F172A", "#DCE4EE"
    title = chart["title"] or "原生图表"
    title_lines = wrap(title, width - 40, title_font.size, True)
    for i, line in enumerate(title_lines):
        d.text((20, 15 + i * (title_font.size + 4)), line, font=title_font, fill=ink, anchor="lt")

    def values(series, field):
        return {int(p["index"]): p["value"] for p in series.get(field, {}).get("points", [])
                if p["index"] is not None}

    def numbers(series, field):
        result = {}
        for i, value in values(series, field).items():
            try:
                number = float(value)
            except ValueError:
                continue
            if math.isfinite(number):
                result[i] = number
        return result

    series, categories = [], {}
    for plot in chart["plots"]:
        for entry in plot["series"]:
            categories.update({i: v for i, v in values(entry, "cat").items() if i not in categories})
            x_values = numbers(entry, "xVal")
            y_values = numbers(entry, "yVal" if x_values else "val")
            name = next(iter(entry.get("tx", {}).get("values", [])), "")
            series.append((name, plot["type"], y_values, x_values))
    available = [v for _, _, points, _ in series for v in points.values()]
    if not available:
        d.text((width / 2, height / 2), "无可用图表缓存 · 原生数据见 PPTX",
               font=label_font, fill=ink, anchor="mm")
        im.save(path)
        return

    families = {"lineChart", "line3DChart", "barChart", "bar3DChart", "scatterChart"}
    if any(p["type"] not in families or p.get("grouping") in ("stacked", "percentStacked")
           for p in chart["plots"]):
        start = 28 + len(title_lines) * (title_font.size + 4)
        d.text((20, start), "图表数据参考 · 原图样式见 PPTX", font=label_font, fill=ink, anchor="lt")
        rows = [["分类", *[name or f"系列 {i + 1}" for i, (name, _, _, _) in enumerate(series)]]]
        cache = [values(entry, "yVal" if entry.get("xVal") else "val")
                 for plot in chart["plots"] for entry in plot["series"]]
        for i in sorted(set(categories) | {k for points in cache for k in points}):
            rows.append([categories.get(i, str(i + 1)), *[points.get(i, "") for points in cache]])
        area = start + label_font.size + 16
        draw_table(d, dict(x=20, y=area, w=width - 40, h=max(height - area - 16, len(rows) * 20),
                           size=label_font.size, cells=rows))
        im.save(path)
        return

    top = 27 + len(title_lines) * (title_font.size + 4)
    x, y = 20, top
    for i, (name, _, _, _) in enumerate(series):
        name = name or f"系列 {i + 1}"
        for label in wrap(name, width - 65, label_font.size, False):
            span = label_font.getlength(label) + 42
            if x + span > width - 20:
                x, y = 20, y + label_font.size + 9
            if y > height * .39:
                break
            color = colors[i % len(colors)]
            d.rectangle((x, y + 3, x + 13, y + 12), fill=color)
            d.text((x + 19, y), label, font=label_font, fill=ink, anchor="lt")
            x += span
    top = min(height * .48, y + label_font.size + 28)
    bottom = height - label_font.size * 3
    bars = [i for i, (_, style, _, _) in enumerate(series) if style in ("barChart", "bar3DChart")]
    low, high = min(available), max(available)
    if bars:
        low, high = min(0, low), max(0, high)
    if low == high:
        low, high = low - 1, high + 1
    ticks = [low + (high - low) * i / 5 for i in range(6)]
    left = max(44, max(label_font.getlength(f"{v:.6g}") for v in ticks) + 23)
    right = width - 24
    point_indices = set(categories) | {i for _, _, points, _ in series for i in points}
    count = max(point_indices) + 1
    stride = (right - left) / count
    x_values = [v for _, _, _, xs in series for v in xs.values()]
    x_min, x_max = (min(x_values), max(x_values)) if x_values else (0, 0)

    def y_of(value):
        return bottom - (value - low) / (high - low) * (bottom - top)

    def x_of(index):
        return left + (index + .5) * stride

    for value in ticks:
        py = y_of(value)
        d.line((left, py, right, py), fill=grid, width=2)
        d.text((left - 8, py), f"{value:.6g}", font=label_font, fill=ink, anchor="rm")
    d.line((left, top, left, bottom, right, bottom), fill=ink, width=2)
    if not x_values:
        every = max(1, math.ceil(count / max(1, int((right - left) / (label_font.size * 5)))))
        for i in sorted(point_indices)[::every]:
            for line_index, line in enumerate(wrap(categories.get(i, str(i + 1)),
                                                   max(1, every * stride - 5), label_font.size, False)[:2]):
                d.text((x_of(i), bottom + 8 + line_index * (label_font.size + 4)), line,
                       font=label_font, fill=ink, anchor="mt")
    else:
        for i in range(5):
            value = x_min + (x_max - x_min) * i / 4
            px = left + (right - left) * (i / 4 if x_min != x_max else .5)
            d.text((px, bottom + 8), f"{value:.6g}", font=label_font, fill=ink, anchor="mt")
            if x_min == x_max:
                break
    for i, (_, style, points, xs) in enumerate(series):
        color = colors[i % len(colors)]
        previous = None
        for idx, value in sorted(points.items()):
            px, py = x_of(idx), y_of(value)
            if i in bars:
                unit = stride * .78 / len(bars)
                bx = px - stride * .39 + unit * bars.index(i)
                base = y_of(0)
                d.rectangle((bx, min(py, base), bx + max(0, unit - 2), max(py, base)), fill=color)
                continue
            if xs:
                if idx not in xs:
                    continue
                px = left + (right - left) * ((xs[idx] - x_min) / (x_max - x_min) if x_min != x_max else .5)
            if previous and idx == previous[0] + 1 and style not in ("scatterChart", "bubbleChart"):
                d.line((previous[1], (px, py)), fill=color, width=4)
            d.ellipse((px - 4, py - 4, px + 4, py + 4), fill=color)
            previous = idx, (px, py)
    im.save(path)


def set_font(font_obj, size, bold, color):
    font_obj.name = FONTNAME
    font_obj.size = Pt(size * .75)
    font_obj.bold = bold
    font_obj.color.rgb = RGBColor.from_string(color)
    props = font_obj._element
    for script in ("ea", "cs"):
        element = props.find(qn("a:" + script))
        if element is None:
            element = OxmlElement("a:" + script)
            props.insert_element_before(element, "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:extLst")
        element.set("typeface", FONTNAME)


def write_paragraphs(frame, paragraphs, size, step, ink, indent=16, align=PP_ALIGN.LEFT, *, styled_runs=False):
    frame.clear()
    for i, item in enumerate(paragraphs):
        paragraph = frame.add_paragraph() if i else frame.paragraphs[0]
        paragraph.level = item.get("level", 0)
        paragraph.alignment = align
        paragraph.space_before = paragraph.space_after = Pt(0)
        paragraph.line_spacing = Pt(step * .75)
        paragraph._p.get_or_add_pPr().set("marL", str(int(Inches(indent * paragraph.level / 96))))
        runs = item.get("runs") or []
        if "".join(run["text"] for run in runs) != item["text"]:
            runs = [dict(text=item["text"], bold=item.get("bold", False))]
        set_font(paragraph.font, size, item.get("bold", False), ink)
        for source in runs:
            for j, line in enumerate(source["text"].split("\v")):
                if j:
                    paragraph.add_line_break()
                run = paragraph.add_run()
                run.text = line
                bold = item.get("bold", False)
                weight = source.get("bold", bold) if styled_runs else source.get("bold") or bold
                set_font(run.font, source.get("size", size), weight, source.get("color", ink))


def write_table(slide, xy, node, u, native):
    sizes, steps, pad, widths, heights, _, spans = table_metrics(node)
    cells = node["cells"]
    source = node.get("source_shape")
    table = (native.shape(slide, source, xy, restyle_fonts=False).table if source is not None
             else slide.shapes.add_table(len(cells), len(widths), *xy).table)
    table.first_row = table.horz_banding = False
    for col, width in zip(table.columns, widths):
        col.width = u(width)
    for row, height in zip(table.rows, heights):
        row.height = u(height)
    if source is None:
        for (i, j), (rows, columns) in spans.items():
            table.cell(i, j).merge(table.cell(i + rows - 1, j + columns - 1))
    for i, row in enumerate(cells):
        for j, text in enumerate(row):
            fill, _, _ = table_cell_style(node, i, j)
            cell = table.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(fill)
            cell.margin_left = cell.margin_right = u(pad)
            cell.margin_top = cell.margin_bottom = u(pad)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.word_wrap = True
            cell.text_frame.auto_size = MSO_AUTO_SIZE.NONE
            if source is None:
                cell.text = text
            logical_line = 0
            for paragraph in cell.text_frame.paragraphs:
                paragraph.space_before = paragraph.space_after = Pt(0)
                paragraph.line_spacing = Pt(steps[i] * .75)
                if node.get("editorial"):
                    paragraph.alignment = PP_ALIGN.CENTER if center_table_index(node, j) else PP_ALIGN.LEFT
                    props = paragraph._p.get_or_add_pPr()
                    bullet = props.find(qn("a:buChar"))
                    if bullet is not None:
                        props.set("marL", str(u(sizes[i] * 1.25)))
                        props.set("indent", str(-u(sizes[i] * 1.05)))
                ink, bold = table_line_style(node, i, j, logical_line)
                set_font(paragraph.font, sizes[i], bold, ink)
                runs = {run._r: run for run in paragraph.runs}
                for child in paragraph._p:
                    if child.tag == qn("a:br"):
                        logical_line += 1
                        ink, bold = table_line_style(node, i, j, logical_line)
                    if child in runs:
                        set_font(runs[child].font, sizes[i], bold, ink)
                logical_line += 1
            props = cell._tc.get_or_add_tcPr()
            for side in ("lnL", "lnR", "lnT", "lnB"):
                old = props.find(qn("a:" + side))
                if old is not None:
                    props.remove(old)
                line = OxmlElement("a:" + side)
                ink, weight = table_border(node, side, i, i + spans.get((i, j), (1, 1))[0])
                line.set("w", str(int(u(weight))))
                if ink is None:
                    line.append(OxmlElement("a:noFill"))
                else:
                    solid = OxmlElement("a:solidFill")
                    color = OxmlElement("a:srgbClr")
                    color.set("val", ink)
                    solid.append(color)
                    line.append(solid)
                props.insert_element_before(line, "a:cell3D", "a:solidFill", "a:extLst")


class NativeParts:
    """Copy native evidence with its OPC relationships, including embedded chart workbooks."""

    def __init__(self, presentation):
        self.package = presentation.part.package
        self.parts = {}

    def copy(self, part):
        if part in self.parts:
            return self.parts[part]
        name = part.partname
        number = len(self.parts) + 1
        dest = Part(PackURI(f"{name.baseURI}/redesign-{number}-{name.filename}"),
                    part.content_type, self.package, part.blob)
        self.parts[part] = dest
        for rid, relation in part.rels.items():
            if relation.reltype == RT.SLIDE and relation.target_part not in self.parts:
                continue
            external = relation.is_external
            target = relation.target_ref if external else self.copy(relation.target_part)
            dest.rels._rels[rid] = _Relationship(dest.partname.baseURI, rid, relation.reltype,
                                                RTM.EXTERNAL if external else RTM.INTERNAL, target)
        return dest

    def shape(self, slide, original, xy, *, picture=False, restyle_fonts=True, strip_text=False,
              equation=False):
        source = original._element
        choice = source.getparent()
        wrapped = equation and choice.tag == MC + "Choice"
        container = deepcopy(choice.getparent() if wrapped else source)
        element = container[list(choice.getparent()).index(choice)][list(choice).index(source)] if wrapped else container
        if equation:
            for child in element.xpath("./p:txBody/a:p/a:r | ./p:txBody/a:p/a:br | ./p:txBody/a:p/a:fld"):
                child.getparent().remove(child)
        for placeholder in element.xpath("./*/p:nvPr/p:ph"):
            placeholder.getparent().remove(placeholder)
        rid_namespace = qn("r:id").split("}")[0] + "}"
        for item in container.iter():
            for attr, rid in list(item.attrib.items()):
                if not attr.startswith(rid_namespace) or rid not in original.part.rels:
                    continue
                rel = original.part.rels[rid]
                if rel.reltype == RT.SLIDE and rel.target_part not in self.parts:
                    item.getparent().remove(item)
                    break
                target = rel.target_ref if rel.is_external else self.copy(rel.target_part)
                item.set(attr, slide.part.relate_to(target, rel.reltype, rel.is_external))
        next_id = slide.shapes._next_shape_id
        ids = {}
        for i, props in enumerate(container.iter(qn("p:cNvPr")), next_id):
            ids[props.get("id")] = str(i)
            props.set("id", str(i))
        for connector in element.xpath(".//a:stCxn | .//a:endCxn"):
            if connector.get("id") in ids:
                connector.set("id", ids[connector.get("id")])
            else:
                connector.getparent().remove(connector)
        if picture:
            for crop in element.xpath("./p:blipFill/a:srcRect | ./p:spPr/a:blipFill/a:srcRect"):
                crop.getparent().remove(crop)
            for transform in element.xpath("./p:spPr/a:xfrm"):
                for attr in ("rot", "flipH", "flipV"):
                    transform.attrib.pop(attr, None)
        if strip_text:
            for text in element.xpath("./p:txBody"):
                element.remove(text)
        if restyle_fonts:
            for family in element.xpath(".//a:rPr/a:latin | .//a:rPr/a:ea | .//a:rPr/a:cs | .//a:defRPr/a:latin | .//a:defRPr/a:ea"):
                family.set("typeface", FONTNAME)
        slide.shapes._spTree.insert_element_before(container, "p:extLst")
        shape = slide.shapes._shape_factory(element)
        shape.left, shape.top, shape.width, shape.height = xy
        if wrapped:
            for fallback in container.findall(MC + "Fallback"):
                for candidate in fallback:
                    if candidate.tag in (qn("p:sp"), qn("p:pic"), qn("p:graphicFrame")):
                        proxy = slide.shapes._shape_factory(candidate)
                        proxy.left, proxy.top, proxy.width, proxy.height = xy
        return shape


def panel_accent(n):
    bar = n.get("accent_bar")
    if bar is None:
        return None
    x, y, w, h = (n[k] for k in ("x", "y", "w", "h"))
    weight = bar["width"]
    inset = max(weight * 1.5, n.get("corner_radius", 12) * .65)
    if bar["side"] == "left":
        return x + weight, y + inset, weight, max(1, h - 2 * inset)
    return x + inset, y + weight, max(1, w - 2 * inset), weight


def draw_panel(image, draw, n):
    x, y, w, h = (n[k] for k in ("x", "y", "w", "h"))
    radius = n.get("corner_radius", min(12, w / 2, h / 2))
    if n.get("shadow"):
        mask = Image.new("L", image.size)
        ImageDraw.Draw(mask).rounded_rectangle((x, y + 5, x + w, y + h + 5), radius=radius, fill=46)
        image.paste("#647CAA", (0, 0, *image.size), mask.filter(ImageFilter.GaussianBlur(8)))
    draw.rounded_rectangle((x, y, x + w, y + h), radius=radius,
                           fill="#" + n["fill"] if n.get("fill") else None,
                           outline="#" + n["stroke"] if n.get("stroke") else None,
                           width=round(n.get("stroke_width", 1)))
    if bar := panel_accent(n):
        a, b, c, d = bar
        draw.rounded_rectangle((a, b, a + c, b + d), radius=min(c, d) / 2,
                               fill="#" + n["accent_bar"]["color"])


def write_panel_effects(slide, shape, node, u):
    if node.get("shadow"):
        props = shape._element.spPr
        effects = OxmlElement("a:effectLst")
        shadow = OxmlElement("a:outerShdw")
        for key, value in dict(blurRad=str(u(12)), dist=str(u(5)), dir="5400000",
                               algn="ctr", rotWithShape="0").items():
            shadow.set(key, value)
        ink = OxmlElement("a:srgbClr")
        ink.set("val", "647CAA")
        alpha = OxmlElement("a:alpha")
        alpha.set("val", "18000")
        ink.append(alpha)
        shadow.append(ink)
        effects.append(shadow)
        props.insert_element_before(effects, "a:scene3d", "a:sp3d", "a:extLst")
    if bar := panel_accent(node):
        accent = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, *(u(v) for v in bar))
        flat_shape(accent)
        accent.name = shape.name + " / accent"
        accent.adjustments[0] = .5
        accent.fill.solid()
        accent.fill.fore_color.rgb = RGBColor.from_string(node["accent_bar"]["color"])
        accent.line.fill.background()


def scene_nodes(scene):
    return [*(dict(panel, type="panel") for panel in scene.get("panels", [])), *scene["nodes"]]


def proof(sc,root,out):
    cw,ch=sc.get("width",W),sc.get("height",H)
    im=Image.new("RGB",(cw,ch),"#"+sc["bg"]); d=ImageDraw.Draw(im)
    for n in sc.get("panels", []):
        draw_panel(im, d, n)
    boxes=[n for n in sc["nodes"] if n["type"]=="diagram_box"]
    for a,b,style in graph_edges(sc):
        _,_,start,end=graph_ports(boxes[a],boxes[b])
        ink="#"+style["color"]
        d.line((start,end),fill=ink,width=style["width"])
        angle=math.atan2(end[1]-start[1],end[0]-start[0])
        arrow=max(7,style["width"]*3.5)
        d.polygon([end,*[(end[0]-arrow*math.cos(angle+v),end[1]-arrow*math.sin(angle+v)) for v in (-.5,.5)]],fill=ink)
    for n in sc["nodes"]:
        x,y,w,h=(n[k] for k in ("x","y","w","h")); t=n["type"]; color="#"+n.get("color","000000")
        if t in ("text","number","diagram_number"):
            if n.get("fill") or n.get("stroke"):
                stroke=n.get("stroke")
                d.rounded_rectangle((x,y,x+w,y+h),radius=n.get("corner_radius",min(12,h//5)),
                                    fill="#"+n["fill"] if n.get("fill") else None,
                                    outline="#"+stroke if stroke else None,width=n.get("stroke_width",1))
            draw_text(d,n)
        elif t=="diagram_box":
            stroke=n.get("stroke")
            d.rounded_rectangle((x,y,x+w,y+h),radius=n.get("corner_radius",min(12,h//5)),fill="#"+n["fill"],
                                outline="#"+stroke if stroke else None,width=n.get("stroke_width",1))
            draw_text(d,n)
        elif t=="rule": d.rectangle((x,y,x+w,y+h),fill=color)
        elif t == "panel":
            draw_panel(im, d, n)
        elif t == "ellipse":
            opts = dict(fill="#" + n["fill"] if n.get("fill") else None,
                        outline="#" + n["stroke"] if n.get("stroke") else None,
                        width=n.get("stroke_width", 1))
            d.ellipse((x,y,x+w,y+h), **opts)
        elif t=="image":
            a,b,c,e=placement(n,root/n["file"])
            try:
                with Image.open(root/n["file"]) as pic:
                    pic = pic.convert("RGBA")
                    pic = (ImageOps.fit(pic, (c, e), Image.Resampling.LANCZOS) if n.get("crop_to_fill")
                           else pic.resize((c, e), Image.Resampling.LANCZOS))
                    im.paste(pic, (a, b), pic)
            except OSError:
                if "source_shape" not in n:
                    raise
                d.rectangle((a,b,a+c,b+e),outline="#B7CAC2")
                d.text((a+4,b+4),"原始图片 · 见 PPTX",font=font(14),fill="#193734")
        elif t=="table":
            draw_table(d,n)
        elif t in ("native_chart", "equation") and n.get("preview"):
            with Image.open(root / n["preview"]) as image:
                im.paste(image.convert("RGB").resize((max(1, round(w)), max(1, round(h))),
                                                       Image.Resampling.LANCZOS), (round(x), round(y)))
        elif t in ("native_chart","native_object","equation"):
            d.rectangle((x,y,x+w,y+h),fill="#FFFFFF",outline="#B7CAC2")
            label="原生图表" if t=="native_chart" else "原生对象"
            d.text((x+w/2,y+h/2),label+" · 见 PPTX",font=font(18),fill="#193734",anchor="mm")
        elif t=="flow":
            boxes=geometry(n)
            for j,(a,b,c,e,txt) in enumerate(boxes):
                if j: d.line((a-40,b+e/2,a,b+e/2),fill=color,width=3)
                d.rectangle((a,b,a+c,b+e),fill="#"+n["pale"],outline=color,width=2)
                d.text((a+c/2,b+e/2),txt,font=font(min(23,int((c-8)/max(1,len(txt)))),True),fill=color,anchor="mm")
        elif t=="chart":
            data=n["data"]; vals=data["values"];peak=max(vals) or 1;cell=w/len(vals);ink="#"+n.get("ink","243632")
            for j,(cat,val) in enumerate(zip(data["categories"],vals)):
                cx=x+(j+.5)*cell; base=y+h-39; height=(h-87)*val/peak
                d.rectangle((cx-cell*.24,base-height,cx+cell*.24,base),fill=color)
                label=f"{val:g} {data['unit']}".strip()
                d.text((cx,base-height-8),label,font=font(19),fill=ink,anchor="mb")
                d.text((cx,base+8),cat,font=font(19),fill=ink,anchor="mt")
    for callout in sc.get("callouts",[]):
        points=[tuple(p) for p in callout["points"]];ink="#"+callout["color"]
        d.line(points,fill=ink,width=callout["width"])
        d.ellipse(marker_bounds(points[-1]),fill="#FFFFFF",outline=ink,width=callout["width"])
    im.save(out)


def crop_region(src,box,dest,cw=W,ch=H):
    with Image.open(src) as im:
        im=im.convert("RGB").resize((cw,ch),Image.Resampling.LANCZOS)
        x,y,w,h=int(box["x"]),int(box["y"]),int(box["w"]),int(box["h"])
        x=max(0,min(cw-2,x));y=max(0,min(ch-2,y))
        w=max(2,min(cw-x,w));h=max(2,min(ch-y,h))
        im.crop((x,y,x+w,y+h)).save(dest,"PNG")


def write_text(frame,n,u):
    diagram=n["type"]=="diagram_box"
    frame.clear()
    frame.vertical_anchor={"top":MSO_ANCHOR.TOP,"middle":MSO_ANCHOR.MIDDLE,"bottom":MSO_ANCHOR.BOTTOM}[
        n.get("valign","middle" if diagram else "top")]
    frame.margin_left=frame.margin_right=u(n.get("pad_x",8 if diagram else 0))
    frame.margin_top=frame.margin_bottom=u(n.get("pad_y",2 if diagram else 0))
    frame.word_wrap=not n.get("keep_line_breaks",False)
    if n.get("keep_line_breaks"):
        frame.auto_size=MSO_AUTO_SIZE.NONE
    align={"left":PP_ALIGN.LEFT,"center":PP_ALIGN.CENTER,"right":PP_ALIGN.RIGHT}[
        n.get("align","center" if diagram else "left")]
    if "replica_paragraphs" in n:
        frame.auto_size=MSO_AUTO_SIZE.NONE
        write_paragraphs(frame,n["replica_paragraphs"],n["size"],n["step"],n["color"],0,align,styled_runs=True)
        return
    if n.get("runs"):
        for j,line_runs in enumerate(run_lines(n)):
            p=frame.add_paragraph() if j else frame.paragraphs[0]
            p.alignment=align
            p.space_before=p.space_after=Pt(0)
            p.line_spacing=Pt(n["step"]*.75)
            for item in line_runs:
                r=p.add_run();r.text=item["text"]
                set_font(r.font,item["size"],item["bold"],item["color"])
        return
    for j,line in enumerate(n["text"].split("\n")):
        p=frame.add_paragraph() if j else frame.paragraphs[0]
        p.alignment=align
        p.space_before=p.space_after=Pt(0)
        p.line_spacing=Pt(n["step"]*.75)
        r=p.add_run();r.text=line
        set_font(r.font,n["size"],n["bold"],n["color"])
        if n["type"]=="number":
            el=OxmlElement("a:fld");el.set("id","{"+str(uuid.uuid4())+"}");el.set("type","slidenum")
            for child in list(r._r):el.append(child)
            r._r.getparent().replace(r._r,el)


def flat_shape(shape):
    for effect in shape._element.xpath("./p:style/a:effectRef"):
        effect.set("idx","0")


def decks(scenes,root,dest,*,editable_name=None):
    def u(px):return Inches(px/96)
    def rgb(c):return RGBColor.from_string(c)
    cw,ch=(scenes[0].get("width",W),scenes[0].get("height",H)) if scenes else (W,H)
    modes=[(False,editable_name)] if editable_name else [(True,"image.pptx"),(False,"editable.pptx")]
    for raster,name in modes:
        prs=Presentation();prs.slide_width=u(cw);prs.slide_height=u(ch)
        native=NativeParts(prs)
        slides=[prs.slides.add_slide(prs.slide_layouts[6]) for _ in scenes]
        native.parts.update({sc["source_part"]: sl.part for sc,sl in zip(scenes,slides) if "source_part" in sc})
        for i,(sc,sl) in enumerate(zip(scenes,slides),1):
            sl.notes_slide.notes_text_frame.text=sc.get("notes","")
            if raster:
                sl.shapes.add_picture(str(root/f"pages/{i:02}.png"),0,0,u(cw),u(ch)); continue
            sl.background.fill.solid();sl.background.fill.fore_color.rgb=rgb(sc["bg"])
            diagram_shapes=[]
            for n in scene_nodes(sc):
                xy=[u(n[k]) for k in ("x","y","w","h")];t=n["type"]
                if t=="image":
                    image_xy=[u(v) for v in placement(n,root/n["file"],pixels="source_shape" not in n and not n.get("crop_to_fill"))]
                    if "source_shape" in n:
                        sh=native.shape(sl,n["source_shape"],image_xy,picture=True,
                                        strip_text=n.get("replica_image",False))
                    else:
                        sh=sl.shapes.add_picture(str(root/n["file"]),*image_xy)
                        if n.get("crop_to_fill"):
                            width, height = sh.image.size
                            ratio = (width / height) / (n["w"] / n["h"])
                            if ratio > 1:
                                sh.crop_left = sh.crop_right = (1 - 1 / ratio) / 2
                            else:
                                sh.crop_top = sh.crop_bottom = (1 - ratio) / 2
                    sh.name=n.get("name") or "原始图片";continue
                if t=="table":
                    write_table(sl,xy,n,u,native)
                    continue
                if t in ("native_chart","native_object","equation"):
                    native.shape(sl,n["source_shape"],xy, restyle_fonts=t != "equation", equation=t == "equation")
                    continue
                if t=="diagram_box":
                    radius=n.get("corner_radius")
                    shape=MSO_SHAPE.RECTANGLE if radius==0 else MSO_SHAPE.ROUNDED_RECTANGLE
                    sh=sl.shapes.add_shape(shape,*xy)
                    flat_shape(sh)
                    sh.name="关系节点："+n["text"].replace("\n","")
                    if radius!=0:
                        sh.adjustments[0]=.24 if radius is None else radius/min(n["w"],n["h"])
                    sh.fill.solid();sh.fill.fore_color.rgb=rgb(n["fill"])
                    if n.get("stroke"):
                        sh.line.color.rgb=rgb(n["stroke"])
                        sh.line.width=Pt(n["stroke_width"]*.75)
                    else:
                        sh.line.fill.background()
                    write_text(sh.text_frame,n,u)
                    diagram_shapes.append((n,sh))
                    continue
                if t=="chart":
                    cd=CategoryChartData();cd.categories=n["data"]["categories"];cd.add_series(n["data"]["unit"] or "数值",n["data"]["values"])
                    obj=sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,*xy,cd);obj.name=n.get("name") or "数据图";ch=obj.chart
                    ch.has_legend=False;ch.has_title=False
                    deleted=OxmlElement("c:autoTitleDeleted");deleted.set("val","1");ch._chartSpace.chart.insert(0,deleted)
                    ch.value_axis.minimum_scale=0;ch.value_axis.visible=False
                    ch.value_axis.has_major_gridlines=False
                    plot=ch.plots[0];plot.has_data_labels=True;plot.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END
                    unit=n["data"]["unit"].replace('"','')
                    plot.data_labels.number_format=f'0.##" {unit}"' if unit else '0.##'
                    fill=ch.series[0].format.fill;fill.solid();fill.fore_color.rgb=rgb(n["color"]);continue
                if t=="flow":
                    prev=None
                    for a,b,c,e,txt in geometry(n):
                        sh=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,u(a),u(b),u(c),u(e))
                        sh.fill.solid();sh.fill.fore_color.rgb=rgb(n["pale"]);sh.line.color.rgb=rgb(n["color"])
                        sh.text=txt;p=sh.text_frame.paragraphs[0];p.alignment=PP_ALIGN.CENTER;p.font.name=FONTNAME;p.font.size=Pt(min(17,c*.7/max(1,len(txt))));p.font.bold=True;p.font.color.rgb=rgb(n["color"])
                        if prev is not None:
                            co=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,u(a-40),u(b+e/2),u(a),u(b+e/2))
                            co.begin_connect(prev,3);co.end_connect(sh,1);co.line.color.rgb=rgb(n["color"])
                        prev=sh
                    continue
                if t in ("rule", "panel", "ellipse") or n.get("fill") or n.get("stroke"):
                    radius=n.get("corner_radius")
                    if t == "ellipse":
                        shape=MSO_SHAPE.OVAL
                    elif t == "rule" or radius == 0:
                        shape=MSO_SHAPE.RECTANGLE
                    else:
                        shape=MSO_SHAPE.ROUNDED_RECTANGLE
                    obj=sl.shapes.add_shape(shape,*xy)
                    flat_shape(obj)
                    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
                        radius = 12 if t == "panel" and radius is None else radius
                        obj.adjustments[0] = .16 if radius is None else min(.5, radius / min(n["w"], n["h"]))
                    fill=n["color"] if t == "rule" else n.get("fill")
                    if fill:
                        obj.fill.solid();obj.fill.fore_color.rgb=rgb(fill)
                    else:
                        obj.fill.background()
                    if n.get("stroke"):
                        obj.line.color.rgb=rgb(n["stroke"])
                        obj.line.width=Pt(n.get("stroke_width",1)*.75)
                    else:
                        obj.line.fill.background()
                    if t in ("rule", "panel", "ellipse"):
                        obj.name=n.get("name", obj.name)
                        if t == "panel":
                            write_panel_effects(sl, obj, n, u)
                        continue
                else:
                    obj=sl.shapes.add_textbox(*xy)
                obj.name=n.get("name") or n["text"][:40]
                if "paragraphs" in n:
                    frame=obj.text_frame
                    frame.word_wrap=True
                    frame.auto_size=MSO_AUTO_SIZE.NONE
                    frame.vertical_anchor=MSO_ANCHOR.TOP
                    frame.margin_left=frame.margin_right=u(n.get("pad_x",0))
                    frame.margin_top=frame.margin_bottom=u(n.get("pad_y",0))
                    write_paragraphs(frame,n["paragraphs"],n["size"],n["step"],n["color"],n.get("indent",16))
                else:
                    write_text(obj.text_frame,n,u)
            for a,b,style in graph_edges(sc):
                first,src=diagram_shapes[a];second,dst=diagram_shapes[b]
                p1,p2,start,end=graph_ports(first,second)
                co=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*(u(v) for v in (*start,*end)))
                flat_shape(co)
                co.name="关系连线"
                co.begin_connect(src,p1);co.end_connect(dst,p2)
                co.line.color.rgb=rgb(style["color"]);co.line.width=Pt(style["width"]*.75 if "diagram_edge_styles" in sc else 2)
                arrow=OxmlElement("a:tailEnd");arrow.set("type","triangle")
                co.line._get_or_add_ln().append(arrow)
            for callout in sc.get("callouts",[]):
                points=callout["points"];ink=rgb(callout["color"]);weight=Pt(callout["width"]*.75)
                for start,end in zip(points,points[1:]):
                    co=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*(u(v) for v in (*start,*end)))
                    flat_shape(co);co.name="部件引线"
                    co.line.color.rgb=ink;co.line.width=weight
                x,y,_,_=marker_bounds(points[-1])
                dot=sl.shapes.add_shape(MSO_SHAPE.OVAL,u(x),u(y),u(8),u(8))
                flat_shape(dot);dot.name="部件定位点"
                dot.fill.solid();dot.fill.fore_color.rgb=rgb("FFFFFF")
                dot.line.color.rgb=ink;dot.line.width=weight
        prs.save(dest/name)


def verify_editable(file,scenes):
    deck=Presentation(file)
    if len(deck.slides)!=len(scenes):
        raise ValueError("实际导出的 PPTX 与预览页数不符")
    for i,(page,scene) in enumerate(zip(deck.slides,scenes),1):
        shapes=page.shapes
        nodes=scene["nodes"]
        texts={s.text.replace("\n","") for s in shapes if s.has_text_frame}
        required={n["text"].replace("\n","") for n in nodes if n["type"] in ("text","diagram_box","diagram_number") and n["text"]}
        chart_count=sum(s.has_chart for s in shapes)
        diagram_edges=[s for s in shapes if s.name=="关系连线"]
        callouts=scene.get("callouts",[])
        if (not required.issubset(texts) or chart_count!=sum(n["type"]=="chart" for n in nodes) or
            len(diagram_edges)!=len(scene.get("diagram_links",[])) or
            any(not (s._element.xpath(".//a:stCxn") and s._element.xpath(".//a:endCxn")) for s in diagram_edges) or
            sum(s.name=="部件引线" for s in shapes)!=sum(len(c["points"])-1 for c in callouts) or
            sum(s.name=="部件定位点" for s in shapes)!=len(callouts)):
            raise ValueError(f"实际导出的 PPTX 第 {i} 页缺少原生文字、图表或连接")
