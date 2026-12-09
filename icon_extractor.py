#!/usr/bin/env python3
"""
icon_extractor.py - build an SVG icon repository from PowerPoint, SVG, PDF or AI files.

    pip install python-pptx lxml svgelements pymupdf
    # optional, only for --ai-name:  pip install anthropic cairosvg

    python icon_extractor.py deck.pptx -o icon_repository
    python icon_extractor.py illustration.svg illustration.ai -o icon_repository

Output (inside the -o folder):
    <name>.svg           one clean SVG per icon
    manifest.csv         file, name, how the name was chosen, slide, label/alt/shape name, size
    index.html           visual contact sheet to check the result
    _raster_unconverted/ pictures that are bitmaps (PNG/JPG/EMF) and cannot become real SVG

How icons are found in a .pptx
    1. Insert > Icons graphics (SVG pictures)        -> original SVG is copied out untouched
    2. Freeform vector shapes (converted from PPT)   -> rebuilt as SVG paths
    3. Groups made only of vector shapes             -> exported as ONE icon

How the name is chosen (order set with --priority, default label,alt,name)
    label : short text box sitting right under / next to the icon
    alt   : the picture's alt text  (PowerPoint's "... with solid fill" is trimmed)
    name  : the shape name in the Selection Pane (ignored when generic, e.g. "Graphic 12")
    --ai-name asks Claude to name anything still unnamed (sends the icon image to the API!)
"""

import argparse
import base64
import colorsys
import csv
import hashlib
import html
import io
import math
import re
import sys
from pathlib import Path

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
}
R_EMBED = "{%s}embed" % NS["r"]
SVGNS = "http://www.w3.org/2000/svg"
EMU_PT = 12700.0

GENERIC = re.compile(
    r"^(graphic|picture|image|freeform|group|shape|icon|oval|rectangle|rounded rectangle|object|"
    r"vector|path|layer|g|rect|content placeholder|text placeholder|title|google shape|clip ?art)"
    r"(\s*:\s*shape)?[\s_;-]*[\d;pP_-]*$",
    re.I,
)


# --------------------------------------------------------------------------- helpers
def local(el):
    return etree.QName(el).localname


def fmt(v):
    s = ("%.2f" % v).rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


def slugify(text, maxlen=60):
    text = re.sub(r"([a-z0-9])([A-Z])", r"\1-\2", text)  # camelCase -> camel-case
    text = re.sub(r"[^A-Za-z0-9]+", "-", text).strip("-").lower()
    return text[:maxlen].strip("-")


def clean_alt(text):
    text = re.sub(r"\s+with\s+(solid\s+fill|no\s+fill)\s*$", "", text or "", flags=re.I).strip()
    return text


def valid_name(text, max_words=6):
    text = " ".join((text or "").split())
    if not text or GENERIC.match(text) or len(text.split()) > max_words or len(text) > 60:
        return None
    return text


# --------------------------------------------------------------------------- theme / colour
CLR_ALIAS = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
PRST = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000",
        "blue": "0000FF", "yellow": "FFFF00", "gray": "808080", "grey": "808080"}


def load_theme(slide):
    colors = {}
    try:
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT

        part = slide.slide_layout.slide_master.part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob)
        scheme = root.find(".//a:clrScheme", NS)
        for el in scheme:
            if not isinstance(el.tag, str) or len(el) == 0:
                continue
            c = el[0]
            colors[local(el)] = c.get("val") if local(c) == "srgbClr" else c.get("lastClr")
    except Exception:
        pass
    return colors


def apply_mods(hexv, node):
    r, g, b = [int(hexv[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    alpha, tint, shade = 1.0, None, None
    for m in node:
        if not isinstance(m.tag, str):
            continue
        n, v = local(m), int(m.get("val", "0")) / 100000
        if n == "lumMod": l *= v
        elif n == "lumOff": l += v
        elif n == "satMod": s *= v
        elif n == "alpha": alpha = v
        elif n == "tint": tint = v
        elif n == "shade": shade = v
    l, s = min(max(l, 0), 1), min(max(s, 0), 1)
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    if tint is not None:
        r, g, b = [c * tint + (1 - tint) for c in (r, g, b)]
    if shade is not None:
        r, g, b = [c * shade for c in (r, g, b)]
    return "#%02x%02x%02x" % tuple(round(min(max(c, 0), 1) * 255) for c in (r, g, b)), alpha


def color_of(parent, theme):
    """parent holds a colour child (solidFill, fillRef, ...). Returns (#hex, alpha) or None."""
    if parent is None:
        return None
    for c in parent:
        if not isinstance(c.tag, str):
            continue
        n = local(c)
        if n == "srgbClr": base = c.get("val")
        elif n == "schemeClr":
            v = c.get("val")
            base = theme.get(CLR_ALIAS.get(v, v))
        elif n == "sysClr": base = c.get("lastClr") or "000000"
        elif n == "prstClr": base = PRST.get(c.get("val"), "000000")
        else: continue
        return apply_mods(base, c) if base else None
    return None


# --------------------------------------------------------------------------- PPTX geometry
def xfrm_of(el):
    tag = local(el)
    x = el.find("p:grpSpPr/a:xfrm", NS) if tag == "grpSp" else el.find("p:spPr/a:xfrm", NS)
    if x is None:
        return None
    off, ext = x.find("a:off", NS), x.find("a:ext", NS)
    if off is None or ext is None:
        return None
    d = dict(x=int(off.get("x")), y=int(off.get("y")), cx=int(ext.get("cx")), cy=int(ext.get("cy")),
             rot=int(x.get("rot", "0")) / 60000.0,
             flipH=x.get("flipH") in ("1", "true"), flipV=x.get("flipV") in ("1", "true"))
    co, ce = x.find("a:chOff", NS), x.find("a:chExt", NS)
    d["chX"], d["chY"] = (int(co.get("x")), int(co.get("y"))) if co is not None else (d["x"], d["y"])
    d["chCx"], d["chCy"] = (int(ce.get("cx")), int(ce.get("cy"))) if ce is not None else (d["cx"], d["cy"])
    return d


def compose(T, g):
    sx, sy, tx, ty = T
    kx = g["cx"] / g["chCx"] if g["chCx"] else 1.0
    ky = g["cy"] / g["chCy"] if g["chCy"] else 1.0
    return (sx * kx, sy * ky, sx * (g["x"] - g["chX"] * kx) + tx, sy * (g["y"] - g["chY"] * ky) + ty)


def abs_box(T, xf):
    sx, sy, tx, ty = T
    return (sx * xf["x"] + tx, sy * xf["y"] + ty, sx * xf["cx"], sy * xf["cy"])


def xf_transform(xf):
    parts = ["translate(%s %s)" % (fmt(xf["x"]), fmt(xf["y"]))]
    if xf["rot"]:
        parts.append("rotate(%s %s %s)" % (fmt(xf["rot"]), fmt(xf["cx"] / 2), fmt(xf["cy"] / 2)))
    if xf["flipH"] or xf["flipV"]:
        parts.append("translate(%s %s) scale(%d %d)" % (
            xf["cx"] if xf["flipH"] else 0, xf["cy"] if xf["flipV"] else 0,
            -1 if xf["flipH"] else 1, -1 if xf["flipV"] else 1))
    return " ".join(parts)


def style_attrs(el, ctx):
    spPr, style, theme = el.find("p:spPr", NS), el.find("p:style", NS), ctx.theme
    fill, fop = "none", None
    if spPr is not None:
        c = None
        if spPr.find("a:noFill", NS) is not None:
            pass
        elif spPr.find("a:solidFill", NS) is not None:
            c = color_of(spPr.find("a:solidFill", NS), theme)
        elif spPr.find("a:gradFill", NS) is not None:
            c = color_of(spPr.find("a:gradFill/a:gsLst/a:gs", NS), theme)
        elif style is not None:
            ref = style.find("a:fillRef", NS)
            if ref is not None and ref.get("idx", "0") != "0":
                c = color_of(ref, theme)
        if c:
            fill, fop = c[0], (c[1] if c[1] < 1 else None)
    stroke, sw, extra = "none", 0, ""
    ln = spPr.find("a:ln", NS) if spPr is not None else None
    sc = None
    if ln is not None and ln.find("a:noFill", NS) is not None:
        pass
    elif ln is not None and ln.find("a:solidFill", NS) is not None:
        sc, sw = color_of(ln.find("a:solidFill", NS), theme), int(ln.get("w", 12700))
    elif style is not None:
        ref = style.find("a:lnRef", NS)
        if ref is not None and ref.get("idx", "0") != "0":
            sc = color_of(ref, theme)
            sw = int(ln.get("w")) if ln is not None and ln.get("w") else 12700
    if sc:
        stroke = sc[0]
        ctx.max_stroke = max(ctx.max_stroke, sw)
        cap = {"rnd": "round", "sq": "square"}.get(ln.get("cap") if ln is not None else None)
        extra += ' stroke-width="%d"' % sw + (' stroke-linecap="%s"' % cap if cap else "")
        if ln is not None:
            for j, v in (("round", "round"), ("bevel", "bevel"), ("miter", "miter")):
                if ln.find("a:" + j, NS) is not None:
                    extra += ' stroke-linejoin="%s"' % v
    out = 'fill="%s" stroke="%s"%s' % (fill, stroke, extra)
    if fop is not None:
        out += ' fill-opacity="%s"' % fmt(fop)
    return out


def arc_points(cur, cmd, sx, sy):
    """OOXML arcTo -> list of SVG 'A' commands and new current point."""
    wR, hR = int(cmd.get("wR")) * sx, int(cmd.get("hR")) * sy
    st, sw = int(cmd.get("stAng")) / 60000.0, int(cmd.get("swAng")) / 60000.0

    def param(a):
        ar = math.radians(a)
        return math.atan2(wR * math.sin(ar), hR * math.cos(ar))

    t1 = param(st)
    ccx, ccy = cur[0] - wR * math.cos(t1), cur[1] - hR * math.sin(t1)
    n = max(1, int(math.ceil(abs(sw) / 180.0 - 1e-9)))
    out, pt = [], cur
    for i in range(1, n + 1):
        t = param(st + sw * i / n)
        pt = (ccx + wR * math.cos(t), ccy + hR * math.sin(t))
        out.append("A%s %s 0 0 %d %s %s" % (fmt(wR), fmt(hR), 1 if sw > 0 else 0, fmt(pt[0]), fmt(pt[1])))
    return out, pt


def custgeom_paths(cg, cx, cy):
    """Yield (d, fill_none, stroke_none) in shape-local EMU coordinates."""
    for path in cg.findall("a:pathLst/a:path", NS):
        w, h = int(path.get("w") or 0) or cx, int(path.get("h") or 0) or cy
        sx, sy = (cx / w if w else 1.0), (cy / h if h else 1.0)
        d, cur, start = [], (0, 0), (0, 0)

        def P(pt):
            return (int(pt.get("x")) * sx, int(pt.get("y")) * sy)

        for cmd in path:
            if not isinstance(cmd.tag, str):
                continue
            t = local(cmd)
            if t == "moveTo":
                cur = start = P(cmd[0]); d.append("M%s %s" % (fmt(cur[0]), fmt(cur[1])))
            elif t == "lnTo":
                cur = P(cmd[0]); d.append("L%s %s" % (fmt(cur[0]), fmt(cur[1])))
            elif t == "cubicBezTo":
                p = [P(q) for q in cmd]
                d.append("C" + " ".join("%s %s" % (fmt(a), fmt(b)) for a, b in p)); cur = p[-1]
            elif t == "quadBezTo":
                p = [P(q) for q in cmd]
                d.append("Q" + " ".join("%s %s" % (fmt(a), fmt(b)) for a, b in p)); cur = p[-1]
            elif t == "arcTo":
                segs, cur = arc_points(cur, cmd, sx, sy); d.extend(segs)
            elif t == "close":
                d.append("Z"); cur = start
        if d:
            yield " ".join(d), path.get("fill") == "none", path.get("stroke") in ("0", "false")


def prst_shape(prst, sp, cx, cy, attrs):
    def adj(default):
        gd = sp.find("p:spPr/a:prstGeom/a:avLst/a:gd", NS)
        if gd is not None:
            m = re.search(r"val\s+(-?\d+)", gd.get("fmla", ""))
            if m:
                return int(m.group(1)) / 100000.0
        return default

    if prst == "rect":
        return '<rect width="%d" height="%d" %s/>' % (cx, cy, attrs)
    if prst == "roundRect":
        r = min(cx, cy) * adj(0.16667)
        return '<rect width="%d" height="%d" rx="%s" ry="%s" %s/>' % (cx, cy, fmt(r), fmt(r), attrs)
    if prst == "ellipse":
        return '<ellipse cx="%s" cy="%s" rx="%s" ry="%s" %s/>' % (fmt(cx / 2), fmt(cy / 2), fmt(cx / 2), fmt(cy / 2), attrs)
    if prst == "triangle":
        return '<polygon points="%s,0 %d,%d 0,%d" %s/>' % (fmt(cx * adj(0.5)), cx, cy, cy, attrs)
    if prst == "diamond":
        return '<polygon points="%s,0 %d,%s %s,%d 0,%s" %s/>' % (
            fmt(cx / 2), cx, fmt(cy / 2), fmt(cx / 2), cy, fmt(cy / 2), attrs)
    if prst in ("line", "straightConnector1"):
        return '<line x1="0" y1="0" x2="%d" y2="%d" %s/>' % (cx, cy, attrs)
    return None


def render_el(el, ctx):
    """Return an SVG fragment (EMU units, parent's coordinate space) for sp / cxnSp / grpSp."""
    tag = local(el)
    xf = xfrm_of(el)
    if xf is None:
        return ""
    if tag == "grpSp":
        kx = xf["cx"] / xf["chCx"] if xf["chCx"] else 1.0
        ky = xf["cy"] / xf["chCy"] if xf["chCy"] else 1.0
        inner = "".join(render_el(c, ctx) for c in el if isinstance(c.tag, str) and local(c) in ("sp", "cxnSp", "grpSp"))
        return '<g transform="%s scale(%s %s) translate(%d %d)">%s</g>' % (
            xf_transform(xf), repr(kx), repr(ky), -xf["chX"], -xf["chY"], inner)
    attrs = style_attrs(el, ctx)
    cg = el.find("p:spPr/a:custGeom", NS)
    body = ""
    if cg is not None:
        for d, fill_none, stroke_none in custgeom_paths(cg, xf["cx"], xf["cy"]):
            a = attrs
            if fill_none: a = re.sub(r'fill="[^"]*"', 'fill="none"', a, count=1)
            if stroke_none: a = re.sub(r'stroke="[^"]*"', 'stroke="none"', a, count=1)
            body += '<path d="%s" %s/>' % (d, a)
    else:
        pg = el.find("p:spPr/a:prstGeom", NS)
        prst = pg.get("prst") if pg is not None else None
        shape = prst_shape(prst, el, xf["cx"], xf["cy"], attrs) if prst else None
        if shape is None:
            ctx.warn("unsupported preset shape '%s' skipped inside an icon" % prst)
            return ""
        body = shape
    return '<g transform="%s">%s</g>' % (xf_transform(xf), body)


def shape_text(el):
    return " ".join(" ".join(t.text or "" for t in el.iterfind(".//a:t", NS)).split())


def is_icon_group(g):
    if any((t.text or "").strip() for t in g.iterfind(".//a:t", NS)):
        return False
    if g.find(".//p:pic", NS) is not None or g.find(".//p:graphicFrame", NS) is not None:
        return False
    return g.find(".//a:custGeom", NS) is not None


def cnv_pr(el):
    return el.find("./*[1]/p:cNvPr", NS)


class SlideCtx:
    def __init__(self, slide, idx, sw, sh, theme, args):
        self.slide, self.idx, self.sw, self.sh = slide, idx, sw, sh
        self.theme, self.args = theme, args
        self.icons, self.labels, self.max_stroke = [], [], 0

    def warn(self, msg):
        print("   [slide %d] warning: %s" % (self.idx, msg))

    def size_ok(self, box):
        _, _, w, h = box
        if w < 45720 and h < 45720:  # < 0.05 inch: dots / hairlines
            return False
        return w <= self.sw * 0.6 and h <= self.sh * 0.6  # skip backgrounds / big artwork


def walk(container, T, ctx):
    for el in container:
        if not isinstance(el.tag, str):
            continue
        tag = local(el)
        pr = cnv_pr(el) if tag in ("sp", "pic", "grpSp", "cxnSp") else None
        alt = (pr.get("descr") if pr is not None else "") or ""
        name = (pr.get("name") if pr is not None else "") or ""
        if tag == "grpSp":
            g = xfrm_of(el)
            if g is None:
                continue
            box = abs_box(T, g)
            if is_icon_group(el) and ctx.size_ok(box):
                ctx.icons.append(dict(kind="vector", el=el, T=T, box=box, alt=alt, name=name))
            else:
                walk(el, compose(T, g), ctx)
        elif tag == "pic":
            xf, blip = xfrm_of(el), el.find("p:blipFill/a:blip", NS)
            if xf is None or blip is None:
                continue
            box = abs_box(T, xf)
            sv = blip.find(".//asvg:svgBlip", NS)
            try:
                if sv is not None:
                    blob = ctx.slide.part.related_part(sv.get(R_EMBED)).blob
                    ctx.icons.append(dict(kind="svg", blob=blob, box=box, alt=alt, name=name))
                elif ctx.size_ok(box) and not ctx.args.no_raster:
                    part = ctx.slide.part.related_part(blip.get(R_EMBED))
                    ext = Path(str(part.partname)).suffix.lstrip(".") or "bin"
                    ctx.icons.append(dict(kind="raster", blob=part.blob, ext=ext, box=box, alt=alt, name=name))
            except KeyError:
                ctx.warn("picture '%s' has a broken image link" % name)
        elif tag in ("sp", "cxnSp"):
            xf = xfrm_of(el)
            if xf is None:
                continue
            box = abs_box(T, xf)
            text = shape_text(el)
            if text:
                ctx.labels.append(dict(text=text, box=box))
            elif el.find("p:spPr/a:custGeom", NS) is not None and ctx.size_ok(box):
                ctx.icons.append(dict(kind="vector", el=el, T=T, box=box, alt=alt, name=name))


def match_labels(icons, labels):
    """Greedy nearest-label assignment: label below or right of the icon."""
    cands = []
    for i, ic in enumerate(icons):
        ix, iy, iw, ih = ic["box"]
        size = max(iw, ih)
        for j, lb in enumerate(labels):
            if len(lb["text"].split()) > 6 or len(lb["text"]) > 60:
                continue
            lx, ly, lw, lh = lb["box"]
            below_gap = ly - (iy + ih)
            if -0.2 * ih <= below_gap <= 1.5 * size + 365760 and abs((lx + lw / 2) - (ix + iw / 2)) <= max(iw, lw) * 0.75:
                cands.append((below_gap + abs((lx + lw / 2) - (ix + iw / 2)) * 0.5, i, j))
            right_gap = lx - (ix + iw)
            if -0.2 * iw <= right_gap <= 2 * size + 365760 and abs((ly + lh / 2) - (iy + ih / 2)) <= max(ih, lh) * 0.75:
                cands.append((right_gap + abs((ly + lh / 2) - (iy + ih / 2)) * 0.5 + 1, i, j))
    cands.sort()
    used_i, used_j, out = set(), set(), {}
    for _, i, j in cands:
        if i in used_i or j in used_j:
            continue
        used_i.add(i); used_j.add(j); out[i] = labels[j]["text"]
    return out


def vector_svg(icon, ctx):
    ctx.max_stroke = 0
    frag = render_el(icon["el"], ctx)
    if not frag:
        return None
    x, y, w, h = icon["box"]
    sx, sy, tx, ty = icon["T"]
    pad = ctx.max_stroke / 2.0
    W, H = (w + 2 * pad) / EMU_PT, (h + 2 * pad) / EMU_PT
    return (
        '<svg xmlns="%s" viewBox="0 0 %s %s" width="%s" height="%s">'
        '<g transform="scale(%s) translate(%s %s) translate(%s %s) scale(%s %s)">%s</g></svg>'
        % (SVGNS, fmt(W), fmt(H), fmt(W), fmt(H), repr(1 / EMU_PT), fmt(-(x - pad)), fmt(-(y - pad)),
           fmt(tx), fmt(ty), repr(sx), repr(sy), frag)
    ), (W, H)


# --------------------------------------------------------------------------- repository
class Repo:
    def __init__(self, out, priority, ai_model=None):
        self.out = Path(out)
        self.out.mkdir(parents=True, exist_ok=True)
        self.priority = [p.strip() for p in priority.split(",") if p.strip()]
        self.ai_model = ai_model
        self.names, self.hashes, self.rows = set(), {}, []
        self.counter = 0
        self._ai = None

    def _unique(self, slug, folder):
        base, n = slug, 2
        while (folder, slug) in self.names:
            slug = "%s-%d" % (base, n); n += 1
        self.names.add((folder, slug))
        return slug

    def _ai_name(self, svg_text):
        try:
            if self._ai is None:
                import anthropic
                self._ai = anthropic.Anthropic()
            import cairosvg
            png = cairosvg.svg2png(bytestring=svg_text.encode(), output_width=256, output_height=256,
                                   background_color="white")
            msg = self._ai.messages.create(
                model=self.ai_model, max_tokens=30,
                messages=[{"role": "user", "content": [
                    {"type": "image", "source": {"type": "base64", "media_type": "image/png",
                                                 "data": base64.b64encode(png).decode()}},
                    {"type": "text", "text": "Name this icon with 1-3 lowercase words describing what it "
                                             "depicts (e.g. shield-check, cloud-upload). Reply with the name only."}]}])
            return valid_name(msg.content[0].text.strip().replace("-", " "), 4)
        except Exception as e:
            print("   AI naming failed: %s" % e)
            return None

    def add(self, content, kind, cands, meta, size=None, ext="svg"):
        data = content.encode("utf-8") if isinstance(content, str) else content
        key = hashlib.sha1(re.sub(rb"\s+", b"", data)).hexdigest()
        if key in self.hashes:
            print("   duplicate of %s - skipped" % self.hashes[key])
            return
        name, method = None, ""
        for p in self.priority:
            if cands.get(p):
                name, method = cands[p], p
                break
        if not name and self.ai_model and kind == "svg":
            name = self._ai_name(content if isinstance(content, str) else data.decode("utf-8", "ignore"))
            method = "ai" if name else ""
        if not name:
            self.counter += 1
            name, method = "%s-icon-%03d" % (slugify(meta.get("src", "icon")), self.counter), "fallback"
        folder = "" if kind == "svg" else "_raster_unconverted"
        slug = self._unique(slugify(name) or "icon", folder)
        target = self.out / folder
        target.mkdir(parents=True, exist_ok=True)
        fname = "%s.%s" % (slug, ext)
        (target / fname).write_bytes(data)
        rel = (folder + "/" if folder else "") + fname
        self.hashes[key] = rel
        self.rows.append(dict(file=rel, name=slug, naming=method, location=meta.get("loc", ""),
                              label=cands.get("label", ""), alt=cands.get("alt", ""),
                              shape_name=cands.get("name", ""),
                              width=fmt(size[0]) if size else "", height=fmt(size[1]) if size else "",
                              source=meta.get("src", "")))
        print("   + %-40s (%s)" % (rel, method))

    def finish(self):
        cols = ["file", "name", "naming", "location", "label", "alt", "shape_name", "width", "height", "source"]
        with open(self.out / "manifest.csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=cols)
            w.writeheader(); w.writerows(self.rows)
        cards = "".join(
            '<figure><img src="%s" loading="lazy"><figcaption>%s<small>%s</small></figcaption></figure>'
            % (html.escape(r["file"]), html.escape(r["name"]), html.escape(r["naming"]))
            for r in self.rows)
        (self.out / "index.html").write_text(
            "<!doctype html><meta charset=utf-8><title>Icon repository</title><style>"
            "body{font:13px system-ui;margin:24px;background:#fafafa}"
            ".g{display:grid;grid-template-columns:repeat(auto-fill,140px);gap:12px}"
            "figure{margin:0;background:#fff;border:1px solid #ddd;border-radius:8px;padding:12px;text-align:center}"
            "img{width:64px;height:64px;object-fit:contain}figcaption{margin-top:8px;word-break:break-word}"
            "small{display:block;color:#888}</style><h2>Icon repository (%d)</h2><div class=g>%s</div>"
            % (len(self.rows), cards), encoding="utf-8")


# --------------------------------------------------------------------------- PPTX driver
def process_pptx(path, repo, args):
    from pptx import Presentation

    prs = Presentation(str(path))
    for idx, slide in enumerate(prs.slides, 1):
        ctx = SlideCtx(slide, idx, prs.slide_width, prs.slide_height, load_theme(slide), args)
        walk(slide.shapes._spTree, (1.0, 1.0, 0.0, 0.0), ctx)
        if not ctx.icons:
            continue
        print(" slide %d: %d icon(s)" % (idx, len(ctx.icons)))
        labels = match_labels(ctx.icons, ctx.labels)
        order = sorted(range(len(ctx.icons)), key=lambda i: (ctx.icons[i]["box"][1] // 200000, ctx.icons[i]["box"][0]))
        for i in order:
            ic = ctx.icons[i]
            cands = {k: v for k, v in (
                ("label", valid_name(labels.get(i))),
                ("alt", valid_name(clean_alt(ic["alt"]))),
                ("name", valid_name(ic["name"]))) if v}
            meta = dict(src=Path(path).stem, loc="slide %d" % idx)
            if ic["kind"] == "svg":
                repo.add(ic["blob"], "svg", cands, meta, size=(ic["box"][2] / EMU_PT, ic["box"][3] / EMU_PT))
            elif ic["kind"] == "vector":
                res = vector_svg(ic, ctx)
                if res:
                    repo.add(res[0], "svg", cands, meta, size=res[1])
            else:
                repo.add(ic["blob"], "raster", cands, meta, size=(ic["box"][2] / EMU_PT, ic["box"][3] / EMU_PT),
                         ext=ic["ext"])


# --------------------------------------------------------------------------- SVG / PDF / AI driver
def _svg_candidates(el):
    c = {}
    t = el.find("{%s}title" % SVGNS)
    names = [el.get("data-name"), el.get("{http://www.inkscape.org/namespaces/inkscape}label"),
             t.text if t is not None else None, el.get("id")]
    for n in names:
        if not n:
            continue
        n = re.sub(r"_x([0-9A-Fa-f]{2})_", lambda m: chr(int(m.group(1), 16)), n)
        n = re.sub(r"[_-]\d+_?$", "", n).replace("_", " ")  # Illustrator "Home_1" -> "Home"
        if valid_name(n):
            c["name"] = valid_name(n)
            break
    return c


def _wrap(chain, el):
    node = etree.fromstring(etree.tostring(el))
    for attrib in reversed(chain):
        g = etree.Element("{%s}g" % SVGNS)
        for k, v in attrib.items():
            g.set(k, v)
        g.append(node)
        node = g
    return node


def _standalone(members, root, shared):
    attrs = {k: v for k, v in root.attrib.items() if k not in ("viewBox", "width", "height", "x", "y") and "space" not in k}
    new = etree.Element("{%s}svg" % SVGNS, nsmap=root.nsmap, attrib=attrs)
    body = [_wrap(ch, el) for ch, el in members]
    text = b"".join(etree.tostring(b) for b in body).decode("utf-8", "ignore")
    rest = [s for s in shared if local(s) == "defs"]
    kids = [k for d in rest for k in d if isinstance(k.tag, str)]
    keep, changed = [], True
    while changed:
        changed = False
        for k in list(kids):
            kid = k.get("id")
            if kid is None or ("#" + kid) in text:
                keep.append(k); kids.remove(k)
                text += etree.tostring(k).decode("utf-8", "ignore"); changed = True
    for s in shared:
        if local(s) == "style":
            new.append(etree.fromstring(etree.tostring(s)))
    if keep:
        d = etree.SubElement(new, "{%s}defs" % SVGNS)
        for k in keep:
            d.append(etree.fromstring(etree.tostring(k)))
    for b in body:
        new.append(b)
    return new


def _bbox(svg_el):
    from svgelements import SVG

    s = SVG.parse(io.StringIO(etree.tostring(svg_el).decode("utf-8")), reify=True)
    return s.bbox()


def split_svg(data, cluster_gap, depth, src, repo, loc=""):
    root = etree.fromstring(data)
    skip = ("title", "desc", "metadata", "namedview", "script")
    shared, content = [], []
    for c in root:
        if not isinstance(c.tag, str):
            continue
        (shared if local(c) in ("defs", "style") else [] if local(c) in skip else content).append(c)
    items, chain = [], []

    def collect(els, chain, left):
        els = [e for e in els if isinstance(e.tag, str)]
        if len(els) == 1 and local(els[0]) == "g" and len(els[0]):  # auto-descend single wrapper group
            g = els[0]
            for d in g:
                if isinstance(d.tag, str) and local(d) in ("defs", "style"):
                    shared.append(d)
            collect([c for c in g if local(c) not in ("defs", "style", "title", "desc")],
                    chain + [{k: v for k, v in g.attrib.items() if k != "id"}], left)
            return
        for e in els:
            if left > 0 and local(e) == "g" and len(e):
                collect([c for c in e if local(c) not in ("defs", "style", "title", "desc")],
                        chain + [{k: v for k, v in e.attrib.items() if k != "id"}], left - 1)
            else:
                items.append((chain, e))

    collect(content, chain, depth)
    boxes = []
    for ch, el in items:
        try:
            b = _bbox(_standalone([(ch, el)], root, shared))
        except Exception:
            b = None
        boxes.append(b if b and b[2] > b[0] and b[3] > b[1] else None)
    live = [i for i, b in enumerate(boxes) if b]
    if live:
        pw = max(boxes[i][2] for i in live) - min(boxes[i][0] for i in live)
        ph = max(boxes[i][3] for i in live) - min(boxes[i][1] for i in live)
        live = [i for i in live if not ((boxes[i][2] - boxes[i][0]) > 0.6 * pw and (boxes[i][3] - boxes[i][1]) > 0.6 * ph and len(live) > 3)]
    # optional clustering of touching pieces into one icon
    parent = {i: i for i in live}

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]; i = parent[i]
        return i

    if cluster_gap is not None and cluster_gap >= 0:
        for a in live:
            for b in live:
                if a < b:
                    A, B = boxes[a], boxes[b]
                    if A[0] - cluster_gap <= B[2] and B[0] - cluster_gap <= A[2] and A[1] - cluster_gap <= B[3] and B[1] - cluster_gap <= A[3]:
                        parent[find(a)] = find(b)
    groups = {}
    for i in live:
        groups.setdefault(find(i), []).append(i)
    print(" %s: %d icon(s)" % (loc or src, len(groups)))
    for members in sorted(groups.values(), key=lambda m: (round(boxes[m[0]][1] / 50), boxes[m[0]][0])):
        svg = _standalone([items[i] for i in members], root, shared)
        x0, y0 = min(boxes[i][0] for i in members), min(boxes[i][1] for i in members)
        x1, y1 = max(boxes[i][2] for i in members), max(boxes[i][3] for i in members)
        pad = max(x1 - x0, y1 - y0) * 0.02
        w, h = x1 - x0 + 2 * pad, y1 - y0 + 2 * pad
        svg.set("viewBox", "%s %s %s %s" % (fmt(x0 - pad), fmt(y0 - pad), fmt(w), fmt(h)))
        svg.set("width", fmt(w)); svg.set("height", fmt(h))
        cands = {}
        for i in members:
            cands = _svg_candidates(items[i][1])
            if cands:
                break
        repo.add(etree.tostring(svg, xml_declaration=False).decode("utf-8"), "svg", cands,
                 dict(src=src, loc=loc), size=(w, h))


def process_svg(path, repo, args):
    gap = args.cluster_gap
    split_svg(Path(path).read_bytes(), gap, args.svg_depth, Path(path).stem, repo, Path(path).name)


def process_pdf(path, repo, args):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    gap = args.cluster_gap if args.cluster_gap is not None else 2.0
    doc = fitz.open(str(path))
    for n, page in enumerate(doc, 1):
        svg = page.get_svg_image(text_as_path=True).encode("utf-8")
        split_svg(svg, gap, args.svg_depth, Path(path).stem, repo, "%s page %d" % (Path(path).name, n))


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Extract icons from PPTX / SVG / PDF / AI into an SVG repository.")
    ap.add_argument("inputs", nargs="+", help=".pptx, .svg, .pdf or .ai files")
    ap.add_argument("-o", "--out", default="icon_repository", help="output folder")
    ap.add_argument("--priority", default="label,alt,name", help="name sources in order of preference")
    ap.add_argument("--ai-name", action="store_true", help="ask Claude to name unnamed icons (needs ANTHROPIC_API_KEY)")
    ap.add_argument("--model", default="claude-sonnet-5-5", help="model used by --ai-name")
    ap.add_argument("--no-raster", action="store_true", help="ignore bitmap pictures in PPTX")
    ap.add_argument("--cluster-gap", type=float, default=None,
                    help="SVG/PDF: merge touching pieces into one icon (gap in user units; PDF default 2, SVG off)")
    ap.add_argument("--svg-depth", type=int, default=0,
                    help="SVG/PDF: how many extra group levels to open before treating each child as an icon")
    args = ap.parse_args()

    repo = Repo(args.out, args.priority, args.model if args.ai_name else None)
    for f in args.inputs:
        p = Path(f)
        ext = p.suffix.lower()
        print("Reading %s" % p.name)
        if ext in (".pptx", ".pptm"):
            process_pptx(p, repo, args)
        elif ext == ".svg":
            process_svg(p, repo, args)
        elif ext in (".pdf", ".ai"):
            process_pdf(p, repo, args)
        else:
            print("   skipped (unsupported type)")
    repo.finish()
    print("\nDone: %d file(s) in %s  (see manifest.csv and index.html)" % (len(repo.rows), repo.out))


if __name__ == "__main__":
    sys.exit(main())
