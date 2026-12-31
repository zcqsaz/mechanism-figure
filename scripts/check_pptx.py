"""Inspect an existing PPTX without modifying it or extracting any media."""
import argparse
import math
import posixpath
import struct
import sys
import zipfile
from urllib.parse import unquote
from xml.etree import ElementTree as ET

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
IDENTITY = (1, 0, 0, 1)


def read_xml(archive, path):
    with archive.open(path) as source:
        return ET.parse(source).getroot()


def relations(archive, path):
    base, name = posixpath.split(path)
    rel_path = posixpath.join(base, "_rels", name + ".rels")
    if rel_path not in archive.NameToInfo:
        return {}
    result = {}
    for rel in read_xml(archive, rel_path):
        target = unquote(rel.get("Target", ""))
        if rel.get("TargetMode") == "External":
            result[rel.get("Id")] = None
        else:
            result[rel.get("Id")] = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
    return result


def pixel_size(archive, path):
    # Header reads only. SVG, EMF and other vectors do not have one native PPI.
    with archive.open(path) as f:
        first = f.read(24)
        if first.startswith(b"\x89PNG\r\n\x1a\n") and first[12:16] == b"IHDR":
            return struct.unpack(">II", first[16:24])
        if first.startswith((b"GIF87a", b"GIF89a")):
            return struct.unpack("<HH", first[6:10])
        if first[:2] == b"\xff\xd8":
            f.seek(2)
            while f.tell() < 4 * 1024 * 1024 and f.read(1) == b"\xff":
                tag = f.read(1)
                while tag == b"\xff":
                    tag = f.read(1)
                if not tag or tag in (b"\xda", b"\xd9"):
                    break
                size = int.from_bytes(f.read(2), "big")
                if size < 2:
                    break
                if tag[0] in (192, 193, 194, 195, 197, 198, 199, 201, 202, 203, 205, 206, 207):
                    h, w = struct.unpack(">HH", f.read(5)[1:])
                    return w, h
                f.seek(size - 2, 1)
    return None


def transform(parent, xf, group):
    # Translation cancels when measuring lengths. Compose rotations, flips and scale.
    if xf is None or parent is None:
        return None
    ext = xf.find(A + "ext")
    if ext is None:
        return None
    x, y = float(ext.get("cx")), float(ext.get("cy"))
    if group:
        child = xf.find(A + "chExt")
        if child is None or min(float(child.get("cx")), float(child.get("cy"))) <= 0:
            return None
        x /= float(child.get("cx"))
        y /= float(child.get("cy"))
    if xf.get("flipH") in ("1", "true"):
        x = -x
    if xf.get("flipV") in ("1", "true"):
        y = -y
    theta = math.radians(float(xf.get("rot", "0")) / 60000)
    c, s = math.cos(theta), math.sin(theta)
    m, n, p, q = parent
    return ((m*c+n*s)*x, (n*c-m*s)*y, (p*c+q*s)*x, (q*c-p*s)*y)


def edge(rect, key):
    item = rect.get(key, "0") if rect is not None else "0"
    return float(item[:-1]) / 100 if item.endswith("%") else float(item) / 100000


def density(pic, parent, size, inch_per_emu):
    fill = pic.find(P + "blipFill")
    xf = pic.find(P + "spPr/" + A + "xfrm")
    matrix = transform(parent, xf, False)
    if not (matrix and size and inch_per_emu and fill is not None):
        return None
    if fill.find(A + "stretch") is None or fill.find(".//{*}svgBlip") is not None:
        return None
    clip = fill.find(A + "srcRect")
    dest = fill.find(A + "stretch/" + A + "fillRect")
    if any(edge(dest, key) != 0 for key in "ltrb"):
        return None
    m, n, p, q = matrix
    width = math.hypot(m, p) * inch_per_emu
    height = math.hypot(n, q) * inch_per_emu
    if width <= 0 or height <= 0:
        return None
    ax = 1 - edge(clip, "l") - edge(clip, "r")
    ay = 1 - edge(clip, "t") - edge(clip, "b")
    if min(ax, ay) <= 0 or min(size) <= 0:
        return None
    return size[0] * ax / width, size[1] * ay / height


def inspect(filename, width_mm=None, details=False):
    broken = 0
    with zipfile.ZipFile(filename) as arc:
        root = "ppt/presentation.xml"
        pres = read_xml(arc, root)
        routes = relations(arc, root)
        slides = pres.findall(P + "sldIdLst/" + P + "sldId")
        if not slides:
            raise ValueError("没有可识别的幻灯片，需检查文件格式或命名空间")
        scale = width_mm / 25.4 / int(pres.find(P + "sldSz").get("cx")) if width_mm else None
        sizes = {}
        for index, ref in enumerate(slides, 1):
            path = routes[ref.get(R + "id")]
            slide = read_xml(arc, path)
            rels = relations(arc, path)
            tree = slide.find(P + "cSld/" + P + "spTree")
            if tree is None:
                raise ValueError(f"第 {index} 页没有可读的对象树")
            groups = len(tree.findall(".//" + P + "grpSp"))
            shapes = tree.findall(".//" + P + "sp")
            text = sum(bool("".join(t.text or "" for t in s.findall(".//" + A + "t")).strip()) for s in shapes)
            other = len(shapes) - text + len(tree.findall(".//" + P + "cxnSp"))
            records, issues = [], []
            def walk(container, parent):
                nonlocal broken
                for item in container:
                    if item.tag == P + "grpSp":
                        xf = item.find(P + "grpSpPr/" + A + "xfrm")
                        walk(item, transform(parent, xf, True))
                    elif item.tag == P + "pic":
                        prop = item.find(P + "nvPicPr/" + P + "cNvPr")
                        name = prop.get("name", "图片") if prop is not None else "图片"
                        blip = item.find(P + "blipFill/" + A + "blip")
                        rid = blip.get(R + "embed") if blip is not None else None
                        linked = blip is not None and blip.get(R + "link") is not None
                        if linked:
                            issues.append(name + " 含外链，未访问")
                        key = rels.get(rid)
                        dpi = None
                        if key and key in arc.NameToInfo:
                            if key not in sizes:
                                sizes[key] = pixel_size(arc, key)
                            dpi = density(item, parent, sizes[key], scale)
                        elif rid or not linked:
                            broken += 1
                            issues.append(name + " 缺少嵌入图片或关系")
                        records.append((name, dpi))
            walk(tree, IDENTITY)
            values = [(min(v), name) for name, v in records if v]
            msg = f"第 {index} 页  图片 {len(records)}  含字对象 {text}  组 {groups}  非文字形状与连接线 {other}"
            if width_mm:
                msg += f"  可估算 {len(values)}/{len(records)}"
                if values:
                    value, name = min(values)
                    msg += f"  最低约 {value:.0f} PPI（{name}）"
            print(msg)
            if records and not text:
                issues.append("未发现含字形状，请核查标签是否已合入图片")
            if tree.find(".//{*}AlternateContent") is not None or tree.find(".//" + P + "graphicFrame") is not None:
                issues.append("含兼容分支、图表或其他复合对象，请另查渲染和编辑能力")
            if details:
                for name, v in records:
                    print("  ", name, f"{v[0]:.0f} × {v[1]:.0f} PPI" if v else "未估算")
            for issue in issues:
                print("  请核查", issue)
    return broken


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="只读检查标准 PPTX 的图片、含字对象与分组，仅读取文件内部数据。")
    parser.add_argument("file")
    parser.add_argument("--width-mm", type=float, help="整页等比排印宽度，单位 mm。不提供时仅查结构")
    parser.add_argument("--details", action="store_true", help="逐件显示横向和纵向有效 PPI 估算")
    args = parser.parse_args()
    if args.width_mm is not None and (not math.isfinite(args.width_mm) or args.width_mm <= 0):
        parser.error("排印宽度必须是有限正数")
    try:
        missing = inspect(args.file, args.width_mm, args.details)
    except (OSError, KeyError, ValueError, TypeError, AttributeError, ET.ParseError, zipfile.BadZipFile,
            ZeroDivisionError, struct.error, RuntimeError, NotImplementedError) as exc:
        sys.exit(f"无法完成检查，请核实源文件和格式。{exc}")
    sys.exit(1 if missing else 0)
