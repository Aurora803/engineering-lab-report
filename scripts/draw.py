"""Render reviewed engineering diagrams or plot a numeric evidence CSV."""

import argparse
import csv
from html import escape
import json
import math
import os
from pathlib import Path
import re


EVIDENCE = ("theory", "simulation", "measured")
SHAPES = ("process", "terminal", "decision")


def font_path(requested):
    candidates = [
        Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts/msyh.ttc",
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    ]
    if requested:
        candidates = [Path(requested)]
    return next((path for path in candidates if path.is_file()), None)


def document_font(requested, labels):
    path = font_path(requested)
    if requested and path is None:
        raise ValueError(f"Font file not found: {requested}")
    if any(re.search(r"[\u3400-\u9fff]", label) for label in labels):
        if not path or path.name == "DejaVuSans.ttf":
            raise ValueError("Supply --font with a CJK font when drawing Chinese labels.")
    return path


def endpoint(node, side):
    x, y, w, h = (node[key] for key in ("x", "y", "w", "h"))
    return {
        "n": (x + w / 2, y),
        "s": (x + w / 2, y + h),
        "w": (x, y + h / 2),
        "e": (x + w, y + h / 2),
    }[side]


def validate(spec):
    kind = spec["kind"]
    if kind not in ("flow", "system", "wiring"):
        raise ValueError("kind must be flow, system or wiring")
    if not spec["source"].strip():
        raise ValueError("Provide a source and locator for the diagram")
    width, height = spec["size"]
    if not all(isinstance(n, int) and 64 <= n <= 4000 for n in (width, height)):
        raise ValueError("Canvas dimensions must be integers between 64 and 4000")
    nodes = {}
    for node in spec["nodes"]:
        name = node["id"]
        if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", name) or name in nodes:
            raise ValueError(f"Invalid or duplicate node ID: {name}")
        x, y, w, h = (node[key] for key in ("x", "y", "w", "h"))
        if not (x > 4 and y > 4 and w > 30 and h > 30 and x + w < width - 4 and y + h < height - 4):
            raise ValueError(f"Node outside useful canvas: {name}")
        if node.get("shape", "process") not in SHAPES or not node["label"].strip():
            raise ValueError(f"Invalid shape or empty label: {name}")
        nodes[name] = node
    if not nodes:
        raise ValueError("The diagram needs at least one node")
    for edge in spec["edges"]:
        for key in ("from", "to"):
            if edge[key] not in nodes:
                raise ValueError(f"Unknown endpoint: {edge[key]}")
        if kind == "wiring" and not all(edge.get(key, "").strip() for key in ("from_pin", "to_pin", "evidence")):
            raise ValueError("Each wiring edge needs both pins and an evidence locator")
        points = route(edge, nodes)
        if any(not (4 < x < width - 4 and 4 < y < height - 4) for x, y in points):
            raise ValueError(f"Edge outside canvas: {edge['from']} to {edge['to']}")
        if any(a == b for a, b in zip(points, points[1:])):
            raise ValueError("Edge contains consecutive identical points")
    if kind == "flow":
        for name, node in nodes.items():
            outgoing = [edge for edge in spec["edges"] if edge["from"] == name]
            if node.get("shape") == "decision":
                labels = [edge.get("label", "").strip() for edge in outgoing]
                if len(labels) < 2 or not all(labels) or len(set(labels)) != len(labels):
                    raise ValueError(f"Decision {name} needs distinct labels on all branches")
                if not node.get("evidence", "").strip():
                    raise ValueError(f"Decision {name} needs a source locator")
    return nodes


def route(edge, nodes):
    return [
        endpoint(nodes[edge["from"]], edge.get("exit", "s")),
        *(tuple(point) for point in edge.get("via", [])),
        endpoint(nodes[edge["to"]], edge.get("enter", "n")),
    ]


def edge_label(edge, kind):
    pin_label = ""
    if kind == "wiring":
        pin_label = f"{edge['from_pin']} → {edge['to_pin']}" if edge.get("arrow", False) else f"{edge['from_pin']} — {edge['to_pin']}"
    return "\n".join(value for value in (edge.get("label", ""), pin_label) if value)


def svg_points(points):
    return " ".join(f"{x:.2f},{y:.2f}" for x, y in points)


def diagram(args):
    from PIL import Image, ImageDraw, ImageFont

    spec = json.loads(args.spec.read_text(encoding="utf-8-sig"))
    nodes = validate(spec)
    width, height = spec["size"]
    labels = [node["label"] for node in nodes.values()] + [
        edge_label(edge, spec["kind"]) for edge in spec["edges"]
    ]
    path = document_font(args.font, labels)
    font_name = args.svg_font or ("Microsoft YaHei" if path and path.name == "msyh.ttc" else "sans-serif")
    if not math.isfinite(args.width_mm) or not 20 <= args.width_mm <= 400 or not 300 <= args.dpi <= 1200:
        raise ValueError("Choose print width 20–400 mm and DPI 300–1200")
    pixels = math.ceil(args.width_mm / 25.4 * args.dpi)
    scale = pixels / width
    raster_height = math.ceil(height * scale)
    if pixels * raster_height > 40_000_000:
        raise ValueError("Reduce the requested width, height or DPI")
    raster = Image.new("RGB", (pixels, raster_height), "white")
    draw = ImageDraw.Draw(raster)
    stroke = max(1, round(2 * scale))
    svg = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" width="{args.width_mm}mm" height="{args.width_mm * height / width:.4f}mm">',
        f"<desc>{escape(spec['source'])}</desc>",
        f'<rect width="{width}" height="{height}" fill="white"/>',
    ]

    def scaled(points):
        return [(round(x * scale), round(y * scale)) for x, y in points]

    def label(text, x, y, size, bounds=None, background=False):
        font_size = max(1, round(size * scale))
        font = ImageFont.truetype(str(path), font_size) if path else ImageFont.load_default(size=font_size)
        lines = text.splitlines()
        for i, line in enumerate(lines):
            line_y = y + (i - (len(lines) - 1) / 2) * size * 1.24
            layout = scaled([(x, line_y)])[0]
            left, top, right, bottom = draw.textbbox(layout, line, font=font, anchor="mm")
            if bounds:
                bound_w, bound_h = bounds
                if right - left > bound_w * scale or bottom - top + (len(lines) - 1) * size * 1.24 * scale > bound_h * scale:
                    raise ValueError(f"Label does not fit its node: {text!r}")
            if left < 0 or top < 0 or right > pixels or bottom > raster_height:
                raise ValueError(f"Label extends beyond the canvas: {text!r}")
            if background:
                draw.rectangle((left - 2, top - 1, right + 2, bottom + 1), fill="white")
                svg.append(f'<rect x="{(left - 2) / scale:.2f}" y="{(top - 1) / scale:.2f}" width="{(right - left + 4) / scale:.2f}" height="{(bottom - top + 2) / scale:.2f}" fill="white"/>')
            draw.text(layout, line, font=font, fill="black", anchor="mm")
            svg.append(f'<text x="{x:.2f}" y="{line_y:.2f}" text-anchor="middle" dominant-baseline="central" font-family="{escape(font_name, quote=True)}" font-size="{size}">{escape(line)}</text>')

    for edge in spec["edges"]:
        points = route(edge, nodes)
        draw.line(scaled(points), fill="black", width=stroke, joint="curve")
        svg.append(f'<polyline points="{svg_points(points)}" fill="none" stroke="black" stroke-width="2"/>')
        if edge.get("arrow", spec["kind"] != "wiring"):
            (ax, ay), (bx, by) = points[-2:]
            dx, dy = bx - ax, by - ay
            length = math.hypot(dx, dy)
            ux, uy = dx / length, dy / length
            tip = [(bx, by), (bx - 10 * ux + 4 * uy, by - 10 * uy - 4 * ux),
                   (bx - 10 * ux - 4 * uy, by - 10 * uy + 4 * ux)]
            draw.polygon(scaled(tip), fill="black")
            svg.append(f'<polygon points="{svg_points(tip)}" fill="black"/>')
    for node in nodes.values():
        [x, y, w, h] = [node[key] for key in ("x", "y", "w", "h")]
        shape = node.get("shape", "process")
        if shape == "decision":
            points = [endpoint(node, side) for side in ("n", "e", "s", "w")]
            draw.polygon(scaled(points), fill="white", outline="black", width=stroke)
            svg.append(f'<polygon points="{svg_points(points)}" fill="white" stroke="black" stroke-width="2"/>')
            label(node["label"], x + w / 2, y + h / 2, node.get("font_size", 18), (w * 0.65, h * 0.54))
        else:
            radius = h / 2 if shape == "terminal" else 0
            corners = scaled([(x, y), (x + w, y + h)])
            draw.rounded_rectangle(corners, radius=round(radius * scale), fill="white", outline="black", width=stroke)
            svg.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{radius}" fill="white" stroke="black" stroke-width="2"/>')
            label(node["label"], x + w / 2, y + h / 2, node.get("font_size", 18), (w * 0.86, h * 0.85))
    for edge in spec["edges"]:
        caption = edge_label(edge, spec["kind"])
        if caption:
            label(caption, *edge["label_at"], edge.get("font_size", 16), background=True)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    out(args, ".svg").write_text("\n".join([*svg, "</svg>"]), encoding="utf-8")
    raster.save(out(args, ".png"), dpi=(args.dpi, args.dpi))
    if spec["kind"] == "flow":
        mermaid(spec, out(args, ".mmd"))


def mermaid(spec, output):
    # IDs are prefixed to avoid Mermaid's reserved words, including "end".
    wrappers = {"process": ('["', '"]'), "terminal": ('(["', '"])'), "decision": ('{"', '"}')}

    def literal(text):
        return escape(text).replace("|", "&#124;").replace("\n", "<br/>")

    lines = ["flowchart TD"]
    for node in spec["nodes"]:
        left, right = wrappers[node.get("shape", "process")]
        lines.append(f"    node_{node['id']}{left}{literal(node['label'])}{right}")
    for edge in spec["edges"]:
        label = f'|"{literal(edge["label"])}"|' if edge.get("label") else ""
        lines.append(f"    node_{edge['from']} -->{label} node_{edge['to']}")
    output.write_text("\n".join(lines) + "\n", encoding="utf-8")


def plot(args):
    import matplotlib

    matplotlib.use("Agg")
    from matplotlib import pyplot as plt
    from matplotlib.font_manager import FontProperties

    if not args.source.strip() or not args.xlabel.strip() or not args.ylabel.strip():
        raise ValueError("Provide an evidence locator and both axis labels")
    if not math.isfinite(args.width_mm) or not 70 <= args.width_mm <= 400 or not 300 <= args.dpi <= 1200:
        raise ValueError("Choose plot width 70–400 mm and DPI 300–1200")
    columns = [args.x, *args.y]
    with args.csv.open(encoding=args.encoding, newline="") as stream:
        reader = csv.DictReader(stream)
        if not reader.fieldnames or len(set(reader.fieldnames)) != len(reader.fieldnames):
            raise ValueError("The CSV needs unique column names")
        if len(set(columns)) != len(columns) or not set(columns).issubset(reader.fieldnames):
            raise ValueError(f"Specify distinct columns from: {', '.join(reader.fieldnames)}")
        data = {column: [] for column in columns}
        for line, row in enumerate(reader, start=2):
            if None in row or None in row.values():
                raise ValueError(f"Wrong number of values on CSV line {line}")
            for column in columns:
                value = row[column]
                if args.allow_missing_y and column != args.x and not value.strip():
                    data[column].append(math.nan)
                    continue
                try:
                    number = float(value)
                except (ValueError, TypeError) as error:
                    raise ValueError(f"Invalid numeric value on CSV line {line}, column {column}") from error
                if not math.isfinite(number):
                    raise ValueError(f"Non-finite data on CSV line {line}, column {column}")
                data[column].append(number)
    if not data[args.x] or (args.mode == "line" and len(data[args.x]) < 2):
        raise ValueError("The selected plot needs more data rows")
    if args.mode == "line" and any(a > b for a, b in zip(data[args.x], data[args.x][1:])):
        raise ValueError("Line plots need ordered x values. Check acquisition order or choose scatter.")
    for column in args.y:
        if all(math.isnan(value) for value in data[column]):
            raise ValueError(f"No numeric observations in column {column}")
    path = document_font(args.font, [args.xlabel, args.ylabel, *args.y])
    font = FontProperties(fname=str(path), size=9) if path else FontProperties(size=9)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    width = args.width_mm / 25.4
    fig, ax = plt.subplots(figsize=(width, max(2, width * 0.62)), layout="constrained")
    flags = {"fontproperties": font}
    for index, column in enumerate(args.y):
        marker = ("o", "s", "^", "D")[index % 4]
        if args.mode == "scatter":
            ax.scatter(data[args.x], data[column], label=column, marker=marker, s=17)
        else:
            ax.plot(data[args.x], data[column], label=column, marker=marker, markersize=2.5,
                    linestyle=("-", "--", "-.", ":")[index % 4], linewidth=1.15)
    ax.set_xlabel(args.xlabel, **flags)
    ax.set_ylabel(args.ylabel, **flags)
    ax.grid(axis="y", color="0.84", linewidth=0.5)
    ax.tick_params(labelsize=8)
    if len(args.y) > 1:
        ax.legend(prop=font, frameon=False)
    description = f"Evidence: {args.evidence}; Source: {args.source}"
    fig.savefig(out(args, ".svg"), metadata={"Description": description})
    fig.savefig(out(args, ".png"), dpi=args.dpi, metadata={"Description": description})
    plt.close(fig)


def out(args, suffix):
    return args.output.with_name(args.output.name + suffix)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="mode_name", required=True)
    figure = modes.add_parser("diagram", help="validated JSON to SVG, PNG and optional Mermaid")
    figure.add_argument("spec", type=Path)
    figure.add_argument("--svg-font", help="SVG font family for a portable editable vector")
    chart = modes.add_parser("plot", help="numeric CSV to Matplotlib plot")
    chart.add_argument("csv", type=Path)
    chart.add_argument("--x", required=True)
    chart.add_argument("--y", nargs="+", required=True)
    chart.add_argument("--xlabel", required=True)
    chart.add_argument("--ylabel", required=True)
    chart.add_argument("--mode", choices=("line", "scatter"), default="line")
    chart.add_argument("--allow-missing-y", action="store_true",
                       help="Treat blank y values as missing (line gaps or omitted points)")
    chart.add_argument("--source", required=True)
    chart.add_argument("--evidence", choices=EVIDENCE, required=True)
    chart.add_argument("--encoding", default="utf-8-sig")
    for mode in (figure, chart):
        mode.add_argument("output", type=Path, help="output filename stem, without extension")
        mode.add_argument("--width-mm", type=float, default=145)
        mode.add_argument("--dpi", type=int, default=300)
        mode.add_argument("--font", help="path to a TrueType/OpenType font file")
    args = parser.parse_args()
    try:
        (diagram if args.mode_name == "diagram" else plot)(args)
    except (ValueError, KeyError, TypeError, OSError, ImportError) as error:
        parser.exit(2, f"{error}\n")


if __name__ == "__main__":
    main()
