"""Build a padded rockhead grid and export two co-registered DXFs with Surfer 8."""
from __future__ import annotations

import csv
from collections import Counter
from datetime import datetime
import json
import math
import os
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory

import ezdxf
from ezdxf import bbox
import numpy as np

from rockhead import (DEFAULT_PADDING_PERCENT, DEFAULT_SURFER_INTERVAL, PADDING_OPTIONS, SURFER_INTERVALS,
                      Settings, automatic_bounds, build_grid, extract_points,
                      infer_columns, read_table, write_grid)
from surfer_renderer import render


def round_outward(bounds):
    xmin, xmax, ymin, ymax = bounds
    return (10 * math.floor(xmin / 10), 10 * math.ceil(xmax / 10),
            10 * math.floor(ymin / 10), 10 * math.ceil(ymax / 10))


def padded_bounds(xyz, padding_percent=DEFAULT_PADDING_PERCENT):
    if padding_percent not in PADDING_OPTIONS:
        raise ValueError("边界留白请选择 5%、10%、15% 或 20%。")
    xmin, xmax, ymin, ymax = automatic_bounds(xyz)
    padding = (padding_percent / 100) * max(xmax - xmin, ymax - ymin)
    return round_outward((xmin-padding, xmax+padding, ymin-padding, ymax+padding)), padding


def write_points(path, points):
    with path.open("w", encoding="mbcs", errors="strict", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(["Drillhole Number", "Easting", "Northing", "Rockhead (mPD)"])
        for label, xyz in zip(points.ids, points.xyz):
            writer.writerow([label, *(format(value, ".15g") for value in xyz)])


def write_post_data(path, points):
    with path.open("w", encoding="mbcs", newline="") as stream:
        # Surfer 8 treats a quoted CSV cell as literal label text. An unquoted + is lost on import.
        writer = csv.writer(stream, quoting=csv.QUOTE_NONNUMERIC)
        writer.writerow(["Drillhole Number", "Easting", "Northing", "Elevation label"])
        for hole_id, (x, y, z) in zip(points.ids, points.xyz):
            elevation = float(format(z, ".15g"))
            if z > 0:
                elevation = format(z, "+.15g")
            elif z == 0:
                elevation = 0
            writer.writerow([hole_id, float(format(x, ".15g")), float(format(y, ".15g")), elevation])


def inspect_holes(layout, points):
    texts = [e.dxf.text for e in layout.query("TEXT")]
    missing = Counter(points.ids) - Counter(texts)
    if missing or len(texts) != 2 * len(points.ids):
        raise ValueError("请检查钻孔图中的孔号和标高数量。" + " ".join(missing))
    elevations = Counter(texts) - Counter(points.ids)
    positive = Counter(format(z, "+.15g") for z in points.xyz[:, 2] if z > 0)
    if Counter({s: n for s, n in elevations.items() if s.startswith("+")}) != positive:
        raise ValueError("钻孔图中的正标高与输入数据不一致，请检查标注。")
    strokes = list(layout.query("POLYLINE"))
    if len(strokes) != 2 * len(points.ids) or len(layout) != len(strokes) + len(texts):
        raise ValueError("钻孔图的十字符号或图层内容异常。")
    centers = [[], []]
    for stroke in strokes:
        if len(stroke.vertices) != 2:
            raise ValueError("钻孔图中存在意外的线形。")
        a, b = (v.dxf.location for v in stroke.vertices)
        if abs(a.x-b.x) < 1e-8:
            direction = 0
        elif abs(a.y-b.y) < 1e-8:
            direction = 1
        else:
            raise ValueError("钻孔符号的方向异常。")
        centers[direction].append(((a.x+b.x)/2, (a.y+b.y)/2))
    # Match one horizontal and one vertical stroke to every input coordinate.
    from scipy.spatial import cKDTree
    xy = points.xyz[:, :2]
    for group in centers:
        if len(group) != len(xy):
            raise ValueError("钻孔十字符号数量异常。")
        tree = cKDTree(group)
        if tree.query(xy)[0].max() > 1e-6:
            raise ValueError("钻孔图坐标与输入数据不一致。")
    box = bbox.extents(layout)
    return (box.extmin.x, box.extmax.x, box.extmin.y, box.extmax.y)


def preview(layouts, bounds, path):
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from ezdxf.addons.drawing import Frontend, RenderContext
    from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
    from ezdxf.addons.drawing.properties import LayoutProperties

    xmin, xmax, ymin, ymax = bounds
    scale = 8 / max(xmax-xmin, ymax-ymin)
    fig = Figure(figsize=((xmax-xmin)*scale, (ymax-ymin)*scale), dpi=200)
    FigureCanvasAgg(fig)
    ax = fig.add_axes((0, 0, 1, 1))
    backend = MatplotlibBackend(ax)
    for layout in layouts:
        prop = LayoutProperties.from_layout(layout)
        prop.set_colors("#ffffff", "#151515")
        Frontend(RenderContext(layout.doc), backend).draw_layout(layout, layout_properties=prop)
    ax.set_aspect("equal", adjustable="box")
    ax.set_xlim(xmin, xmax)
    ax.set_ylim(ymin, ymax)
    fig.savefig(path, facecolor="white")
    fig.clear()


def resolve_surfer_template(template_path=None):
    if template_path:
        p = Path(template_path).expanduser().resolve()
        return p if p.is_file() else None
    env_path = os.environ.get("ROCKHEAD_SURFER_TEMPLATE", "").strip()
    if env_path:
        p = Path(env_path).expanduser().resolve()
        if p.is_file():
            return p
    home = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parents[1]
    default_tpl = home / "templates" / "surfer_template.srf"
    return default_tpl if default_tpl.is_file() else None


def generate_surfer(source, output_root, settings=None, sheet=None, header_row=1, columns=None, progress=lambda msg: None,
                    *, padding_percent=DEFAULT_PADDING_PERCENT, interval=DEFAULT_SURFER_INTERVAL, template_path=None):
    if interval not in SURFER_INTERVALS:
        raise ValueError("等高距请选择 1 m 或 2 m。")
    template = resolve_surfer_template(template_path)
    if template is None:
        raise ValueError("缺少 Surfer 8 模板文件（templates/surfer_template.srf 或环境变量 ROCKHEAD_SURFER_TEMPLATE）。")
    source = Path(source).resolve()
    table = read_table(source, sheet, header_row)
    columns = columns or infer_columns(table.headers)
    points = extract_points(table, columns)
    bounds, padding = padded_bounds(points.xyz, padding_percent)
    # Keep paper symbol/text sizes constant in map units if an edge label needs more room.
    scale = max(bounds[1]-bounds[0], bounds[3]-bounds[2]) / 6
    root = Path(output_root).resolve()
    root.mkdir(parents=True, exist_ok=True)
    dest = root / (source.stem + f"_Surfer_{padding_percent}pct_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f"))
    # Surfer 8 writes DXF records in small blocks. Render locally before publishing to a removable drive.
    with TemporaryDirectory() as temporary, TemporaryDirectory(dir=root) as pending:
        work = Path(temporary) / "drawing"
        work.mkdir()
        grid = work / "rockhead_contours.grd"
        contours = work / "rockhead_contours.dxf"
        holes = work / "boreholes.dxf"
        png = work / "rockhead_contours.png"
        point_file = work / "input_points.csv"
        write_points(point_file, points)
        post_file = Path(temporary) / "post_labels.csv"
        write_post_data(post_file, points)
        for attempt in range(3):
            progress("正在按外扩范围计算岩面网格…" if not attempt else "正在为边缘标注加宽网格并重新出图…")
            x, y, z, model, outside = build_grid(points, Settings(interval=interval, nx=1000, ny=1000, bounds=bounds))
            write_grid(grid, x, y, z)
            zmin, zmax = float(np.min(z)), float(np.max(z))
            progress("Surfer 8 正在分别导出等高线图和钻孔图…")
            for previous in (contours, holes):
                previous.unlink(missing_ok=True)
            render(template, grid, post_file, contours, holes, bounds, zmin, zmax, scale, interval)
            hole_layout = ezdxf.readfile(holes).modelspace()
            footprint = inspect_holes(hole_layout, points)
            # Use exported symbol and text extents, with a small clearance beyond their ink.
            clearance = scale * 0.02
            left, right, bottom, top = footprint
            xmin, xmax, ymin, ymax = bounds
            wider = round_outward((min(xmin, left-clearance), max(xmax, right+clearance),
                                   min(ymin, bottom-clearance), max(ymax, top+clearance)))
            if wider == bounds:
                break
            bounds = wider
        else:
            raise ValueError("钻孔标注超出网格范围，请检查孔号长度和钻孔坐标。")
        contour_layout = ezdxf.readfile(contours).modelspace()
        contour_labels = list(contour_layout.query("TEXT"))
        lines = len(contour_layout.query("POLYLINE"))
        if len(contour_layout) != lines + len(contour_labels):
            raise ValueError("等高线图含有意外的实体。")
        if lines == 0:
            points.warnings.append(f"当前网格在 {interval:g} m 等高距下没有可绘制的等高线。")
        for entity in contour_labels:
            value = float(entity.dxf.text)
            if value % interval != 0 or not math.floor(zmin) <= value <= math.ceil(zmax):
                raise ValueError("等高线图含有意外的标注。")
        progress("正在核对两张 DXF 并生成叠合预览…")
        preview((contour_layout, hole_layout), bounds, png)
        grid.with_suffix(".grd.lvl").unlink(missing_ok=True)
        report = dict(version="1.2", renderer=f"Surfer 8 / {template.name}", source=str(source),
                      sheet=table.sheet, header_row=header_row, columns=columns, boreholes=len(points.ids),
                      interval=interval, grid_shape=[1000, 1000], bounds=bounds, padding_percent=padding_percent, initial_padding_m=padding,
                      borehole_drawing_extents=footprint, outside_hull_fraction=outside,
                      point_reproduction_max_error=model.max_point_error, warnings=points.warnings,
                      contour_polylines=lines, contour_labels=len(contour_labels), text_count=len(contour_labels)+2*len(points.ids),
                      dxf=str(dest/contours.name), boreholes_dxf=str(dest/holes.name),
                      preview=str(dest/png.name), output_dir=str(dest))
        (work / "run_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        staged = Path(pending) / "drawing"
        shutil.move(str(work), str(staged))
        staged.rename(dest)
    return report
