"""Excel/CSV -> ordinary linear Kriging -> contours -> georeferenced DXF.

All distances are in input map units. Elevations are supplied, never inferred.
The engine is independent of Surfer and does not require a Surfer installation.
"""
from __future__ import annotations

import csv
import hashlib
import io
import json
import math
import re
import struct
import sys
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable

import numpy as np
from scipy.linalg import solve
from scipy.spatial import ConvexHull, Delaunay
from scipy.spatial.distance import cdist
import contourpy
import ezdxf
from ezdxf.enums import TextEntityAlignment

VERSION = "1.2.0"
DEFAULT_PADDING_PERCENT = 10
PADDING_OPTIONS = (5, 10, 15, 20)
DEFAULT_SURFER_INTERVAL = 1
SURFER_INTERVALS = (1, 2)


class InputError(ValueError):
    pass


@dataclass
class Table:
    headers: list[str]
    rows: list[list]
    row_numbers: list[int]
    sheet: str
    header_row: int


@dataclass
class Points:
    ids: list[str]
    xyz: np.ndarray
    rows: list[int]
    warnings: list[str]


@dataclass
class Settings:
    interval: float = 0.5
    # Dense gridding smooths the representation without displacing contour lines.
    nx: int = 401
    ny: int = 401
    bounds: tuple[float, float, float, float] | None = None
    extent: str = "rectangle"  # screenshot workflow; optional convex-hull mask
    text_height: float = 0.0  # auto: equivalent to 4pt across a 6-inch map
    contour_z: bool = False  # reference DXF is planar; optional real elevations
    frame: bool = True

    def check(self):
        if not math.isfinite(self.interval) or self.interval <= 0:
            raise InputError("等高距必须是大于 0 的有限数字。")
        if not (10 <= self.nx <= 1200 and 10 <= self.ny <= 1200):
            raise InputError("X、Y 网格节点数须在 10–1200 之间。")
        if self.extent not in ("rectangle", "hull"):
            raise InputError("未知的出图范围模式。")
        if not math.isfinite(self.text_height) or self.text_height < 0:
            raise InputError("文字高度须为非负数（0 表示自动）。")
        if self.bounds is not None:
            a, b, c, d = self.bounds
            if not all(math.isfinite(v) for v in self.bounds) or a >= b or c >= d:
                raise InputError("范围须满足 Xmin < Xmax 且 Ymin < Ymax。")


def sheet_names(path: str | Path) -> list[str]:
    path = Path(path)
    if path.suffix.lower() == ".csv":
        return ["CSV"]
    if path.suffix.lower() == ".xls":
        import xlrd
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            return book.sheet_names()
        finally:
            book.release_resources()
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            return [sheet.title for sheet in book.worksheets]
        finally:
            book.close()
    raise InputError("支持 .xlsx、.xlsm、.xls、.csv 文件。")


def _table_rows(path, sheet, limit=None):
    path = Path(path)
    ext = path.suffix.lower()
    if ext == ".csv":
        raw = path.read_bytes()
        content = None
        encodings = ("utf-16",) if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else ("utf-8-sig", "gb18030", "cp1252")
        for encoding in encodings:
            try:
                content = raw.decode(encoding)
                break
            except UnicodeError:
                continue
        if content is None:
            raise InputError("无法识别 CSV 编码，请另存为 UTF-8 CSV。")
        try:
            dialect = csv.Sniffer().sniff(content[:8192], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = list(csv.reader(io.StringIO(content), dialect))
        selected = "CSV"
    elif ext == ".xls":
        import xlrd
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            tab = book.sheet_by_name(sheet) if sheet else book.sheet_by_index(0)
            selected = tab.name
            count = tab.nrows if limit is None else min(tab.nrows, limit)
            rows = [tab.row_values(i) for i in range(count)]
        finally:
            book.release_resources()
    elif ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            tab = book[sheet] if sheet else book.worksheets[0]
            selected = tab.title
            rows = [list(row) for row in tab.iter_rows(max_row=limit, values_only=True)]
        finally:
            book.close()
    else:
        raise InputError("支持 .xlsx、.xlsm、.xls、.csv 文件。")
    return selected, rows

def find_header(path, sheet):
    """Locate an unambiguous X/Y/elevation header near the top of a drillhole table."""
    _, rows = _table_rows(path, sheet, limit=30)
    for number, row in enumerate(rows[:30], start=1):
        columns = infer_columns([str(val) if val is not None else "" for val in row])
        if all(columns[key] is not None for key in ("x", "y", "z")):
            return number
    return None

def read_table(path: str | Path, sheet: str | None = None, header_row: int = 1) -> Table:
    if not 1 <= header_row <= 1000:
        raise InputError("表头行号须在 1–1000 之间。")
    selected, rows = _table_rows(path, sheet)
    if len(rows) <= header_row:
        raise InputError("表头后没有数据，请检查工作表与表头行号。")
    header = list(rows[header_row - 1])
    while header and header[-1] in (None, ""):
        header.pop()
    if len(header) < 3:
        raise InputError("至少需要 Easting、Northing、Rockhead 三列。")
    headers = [str(v).strip() if v is not None else f"未命名列 {i+1}" for i, v in enumerate(header)]
    data = [list(r) + [None] * max(0, len(headers) - len(r)) for r in rows[header_row:]]
    return Table(headers, data, list(range(header_row + 1, len(rows) + 1)), selected, header_row)


def infer_columns(headers: list[str]) -> dict[str, int | None]:
    """Only unique semantic matches are automatic; never guess X/Y by position."""
    normalized = [re.sub(r"[\s_()（）\-./]+", "", x).lower() for x in headers]
    patterns = {
        "id": lambda s: s in ("id", "bh", "hole", "编号", "孔号", "钻孔编号", "钻孔号")
        or "holeid" in s or "holen" in s or "drillholenumber" in s or "borehole" in s,
        "x": lambda s: s in ("x", "e", "xcoordinate", "x坐标", "东坐标", "东距") or "easting" in s,
        "y": lambda s: s in ("y", "n", "ycoordinate", "y坐标", "北坐标", "北距") or "northing" in s,
        "z": lambda s: s in ("z", "rl", "岩面标高", "岩面高程", "rockhead", "岩面水平")
        or (("rockhead" in s or "rocklevel" in s) and "depth" not in s),
    }
    result = {}
    for key, match in patterns.items():
        hits = [i for i, name in enumerate(normalized) if match(name)]
        result[key] = hits[0] if len(hits) == 1 else None
    return result


def extract_points(table: Table, columns: dict[str, int | None]) -> Points:
    selected = [columns.get(k) for k in ("x", "y", "z")]
    if any(i is None or not 0 <= i < len(table.headers) for i in selected):
        raise InputError("请选择 Easting、Northing 和 Rockhead 标高列。")
    if len(set(selected)) != 3 or columns.get("id") in selected:
        raise InputError("孔号、X、Y、标高必须选择不同列。")
    ids, xyz, source_rows, errors, notes = [], [], [], [], []
    seen_xy, seen_ids = {}, set()
    for row, number in zip(table.rows, table.row_numbers):
        if all(v is None or str(v).strip() == "" for v in row):
            continue
        label = str(row[columns["id"]]).strip() if columns.get("id") is not None else f"BH-{number}"
        if label in ("", "None"):
            errors.append(f"第 {number} 行：孔号为空")
            continue
        try:
            vals = []
            for i in selected:
                if isinstance(row[i], bool) or row[i] is None or str(row[i]).strip() == "":
                    raise ValueError()
                val = float(str(row[i]).strip().replace("−", "-"))
                if not math.isfinite(val):
                    raise ValueError()
                vals.append(val)
        except (ValueError, TypeError):
            errors.append(f"第 {number} 行 ({label})：坐标/标高不是有效数字；未缓存的 Excel 公式请先在 Excel 中重算并保存")
            continue
        key = tuple(vals[:2])
        if key in seen_xy:
            prior_id, prior_z, prior_row = seen_xy[key]
            if prior_z != vals[2]:
                errors.append(f"第 {number} 行 ({label}) 与第 {prior_row} 行 ({prior_id}) 坐标相同但标高冲突")
            else:
                notes.append(f"第 {number} 行与第 {prior_row} 行坐标、标高相同；合并计算，保留两个孔号标注。")
        if label in seen_ids:
            errors.append(f"第 {number} 行：孔号 {label} 重复，请检查数据")
        seen_xy[key] = (label, vals[2], number)
        seen_ids.add(label)
        ids.append(label)
        xyz.append(vals)
        source_rows.append(number)
    if errors:
        raise InputError("\n".join(errors[:15]) + (f"\n另有 {len(errors)-15} 项错误" if len(errors)>15 else ""))
    array = np.array(xyz, dtype=float).reshape(-1, 3)
    if len(seen_xy) < 3:
        raise InputError("至少需要 3 个坐标不同且不共线的有效钻孔。")
    if len(seen_xy) > 3000:
        raise InputError("本版全局 Kriging 支持最多 3000 个不同坐标；请按场地拆分数据。")
    centered = array[:, :2] - array[:, :2].mean(axis=0)
    if np.linalg.matrix_rank(centered) < 2:
        raise InputError("钻孔坐标共线，无法生成二维等高线。")
    if columns.get("id") is None:
        notes.append("未指定孔号列，使用 BH-Excel行号 作为标识。")
    return Points(ids, array, source_rows, notes)


class LinearKriging:
    """Ordinary point Kriging: gamma(h)=h, isotropic, zero nugget, no drift.

    Solve once for coefficients (symmetry) instead of solving weights per node.
    Translation/scaling improves numerical conditioning at large map coordinates.
    """
    def __init__(self, xyz: np.ndarray):
        _, indices = np.unique(xyz[:, :2], axis=0, return_index=True)
        data = xyz[np.sort(indices)]
        self.origin = data[:, :2].mean(axis=0)
        self.scale = float(np.max(np.ptp(data[:, :2], axis=0)))
        self.xy = (data[:, :2] - self.origin) / self.scale
        self.mean = float(np.mean(data[:, 2]))
        n = len(data)
        matrix = np.ones((n + 1, n + 1))
        matrix[:n, :n] = cdist(self.xy, self.xy)
        matrix[n, n] = 0
        try:
            self.coefficients = solve(matrix, np.r_[data[:, 2] - self.mean, 0.], assume_a="sym")
        except Exception as exc:
            raise InputError("Kriging 矩阵无法求解，请检查重复或极接近的孔位。") from exc
        fitted = self.predict(data[:, :2])
        self.max_point_error = float(np.max(np.abs(fitted - data[:, 2])))
        if not np.isfinite(fitted).all() or self.max_point_error > 1e-6:
            raise InputError("Kriging 回代误差超过 1e-6，请检查极接近或异常孔位。")

    def predict(self, xy: np.ndarray) -> np.ndarray:
        xy = np.asarray(xy, dtype=float)
        result = np.empty(len(xy))
        chunk = max(64, min(8192, 2_000_000 // len(self.xy)))
        for start in range(0, len(xy), chunk):
            distance = cdist((xy[start:start+chunk] - self.origin) / self.scale, self.xy)
            result[start:start+chunk] = distance @ self.coefficients[:-1] + self.coefficients[-1] + self.mean
        return result


def automatic_bounds(xyz: np.ndarray):
    xmin, ymin = xyz[:, :2].min(axis=0)
    xmax, ymax = xyz[:, :2].max(axis=0)
    return tuple(float(v) for v in (xmin, xmax, ymin, ymax))


def build_grid(points: Points, settings: Settings):
    settings.check()
    bounds = settings.bounds or automatic_bounds(points.xyz)
    xmin, xmax, ymin, ymax = bounds
    inside = ((points.xyz[:, 0] >= xmin) & (points.xyz[:, 0] <= xmax)
              & (points.xyz[:, 1] >= ymin) & (points.xyz[:, 1] <= ymax))
    if not inside.all():
        raise InputError("指定范围排除了部分钻孔；请扩大范围或先明确筛选输入数据。")
    x = np.linspace(xmin, xmax, settings.nx)
    y = np.linspace(ymin, ymax, settings.ny)
    gx, gy = np.meshgrid(x, y)
    xy = np.column_stack([gx.ravel(), gy.ravel()])
    model = LinearKriging(points.xyz)
    z = model.predict(xy).reshape(len(y), len(x))
    inside_hull = Delaunay(points.xyz[:, :2]).find_simplex(xy) >= 0
    if settings.extent == "hull":
        z = np.where(inside_hull.reshape(z.shape), z, np.nan)
    if not np.isfinite(z).any():
        raise InputError("网格范围内没有有效节点，请增加网格密度或检查边界。")
    return x, y, z, model, float(np.mean(~inside_hull))


def contour_lines(x, y, z, interval):
    low, high = float(np.nanmin(z)), float(np.nanmax(z))
    first = math.ceil((low - 1e-10) / interval)
    last = math.floor((high + 1e-10) / interval)
    if last - first > 2000:
        raise InputError("等高线级别超过 2000；请增大等高距或检查异常标高。")
    generator = contourpy.contour_generator(x=x, y=y, z=np.ma.masked_invalid(z), name="serial", corner_mask=False)
    lines = []
    for i in range(first, last + 1):
        level = float(i * interval)
        for line in generator.lines(level):
            if len(line) >= 2 and np.linalg.norm(np.diff(line, axis=0), axis=1).sum() > 1e-8:
                lines.append((level, line))
    return lines


def borehole_annotations(points: Points, height: float, bounds):
    """Keep hole ID above level; move a crowded pair together with a leader."""
    xmin,xmax,ymin,ymax = bounds
    result, occupied = [], []
    offsets = [(0,0)] + [(dx,dy) for radius in (3.5,6,9,13,18)
                         for dx,dy in ((radius,0),(-radius,0),(0,radius),(0,-radius),
                                       (radius,radius),(-radius,radius),(radius,-radius),(-radius,-radius))]
    for label,(px,py,pz) in zip(points.ids,points.xyz):
        width = height * max(len(label),len(f"{pz:.2f}")) * .7
        best = None
        for dx,dy in offsets:
            tx,ty = px+dx*height,py+dy*height
            box = (tx-width/2-height*.4,ty-height*2.4,tx+width/2+height*.4,ty+height*2.4)
            if box[0]<xmin or box[2]>xmax or box[1]<ymin or box[3]>ymax:
                continue
            overlap=sum(max(0,min(box[2],b[2])-max(box[0],b[0]))*max(0,min(box[3],b[3])-max(box[1],b[1])) for b in occupied)
            # Avoid displacing labels onto any other hole marker.
            overlap += height**2 * 30 * sum(box[0]<x<box[2] and box[1]<y<box[3] and (x!=px or y!=py) for x,y,_ in points.xyz)
            score=overlap*100 + math.hypot(dx,dy)
            if best is None or score<best[0]:best=(score,tx,ty,box)
            if overlap==0:break
        if best is None:
            tx,ty=px,py
            box=(tx-width/2,ty-height*2.4,tx+width/2,ty+height*2.4)
        else:
            _,tx,ty,box=best
        result.append((float(tx),float(ty)))
        occupied.append(box)
    return result,occupied


def label_positions(lines, points: Points, height: float, bounds, occupied=None):
    """Place editable labels along curves; preserve continuous DXF polylines."""
    labels, occupied = [], list(occupied or [])
    xmin, xmax, ymin, ymax = bounds
    for px, py, _ in points.xyz:
        occupied.append((px - height*5, py - height*3, px + height*5, py + height*3))
    for level, line in sorted(lines, key=lambda item: -len(item[1])):
        length = np.r_[0, np.cumsum(np.linalg.norm(np.diff(line, axis=0), axis=1))]
        text = f"{level:g}"
        width = height * max(2.5, len(text)*0.65)
        if length[-1] < width*2:
            continue
        # One label per ~1/3 map width, minimum one on a sufficiently long segment.
        count = max(1, int(length[-1] / max((xmax-xmin)/3, width*8)))
        for fraction in np.linspace(.18, .82, min(count*4, 28)):
            d = fraction * length[-1]
            px, py = [float(np.interp(d, length, line[:, k])) for k in range(2)]
            if not (xmin+width/2 < px < xmax-width/2 and ymin+height*2 < py < ymax-height*2):
                continue
            box = (px-width*.65, py-height*1.3, px+width*.65, py+height*1.3)
            if any(box[0]<b[2] and box[2]>b[0] and box[1]<b[3] and box[3]>b[1] for b in occupied):
                continue
            p0 = np.array([np.interp(max(0,d-height), length, line[:,k]) for k in range(2)])
            p1 = np.array([np.interp(min(length[-1],d+height), length, line[:,k]) for k in range(2)])
            angle = math.degrees(math.atan2(*(p1-p0)[::-1]))
            if angle > 90: angle -= 180
            if angle < -90: angle += 180
            labels.append((text, px, py, angle, level))
            occupied.append(box)
            count -= 1
            if count <= 0:
                break
    return labels


def write_grid(path: Path, x, y, z):
    """Surfer 7 binary, no rotation, rows in increasing Northing order."""
    blank = 1.70141e38
    values = np.where(np.isfinite(z), z, blank).astype("<f8")
    with path.open("wb") as stream:
        stream.write(struct.pack("<4sii", b"DSRB", 4, 1))
        stream.write(struct.pack("<4si", b"GRID", 72))
        dx = (x[-1] - x[0]) / (len(x) - 1)
        dy = (y[-1] - y[0]) / (len(y) - 1)
        stream.write(struct.pack("<ii8d", len(y), len(x), x[0], y[0], dx, dy,
                                 float(np.nanmin(z)), float(np.nanmax(z)), 0., blank))
        stream.write(struct.pack("<4si", b"DATA", values.nbytes))
        stream.write(values.tobytes())


def nice_tick(span):
    raw = span/10
    exponent = 10**math.floor(math.log10(raw))
    return next(m*exponent for m in (1,2,5,10) if m*exponent >= raw)


def write_dxf(path, lines, points, labels, settings, bounds, height, annotations=None):
    # R12 ASCII is compatible with the tutorial's Release 13 or earlier export.
    doc = ezdxf.new("R12")
    doc.styles.new("RH_ARIAL", dxfattribs={"font": "arial.ttf"})
    for name, color in (("RH_CONTOUR", 7), ("RH_INDEX", 7), ("RH_LABEL", 7),
                        ("BH_SYMBOL", 1), ("BH_ID", 7), ("BH_LEVEL", 3), ("BH_LEADER", 8), ("MAP_FRAME", 8)):
        doc.layers.new(name, dxfattribs={"color": color})
    msp = doc.modelspace()
    for level, line in lines:
        major = abs(level/(settings.interval*5) - round(level/(settings.interval*5))) < 1e-7
        closed = bool(np.linalg.norm(line[0]-line[-1]) < 1e-7)
        vertices = line[:-1] if closed else line
        attrs = {"layer": "RH_INDEX" if major else "RH_CONTOUR"}
        if settings.contour_z:
            msp.add_polyline3d([(float(px),float(py),level) for px,py in vertices], close=closed, dxfattribs=attrs)
        else:
            msp.add_polyline2d(vertices.tolist(), close=closed, dxfattribs=attrs)
    def text(value, pos, layer, align=TextEntityAlignment.MIDDLE_CENTER, angle=0, size=height):
        e = msp.add_text(value, dxfattribs={"height":size,"layer":layer,"style":"RH_ARIAL","rotation":angle})
        e.set_placement(pos, align=align)
    for value, px, py, angle, level in labels:
        text(value, (px,py, level if settings.contour_z else 0), "RH_LABEL", angle=angle)
    annotations=annotations or [(float(p[0]),float(p[1])) for p in points.xyz]
    for label, (px,py,pz), (tx,ty) in zip(points.ids, points.xyz, annotations):
        z = float(pz) if settings.contour_z else 0.
        radius = height*.9
        msp.add_line((px-radius,py,z),(px+radius,py,z),dxfattribs={"layer":"BH_SYMBOL"})
        msp.add_line((px,py-radius,z),(px,py+radius,z),dxfattribs={"layer":"BH_SYMBOL"})
        if math.hypot(tx-px,ty-py)>height:
            msp.add_line((px,py,z),(tx,ty,z),dxfattribs={"layer":"BH_LEADER"})
        text(label,(tx,ty+height*1.4,z),"BH_ID")
        text(f"{pz:.2f}",(tx,ty-height*1.4,z),"BH_LEVEL")
    xmin,xmax,ymin,ymax = bounds
    if settings.frame:
        msp.add_polyline2d([(xmin,ymin),(xmax,ymin),(xmax,ymax),(xmin,ymax)],close=True,dxfattribs={"layer":"MAP_FRAME"})
        step = nice_tick(max(xmax-xmin,ymax-ymin))
        for px in np.arange(math.ceil(xmin/step)*step,xmax+step*1e-8,step):
            msp.add_line((px,ymin),(px,ymin-height*.6),dxfattribs={"layer":"MAP_FRAME"})
            text(f"{px:g}",(px,ymin-height*2.5,0),"MAP_FRAME",size=height*1.2)
        for py in np.arange(math.ceil(ymin/step)*step,ymax+step*1e-8,step):
            msp.add_line((xmin,py),(xmin-height*.6,py),dxfattribs={"layer":"MAP_FRAME"})
            text(f"{py:g}",(xmin-height*2.5,py,0),"MAP_FRAME",angle=90,size=height*1.2)
    doc.set_modelspace_vport(height=(ymax-ymin)*1.2, center=((xmin+xmax)/2,(ymin+ymax)/2))
    doc.saveas(path)
    check = ezdxf.readfile(path)
    audit = check.audit()
    if audit.has_errors:
        raise RuntimeError("生成的 DXF 校验未通过。")
    return len(check.modelspace())


def preview_png(path, lines, points, labels, bounds, height, settings, annotations=None):
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.ticker import ScalarFormatter, MultipleLocator
    fig = Figure(figsize=(10,9), dpi=150, facecolor="white")
    FigureCanvasAgg(fig)
    ax = fig.add_subplot(111)
    for level, line in lines:
        major = abs(level/(settings.interval*5) - round(level/(settings.interval*5))) < 1e-7
        ax.plot(line[:,0],line[:,1],color="#354956",linewidth=.85 if major else .45)
    for value,px,py,angle,_ in labels:
        ax.text(px,py,value,fontsize=6,rotation=angle,ha="center",va="center",color="#1c3544",
                bbox={"facecolor":"white","edgecolor":"none","pad":.3})
    annotations=annotations or [(float(p[0]),float(p[1])) for p in points.xyz]
    for label,(px,py,pz),(tx,ty) in zip(points.ids,points.xyz,annotations):
        ax.plot(px,py,"+",color="#ba5336",markersize=4,markeredgewidth=.7)
        if math.hypot(tx-px,ty-py)>height:ax.plot([px,tx],[py,ty],color="#90a1a7",linewidth=.4)
        ax.text(tx,ty+height*1.4,label,ha="center",va="center",fontsize=5.5,
                bbox={"facecolor":"white","edgecolor":"none","pad":.1})
        ax.text(tx,ty-height*1.4,f"{pz:.2f}",ha="center",va="center",fontsize=5.5,color="#256c60",
                bbox={"facecolor":"white","edgecolor":"none","pad":.1})
    xmin,xmax,ymin,ymax = bounds
    ax.set(xlim=(xmin,xmax),ylim=(ymin,ymax),xlabel="Easting",ylabel="Northing",aspect="equal")
    for axis in (ax.xaxis,ax.yaxis):
        axis.set_major_formatter(ScalarFormatter(useOffset=False))
        axis.get_major_formatter().set_scientific(False)
        axis.set_major_locator(MultipleLocator(nice_tick(max(xmax-xmin,ymax-ymin))))
    ax.tick_params(labelsize=7)
    ax.set_title("ROCKHEAD CONTOURS",loc="left",fontsize=16,fontweight="bold",pad=22)
    ax.text(0,1.018,f"{len(points.ids)} boreholes  |  Interval {settings.interval:g}  |  Ordinary linear Kriging",
            transform=ax.transAxes,fontsize=8,color="#526670")
    mode = "Rectangle (includes extrapolation)" if settings.extent=="rectangle" else "Inside borehole convex hull"
    fig.text(.13,.035,mode+". Coordinates and elevations in source units.",fontsize=8,color="#526670")
    fig.subplots_adjust(left=.13,right=.96,top=.89,bottom=.11)
    fig.savefig(path)


def generate(source: str | Path, output_root: str | Path, settings: Settings | None = None,
             sheet: str | None = None, header_row: int = 1, columns: dict | None = None,
             progress: Callable[[str],None] = lambda _: None) -> dict:
    settings = settings or Settings()
    settings.check()
    source = Path(source).resolve()
    progress("读取并校验输入数据…")
    table = read_table(source, sheet, header_row)
    columns = columns or infer_columns(table.headers)
    points = extract_points(table, columns)
    progress(f"计算 {len(points.ids)} 个钻孔的 Kriging 网格…")
    x,y,z,model,outside = build_grid(points,settings)
    bounds = (float(x[0]),float(x[-1]),float(y[0]),float(y[-1]))
    progress("生成等高线和自动标注…")
    lines = contour_lines(x,y,z,settings.interval)
    height = settings.text_height or max(x[-1]-x[0],y[-1]-y[0]) / 108
    annotations,occupied = borehole_annotations(points,height,bounds)
    labels = label_positions(lines,points,height,bounds,occupied)
    notes = list(points.warnings)
    if settings.extent == "rectangle" and outside > 0:
        notes.append(f"矩形网格中 {outside:.1%} 节点在钻孔凸包以外，属于外推；与教程矩形出图方式一致。")
    if not lines:
        notes.append("当前标高范围及等高距未产生等高线；输出保留钻孔与边框。")
    notes.append("采用高密度网格改善线条平滑度；不复刻 Surfer 8 的 High 曲线平滑及手动标签位置。")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    dest = Path(output_root).resolve() / f"{source.stem}_RH_{timestamp}"
    dest.mkdir(parents=True, exist_ok=False)
    stem = "rockhead_contours"
    try:
        progress("写入 DXF、Surfer 网格和预览图…")
        write_grid(dest/(stem+".grd"),x,y,z)
        entities = write_dxf(dest/(stem+".dxf"),lines,points,labels,settings,bounds,height,annotations)
        preview_png(dest/(stem+".png"),lines,points,labels,bounds,height,settings,annotations)
        with (dest/"input_points.csv").open("w",encoding="utf-8-sig",newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["Drillhole Number","Easting","Northing","Rockhead (source units)","Source row"])
            for label,xyz,row in zip(points.ids,points.xyz,points.rows): writer.writerow([label,*xyz,row])
        report = {
            "version":VERSION,"source":str(source),"source_sha256":hashlib.sha256(source.read_bytes()).hexdigest(),
            "sheet":table.sheet,"header_row":header_row,"columns":{k:table.headers[v] if v is not None else None for k,v in columns.items()},
            "settings":asdict(settings),"effective_bounds":bounds,"text_height":height,
            "method":{"kriging":"ordinary point","variogram":"linear gamma(h)=h","nugget":0,"drift":"none","anisotropy":1,"search":"all unique points"},
            "boreholes":len(points.ids),"grid_range":[float(np.nanmin(z)),float(np.nanmax(z))],
            "point_reproduction_max_error":model.max_point_error,"outside_hull_fraction":outside,
            "contour_segments":len(lines),"contour_labels":len(labels),"dxf_entities":entities,
            "dxf_format":"R12 ASCII","dxf_coordinate_units":"input coordinates unchanged; no reprojection or unit conversion",
            "dxf":str(dest/(stem+".dxf")),"preview":str(dest/(stem+".png")),"output_dir":str(dest),"notes":notes,
        }
        (dest/"run_report.json").write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
        (dest/"生成说明.txt").write_text(
            f"Rockhead Contour {VERSION}\n输入：{source.name}\n钻孔：{len(points.ids)}\n"
            f"等高距：{settings.interval:g}\n网格：{len(x)} × {len(y)}\n"
            f"X：{x[0]} 至 {x[-1]}\nY：{y[0]} 至 {y[-1]}\n"
            f"标高：{np.nanmin(z):.4f} 至 {np.nanmax(z):.4f}\n"
            f"输出为 R12 ASCII DXF；使用输入真实坐标，无平移/缩放/坐标转换。\n"
            f"等高线实体 Z：{'实际等高线标高' if settings.contour_z else '0（平面图）'}\n"
            "RH_CONTOUR/RH_INDEX：等高线；RH_LABEL：线标高；BH_SYMBOL：孔位；BH_ID：孔号；BH_LEVEL：岩面标高；BH_LEADER：移位标签引线；MAP_FRAME：坐标边框。\n"
            "每次生成新文件夹，不覆盖旧成果。自动标签可在 CAD 中继续移动；短线/拥挤区域可能没有标签。\n\n"
            + "\n".join(notes),encoding="utf-8")
        progress("完成")
        return report
    except Exception:
        (dest/"FAILED.txt").write_text("本次生成未完成，不应使用此目录中的部分成果。",encoding="utf-8")
        raise


def cli():
    import argparse
    parser = argparse.ArgumentParser(description="Rockhead Excel/CSV to DXF")
    parser.add_argument("input")
    parser.add_argument("--out",default="outputs")
    parser.add_argument("--interval", type=float, help="Contour interval in metres (1 or 2 with --surfer, default 1)")
    parser.add_argument("--nx",type=int,default=401)
    parser.add_argument("--ny",type=int,default=401)
    parser.add_argument("--bounds",type=float,nargs=4,metavar=("XMIN","XMAX","YMIN","YMAX"))
    parser.add_argument("--hull",action="store_true")
    parser.add_argument("--3d",dest="three_d",action="store_true")
    parser.add_argument("--sheet")
    parser.add_argument("--surfer",action="store_true",help="Render co-registered dual DXFs with Surfer 8 template")
    parser.add_argument("--template",help="Path to a Surfer 8 .srf style template (used with --surfer)")
    parser.add_argument("--padding-percent", type=int, choices=PADDING_OPTIONS,
                        help="Per-side margin as a percent of the site long side (--surfer)")
    parser.add_argument("--header-row",type=int,default=1)
    parser.add_argument("--columns",help="1-based ID,X,Y,Z columns, e.g. 1,2,3,4; ID=0 for generated IDs")
    args=parser.parse_args()
    columns=None
    if args.columns:
        vals=[int(v)-1 for v in args.columns.split(",")]
        if len(vals)!=4: parser.error("--columns requires ID,X,Y,Z")
        columns=dict(zip(("id","x","y","z"),[v if v>=0 else None for v in vals]))
    if args.padding_percent is not None and not args.surfer:
        parser.error("--padding-percent requires --surfer")
    if args.surfer:
        from surfer_mode import generate_surfer
        interval = DEFAULT_SURFER_INTERVAL if args.interval is None else args.interval
        if interval not in SURFER_INTERVALS:
            parser.error("--surfer --interval must be 1 or 2 metres")
        report=generate_surfer(args.input,args.out,sheet=args.sheet,header_row=args.header_row,
                               columns=columns,progress=print,interval=int(interval),
                               padding_percent=args.padding_percent or DEFAULT_PADDING_PERCENT,
                               template_path=args.template)
    else:
        settings=Settings(interval=Settings.interval if args.interval is None else args.interval,
                          nx=args.nx,ny=args.ny,bounds=tuple(args.bounds) if args.bounds else None,
                          extent="hull" if args.hull else "rectangle",contour_z=args.three_d)
        report=generate(args.input,args.out,settings,args.sheet,args.header_row,columns,print)
    print(report["dxf"])
    if args.surfer:
        print(report["boreholes_dxf"])


if __name__ == "__main__":
    cli()
