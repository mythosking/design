from __future__ import annotations

import json
import math
from datetime import date
from pathlib import Path
from typing import Iterable

import ezdxf
import pandas as pd
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


ROOT = Path(__file__).resolve().parents[1]
SPEC_PATH = ROOT / "data" / "prototype_spec.json"
OUT_ROOT = ROOT / "deliverables" / "v1.0"


def load_spec() -> dict:
    return json.loads(SPEC_PATH.read_text(encoding="utf-8"))


def ensure_dirs() -> dict[str, Path]:
    paths = {
        "root": OUT_ROOT,
        "csv": OUT_ROOT / "csv",
        "xlsx": OUT_ROOT / "xlsx",
        "dxf": OUT_ROOT / "dxf",
        "pdf": OUT_ROOT / "pdf",
        "cad": OUT_ROOT / "cad",
        "docs": OUT_ROOT / "docs",
    }
    for path in paths.values():
        path.mkdir(parents=True, exist_ok=True)
    return paths


def mm_to_m(length_mm: float) -> float:
    return length_mm / 1000.0


def polygon_area(points: list[list[float]]) -> float:
    area = 0.0
    for i, (x1, y1) in enumerate(points):
        x2, y2 = points[(i + 1) % len(points)]
        area += x1 * y2 - x2 * y1
    return abs(area) / 2.0


def slot_area(length_mm: float, width_mm: float) -> float:
    rect_len = max(length_mm - width_mm, 0)
    radius = width_mm / 2.0
    return rect_len * width_mm + math.pi * radius * radius


def plate_outline_area_mm2(plate: dict) -> float:
    if plate["shape"] == "rect":
        return plate["width_mm"] * plate["height_mm"]
    if plate["shape"] == "polygon":
        return polygon_area(plate["points_mm"])
    raise ValueError(f"Unsupported shape: {plate['shape']}")


def plate_hole_area_mm2(plate: dict) -> float:
    total = 0.0
    for hole in plate["holes"]:
        if hole["type"] == "circle":
            radius = hole["diameter_mm"] / 2.0
            total += math.pi * radius * radius
        elif hole["type"] == "slot":
            total += slot_area(hole["length_mm"], hole["width_mm"])
        else:
            raise ValueError(f"Unsupported hole type: {hole['type']}")
    return total


def build_member_rows(spec: dict) -> list[dict]:
    profiles = {profile["profile_id"]: profile for profile in spec["profiles"]}
    rows = []
    for member in spec["members"]:
        profile = profiles[member["profile_id"]]
        stock_length_m = mm_to_m(member["length_mm"])
        unit_weight = round(profile["weight_kg_per_m"] * stock_length_m, 3)
        unit_cost = round(profile["unit_cost_cny_per_m"] * stock_length_m, 2)
        rows.append(
            {
                "part_no": member["part_no"],
                "name": member["name"],
                "category": "铝型材",
                "material": profile["material"],
                "profile": profile["name"],
                "length_mm": member["length_mm"],
                "qty": member["qty"],
                "unit_weight_kg": unit_weight,
                "total_weight_kg": round(unit_weight * member["qty"], 3),
                "unit_cost_cny": unit_cost,
                "total_cost_cny": round(unit_cost * member["qty"], 2),
                "module": member["module"],
                "shared_with_bike": "是" if member["shared_with_bike"] else "否",
                "notes": member["hole_schedule"],
            }
        )
    return rows


def build_panel_rows(spec: dict) -> list[dict]:
    rows = []
    for panel in spec["panels"]:
        rows.append(
            {
                "part_no": panel["part_no"],
                "name": panel["name"],
                "category": "甲板",
                "material": panel["material"],
                "profile": "-",
                "length_mm": panel["length_mm"],
                "qty": panel["qty"],
                "unit_weight_kg": panel["weight_kg_each"],
                "total_weight_kg": round(panel["weight_kg_each"] * panel["qty"], 3),
                "unit_cost_cny": panel["unit_cost_cny"],
                "total_cost_cny": round(panel["unit_cost_cny"] * panel["qty"], 2),
                "module": "甲板模块",
                "shared_with_bike": "否",
                "notes": f"{panel['width_mm']} x {panel['length_mm']} x {panel['thickness_mm']} mm",
            }
        )
    return rows


def build_plate_rows(spec: dict) -> list[dict]:
    rows = []
    for plate in spec["plates"]:
        outline_area = plate_outline_area_mm2(plate)
        net_area = outline_area - plate_hole_area_mm2(plate)
        thickness = plate["thickness_mm"]
        volume_cm3 = net_area * thickness / 1000.0
        unit_weight = round(volume_cm3 * 2.70 / 1000.0, 3)
        unit_cost = round(unit_weight * 38 + 12, 2)
        rows.append(
            {
                "part_no": plate["part_no"],
                "name": plate["name"],
                "category": "板件",
                "material": plate["material"],
                "profile": f"{plate['thickness_mm']} mm",
                "length_mm": round(math.sqrt(outline_area), 1),
                "qty": plate["qty"],
                "unit_weight_kg": unit_weight,
                "total_weight_kg": round(unit_weight * plate["qty"], 3),
                "unit_cost_cny": unit_cost,
                "total_cost_cny": round(unit_cost * plate["qty"], 2),
                "module": "板件库",
                "shared_with_bike": "是" if plate["part_no"] in {"PL-006", "PL-007", "PL-008", "PL-009"} else "否",
                "notes": plate["usage"],
            }
        )
    return rows


def build_standard_rows(spec: dict) -> list[dict]:
    rows = []
    for item in spec["standard_parts"]:
        rows.append(
            {
                "part_no": item["part_no"],
                "name": item["name"],
                "category": item["category"],
                "material": "-",
                "profile": item["spec"],
                "length_mm": "-",
                "qty": item["qty"],
                "unit_weight_kg": item["unit_weight_kg"],
                "total_weight_kg": round(item["unit_weight_kg"] * item["qty"], 3),
                "unit_cost_cny": item["unit_cost_cny"],
                "total_cost_cny": round(item["unit_cost_cny"] * item["qty"], 2),
                "module": item["category"],
                "shared_with_bike": "是" if item["category"] in {"轮组", "童车专用"} else "否",
                "notes": item["spec"],
            }
        )
    return rows


def build_bom(spec: dict) -> pd.DataFrame:
    rows = build_member_rows(spec) + build_panel_rows(spec) + build_plate_rows(spec) + build_standard_rows(spec)
    return pd.DataFrame(rows)


def build_parameters(spec: dict) -> pd.DataFrame:
    rows = []
    for key, value in spec["parameters"].items():
        rows.append({"parameter": key, "value": value})
    return pd.DataFrame(rows)


def build_cut_list(spec: dict) -> pd.DataFrame:
    rows = []
    for member in spec["members"]:
        rows.append(
            {
                "part_no": member["part_no"],
                "name": member["name"],
                "profile_id": member["profile_id"],
                "length_mm": member["length_mm"],
                "qty": member["qty"],
                "module": member["module"],
                "end_process": member["end_process"],
                "hole_schedule_id": member["hole_schedule_id"],
                "hole_schedule": member["hole_schedule"],
                "shared_with_bike": "是" if member["shared_with_bike"] else "否",
            }
        )
    return pd.DataFrame(rows)


def build_fastener_matrix(spec: dict) -> pd.DataFrame:
    rows = []
    for node in spec["fastener_nodes"]:
        rows.append(
            {
                "node_id": node["node_id"],
                "location": node["location"],
                "fastener": node["fastener"],
                "qty_per_node": node["qty_per_node"],
                "node_count": node["node_count"],
                "total_qty": node["qty_per_node"] * node["node_count"],
                "notes": node["notes"],
            }
        )
    return pd.DataFrame(rows)


def build_procurement_table(spec: dict) -> pd.DataFrame:
    return pd.DataFrame(spec["procurement_notes"])


def build_plate_catalog(spec: dict) -> pd.DataFrame:
    rows = []
    for plate in spec["plates"]:
        if plate["shape"] == "rect":
            envelope = f"{plate['width_mm']} x {plate['height_mm']}"
        else:
            xs = [point[0] for point in plate["points_mm"]]
            ys = [point[1] for point in plate["points_mm"]]
            envelope = f"{max(xs) - min(xs)} x {max(ys) - min(ys)}"
        rows.append(
            {
                "part_no": plate["part_no"],
                "name": plate["name"],
                "material": plate["material"],
                "thickness_mm": plate["thickness_mm"],
                "qty": plate["qty"],
                "envelope_mm": envelope,
                "hole_count": len(plate["holes"]),
                "usage": plate["usage"],
            }
        )
    return pd.DataFrame(rows)


def build_subassembly_table() -> pd.DataFrame:
    return pd.DataFrame(
        [
            {"subassembly": "SA-01 左/右侧边框", "core_parts": "EX-01, EX-02, PL-001, PL-002", "outputs": "双4040叠梁主承力侧框"},
            {"subassembly": "SA-02 前桥转向模块", "core_parts": "EX-03, EX-09, PL-003, PL-004, PL-005, PL-006, SP-005, SP-006", "outputs": "第五轮转向桥"},
            {"subassembly": "SA-03 后桥驻车模块", "core_parts": "EX-03, PL-003, PL-007, PL-010, PL-011", "outputs": "固定后桥 + 驻车锁"},
            {"subassembly": "SA-04 甲板/侧框模块", "core_parts": "EX-04, EX-07, EX-08, PN-01, PN-02, PL-012, PL-013, SP-017, SP-021", "outputs": "货斗 / 平板切换界面"},
            {"subassembly": "SA-05 童车重构模块", "core_parts": "EX-05, EX-06, EX-09, EX-10, EX-11, PL-006, PL-007, PL-008, PL-009", "outputs": "20寸单速儿童脚踏车"},
        ]
    )


def build_drawing_index(paths: dict[str, Path]) -> pd.DataFrame:
    rows = []
    for category, folder in [("PDF", "pdf"), ("DXF", "dxf"), ("CAD", "cad"), ("DOC", "docs")]:
        for path in sorted(paths[folder].glob("*")):
            rows.append({"category": category, "file_name": path.name, "relative_path": path.relative_to(paths["root"]).as_posix()})
    return pd.DataFrame(rows)


def build_weight_cost_summary(bom: pd.DataFrame) -> pd.DataFrame:
    summary = bom.groupby("category", dropna=False).agg(
        total_weight_kg=("total_weight_kg", "sum"),
        total_cost_cny=("total_cost_cny", "sum"),
    )
    summary = summary.reset_index()
    grand_total = pd.DataFrame(
        [
            {
                "category": "总计",
                "total_weight_kg": round(summary["total_weight_kg"].sum(), 3),
                "total_cost_cny": round(summary["total_cost_cny"].sum(), 2),
            }
        ]
    )
    return pd.concat([summary, grand_total], ignore_index=True)


def build_mode_weight_table(bom: pd.DataFrame) -> pd.DataFrame:
    part_lookup = bom.set_index("part_no")
    operational_parts = {
        "EX-01": 4, "EX-02": 4, "EX-03": 2, "EX-04": 1, "EX-07": 2, "EX-08": 4,
        "EX-09": 2, "EX-10": 2, "EX-11": 1,
        "PN-01": 1, "PN-02": 1,
        "PL-001": 8, "PL-002": 4, "PL-003": 8, "PL-004": 1, "PL-005": 1, "PL-006": 2, "PL-007": 2,
        "PL-010": 2, "PL-011": 2, "PL-012": 4, "PL-013": 4,
        "SP-001": 2, "SP-002": 2, "SP-003": 4, "SP-004": 4, "SP-005": 1, "SP-006": 1,
        "SP-017": 1, "SP-018": 1, "SP-019": 1, "SP-020": 8, "SP-021": 1, "SP-022": 1,
    }
    bike_parts = {
        "EX-01": 1, "EX-02": 1, "EX-05": 1, "EX-06": 2, "EX-09": 2, "EX-10": 2, "EX-11": 1,
        "PL-003": 4, "PL-006": 2, "PL-007": 2, "PL-008": 2, "PL-009": 2,
        "SP-001": 1, "SP-002": 1, "SP-003": 2, "SP-004": 2,
        "SP-007": 1, "SP-008": 1, "SP-009": 1, "SP-010": 1, "SP-011": 1, "SP-012": 1,
        "SP-013": 1, "SP-014": 1, "SP-015": 1, "SP-016": 1,
    }
    bridge_parts = {
        "EX-03": 2, "PL-004": 1, "PL-005": 1, "PL-006": 2, "PL-007": 2,
        "SP-001": 2, "SP-002": 2, "SP-005": 1, "SP-006": 1,
    }
    rows = []
    for mode, part_qty_map in [
        ("露营车整车", operational_parts),
        ("桥模块组", bridge_parts),
        ("儿童车模式", bike_parts),
    ]:
        total_weight = 0.0
        total_cost = 0.0
        for part_no, qty_used in part_qty_map.items():
            if part_no not in part_lookup.index:
                continue
            total_weight += float(part_lookup.loc[part_no, "unit_weight_kg"]) * qty_used
            total_cost += float(part_lookup.loc[part_no, "unit_cost_cny"]) * qty_used
        rows.append(
            {
                "mode": mode,
                "estimated_weight_kg": round(total_weight, 3),
                "estimated_cost_cny": round(total_cost, 2),
            }
        )
    return pd.DataFrame(rows)


def build_onshape_variables(spec: dict) -> pd.DataFrame:
    return pd.DataFrame(spec["onshape_guidance"]["variables"])


def save_tables(paths: dict[str, Path], tables: dict[str, pd.DataFrame]) -> None:
    for name, frame in tables.items():
        frame.to_csv(paths["csv"] / f"{name}.csv", index=False, encoding="utf-8-sig")

    workbook_path = paths["xlsx"] / "FoldingWagon_V1_DataPack.xlsx"
    with pd.ExcelWriter(workbook_path, engine="openpyxl") as writer:
        for name, frame in tables.items():
            frame.to_excel(writer, sheet_name=name[:31], index=False)

    wb = load_workbook(workbook_path)
    for sheet in wb.worksheets:
        for column_cells in sheet.columns:
            length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells)
            sheet.column_dimensions[column_cells[0].column_letter].width = min(max(length + 2, 12), 48)
    wb.save(workbook_path)


def rect_vertices(origin: tuple[float, float, float], size: tuple[float, float, float]) -> tuple[list[tuple[float, float, float]], list[tuple[int, int, int, int]]]:
    x, y, z = origin
    sx, sy, sz = size
    vertices = [
        (x, y, z),
        (x + sx, y, z),
        (x + sx, y + sy, z),
        (x, y + sy, z),
        (x, y, z + sz),
        (x + sx, y, z + sz),
        (x + sx, y + sy, z + sz),
        (x, y + sy, z + sz),
    ]
    faces = [
        (1, 2, 3, 4),
        (5, 6, 7, 8),
        (1, 2, 6, 5),
        (2, 3, 7, 6),
        (3, 4, 8, 7),
        (4, 1, 5, 8),
    ]
    return vertices, faces


def cylinder_vertices(center: tuple[float, float, float], radius: float, length: float, axis: str = "x", segments: int = 20) -> tuple[list[tuple[float, float, float]], list[tuple[int, int, int, int]]]:
    cx, cy, cz = center
    vertices: list[tuple[float, float, float]] = []
    faces: list[tuple[int, int, int, int]] = []
    for i in range(segments):
        angle = 2 * math.pi * i / segments
        ny = radius * math.cos(angle)
        nz = radius * math.sin(angle)
        if axis == "x":
            vertices.append((cx, cy + ny, cz + nz))
            vertices.append((cx + length, cy + ny, cz + nz))
        elif axis == "y":
            vertices.append((cx + ny, cy, cz + nz))
            vertices.append((cx + ny, cy + length, cz + nz))
        else:
            vertices.append((cx + ny, cy + nz, cz))
            vertices.append((cx + ny, cy + nz, cz + length))
    for i in range(segments):
        j = (i + 1) % segments
        a = 2 * i + 1
        b = 2 * i + 2
        c = 2 * j + 2
        d = 2 * j + 1
        faces.append((a, b, c, d))
    return vertices, faces


def write_obj(path: Path, shapes: Iterable[tuple[list[tuple[float, float, float]], list[tuple[int, int, int, int]]]]) -> None:
    vertex_offset = 0
    lines: list[str] = ["# FoldingWagon V1 simplified model"]
    for vertices, faces in shapes:
        for vx, vy, vz in vertices:
            lines.append(f"v {vx:.3f} {vy:.3f} {vz:.3f}")
        for face in faces:
            indices = [index + vertex_offset for index in face]
            lines.append("f " + " ".join(str(index) for index in indices))
        vertex_offset += len(vertices)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def generate_obj_models(spec: dict, paths: dict[str, Path]) -> None:
    params = spec["parameters"]
    deck_len = params["deck_length_mm"]
    deck_w = params["deck_width_mm"]
    deck_h = params["deck_height_mm"]
    wheel_radius = 254

    cargo_shapes = []
    cargo_shapes.append(rect_vertices((0, 0, deck_h), (deck_len, 40, 40)))
    cargo_shapes.append(rect_vertices((0, deck_w - 40, deck_h), (deck_len, 40, 40)))
    cargo_shapes.append(rect_vertices((0, 0, deck_h + 40), (deck_len, 40, 40)))
    cargo_shapes.append(rect_vertices((0, deck_w - 40, deck_h + 40), (deck_len, 40, 40)))
    cargo_shapes.append(rect_vertices((0, 40, deck_h), (40, deck_w - 80, 40)))
    cargo_shapes.append(rect_vertices((deck_len - 40, 40, deck_h), (40, deck_w - 80, 40)))
    cargo_shapes.append(rect_vertices((deck_len / 2 - 20, 40, deck_h), (40, deck_w - 80, 40)))
    cargo_shapes.append(rect_vertices((0, 0, deck_h + 80), (deck_len, deck_w, 12)))
    cargo_shapes.append(rect_vertices((0, 0, deck_h + 92), (deck_len, 20, params["cargo_wall_height_mm"])))
    cargo_shapes.append(rect_vertices((0, deck_w - 20, deck_h + 92), (deck_len, 20, params["cargo_wall_height_mm"])))
    for x in (80, deck_len - 80):
        cargo_shapes.append(cylinder_vertices((x, -90, wheel_radius), wheel_radius, 80, axis="x"))
        cargo_shapes.append(cylinder_vertices((x, deck_w + 10, wheel_radius), wheel_radius, 80, axis="x"))
    write_obj(paths["cad"] / "cargo_mode.obj", cargo_shapes)

    flat_shapes = cargo_shapes[:8]
    write_obj(paths["cad"] / "flatbed_mode.obj", flat_shapes)

    folded_shapes = []
    folded_shapes.append(rect_vertices((0, 0, 0), (deck_len, 80, 80)))
    folded_shapes.append(rect_vertices((0, 90, 0), (deck_len, 80, 80)))
    folded_shapes.append(rect_vertices((0, 180, 0), (deck_len, 40, 260)))
    folded_shapes.append(rect_vertices((0, 225, 0), (deck_len, 40, 260)))
    for x in (120, 420, 720, 1020):
        folded_shapes.append(cylinder_vertices((x, 260, wheel_radius), wheel_radius, 60, axis="x"))
    write_obj(paths["cad"] / "folded_mode.obj", folded_shapes)

    bike_shapes = []
    bike_shapes.append(rect_vertices((120, 250, 340), (620, 40, 40)))
    bike_shapes.append(rect_vertices((270, 260, 520), (530, 40, 40)))
    bike_shapes.append(rect_vertices((470, 250, 320), (40, 40, 420)))
    bike_shapes.append(rect_vertices((500, 230, 300), (320, 40, 40)))
    bike_shapes.append(rect_vertices((500, 310, 460), (360, 40, 40)))
    bike_shapes.append(rect_vertices((90, 250, 260), (560, 30, 30)))
    bike_shapes.append(cylinder_vertices((0, 250, wheel_radius), wheel_radius, 40, axis="x"))
    bike_shapes.append(cylinder_vertices((860, 250, wheel_radius), wheel_radius, 40, axis="x"))
    bike_shapes.append(rect_vertices((40, 240, 650), (100, 20, 20)))
    bike_shapes.append(rect_vertices((480, 240, 720), (20, 20, 140)))
    write_obj(paths["cad"] / "kids_bike_mode.obj", bike_shapes)


def add_slot(msp, center: tuple[float, float], length_mm: float, width_mm: float, rotation_deg: float = 0.0) -> None:
    cx, cy = center
    radius = width_mm / 2.0
    half_straight = max(length_mm - width_mm, 0) / 2.0
    pts = [
        (-half_straight, radius),
        (half_straight, radius),
        (half_straight, -radius),
        (-half_straight, -radius),
    ]
    theta = math.radians(rotation_deg)
    cos_t = math.cos(theta)
    sin_t = math.sin(theta)
    transformed = []
    for x, y in pts:
        transformed.append((cx + x * cos_t - y * sin_t, cy + x * sin_t + y * cos_t))
    msp.add_lwpolyline(transformed, close=True)
    if rotation_deg % 180 == 0:
        msp.add_circle((cx - half_straight, cy), radius)
        msp.add_circle((cx + half_straight, cy), radius)
    else:
        dx = half_straight * cos_t
        dy = half_straight * sin_t
        msp.add_circle((cx - dx, cy - dy), radius)
        msp.add_circle((cx + dx, cy + dy), radius)


def draw_plate(msp, plate: dict, offset: tuple[float, float] = (0.0, 0.0)) -> tuple[float, float]:
    ox, oy = offset
    if plate["shape"] == "rect":
        width = plate["width_mm"]
        height = plate["height_mm"]
        msp.add_lwpolyline(
            [(ox, oy), (ox + width, oy), (ox + width, oy + height), (ox, oy + height)],
            close=True,
        )
        bbox = (width, height)
    elif plate["shape"] == "polygon":
        points = [(ox + x, oy + y) for x, y in plate["points_mm"]]
        msp.add_lwpolyline(points, close=True)
        xs = [x for x, _ in plate["points_mm"]]
        ys = [y for _, y in plate["points_mm"]]
        bbox = (max(xs) - min(xs), max(ys) - min(ys))
    else:
        raise ValueError(f"Unsupported plate shape {plate['shape']}")

    for hole in plate["holes"]:
        if hole["type"] == "circle":
            msp.add_circle((ox + hole["x_mm"], oy + hole["y_mm"]), hole["diameter_mm"] / 2.0)
        elif hole["type"] == "slot":
            add_slot(
                msp,
                (ox + hole["x_mm"], oy + hole["y_mm"]),
                hole["length_mm"],
                hole["width_mm"],
                hole.get("rotation_deg", 0.0),
            )
        else:
            raise ValueError(f"Unsupported hole type {hole['type']}")
    return bbox


def generate_dxf_files(spec: dict, paths: dict[str, Path]) -> None:
    for plate in spec["plates"]:
        doc = ezdxf.new("R2010")
        msp = doc.modelspace()
        draw_plate(msp, plate, (0, 0))
        msp.add_text(plate["part_no"], dxfattribs={"height": 8}).set_placement((0, -15))
        doc.saveas(paths["dxf"] / f"{plate['part_no']}_{plate['name']}.dxf")

    nest_doc = ezdxf.new("R2010")
    nest = nest_doc.modelspace()
    sheet_w = 1500
    sheet_h = 1000
    nest.add_lwpolyline([(0, 0), (sheet_w, 0), (sheet_w, sheet_h), (0, sheet_h)], close=True)
    cursor_x = 20
    cursor_y = 20
    row_h = 0
    gap = 20
    for plate in spec["plates"]:
        for copy_idx in range(plate["qty"]):
            bbox_w, bbox_h = draw_plate(nest, plate, (cursor_x, cursor_y))
            nest.add_text(f"{plate['part_no']}-{copy_idx + 1}", dxfattribs={"height": 6}).set_placement((cursor_x, cursor_y - 10))
            row_h = max(row_h, bbox_h)
            cursor_x += bbox_w + gap
            if cursor_x > sheet_w - 260:
                cursor_x = 20
                cursor_y += row_h + 40
                row_h = 0
    nest_doc.saveas(paths["dxf"] / "PLATE_NESTING_SUGGESTION_1500x1000.dxf")


def make_styles() -> dict[str, ParagraphStyle]:
    pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="CJKBody", parent=styles["BodyText"], fontName="STSong-Light", fontSize=10, leading=14))
    styles.add(ParagraphStyle(name="CJKTitle", parent=styles["Title"], fontName="STSong-Light", fontSize=18, leading=22))
    styles.add(ParagraphStyle(name="CJKH2", parent=styles["Heading2"], fontName="STSong-Light", fontSize=13, leading=16, spaceAfter=6))
    return styles


def df_table(frame: pd.DataFrame, col_widths: list[float] | None = None) -> Table:
    data = [list(frame.columns)] + frame.astype(str).values.tolist()
    table = Table(data, colWidths=col_widths, repeatRows=1)
    table.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, -1), "STSong-Light"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("LEADING", (0, 0), (-1, -1), 10),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E2F3")),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
            ]
        )
    )
    return table


def generate_pdfs(spec: dict, tables: dict[str, pd.DataFrame], paths: dict[str, Path]) -> None:
    styles = make_styles()
    params = spec["parameters"]

    overview_doc = SimpleDocTemplate(str(paths["pdf"] / "FoldingWagon_V1_Overview.pdf"), pagesize=A4, leftMargin=16 * mm, rightMargin=16 * mm, topMargin=14 * mm, bottomMargin=14 * mm)
    story = [
        Paragraph(spec["metadata"]["project_name_cn"], styles["CJKTitle"]),
        Paragraph("首版可下料原型总览", styles["CJKH2"]),
        Paragraph(
            f"版本 {spec['metadata']['version']}，生成日期 {date.today().isoformat()}。"
            f"目标载荷 {params['payload_rating_kg']} kg，静载校核 {params['static_test_kg']} kg，"
            f"平板尺寸 {params['deck_length_mm']} x {params['deck_width_mm']} mm，"
            f"轮组规格 {params['wheel_diameter_in']} 寸 / {params['tire_size']}。",
            styles["CJKBody"],
        ),
        Spacer(1, 6 * mm),
        Paragraph("模式定义", styles["CJKH2"]),
        Paragraph("1. 货斗模式：安装可折叠侧框和围兜，满足露营器材运输。", styles["CJKBody"]),
        Paragraph("2. 平板模式：拆除围兜并放平侧框，形成 1150 x 700 mm 平板。", styles["CJKBody"]),
        Paragraph("3. 收纳模式：拆下桥模块和轮组，侧梁与甲板打包。", styles["CJKBody"]),
        Paragraph("4. 儿童车模式：利用共用轮组、型材与适配板重构成 20 寸单速儿童脚踏车。", styles["CJKBody"]),
        Spacer(1, 6 * mm),
        Paragraph("关键参数", styles["CJKH2"]),
        df_table(tables["parameters"].head(18), [70 * mm, 90 * mm]),
        PageBreak(),
        Paragraph("模式重量/成本估算", styles["CJKH2"]),
        df_table(tables["mode_weights"], [55 * mm, 45 * mm, 45 * mm]),
        Spacer(1, 6 * mm),
        Paragraph("重量 / 成本汇总", styles["CJKH2"]),
        df_table(tables["weight_cost_summary"], [55 * mm, 45 * mm, 45 * mm]),
        Spacer(1, 6 * mm),
        Paragraph("关键风险", styles["CJKH2"]),
        df_table(pd.DataFrame(spec["risk_register"]), [20 * mm, 18 * mm, 48 * mm, 82 * mm]),
    ]
    overview_doc.build(story)

    manufacturing_doc = SimpleDocTemplate(str(paths["pdf"] / "FoldingWagon_V1_Manufacturing_Pack.pdf"), pagesize=A4, leftMargin=12 * mm, rightMargin=12 * mm, topMargin=12 * mm, bottomMargin=12 * mm)
    story = [
        Paragraph("FoldingWagon V1 制造包", styles["CJKTitle"]),
        Paragraph("BOM 总表（摘要）", styles["CJKH2"]),
        df_table(tables["bom"][["part_no", "name", "category", "qty", "total_weight_kg", "total_cost_cny"]].head(24), [22 * mm, 52 * mm, 24 * mm, 14 * mm, 28 * mm, 28 * mm]),
        PageBreak(),
        Paragraph("型材切割表", styles["CJKH2"]),
        df_table(tables["cut_list"], [18 * mm, 42 * mm, 22 * mm, 16 * mm, 12 * mm, 22 * mm, 28 * mm, 78 * mm]),
        PageBreak(),
        Paragraph("紧固件矩阵", styles["CJKH2"]),
        df_table(tables["fastener_matrix"], [18 * mm, 35 * mm, 48 * mm, 18 * mm, 18 * mm, 18 * mm, 36 * mm]),
        Spacer(1, 6 * mm),
        Paragraph("采购口径", styles["CJKH2"]),
        df_table(tables["procurement"], [28 * mm, 52 * mm, 52 * mm, 42 * mm]),
        PageBreak(),
        Paragraph("板件目录", styles["CJKH2"]),
        df_table(tables["plate_catalog"], [18 * mm, 28 * mm, 24 * mm, 16 * mm, 12 * mm, 22 * mm, 18 * mm, 50 * mm]),
    ]
    manufacturing_doc.build(story)

    verification_doc = SimpleDocTemplate(str(paths["pdf"] / "FoldingWagon_V1_Verification_Plan.pdf"), pagesize=A4, leftMargin=16 * mm, rightMargin=16 * mm, topMargin=12 * mm, bottomMargin=12 * mm)
    story = [
        Paragraph("FoldingWagon V1 验证计划", styles["CJKTitle"]),
        Paragraph("验收测试", styles["CJKH2"]),
        df_table(pd.DataFrame(spec["validation_tests"]), [18 * mm, 32 * mm, 58 * mm, 60 * mm]),
        Spacer(1, 6 * mm),
        Paragraph("童车共构映射", styles["CJKH2"]),
        df_table(pd.DataFrame(spec["bike_mapping"]), [55 * mm, 85 * mm]),
        Spacer(1, 6 * mm),
        Paragraph("Onshape 建模顺序", styles["CJKH2"]),
    ]
    for step in spec["onshape_guidance"]["feature_order"]:
        story.append(Paragraph(f"• {step}", styles["CJKBody"]))
    verification_doc.build(story)


def write_docs(spec: dict, tables: dict[str, pd.DataFrame], paths: dict[str, Path]) -> None:
    params = spec["parameters"]
    docs = {
        "design_spec.md": f"""# FoldingWagon V1 设计规格

## 项目目标

- 额定载荷：{params['payload_rating_kg']} kg
- 静载校核：{params['static_test_kg']} kg
- 平板尺寸：{params['deck_length_mm']} x {params['deck_width_mm']} mm
- 甲板离地：{params['deck_height_mm']} mm
- 收纳包络：{params['storage_length_mm']} x {params['storage_width_mm']} x {params['storage_height_mm']} mm
- 轮组：{params['wheel_diameter_in']} 寸，{params['tire_size']}

## 结构原则

- 主承力侧梁采用双 4040 叠梁。
- 前桥采用第五轮转向，后桥固定。
- 非主承力侧框、拉杆和部分童车后上叉采用 2040 型材。
- 允许为童车添加中轴、刹车、链传动、鞍座和碗组等专用小件。

## 交付内容

- CSV / XLSX：参数、BOM、切割表、采购表、重量成本估算
- DXF：PL-001 至 PL-013 单件图，以及套料建议图
- OBJ：四种模式的简化空间模型
- PDF：总览、制造包、验证包
""",
        "assembly_switching_instructions.md": f"""# 装配与切换说明

## 货斗模式装配

1. 组装左右侧边框，确认上下叠梁拼缝上下错开。
2. 安装前桥和后桥横梁。
3. 固定中部甲板横梁，并装配双片甲板与钢琴铰链。
4. 立起侧框 EX-07 / EX-08，插入 10 mm 锁销。
5. 装配围兜软包并张紧。

## 平板模式切换

1. 拆下围兜软包。
2. 拔出侧框锁销。
3. 折叠侧框到甲板外侧并重新插销定位。

## 收纳模式

1. 拆下前桥、后桥和四个轮组。
2. 双片甲板对折。
3. 侧边框并拢打包。

## 儿童车模式

1. 按 `docs/kids_bike_mapping.md` 拆出 EX-01、EX-02、EX-05、EX-06、EX-09、EX-10、EX-11。
2. 组装 PL-008 + SP-014 头管总成。
3. 组装 PL-009 + SP-007 中轴总成。
4. 安装前后掉耳板、轮组、曲柄、链条和 V 刹。
5. 按轴距 {params['bike_wheelbase_mm']} mm 和鞍座高度 {params['bike_saddle_height_min_mm']}-{params['bike_saddle_height_max_mm']} mm 调整。
""",
        "validation_plan.md": "# 验证计划\n\n" + "\n".join(
            [
                f"## {item['test_id']} {item['title']}\n\n- 搭建：{item['setup']}\n- 验收：{item['acceptance']}\n"
                for item in spec["validation_tests"]
            ]
        ),
        "risk_register.md": "# 风险清单\n\n" + "\n".join(
            [
                f"## {item['risk_id']} {item['topic']}\n\n- 严重度：{item['severity']}\n- 应对：{item['mitigation']}\n"
                for item in spec["risk_register"]
            ]
        ),
        "kids_bike_mapping.md": "# 童车重构映射\n\n" + "\n".join(
            [f"- `{item['wagon_parts']}` -> {item['bike_role']}" for item in spec["bike_mapping"]]
        ),
        "onshape_build_guide.md": "# Onshape 建模指南\n\n" + "\n".join(
            [f"- {item['name']} = {item['expression']}，{item['description']}" for item in spec["onshape_guidance"]["variables"]]
        ) + "\n\n## 推荐建模顺序\n\n" + "\n".join(
            [f"{index}. {step}" for index, step in enumerate(spec["onshape_guidance"]["feature_order"], start=1)]
        ),
        "subassembly_breakdown.md": "# 子装配划分\n\n" + "\n".join(
            [
                f"## {row['subassembly']}\n\n- 核心件：{row['core_parts']}\n- 输出：{row['outputs']}\n"
                for _, row in tables["subassemblies"].iterrows()
            ]
        ),
        "drawing_index.md": "# 图纸与交付索引\n\n" + "\n".join(
            [f"- [{row['category']}] `{row['file_name']}` -> `{row['relative_path']}`" for _, row in tables["drawing_index"].iterrows()]
        ),
    }

    for filename, content in docs.items():
        (paths["docs"] / filename).write_text(content, encoding="utf-8")


def write_manifest(spec: dict, tables: dict[str, pd.DataFrame], paths: dict[str, Path]) -> None:
    manifest = {
        "project": spec["metadata"]["project_name"],
        "version": spec["metadata"]["version"],
        "generated_on": date.today().isoformat(),
        "files": {
            "csv": sorted(path.name for path in paths["csv"].glob("*.csv")),
            "xlsx": sorted(path.name for path in paths["xlsx"].glob("*.xlsx")),
            "dxf": sorted(path.name for path in paths["dxf"].glob("*.dxf")),
            "pdf": sorted(path.name for path in paths["pdf"].glob("*.pdf")),
            "cad": sorted(path.name for path in paths["cad"].glob("*")),
            "docs": sorted(path.name for path in paths["docs"].glob("*.md")),
        },
        "totals": {
            "bom_rows": int(len(tables["bom"])),
            "estimated_total_weight_kg": float(tables["weight_cost_summary"].iloc[-1]["total_weight_kg"]),
            "estimated_total_cost_cny": float(tables["weight_cost_summary"].iloc[-1]["total_cost_cny"]),
        },
    }
    (paths["root"] / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> None:
    spec = load_spec()
    paths = ensure_dirs()
    bom = build_bom(spec)
    tables = {
        "parameters": build_parameters(spec),
        "bom": bom,
        "cut_list": build_cut_list(spec),
        "fastener_matrix": build_fastener_matrix(spec),
        "procurement": build_procurement_table(spec),
        "plate_catalog": build_plate_catalog(spec),
        "subassemblies": build_subassembly_table(),
        "weight_cost_summary": build_weight_cost_summary(bom),
        "mode_weights": build_mode_weight_table(bom),
        "onshape_variables": build_onshape_variables(spec),
        "drawing_index": pd.DataFrame(columns=["category", "file_name", "relative_path"]),
    }
    save_tables(paths, tables)
    generate_dxf_files(spec, paths)
    generate_obj_models(spec, paths)
    generate_pdfs(spec, tables, paths)
    write_docs(spec, tables, paths)
    tables["drawing_index"] = build_drawing_index(paths)
    save_tables(paths, tables)
    write_docs(spec, tables, paths)
    write_manifest(spec, tables, paths)


if __name__ == "__main__":
    main()
