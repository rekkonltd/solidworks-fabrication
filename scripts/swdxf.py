# -*- coding: utf-8 -*-
"""Экспорт DXF для лазерной резки и очистка до одного контурного слоя."""
import math
import os
import time

import ezdxf
from ezdxf import bbox

from swcom import EXPORT_SHEET_METAL, SwError, call

CUT_LAYER = "CUT"
TOLERANCE = 1e-4  # мм
ALIGNMENT = (0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0)

CONTOUR_TYPES = {"CIRCLE", "LWPOLYLINE", "POLYLINE", "SPLINE", "ELLIPSE"}


def export_raw(part, path, part_path):
    """Выгрузить только геометрию развертки (без линий гиба, эскизов, скрытых линий)."""
    try:
        ok = part.ExportToDWG2(
            path, part_path, EXPORT_SHEET_METAL, True, ALIGNMENT, False, False, 1, None
        )
    except Exception as exc:
        raise SwError("ошибка ExportToDWG2: %s" % exc)
    if not ok and not (os.path.exists(path) and os.path.getsize(path) > 0):
        raise SwError("DXF не создан: %s" % path)
    if not os.path.exists(path) or os.path.getsize(path) == 0:
        raise SwError("DXF пустой: %s" % path)
    return path


def _distance(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])


def _arc_geometry(entity):
    center = entity.dxf.center
    radius = entity.dxf.radius
    start_angle = math.radians(entity.dxf.start_angle)
    end_angle = math.radians(entity.dxf.end_angle)
    p1 = (center.x + radius * math.cos(start_angle), center.y + radius * math.sin(start_angle))
    p2 = (center.x + radius * math.cos(end_angle), center.y + radius * math.sin(end_angle))
    sweep = (end_angle - start_angle) % (2 * math.pi)
    if sweep < 1e-9:
        sweep = 2 * math.pi
    bulge = math.tan(sweep / 4.0)
    try:
        if entity.dxf.extrusion.z < 0:
            p1, p2 = p2, p1
            bulge = -bulge
    except Exception:
        pass
    return p1, p2, bulge


def _segments(msp):
    result = []
    for entity in msp:
        kind = entity.dxftype()
        if kind == "LINE":
            start = (entity.dxf.start.x, entity.dxf.start.y)
            end = (entity.dxf.end.x, entity.dxf.end.y)
            result.append({"p1": start, "p2": end, "bulge": 0.0, "entity": entity})
        elif kind == "ARC":
            p1, p2, bulge = _arc_geometry(entity)
            result.append({"p1": p1, "p2": p2, "bulge": bulge, "entity": entity})
    return result


def _dedupe(segments, msp):
    seen = set()
    unique = []
    for segment in segments:
        p1, p2 = segment["p1"], segment["p2"]
        bulge = segment["bulge"]
        key1 = (round(p1[0], 6), round(p1[1], 6))
        key2 = (round(p2[0], 6), round(p2[1], 6))
        if key1 > key2:
            key1, key2 = key2, key1
            bulge = -bulge
        key = (key1, key2, round(abs(bulge), 6))
        if key in seen:
            msp.delete_entity(segment["entity"])
            continue
        seen.add(key)
        unique.append(segment)
    return unique


def _chain(segments):
    used = [False] * len(segments)
    chains = []
    for index in range(len(segments)):
        if used[index]:
            continue
        used[index] = True
        first = segments[index]
        points = [first["p1"], first["p2"]]
        bulges = [first["bulge"]]
        start = first["p1"]
        closed = False
        while True:
            end = points[-1]
            if len(points) > 2 and _distance(end, start) <= TOLERANCE:
                closed = True
                break
            match = None
            for candidate_index in range(len(segments)):
                if used[candidate_index]:
                    continue
                candidate = segments[candidate_index]
                if _distance(end, candidate["p1"]) <= TOLERANCE:
                    match = (candidate_index, False)
                    break
                if _distance(end, candidate["p2"]) <= TOLERANCE:
                    match = (candidate_index, True)
                    break
            if match is None:
                break
            candidate_index, reverse = match
            used[candidate_index] = True
            candidate = segments[candidate_index]
            if reverse:
                points.append(candidate["p1"])
                bulges.append(-candidate["bulge"])
            else:
                points.append(candidate["p2"])
                bulges.append(candidate["bulge"])
        if closed:
            points.pop()
        chains.append({"points": points, "bulges": bulges, "closed": closed})
    return chains


def _purge_layers(doc):
    for layer in list(doc.layers):
        name = layer.dxf.name
        if name in ("0", CUT_LAYER):
            continue
        try:
            doc.layers.remove(name)
        except Exception:
            pass


def _bulge_radii(entity):
    """Радиусы дуговых участков LWPOLYLINE (по bulge-факторам)."""
    if entity.dxftype() != "LWPOLYLINE":
        return []
    points = list(entity.get_points("xyb"))
    radii = []
    for index, (x, y, bulge) in enumerate(points):
        if abs(bulge) < 1e-9:
            continue
        x2, y2, _ = points[(index + 1) % len(points)]
        chord = math.hypot(x2 - x, y2 - y)
        sweep = 4.0 * math.atan(bulge)
        if abs(sweep) < 1e-6:
            continue
        radii.append(round(chord / (2.0 * math.sin(abs(sweep) / 2.0)), 2))
    return radii


def clean_dxf(path):
    """Оставить только контур резки на одном слое CUT, в мм, от начала координат."""
    doc = ezdxf.readfile(path)
    msp = doc.modelspace()

    for entity in list(msp):
        kind = entity.dxftype()
        if kind in ("LINE", "ARC"):
            continue
        if kind in CONTOUR_TYPES:
            entity.dxf.layer = CUT_LAYER
        else:
            msp.delete_entity(entity)

    segments = _dedupe(_segments(msp), msp)
    chains = _chain(segments)
    for segment in segments:
        try:
            msp.delete_entity(segment["entity"])
        except Exception:
            pass

    for chain in chains:
        points = [
            (x, y, bulge)
            for (x, y), bulge in zip(chain["points"], chain["bulges"])
        ]
        msp.add_lwpolyline(
            points,
            format="xyb",
            close=chain["closed"],
            dxfattribs={"layer": CUT_LAYER},
        )

    if CUT_LAYER not in doc.layers:
        doc.layers.add(CUT_LAYER, color=7)
    _purge_layers(doc)

    extents = bbox.extents(msp)
    if not extents.has_data:
        raise SwError("в DXF не осталось контурной геометрии: %s" % path)
    dx, dy = -extents.extmin.x, -extents.extmin.y
    if abs(dx) > 1e-9 or abs(dy) > 1e-9:
        for entity in msp:
            try:
                entity.translate(dx, dy, 0)
            except Exception:
                pass

    doc.units = ezdxf.units.MM
    doc.header["$INSUNITS"] = 4
    doc.header["$MEASUREMENT"] = 1
    doc.saveas(path)

    new_extents = bbox.extents(msp)
    closed = 0
    total = 0
    loops = []
    for entity in msp:
        kind = entity.dxftype()
        if kind == "LWPOLYLINE":
            ext = bbox.extents([entity])
            if ext.has_data:
                points = [(round(p[0], 3), round(p[1], 3))
                          for p in entity.get_points("xy")]
                loops.append({
                    "x0": round(ext.extmin.x, 2),
                    "y0": round(ext.extmin.y, 2),
                    "x1": round(ext.extmax.x, 2),
                    "y1": round(ext.extmax.y, 2),
                    "w": round(ext.extmax.x - ext.extmin.x, 2),
                    "h": round(ext.extmax.y - ext.extmin.y, 2),
                    "verts": len(entity),
                    "points": points,
                    "radii": _bulge_radii(entity),
                })
        if kind not in ("LINE", "ARC") and kind not in CONTOUR_TYPES:
            continue
        total += 1
        if kind == "CIRCLE":
            closed += 1
        elif kind in ("LWPOLYLINE", "POLYLINE") and entity.closed:
            closed += 1
    return {
        "entities": total,
        "closed": closed,
        "open": total - closed,
        "width": round(new_extents.extmax.x - new_extents.extmin.x, 2),
        "height": round(new_extents.extmax.y - new_extents.extmin.y, 2),
        "loops": loops,
    }


def export_dxf(part, part_path, target_path, raw_path):
    os.makedirs(os.path.dirname(target_path), exist_ok=True)
    last_error = None
    for attempt in range(3):
        if os.path.exists(raw_path):
            try:
                os.remove(raw_path)
            except OSError:
                pass
        try:
            export_raw(part, raw_path, part_path)
            last_error = None
            break
        except SwError as exc:
            last_error = exc
            if attempt < 2:
                time.sleep(1.0)
    if last_error is not None:
        raise last_error
    stats = clean_dxf(raw_path)
    os.replace(raw_path, target_path)
    return stats
