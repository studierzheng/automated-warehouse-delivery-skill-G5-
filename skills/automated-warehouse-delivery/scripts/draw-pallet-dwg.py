#!/usr/bin/env python3
"""Generate a parametric pallet drawing DWG from design-model.json through AutoCAD COM.

Prerequisites: Windows, AutoCAD installed and licensed, Python 3 with pywin32.
The pallet_design object in the model is the single source of parameters.
The script never guesses missing overall dimensions; it writes a sidecar
*.params.json so the same drawing can be regenerated deterministically.
"""

from __future__ import annotations

import argparse
import json
import sys
import time
from collections import Counter
from pathlib import Path

try:
    import pythoncom
    import win32com.client
    from win32com.client import VARIANT
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "缺少 pywin32（pythoncom / win32com）。请使用安装了 pywin32 的 Python，或执行 pip install pywin32。"
    ) from exc


def pt(x: float, y: float):
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x), float(y), 0.0])


def com_retry(action, attempts: int = 12, delay: float = 0.4):
    last = None
    for _ in range(attempts):
        try:
            return action()
        except Exception as exc:  # noqa: BLE001
            last = exc
            time.sleep(delay)
    raise last


def connect_autocad():
    pythoncom.CoInitialize()
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
        print("Connected to running AutoCAD.")
    except Exception:  # noqa: BLE001
        acad = win32com.client.Dispatch("AutoCAD.Application")
        print("Started AutoCAD.")
    try:
        acad.Visible = True
    except Exception as exc:  # noqa: BLE001
        print(f"Warning: could not set AutoCAD visible: {exc}")
    return acad


def require_number(data: dict, key: str, positive: bool = True) -> float:
    value = data.get(key)
    if value is None:
        raise ValueError(f"pallet_design.{key} 缺失，不能绘图。请在模型中补充后再运行。")
    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"pallet_design.{key} 不是数值：{value!r}") from exc
    if positive and number <= 0:
        raise ValueError(f"pallet_design.{key} 必须为正数：{number}")
    return number


def add_line(space, layer: str, x1: float, y1: float, x2: float, y2: float):
    line = space.AddLine(pt(x1, y1), pt(x2, y2))
    line.Layer = layer
    return line


def add_rect(space, layer: str, x: float, y: float, w: float, h: float):
    # LWPOLYLINE closed rectangle
    coords = [
        (x, y), (x + w, y), (x + w, y + h), (x, y + h)
    ]
    flat = []
    for cx, cy in coords:
        flat.extend([float(cx), float(cy)])
    arr = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat)
    poly = space.AddLightWeightPolyline(arr)
    poly.Closed = True
    poly.Layer = layer
    return poly


def add_text(space, layer: str, text: str, x: float, y: float, height: float, style: str, center: bool = False):
    obj = space.AddText(str(text), pt(x, y), float(height))
    obj.Layer = layer
    if style:
        try:
            obj.StyleName = style
        except Exception:  # noqa: BLE001
            pass
    if center:
        try:
            obj.Alignment = 1  # acAlignmentCenter
            obj.TextAlignmentPoint = pt(x, y)
        except Exception:  # noqa: BLE001
            pass
    return obj


def add_dim(space, x1: float, y1: float, x2: float, y2: float, tx: float, ty: float, layer: str = "DIM"):
    try:
        dim = space.AddDimAligned(pt(x1, y1), pt(x2, y2), pt(tx, ty))
        dim.Layer = layer
        return dim, True
    except Exception as exc:  # noqa: BLE001
        print(f"Warning: dimension failed ({x1},{y1})-({x2},{y2}): {exc}; drawing manual label.")
        midx, midy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
        add_line(space, layer, x1, y1, x2, y2)
        add_text(space, "DIM", f"{abs(x2 - x1) if abs(x2 - x1) > abs(y2 - y1) else abs(y2 - y1):.0f}", midx, midy + 15.0, 32.0, "", True)
        return None, False


def ensure_layer(doc, name: str, color: int, linetype: str | None = None):
    try:
        layer = doc.Layers.Item(name)
    except Exception:  # noqa: BLE001
        layer = doc.Layers.Add(name)
    layer.Color = color
    if linetype:
        try:
            layer.Linetype = linetype
        except Exception:  # noqa: BLE001
            pass
    return layer


def load_linetype(doc, name: str, filename: str = "acadiso.lin"):
    try:
        doc.Linetypes.Item(name)
        return True
    except Exception:  # noqa: BLE001
        pass
    try:
        doc.Linetypes.Load(name, filename)
        return True
    except Exception as exc:  # noqa: BLE001
        print(f"Note: could not load linetype {name}: {exc}")
        return False


def setup_text_style(doc):
    style_name = ""
    try:
        style = doc.TextStyles.Add("CN")
        style.SetFont("SimSun", False, False, 134, 0)
        style_name = "CN"
    except Exception as exc:  # noqa: BLE001
        print(f"Note: could not create Chinese text style, using default: {exc}")
    return style_name


def derive_params(pallet: dict) -> dict:
    L = require_number(pallet, "length_mm")
    W = require_number(pallet, "width_mm")
    H = require_number(pallet, "height_mm")
    entry_h = require_number(pallet, "entry_height_mm")
    fork_gap = require_number(pallet, "fork_opening_width_mm")
    bottom_t = float(pallet.get("bottom_board_thickness_mm", 15.0))
    top_t = float(pallet.get("top_board_thickness_mm", H - entry_h - bottom_t))
    if top_t <= 0 or bottom_t <= 0:
        raise ValueError("顶/底铺板厚度必须为正数；请检查 height_mm、entry_height_mm 与板厚。")
    if abs((top_t + entry_h + bottom_t) - H) > 1.0:
        raise ValueError(
            f"尺寸不闭合：top_board({top_t}) + entry_height({entry_h}) + bottom_board({bottom_t}) != height({H})。"
        )
    stringer_w = float(pallet.get("stringer_width_mm", (W - 2.0 * fork_gap) / 3.0))
    if stringer_w <= 0:
        raise ValueError("stringer_width_mm 必须为正数（或 fork_opening_width_mm 过大导致无法布置三根纵梁）。")
    stringers = [
        (0.0, stringer_w),
        (stringer_w + fork_gap, 2.0 * stringer_w + fork_gap),
        (2.0 * (stringer_w + fork_gap), 3.0 * stringer_w + 2.0 * fork_gap),
    ]
    if stringers[-1][1] > W + 1.0:
        raise ValueError("三根纵梁与两个叉孔宽度之和超过托盘宽度。")
    return {
        "length_mm": L,
        "width_mm": W,
        "height_mm": H,
        "entry_height_mm": entry_h,
        "fork_opening_width_mm": fork_gap,
        "top_board_thickness_mm": top_t,
        "bottom_board_thickness_mm": bottom_t,
        "stringer_width_mm": stringer_w,
        "stringers": [{"x1": a, "x2": b} for a, b in stringers],
    }


def draw_pallet(doc, params: dict, model: dict):
    ms = doc.ModelSpace
    L = params["length_mm"]
    W = params["width_mm"]
    H = params["height_mm"]
    entry_h = params["entry_height_mm"]
    fork_gap = params["fork_opening_width_mm"]
    top_t = params["top_board_thickness_mm"]
    bottom_t = params["bottom_board_thickness_mm"]
    stringers = params["stringers"]
    style = setup_text_style(doc)

    # Layers
    ensure_layer(doc, "OUTLINE", 7)
    ensure_layer(doc, "HIDDEN", 6, "DASHED" if load_linetype(doc, "DASHED") else None)
    ensure_layer(doc, "DIM", 3)
    ensure_layer(doc, "TEXT", 2)
    ensure_layer(doc, "TITLE", 4)
    ensure_layer(doc, "CENTER", 1, "CENTER" if load_linetype(doc, "CENTER") else None)

    # Dimension variables (mm, readable at 1:1)
    for var, val in (("INSUNITS", 4), ("MEASUREMENT", 1), ("LUNITS", 2), ("LUPREC", 0),
                     ("DIMTXT", 32.0), ("DIMASZ", 22.0), ("DIMSCALE", 1.0), ("DIMDEC", 0)):
        try:
            doc.SetVariable(var, val)
        except Exception:  # noqa: BLE001
            pass

    gap = 420.0
    end_y = -gap - H  # bottom of end/side elevations
    side_x = W + gap

    # ---------- Top view ----------
    add_rect(ms, "OUTLINE", 0.0, 0.0, L, W)
    # 3 stringers run along length (hidden under deck)
    for s in stringers:
        add_rect(ms, "HIDDEN", 0.0, s["x1"], L, s["x2"] - s["x1"])
    # deck boards suggested by two dashed lines near edges? keep clean
    # centerlines
    add_line(ms, "CENTER", -80.0, W / 2.0, L + 80.0, W / 2.0)
    add_line(ms, "CENTER", L / 2.0, -80.0, L / 2.0, W + 80.0)
    # fork entry arrows (enter along length from both ends)
    for x0, x1 in ((L + 60.0, L - 260.0), (-60.0, 260.0)):
        add_line(ms, "TEXT", x0, W / 2.0, x1, W / 2.0)
    add_text(ms, "TEXT", "进叉方向", L + 80.0, W / 2.0 + 60.0, 36.0, style)
    add_text(ms, "TEXT", "俯视图（顶面）", 0.0, W + 140.0, 48.0, style)

    add_dim(ms, 0.0, 0.0, L, 0.0, L / 2.0, -120.0, "DIM")       # overall length
    add_dim(ms, 0.0, 0.0, 0.0, W, -120.0, W / 2.0, "DIM")       # overall width

    # ---------- End elevation (fork entry side) ----------
    # Outer boundary
    add_rect(ms, "OUTLINE", 0.0, end_y, W, H)
    # Top deck board and bottom boards
    add_rect(ms, "OUTLINE", 0.0, end_y + H - top_t, W, top_t)
    add_line(ms, "HIDDEN", 0.0, end_y + bottom_t, W, end_y + bottom_t)
    # Three stringers (vertical members)
    for s in stringers:
        add_rect(ms, "OUTLINE", s["x1"], end_y + bottom_t, s["x2"] - s["x1"], H - top_t - bottom_t)
    # centerline
    add_line(ms, "CENTER", W / 2.0, end_y - 70.0, W / 2.0, end_y + H + 70.0)
    add_text(ms, "TEXT", "端视图（进叉面）", 0.0, end_y - 150.0, 48.0, style)

    # Dimensions for end view
    add_dim(ms, 0.0, end_y + H, W, end_y + H, W / 2.0, end_y + H + 110.0, "DIM")  # width
    add_dim(ms, 0.0, end_y, 0.0, end_y + H, -150.0, end_y + H / 2.0, "DIM")       # height
    add_dim(ms, 0.0, end_y, 0.0, end_y + H - top_t, -300.0, end_y + (H - top_t) / 2.0, "DIM")  # entry height
    first_opening = stringers[0]["x2"]
    add_dim(ms, first_opening, end_y, first_opening + fork_gap, end_y, first_opening + fork_gap / 2.0, end_y - 100.0, "DIM")

    # ---------- Side elevation ----------
    add_rect(ms, "OUTLINE", side_x, end_y, L, H)
    add_rect(ms, "OUTLINE", side_x, end_y + H - top_t, L, top_t)
    add_line(ms, "HIDDEN", side_x, end_y + bottom_t, side_x + L, end_y + bottom_t)
    for s in stringers:
        xa = side_x + s["x1"]
        xb = side_x + s["x2"]
        add_line(ms, "HIDDEN", xa, end_y + bottom_t, xa, end_y + H - top_t)
    add_text(ms, "TEXT", "侧视图（长边）", side_x, end_y - 150.0, 48.0, style)
    add_dim(ms, side_x, end_y, side_x + L, end_y, side_x + L / 2.0, end_y - 100.0, "DIM")

    # ---------- Title block ----------
    title_top = end_y - 420.0
    title_w = max(2500.0, side_x + L)
    title_h = 360.0
    add_rect(ms, "TITLE", 0.0, title_top - title_h, title_w, title_h)
    for yy in (title_top - 120.0, title_top - 240.0):
        add_line(ms, "TITLE", 0.0, yy, title_w, yy)
    for xx in (900.0, 1750.0):
        add_line(ms, "TITLE", xx, title_top - 120.0, xx, title_top - title_h)

    document = model.get("document", {}) if isinstance(model, dict) else {}
    project_name = document.get("project_name", "自动化立库项目")
    doc_number = document.get("document_number", "")
    date = document.get("date", "")
    pallet = params.get("raw", {})
    pallet_type = pallet.get("type", "托盘")
    material = pallet.get("material", "")

    add_text(ms, "TEXT", "托盘设计图（方案图，非加工图）", 30.0, title_top - 80.0, 48.0, style)
    add_text(ms, "TEXT", f"项目：{project_name}", 30.0, title_top - 175.0, 30.0, style)
    add_text(ms, "TEXT", f"托盘：{pallet_type} / {material}   外廓 {L:.0f}×{W:.0f}×{H:.0f} mm，进叉高度 {entry_h:.0f} mm，叉孔宽 {fork_gap:.0f} mm", 30.0, title_top - 225.0, 26.0, style)
    add_text(ms, "TEXT", f"图号：{doc_number}-PAL-01   单位：mm   比例：1:1   日期：{date}", 30.0, title_top - 320.0, 26.0, style)
    add_text(ms, "TEXT", f"动载 {pallet.get('dynamic_load_kg', '-')} kg / 静载 {pallet.get('static_load_kg', '-')} kg / 货架载荷 {pallet.get('rack_load_kg', '-')} kg", 930.0, title_top - 175.0, 26.0, style)
    add_text(ms, "TEXT", "尺寸以模型 pallet_design 为准；施工前按厂家样本复核", 1760.0, title_top - 175.0, 26.0, style)
    add_text(ms, "TEXT", "注：虚线表示被遮挡的纵梁/铺板位置；中心线表示对称轴。", 930.0, title_top - 320.0, 24.0, style)

    return {
        "top_view": "俯视图（顶面）",
        "end_view": "端视图（进叉面）",
        "side_view": "侧视图（长边）",
        "title_top_y": title_top,
        "title_bottom_y": title_top - title_h,
    }


def summarize_entities(doc):
    counts = Counter()
    layers = Counter()
    total = com_retry(lambda: doc.ModelSpace.Count)
    for i in range(total):
        entity = com_retry(lambda idx=i: doc.ModelSpace.Item(idx))
        try:
            name = str(entity.ObjectName)
        except Exception:  # noqa: BLE001
            name = "UNKNOWN"
        counts[name] += 1
        try:
            layers[str(entity.Layer)] += 1
        except Exception:  # noqa: BLE001
            layers["UNKNOWN"] += 1
    return total, counts, layers


def main() -> int:
    parser = argparse.ArgumentParser(description="从 design-model.json 的 pallet_design 生成托盘 DWG 图。")
    parser.add_argument("--model", required=True, help="design-model.json 路径")
    parser.add_argument("--output", required=True, help="输出 DWG 路径")
    parser.add_argument("--force", action="store_true", help="允许覆盖已有输出文件")
    args = parser.parse_args()

    model_path = Path(args.model).resolve()
    output_path = Path(args.output).resolve()
    if not model_path.exists():
        print(f"ERROR: model not found: {model_path}")
        return 2
    model = json.loads(model_path.read_text(encoding="utf-8"))
    pallet = model.get("pallet_design")
    if not isinstance(pallet, dict):
        print("ERROR: 模型缺少 pallet_design，无法绘图。请先完成托盘设计并写入模型。")
        return 2
    try:
        params = derive_params(pallet)
    except ValueError as exc:
        print(f"ERROR: {exc}")
        return 2
    params["raw"] = pallet

    if output_path.exists() and not args.force:
        stamp = time.strftime("%Y%m%d_%H%M%S")
        output_path = output_path.with_name(f"{output_path.stem}_{stamp}{output_path.suffix}")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    acad = connect_autocad()
    before_count = com_retry(lambda: acad.Documents.Count)
    try:
        com_retry(lambda: acad.Documents.Add())
        time.sleep(0.5)
        doc = com_retry(lambda: acad.ActiveDocument)
        com_retry(lambda: doc.ModelSpace.Count, attempts=20, delay=0.3)
        print(f"Created drawing: {doc.Name}")
        meta = draw_pallet(doc, params, model)
        total, counts, layers = summarize_entities(doc)
        print(f"Entities: {total}; layers: {dict(layers)}")
        try:
            com_retry(lambda: doc.Regen(1))
        except Exception:  # noqa: BLE001
            pass
        try:
            acad.ZoomExtents()
        except Exception:  # noqa: BLE001
            pass
        com_retry(lambda: doc.SaveAs(str(output_path)), attempts=10, delay=0.6)
        saved_ok = output_path.exists() and output_path.stat().st_size > 0
        print(f"Saved DWG: {output_path} ({output_path.stat().st_size if saved_ok else 0} bytes)")

        # Sidecar parameter file for regeneration
        sidecar = {
            "source_model": str(model_path),
            "pallet_design": pallet,
            "derived": params,
            "views": meta,
            "output_dwg": str(output_path),
            "note": "该文件由 draw-pallet-dwg.py 自动生成，参数来自 design-model.json 的 pallet_design。"
        }
        sidecar_path = output_path.with_suffix(".params.json")
        sidecar_path.write_text(json.dumps(sidecar, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"Parameter file: {sidecar_path}")

        # Validation before closing: required layers and minimum entities
        required_layers = ["OUTLINE", "DIM", "TEXT", "TITLE"]
        missing_layers = [name for name in required_layers if layers.get(name, 0) == 0]
        dim_count = sum(v for k, v in counts.items() if "Dimension" in k)
        text_count = sum(v for k, v in counts.items() if k in ("AcDbText", "AcDbMText"))
        valid = saved_ok and total >= 20 and not missing_layers and dim_count >= 4 and text_count >= 3
        print("Validation summary:")
        print(f"  total entities: {total}")
        print(f"  dimensions: {dim_count}, text/mtext: {text_count}")
        print(f"  layers used: {dict(layers)}")
        print(f"  missing required layers: {missing_layers}")
        print(f"  validation: {'PASS' if valid else 'CHECK WARNINGS'}")

        # Close only the drawing we created
        try:
            com_retry(lambda: doc.Close(False))
        except Exception:  # noqa: BLE001
            pass
        return 0 if valid else 2
    except Exception as exc:  # noqa: BLE001
        print(f"ERROR: AutoCAD DWG generation failed: {exc}")
        try:
            active = acad.ActiveDocument
            if com_retry(lambda: acad.Documents.Count) > before_count:
                active.Close(False)
        except Exception:  # noqa: BLE001
            pass
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
