#!/usr/bin/env python3
"""
DXF Layout Extractor for WinCC Screen Generation (wincc-cad-parser)

Extracts block references (equipment) and text tags from AutoCAD .dxf files,
associates tag names, calculates drawing boundaries, and generates draft_layout.json
and an interactive standalone editor.html.
"""

import os
import sys
import json
import math
import shutil
import argparse
from typing import Dict, Any, List, Optional
import ezdxf

def classify_device_type(name: str, tag: str) -> str:
    combined = f"{name} {tag}".upper()
    if any(k in combined for k in ['PUMP', 'P_', 'P-', 'BENG']):
        return 'Pump'
    if any(k in combined for k in ['VALVE', 'V_', 'V-', 'FCV', 'PCV', 'LCV', 'TCV', 'XV', 'MOV', 'FA']):
        return 'Valve'
    if any(k in combined for k in ['MOTOR', 'M_', 'M-', 'FAN', 'BLOWER', 'COMPRESSOR']):
        return 'Motor'
    if any(k in combined for k in ['TANK', 'TK', 'VESSEL', 'SILO', 'REACTOR', 'COLUMN', 'DRUM']):
        return 'Tank'
    if any(k in combined for k in ['SENSOR', 'TRANSMITTER', 'PT_', 'TT_', 'FT_', 'LT_', 'TE_', 'PT-', 'FT-']):
        return 'Sensor'
    return 'Generic'

def extract_dxf_layout(dxf_path: str) -> Dict[str, Any]:
    if not os.path.exists(dxf_path):
        raise FileNotFoundError(f"DXF file not found: {dxf_path}")

    doc = ezdxf.readfile(dxf_path)
    msp = doc.modelspace()

    blocks_data: List[Dict[str, Any]] = []
    texts_data: List[Dict[str, Any]] = []

    min_x = float('inf')
    min_y = float('inf')
    max_x = float('-inf')
    max_y = float('-inf')

    def update_bounds(x: float, y: float):
        nonlocal min_x, min_y, max_x, max_y
        min_x = min(min_x, x)
        min_y = min(min_y, y)
        max_x = max(max_x, x)
        max_y = max(max_y, y)

    # 1. Extract Texts (TEXT and MTEXT)
    txt_idx = 1
    for entity in msp:
        dxftype = entity.dxftype()
        if dxftype in ('TEXT', 'MTEXT'):
            try:
                content = entity.dxf.text if dxftype == 'TEXT' else entity.text
                content = content.strip()
                if not content:
                    continue

                pos = entity.dxf.insert
                x, y = float(pos.x), float(pos.y)
                update_bounds(x, y)

                texts_data.append({
                    "id": f"txt_{txt_idx}",
                    "text": content,
                    "x": round(x, 2),
                    "y": round(y, 2),
                    "height": float(getattr(entity.dxf, 'height', 10.0)),
                    "layer": str(entity.dxf.layer)
                })
                txt_idx += 1
            except Exception:
                continue

    # 2. Extract Block Inserts (INSERT)
    blk_idx = 1
    for entity in msp.query('INSERT'):
        try:
            block_name = str(entity.dxf.name)
            pos = entity.dxf.insert
            x, y = float(pos.x), float(pos.y)
            rotation = float(getattr(entity.dxf, 'rotation', 0.0))
            layer = str(entity.dxf.layer)

            update_bounds(x, y)

            # Check attributes attached to block insert
            tag = ""
            if hasattr(entity, 'attribs'):
                for attr in entity.attribs:
                    tag_name = getattr(attr.dxf, 'tag', '').upper()
                    val = getattr(attr.dxf, 'text', '').strip()
                    if val and tag_name in ('TAG', 'NAME', 'ID', 'POS', 'EQUIPMENT'):
                        tag = val
                        break
                    elif val and not tag:
                        tag = val

            blocks_data.append({
                "id": f"blk_{blk_idx}",
                "name": block_name,
                "x": round(x, 2),
                "y": round(y, 2),
                "rotation": round(rotation, 1),
                "layer": layer,
                "tag": tag,
                "type": classify_device_type(block_name, tag)
            })
            blk_idx += 1
        except Exception:
            continue

    # 3. Geometry-based detection (for drawings where equipment/instruments are drawn directly on semantic layers)
    has_geom_layers = any(entity.dxf.layer.upper() in ('EQUIPMENT', 'VALVE', 'INSTRUMENT') for entity in msp)
    if not blocks_data or has_geom_layers:
        # A. Circles on INSTRUMENT or EQUIPMENT
        for c in msp.query('CIRCLE'):
            try:
                layer = c.dxf.layer.upper()
                if layer not in ('INSTRUMENT', 'EQUIPMENT', 'DEVICE'):
                    continue
                cx, cy = float(c.dxf.center.x), float(c.dxf.center.y)
                radius = float(c.dxf.radius)

                # Check stacked or nearby text within circle bubble
                nearby = []
                for t in texts_data:
                    if math.hypot(t['x'] - cx, t['y'] - cy) <= max(radius * 1.5, 12.0):
                        nearby.append(t)
                nearby.sort(key=lambda item: item['y'], reverse=True)
                tag = "".join(item['text'].strip() for item in nearby)
                if not tag:
                    tag = f"{layer}_{blk_idx}"

                dev_type = 'Sensor' if 'INSTRUMENT' in layer else ('Pump' if tag == 'E' else 'Equipment')
                blocks_data.append({
                    "id": f"blk_{blk_idx}",
                    "name": f"{layer}_CIRCLE",
                    "x": round(cx, 2),
                    "y": round(cy, 2),
                    "rotation": 0.0,
                    "layer": c.dxf.layer,
                    "tag": tag,
                    "type": dev_type
                })
                blk_idx += 1
            except Exception:
                continue

        # B. LWPOLYLINEs on EQUIPMENT (Vessels, Reactors, Exchangers)
        for p in msp.query('LWPOLYLINE'):
            try:
                layer = p.dxf.layer.upper()
                if layer != 'EQUIPMENT':
                    continue
                pts = p.get_points()
                xs = [pt[0] for pt in pts]
                ys = [pt[1] for pt in pts]
                cx = float(min(xs) + max(xs)) / 2.0
                cy = float(min(ys) + max(ys)) / 2.0

                # Find tag inside or near polyline
                nearby = []
                for t in texts_data:
                    if abs(t['x'] - cx) <= 15.0 and abs(t['y'] - cy) <= 15.0:
                        nearby.append(t)
                nearby.sort(key=lambda item: item['y'], reverse=True)
                tag_candidates = [item['text'] for item in nearby if item['text'] not in ('1 x', '1x', '2x', '-')]
                tag = tag_candidates[0] if tag_candidates else f"EQ_{blk_idx}"

                dev_type = 'Tank' if any(k in tag.upper() for k in ('R1', 'R2', 'TK', 'V')) else 'Generic'
                blocks_data.append({
                    "id": f"blk_{blk_idx}",
                    "name": "EQUIPMENT_VESSEL",
                    "x": round(cx, 2),
                    "y": round(cy, 2),
                    "rotation": 0.0,
                    "layer": p.dxf.layer,
                    "tag": tag,
                    "type": dev_type
                })
                blk_idx += 1
            except Exception:
                continue

        # C. Pairs of Polylines on VALVE (triangles forming a valve)
        valve_points = []
        for p in msp.query('LWPOLYLINE'):
            try:
                if p.dxf.layer.upper() == 'VALVE':
                    pts = p.get_points()
                    xs = [pt[0] for pt in pts]
                    ys = [pt[1] for pt in pts]
                    valve_points.append(((min(xs) + max(xs)) / 2.0, (min(ys) + max(ys)) / 2.0))
            except Exception:
                continue

        used_vp = set()
        v_idx = 1
        for i, (vx1, vy1) in enumerate(valve_points):
            if i in used_vp:
                continue
            pair = [(vx1, vy1)]
            used_vp.add(i)
            for j, (vx2, vy2) in enumerate(valve_points):
                if j not in used_vp and math.hypot(vx1 - vx2, vy1 - vy2) <= 5.0:
                    pair.append((vx2, vy2))
                    used_vp.add(j)
            avg_x = sum(pt[0] for pt in pair) / len(pair)
            avg_y = sum(pt[1] for pt in pair) / len(pair)
            blocks_data.append({
                "id": f"blk_{blk_idx}",
                "name": "VALVE_SYMBOL",
                "x": round(avg_x, 2),
                "y": round(avg_y, 2),
                "rotation": 0.0,
                "layer": "VALVE",
                "tag": f"V{v_idx:02d}",
                "type": "Valve"
            })
            blk_idx += 1
            v_idx += 1

    # 4. Associate nearby texts with blocks if block has no tag
    if texts_data and blocks_data:
        width = max_x - min_x if max_x > min_x else 1000
        height = max_y - min_y if max_y > min_y else 800
        diag = math.hypot(width, height)
        proximity_threshold = max(20.0, diag * 0.06)

        for blk in blocks_data:
            if not blk.get("tag"):
                closest_txt = None
                closest_dist = float('inf')
                for txt in texts_data:
                    d = math.hypot(txt["x"] - blk["x"], txt["y"] - blk["y"])
                    if d < closest_dist and d <= proximity_threshold:
                        closest_dist = d
                        closest_txt = txt["text"]
                if closest_txt:
                    blk["tag"] = closest_txt
                    # Re-classify type if tag provides better clue
                    blk["type"] = classify_device_type(blk["name"], closest_txt)

    if min_x == float('inf'):
        min_x, min_y, max_x, max_y = 0.0, 0.0, 1000.0, 800.0

    width = round(max_x - min_x, 2)
    height = round(max_y - min_y, 2)

    return {
        "status": "Success",
        "source_file": os.path.abspath(dxf_path),
        "bounds": {
            "min_x": round(min_x, 2),
            "min_y": round(min_y, 2),
            "max_x": round(max_x, 2),
            "max_y": round(max_y, 2),
            "width": width,
            "height": height
        },
        "blocks": blocks_data,
        "texts": texts_data
    }

def main():
    parser = argparse.ArgumentParser(description="Parse DXF drawing layout for WinCC HMI screen generation.")
    parser.add_argument("--dxf", required=True, help="Path to input .dxf file.")
    parser.add_argument("--output-dir", default="", help="Output directory for draft_layout.json and editor.html.")
    parser.add_argument("--template-html", default="", help="Path to custom editor.html template.")
    args = parser.parse_args()

    dxf_path = os.path.abspath(args.dxf)
    out_dir = os.path.abspath(args.output_dir) if args.output_dir else os.path.dirname(dxf_path)
    os.makedirs(out_dir, exist_ok=True)

    result = extract_dxf_layout(dxf_path)

    # 1. Write draft_layout.json
    draft_json_path = os.path.join(out_dir, "draft_layout.json")
    with open(draft_json_path, "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)

    # 2. Deploy editor.html with embedded data
    template_path = args.template_html
    if not template_path:
        # Default locate next to skill templates
        script_dir = os.path.dirname(os.path.abspath(__file__))
        template_path = os.path.join(script_dir, "..", "templates", "editor.html")

    editor_out_path = os.path.join(out_dir, "editor.html")
    if os.path.exists(template_path):
        with open(template_path, "r", encoding="utf-8") as f:
            html_content = f.read()

        # Inject layout data into HTML so opening it directly works without webserver CORS limits
        injection = f"\n<script>\nwindow.INITIAL_LAYOUT_DATA = {json.dumps(result, ensure_ascii=False)};\n</script>\n"
        html_content = html_content.replace("<script>", injection + "<script>", 1)

        with open(editor_out_path, "w", encoding="utf-8") as f:
            f.write(html_content)
    else:
        print(f"Warning: HTML template not found at {template_path}, skipped editor.html copy.", file=sys.stderr)

    report = {
        "status": "Success",
        "dxf": dxf_path,
        "draft_layout": draft_json_path,
        "editor_html": editor_out_path if os.path.exists(editor_out_path) else None,
        "total_blocks": len(result["blocks"]),
        "total_texts": len(result["texts"]),
        "bounds": result["bounds"]
    }
    print(json.dumps(report, indent=2, ensure_ascii=False))

if __name__ == "__main__":
    main()
