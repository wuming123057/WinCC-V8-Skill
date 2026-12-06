#!/usr/bin/env python3
"""
WinCC Schema Builder (wincc-schema-builder)

Translates confirmed CAD layout (confirmed_layout.json) into a validated
WinCC Graphics Designer Schema 1 manifest (manifest-schema1.json).

Handles:
- CAD (Y-up) to WinCC Graphics Designer (Y-down) coordinate transformation
- Bounding box normalization and responsive scaling to target canvas resolution (e.g. 1920x1080)
- Equipment type to HMIObject mapping (Pumps, Valves, Motors, Tanks, Sensors, Texts)
"""

import os
import sys
import json
import argparse
from typing import Dict, Any, List, Optional

DEFAULT_TYPE_MAPPINGS: Dict[str, Dict[str, Any]] = {
    "Pump": {
        "hmi_type": "HMICircle",
        "width": 40,
        "height": 40,
        "properties": {
            "GlobalColorScheme": False,
            "BackColor": 12386048  # Teal / Cyan RGB(0, 188, 212)
        }
    },
    "Valve": {
        "hmi_type": "HMIButton",
        "width": 60,
        "height": 32,
        "properties": {
            "GlobalColorScheme": False,
            "Text": "{TAG}"
        }
    },
    "Motor": {
        "hmi_type": "HMIRectangle",
        "width": 50,
        "height": 40,
        "properties": {
            "GlobalColorScheme": False,
            "BackColor": 5025616  # Green RGB(76, 175, 80)
        }
    },
    "Tank": {
        "hmi_type": "HMIRectangle",
        "width": 80,
        "height": 130,
        "properties": {
            "GlobalColorScheme": False,
            "BackColor": 10234032  # Purple RGB(156, 39, 176)
        }
    },
    "Sensor": {
        "hmi_type": "HMICircle",
        "width": 30,
        "height": 30,
        "properties": {
            "GlobalColorScheme": False,
            "BackColor": 15277667  # Pink RGB(233, 30, 99)
        }
    },
    "Generic": {
        "hmi_type": "HMIRectangle",
        "width": 40,
        "height": 40,
        "properties": {
            "GlobalColorScheme": False
        }
    }
}

def transform_cad_to_wincc_coords(
    cad_x: float,
    cad_y: float,
    bounds: Dict[str, float],
    canvas_w: int,
    canvas_h: int,
    padding: int
) -> tuple[int, int]:
    """
    Transforms CAD coordinates (origin lower-left, Y upwards)
    to WinCC screen coordinates (origin upper-left, Y downwards).
    """
    min_x = bounds.get("min_x", 0.0)
    max_x = bounds.get("max_x", 1000.0)
    min_y = bounds.get("min_y", 0.0)
    max_y = bounds.get("max_y", 800.0)

    cad_w = max_x - min_x
    cad_h = max_y - min_y
    if cad_w <= 0:
        cad_w = 1000.0
    if cad_h <= 0:
        cad_h = 800.0

    usable_w = canvas_w - padding * 2
    usable_h = canvas_h - padding * 2

    scale = min(usable_w / cad_w, usable_h / cad_h)

    wincc_x = int(round(padding + (cad_x - min_x) * scale))
    wincc_y = int(round(padding + (max_y - cad_y) * scale))

    return wincc_x, wincc_y

def build_schema1_manifest(
    confirmed_layout: Dict[str, Any],
    picture_name: str = "ProcessOverview.pdl",
    picture_mode: str = "active",
    canvas_width: int = 1920,
    canvas_height: int = 1080,
    padding: int = 80,
    custom_mappings: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:
    mappings = dict(DEFAULT_TYPE_MAPPINGS)
    if custom_mappings:
        mappings.update(custom_mappings)

    bounds = confirmed_layout.get("bounds", {})
    devices = confirmed_layout.get("devices", [])
    texts = confirmed_layout.get("texts", [])

    operations: List[Dict[str, Any]] = []

    # Track used names to guarantee uniqueness in WinCC HMIObjects
    used_names: set[str] = set()

    def get_unique_name(base: str) -> str:
        clean = "".join(c if c.isalnum() or c == '_' else '_' for c in base).strip('_')
        if not clean:
            clean = "obj"
        candidate = clean
        idx = 1
        while candidate.lower() in used_names:
            candidate = f"{clean}_{idx}"
            idx += 1
        used_names.add(candidate.lower())
        return candidate

    # 1. Process Devices / Blocks
    for dev in devices:
        dev_type = dev.get("device_type", "Generic")
        tag = dev.get("tag", "").strip()
        cad_coords = dev.get("cad_coordinates", {})
        cad_x = float(cad_coords.get("x", 0.0))
        cad_y = float(cad_coords.get("y", 0.0))

        # Check if pre-calculated wincc_coordinates exist in confirmed_layout
        pre_coords = dev.get("wincc_coordinates")
        if pre_coords and "left" in pre_coords and "top" in pre_coords:
            wx = int(pre_coords["left"])
            wy = int(pre_coords["top"])
        else:
            wx, wy = transform_cad_to_wincc_coords(cad_x, cad_y, bounds, canvas_width, canvas_height, padding)

        mapping = mappings.get(dev_type, mappings["Generic"])
        hmi_type = mapping["hmi_type"]
        w = mapping.get("width", 40)
        h = mapping.get("height", 40)

        # Center the object on the coordinate
        obj_left = max(0, wx - w // 2)
        obj_top = max(0, wy - h // 2)

        obj_name = get_unique_name(tag if tag else dev.get("id", "dev"))

        props = {
            "Left": obj_left,
            "Top": obj_top,
            "Width": w,
            "Height": h
        }

        # Merge mapped properties
        for k, v in mapping.get("properties", {}).items():
            if isinstance(v, str) and "{TAG}" in v:
                props[k] = v.replace("{TAG}", tag if tag else obj_name)
            else:
                props[k] = v

        operations.append({
            "action": "create",
            "name": obj_name,
            "objectType": hmi_type,
            "properties": props
        })

    # 2. Process Static Texts / Labels
    for txt in texts:
        content = txt.get("text", "").strip()
        if not content:
            continue

        cad_coords = txt.get("cad_coordinates", {})
        cad_x = float(cad_coords.get("x", 0.0))
        cad_y = float(cad_coords.get("y", 0.0))

        pre_coords = txt.get("wincc_coordinates")
        if pre_coords and "left" in pre_coords and "top" in pre_coords:
            wx = int(pre_coords["left"])
            wy = int(pre_coords["top"])
        else:
            wx, wy = transform_cad_to_wincc_coords(cad_x, cad_y, bounds, canvas_width, canvas_height, padding)

        text_name = get_unique_name(f"txt_{content[:12]}")

        # Estimate width from content length
        estimated_w = max(60, len(content) * 10)
        operations.append({
            "action": "create",
            "name": text_name,
            "objectType": "HMIStaticText",
            "properties": {
                "Left": wx,
                "Top": wy,
                "Width": estimated_w,
                "Height": 24,
                "GlobalColorScheme": False,
                "Text": content
            }
        })

    picture_spec: Dict[str, Any] = {
        "mode": picture_mode,
        "width": int(canvas_width),
        "height": int(canvas_height)
    }
    if picture_mode != "new":
        picture_spec["name"] = picture_name

    manifest = {
        "schemaVersion": 1,
        "picture": picture_spec,
        "operations": operations
    }
    return manifest

def main():
    parser = argparse.ArgumentParser(description="Convert confirmed CAD layout to WinCC Schema 1 manifest.")
    parser.add_argument("--confirmed-layout", required=True, help="Path to confirmed_layout.json")
    parser.add_argument("--output-manifest", required=True, help="Path to output manifest-schema1.json")
    parser.add_argument("--picture-name", default="ProcessOverview.pdl", help="Target WinCC picture name")
    parser.add_argument("--picture-mode", default="active", choices=["active", "new"], help="Picture mode: active or new")
    parser.add_argument("--canvas-width", type=int, default=1920, help="Target canvas width in pixels")
    parser.add_argument("--canvas-height", type=int, default=1080, help="Target canvas height in pixels")
    parser.add_argument("--padding", type=int, default=80, help="Canvas padding in pixels")
    parser.add_argument("--mapping-config", default="", help="Optional JSON file with custom type mappings")
    args = parser.parse_args()

    layout_file = os.path.abspath(args.confirmed_layout)
    if not os.path.exists(layout_file):
        raise FileNotFoundError(f"Confirmed layout file not found: {layout_file}")

    with open(layout_file, "r", encoding="utf-8-sig") as f:
        layout_data = json.load(f)

    custom_mappings = None
    if args.mapping_config and os.path.exists(args.mapping_config):
        with open(args.mapping_config, "r", encoding="utf-8-sig") as f:
            custom_mappings = json.load(f)

    manifest = build_schema1_manifest(
        confirmed_layout=layout_data,
        picture_name=args.picture_name,
        picture_mode=args.picture_mode,
        canvas_width=args.canvas_width,
        canvas_height=args.canvas_height,
        padding=args.padding,
        custom_mappings=custom_mappings
    )

    out_file = os.path.abspath(args.output_manifest)
    os.makedirs(os.path.dirname(out_file), exist_ok=True)
    with open(out_file, "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2, ensure_ascii=False)

    report = {
        "status": "Success",
        "confirmed_layout": layout_file,
        "manifest_path": out_file,
        "picture_name": args.picture_name,
        "total_operations": len(manifest["operations"])
    }
    print(json.dumps(report, indent=2, ensure_ascii=False))

if __name__ == "__main__":
    main()
