#!/usr/bin/env python3
"""
Unit tests for build_schema.py in wincc-schema-builder.
"""

import os
import sys
import json
import tempfile
import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'scripts')))
from build_schema import build_schema1_manifest, transform_cad_to_wincc_coords

def test_transform_cad_to_wincc_coords():
    # CAD bounds: [0, 0] to [1000, 1000]
    # Canvas: 1920x1080, padding: 60
    bounds = {"min_x": 0.0, "min_y": 0.0, "max_x": 1000.0, "max_y": 1000.0}
    
    # Top-left in CAD is (0, 1000) -> should map to top-left in WinCC (padding, padding)
    wx, wy = transform_cad_to_wincc_coords(0.0, 1000.0, bounds, 1920, 1080, 60)
    assert wx == 60
    assert wy == 60

    # Bottom-right in CAD is (1000, 0) -> should map to bottom in WinCC
    wx2, wy2 = transform_cad_to_wincc_coords(1000.0, 0.0, bounds, 1920, 1080, 60)
    assert wx2 > 60
    assert wy2 > 60
    # Y must be inverted: lower CAD Y -> larger WinCC Y
    assert wy2 > wy

def test_build_schema1_manifest_generation():
    mock_layout = {
        "schema_version": 1,
        "source_file": "plant.dxf",
        "bounds": {"min_x": 0, "min_y": 0, "max_x": 800, "max_y": 600},
        "devices": [
            {
                "id": "blk_1",
                "tag": "P101A",
                "device_type": "Pump",
                "cad_coordinates": {"x": 200, "y": 400}
            },
            {
                "id": "blk_2",
                "tag": "FCV101",
                "device_type": "Valve",
                "cad_coordinates": {"x": 350, "y": 400}
            },
            {
                "id": "blk_3",
                "tag": "TK01",
                "device_type": "Tank",
                "cad_coordinates": {"x": 600, "y": 300}
            }
        ],
        "texts": [
            {
                "id": "txt_1",
                "text": "RAW WATER FEED",
                "cad_coordinates": {"x": 100, "y": 550}
            }
        ]
    }

    manifest = build_schema1_manifest(
        confirmed_layout=mock_layout,
        picture_name="WaterSystem.pdl",
        picture_mode="active",
        canvas_width=1920,
        canvas_height=1080,
        padding=80
    )

    assert manifest["schemaVersion"] == 1
    assert manifest["picture"]["name"] == "WaterSystem.pdl"
    assert manifest["picture"]["mode"] == "active"
    assert manifest["picture"]["width"] == 1920
    assert manifest["picture"]["height"] == 1080
    assert len(manifest["operations"]) == 4

    # Check operations
    op_map = {op["name"]: op for op in manifest["operations"]}
    assert "P101A" in op_map
    assert op_map["P101A"]["objectType"] == "HMICircle"
    assert op_map["P101A"]["properties"]["Left"] >= 0
    assert op_map["P101A"]["properties"]["Top"] >= 0

    assert "FCV101" in op_map
    assert op_map["FCV101"]["objectType"] == "HMIButton"
    assert op_map["FCV101"]["properties"]["Text"] == "FCV101"

    assert "TK01" in op_map
    assert op_map["TK01"]["objectType"] == "HMIRectangle"

    text_ops = [op for op in manifest["operations"] if op["objectType"] == "HMIStaticText"]
    assert len(text_ops) == 1
    assert text_ops[0]["properties"]["Text"] == "RAW WATER FEED"


def test_build_schema1_new_picture_mode_omits_name():
    mock_layout = {
        "bounds": {"min_x": 0, "min_y": 0, "max_x": 800, "max_y": 600},
        "devices": [{"id": "b1", "tag": "P101", "device_type": "Pump", "cad_coordinates": {"x": 100, "y": 100}}],
        "texts": []
    }
    manifest = build_schema1_manifest(
        confirmed_layout=mock_layout,
        picture_name="IgnoredInNewMode.pdl",
        picture_mode="new",
        canvas_width=1280,
        canvas_height=800
    )
    assert manifest["picture"]["mode"] == "new"
    assert "name" not in manifest["picture"]
    assert manifest["picture"]["width"] == 1280
    assert manifest["picture"]["height"] == 800
