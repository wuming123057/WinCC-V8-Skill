#!/usr/bin/env python3
"""
Offline tests for wincc-cad-parser using ezdxf.
"""

import os
import sys
import json
import tempfile
import pytest
import ezdxf

# Add scripts directory to sys.path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'scripts')))
from parse_dxf import extract_dxf_layout

def test_extract_dxf_layout_creates_structured_json():
    with tempfile.TemporaryDirectory() as tmp_dir:
        dxf_path = os.path.join(tmp_dir, "test_pid.dxf")

        # 1. Create a synthetic DXF drawing using ezdxf
        doc = ezdxf.new('R2010')
        msp = doc.modelspace()

        # Define block definitions in drawing
        blk_pump = doc.blocks.new(name='PUMP_CENTRIFUGAL')
        blk_pump.add_circle(center=(0, 0), radius=15)

        blk_valve = doc.blocks.new(name='VALVE_GATE')
        blk_valve.add_line(start=(-10, -10), end=(10, 10))

        blk_tank = doc.blocks.new(name='TANK_STORAGE')
        blk_tank.add_lwpolyline(points=[(-20, -30), (20, -30), (20, 30), (-20, 30)], close=True)

        # Insert block references
        insert_p = msp.add_blockref('PUMP_CENTRIFUGAL', insert=(200, 300))
        insert_p.add_attrib(tag='TAG', text='P_101A')

        insert_v = msp.add_blockref('VALVE_GATE', insert=(400, 300))
        # Note: no tag attribute, will test nearby text linking

        insert_t = msp.add_blockref('TANK_STORAGE', insert=(700, 500))
        insert_t.add_attrib(tag='TAG', text='TK_01')

        # Add text tags
        msp.add_text('FCV_102', dxfattribs={'insert': (405, 315), 'height': 8})
        msp.add_text('HEADER_LINE', dxfattribs={'insert': (100, 800), 'height': 15})

        doc.saveas(dxf_path)

        # 2. Execute parser
        result = extract_dxf_layout(dxf_path)

        # 3. Verify assertions
        assert result["status"] == "Success"
        assert len(result["blocks"]) == 3
        assert len(result["texts"]) == 2

        blocks = {b["name"]: b for b in result["blocks"]}
        assert "PUMP_CENTRIFUGAL" in blocks
        assert blocks["PUMP_CENTRIFUGAL"]["type"] == "Pump"
        assert blocks["PUMP_CENTRIFUGAL"]["tag"] == "P_101A"
        assert blocks["PUMP_CENTRIFUGAL"]["x"] == 200.0
        assert blocks["PUMP_CENTRIFUGAL"]["y"] == 300.0

        assert "VALVE_GATE" in blocks
        assert blocks["VALVE_GATE"]["type"] == "Valve"
        # Nearby text FCV_102 should be associated
        assert blocks["VALVE_GATE"]["tag"] == "FCV_102"

        assert "TANK_STORAGE" in blocks
        assert blocks["TANK_STORAGE"]["type"] == "Tank"
        assert blocks["TANK_STORAGE"]["tag"] == "TK_01"

        # Check bounds
        bounds = result["bounds"]
        assert bounds["min_x"] <= 100.0
        assert bounds["max_x"] >= 700.0
        assert bounds["min_y"] <= 300.0
        assert bounds["max_y"] >= 800.0
        assert bounds["width"] > 0
        assert bounds["height"] > 0

def test_parse_dxf_cli_execution():
    with tempfile.TemporaryDirectory() as tmp_dir:
        dxf_path = os.path.join(tmp_dir, "sample.dxf")
        doc = ezdxf.new('R2010')
        msp = doc.modelspace()
        msp.add_text('MAIN_FEED', dxfattribs={'insert': (50, 50), 'height': 10})
        doc.saveas(dxf_path)

        # Run CLI parse_dxf.py
        script_path = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'scripts', 'parse_dxf.py'))
        out_dir = os.path.join(tmp_dir, "output")

        import subprocess
        res = subprocess.run(
            [sys.executable, script_path, "--dxf", dxf_path, "--output-dir", out_dir],
            capture_output=True,
            text=True
        )
        assert res.returncode == 0

        # Check draft_layout.json exists and valid
        draft_json = os.path.join(out_dir, "draft_layout.json")
        assert os.path.exists(draft_json)
        with open(draft_json, "r", encoding="utf-8") as f:
            data = json.load(f)
        assert data["status"] == "Success"
        assert len(data["texts"]) == 1
        assert data["texts"][0]["text"] == "MAIN_FEED"

        # Check editor.html exists and contains injected json
        editor_html = os.path.join(out_dir, "editor.html")
        assert os.path.exists(editor_html)
        with open(editor_html, "r", encoding="utf-8") as f:
            html = f.read()
        assert "window.INITIAL_LAYOUT_DATA" in html
        assert "MAIN_FEED" in html
