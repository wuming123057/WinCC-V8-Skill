# Visual CAD Layout Reviewer & Editor

Standalone HTML5 visualizer for reviewing and editing equipment outlines extracted from AutoCAD DXF drawings before generating Siemens WinCC Graphics Designer pictures.

## Features
- **Zero-Dependency**: Single HTML file, runs directly in any modern browser without web servers or internet.
- **Interactive Canvas**: High-performance pan & zoom, responsive coordinate grid, WinCC-styled dark industrial theme.
- **Equipment Inspection**: Visualizes equipment blocks (Pumps, Valves, Motors, Tanks, Sensors) with tag labels.
- **Direct Editing**: Click to select, drag to reposition, edit tag names and mapped WinCC types.
- **Coordinate Conversion**: Real-time display of CAD coordinates vs. WinCC screen pixel coordinates (1920x1080).
- **One-Click Export**: Generates `confirmed_layout.json` ready for `wincc-schema-builder`.
