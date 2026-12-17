"""
SOLIDWORKS MCP Server
Connects Claude AI to SOLIDWORKS via the COM API (local MCP, Windows only).
"""

import asyncio
import logging
import math
import sys
from typing import Any

try:
    import win32com.client
    import pywintypes
except ImportError:
    print("ERROR: pywin32 not installed. Run: pip install pywin32", file=sys.stderr)
    sys.exit(1)

from mcp.server import Server
from mcp.server.stdio import stdio_server
from mcp import types

logging.basicConfig(level=logging.INFO, stream=sys.stderr)
log = logging.getLogger("solidworks-mcp")

app = Server("solidworks-mcp")

SW_DOC_PART = 1
SW_DOC_ASSEMBLY = 2
SW_DOC_DRAWING = 3


def get_sw() -> Any:
    """Return the running SOLIDWORKS Application COM object."""
    try:
        sw = win32com.client.GetActiveObject("SldWorks.Application")
        sw.Visible = True
        return sw
    except pywintypes.com_error as exc:
        raise RuntimeError(
            "SOLIDWORKS is not running. Open SOLIDWORKS first, then retry."
        ) from exc


def get_active_part(sw: Any) -> Any:
    """Return the active Part document, raising if none is open."""
    doc = sw.ActiveDoc
    if doc is None:
        raise RuntimeError("No document is open in SOLIDWORKS.")
    if doc.GetType() != SW_DOC_PART:
        raise RuntimeError("Active document is not a Part. Open or activate a Part.")
    return doc


# ── Tool definitions ──────────────────────────────────────────────────────────

@app.list_tools()
async def list_tools() -> list[types.Tool]:
    return [
        types.Tool(
            name="sw_status",
            description="Check whether SOLIDWORKS is running and return the active document name.",
            inputSchema={"type": "object", "properties": {}},
        ),
        types.Tool(
            name="sw_new_part",
            description="Create a new empty SOLIDWORKS Part document.",
            inputSchema={"type": "object", "properties": {}},
        ),
        types.Tool(
            name="sw_new_sketch_rectangle_extrude",
            description=(
                "In the active Part, sketch a rectangle on a named plane "
                "(Top, Front, or Right) and Boss-Extrude it. "
                "Returns 'SUCCESS' or an error message."
            ),
            inputSchema={
                "type": "object",
                "properties": {
                    "plane": {
                        "type": "string",
                        "enum": ["Top Plane", "Front Plane", "Right Plane"],
                        "description": "Plane to sketch on.",
                    },
                    "width_mm": {
                        "type": "number",
                        "description": "Rectangle width in millimetres.",
                    },
                    "height_mm": {
                        "type": "number",
                        "description": "Rectangle height in millimetres.",
                    },
                    "depth_mm": {
                        "type": "number",
                        "description": "Extrusion depth in millimetres.",
                    },
                },
                "required": ["plane", "width_mm", "height_mm", "depth_mm"],
            },
        ),
        types.Tool(
            name="sw_rebuild",
            description="Force a rebuild of the active SOLIDWORKS document.",
            inputSchema={"type": "object", "properties": {}},
        ),
        types.Tool(
            name="sw_isometric_view",
            description="Set the active document to isometric (trimetric) view.",
            inputSchema={"type": "object", "properties": {}},
        ),
        types.Tool(
            name="sw_save",
            description="Save the active SOLIDWORKS document to the given file path (.SLDPRT).",
            inputSchema={
                "type": "object",
                "properties": {
                    "file_path": {
                        "type": "string",
                        "description": "Full Windows path, e.g. C:\\\\Users\\\\Stan\\\\Documents\\\\Part1.SLDPRT",
                    }
                },
                "required": ["file_path"],
            },
        ),
        types.Tool(
            name="sw_get_mass_properties",
            description="Return volume and mass of the active Part (requires a material or uses default density).",
            inputSchema={"type": "object", "properties": {}},
        ),
        types.Tool(
            name="sw_hexagon_boss_extrude",
            description=(
                "In the active Part, sketch a regular hexagon centred at the origin on Top Plane "
                "and Boss-Extrude it upward. Use this for the body of a hex nut."
            ),
            inputSchema={
                "type": "object",
                "properties": {
                    "across_flats_mm": {
                        "type": "number",
                        "description": "Width across flats (sleutelwijdte) in mm, e.g. 10 for M6.",
                    },
                    "depth_mm": {
                        "type": "number",
                        "description": "Extrusion height (nut thickness) in mm.",
                    },
                },
                "required": ["across_flats_mm", "depth_mm"],
            },
        ),
        types.Tool(
            name="sw_circle_cut_through_all",
            description=(
                "In the active Part, sketch a circle centred at the origin on Top Plane "
                "and cut it through all. Use this to bore the hole through a hex nut body."
            ),
            inputSchema={
                "type": "object",
                "properties": {
                    "diameter_mm": {
                        "type": "number",
                        "description": "Hole diameter in mm, e.g. 5.0 for M6.",
                    },
                },
                "required": ["diameter_mm"],
            },
        ),
        types.Tool(
            name="sw_make_hex_nut",
            description=(
                "Create a complete DIN 934 hex nut in a new SOLIDWORKS Part document. "
                "Provide the nominal thread size (4, 5, 6, 8, 10, or 12 for M4–M12)."
            ),
            inputSchema={
                "type": "object",
                "properties": {
                    "nominal_mm": {
                        "type": "number",
                        "description": "Nominal thread size: 4, 5, 6, 8, 10, or 12.",
                        "enum": [4, 5, 6, 8, 10, 12],
                    },
                },
                "required": ["nominal_mm"],
            },
        ),
    ]


# ── Tool handlers ─────────────────────────────────────────────────────────────

@app.call_tool()
async def call_tool(name: str, arguments: dict) -> list[types.TextContent]:

    def text(msg: str) -> list[types.TextContent]:
        return [types.TextContent(type="text", text=msg)]

    try:
        if name == "sw_status":
            sw = get_sw()
            doc = sw.ActiveDoc
            doc_name = doc.GetTitle() if doc else "(none)"
            version = sw.RevisionNumber()
            return text(f"SOLIDWORKS {version} is running. Active document: {doc_name}")

        elif name == "sw_new_part":
            sw = get_sw()
            template = sw.GetUserPreferenceStringValue(9)  # swDefaultTemplatePart
            if not template:
                template = ""
            doc = sw.NewDocument(template, 0, 0, 0)
            if doc is None:
                return text("ERROR: Could not create a new Part. Check the default template in SOLIDWORKS options.")
            return text(f"New Part created: {doc.GetTitle()}")

        elif name == "sw_new_sketch_rectangle_extrude":
            plane_name = arguments["plane"]
            w = float(arguments["width_mm"]) / 1000.0   # convert mm → m (SOLIDWORKS SI)
            h = float(arguments["height_mm"]) / 1000.0
            d = float(arguments["depth_mm"]) / 1000.0

            sw = get_sw()
            part = get_active_part(sw)
            model_ext = part.Extension

            # Select the plane
            sel_ok = model_ext.SelectByID2(plane_name, "PLANE", 0, 0, 0, False, 0, None, 0)
            if not sel_ok:
                return text(f"ERROR: Could not select plane '{plane_name}'.")

            part.InsertSketch2(True)
            part.ClearSelection2(True)

            # Draw centred rectangle
            sketch_mgr = part.SketchManager
            sketch_mgr.CreateCenterRectangle(0, 0, 0, w / 2, h / 2, 0)

            part.InsertSketch2(True)  # exit sketch

            # Select the sketch for extrusion
            part.ClearSelection2(True)

            # Boss-Extrude (blind, one direction)
            feature = part.FeatureManager.FeatureExtrusion3(
                True,   # single direction
                False,  # flip
                False,  # both directions
                0,      # type: blind
                0,      # type2
                d,      # depth
                0.0,    # depth2
                False, False, False, False,
                0.0, 0.0,
                False, False, False, False,
                True,   # merge
                True,   # start from sketch plane
                True,   # flip offset
                0, 0, False
            )

            if feature is None:
                return text(
                    "ERROR: Extrusion failed. Make sure a closed sketch is active and no dialogues are open in SOLIDWORKS."
                )

            part.ClearSelection2(True)
            return text(
                f"SUCCESS: Created Boss-Extrude of {arguments['width_mm']} x "
                f"{arguments['height_mm']} x {arguments['depth_mm']} mm on {plane_name}."
            )

        elif name == "sw_rebuild":
            sw = get_sw()
            doc = sw.ActiveDoc
            if doc is None:
                return text("ERROR: No active document.")
            doc.ForceRebuild3(False)
            return text("Rebuild complete.")

        elif name == "sw_isometric_view":
            sw = get_sw()
            doc = sw.ActiveDoc
            if doc is None:
                return text("ERROR: No active document.")
            doc.ShowNamedView2("*Isometric", 7)
            return text("Isometric view applied.")

        elif name == "sw_save":
            file_path = arguments["file_path"]
            sw = get_sw()
            doc = sw.ActiveDoc
            if doc is None:
                return text("ERROR: No active document.")
            errors = 0
            warnings = 0
            result = doc.SaveAs4(file_path, 0, 0, errors, warnings)
            if result:
                return text(f"Saved to: {file_path}")
            return text(f"ERROR: Save failed (errors={errors}, warnings={warnings}).")

        elif name == "sw_get_mass_properties":
            sw = get_sw()
            part = get_active_part(sw)
            mass_props = part.Extension.CreateMassProperty()
            mass_props.UseSystemUnits = True
            volume = mass_props.Volume * 1e6  # m³ → cm³
            mass = mass_props.Mass * 1000     # kg → g
            return text(f"Volume: {volume:.4f} cm³  |  Mass: {mass:.4f} g")

        elif name == "sw_hexagon_boss_extrude":
            across_flats = float(arguments["across_flats_mm"]) / 1000.0
            height = float(arguments["depth_mm"]) / 1000.0

            sw = get_sw()
            part = get_active_part(sw)
            model_ext = part.Extension

            sel_ok = model_ext.SelectByID2("Top Plane", "PLANE", 0, 0, 0, False, 0, None, 0)
            if not sel_ok:
                return text("ERROR: Could not select Top Plane.")

            part.InsertSketch2(True)
            part.ClearSelection2(True)

            sketch_mgr = part.SketchManager
            r_hex = (across_flats / 2) / math.cos(math.radians(30))
            # 30° offset so top/bottom faces of hex are flat (horizontal)
            angles = [math.radians(30 + i * 60) for i in range(6)]
            verts = [(r_hex * math.cos(a), r_hex * math.sin(a)) for a in angles]
            for i in range(6):
                x1, y1 = verts[i]
                x2, y2 = verts[(i + 1) % 6]
                sketch_mgr.CreateLine(x1, y1, 0, x2, y2, 0)

            part.InsertSketch2(True)
            part.ClearSelection2(True)

            feature = part.FeatureManager.FeatureExtrusion3(
                True, False, False, 0, 0, height, 0.0,
                False, False, False, False, 0.0, 0.0,
                False, False, False, False,
                True, True, True, 0, 0, False
            )
            if feature is None:
                return text("ERROR: Hexagon extrusion failed.")

            part.ClearSelection2(True)
            return text(
                f"SUCCESS: Hex body {arguments['across_flats_mm']} mm across flats, "
                f"{arguments['depth_mm']} mm tall."
            )

        elif name == "sw_circle_cut_through_all":
            diameter = float(arguments["diameter_mm"]) / 1000.0
            r_hole = diameter / 2

            sw = get_sw()
            part = get_active_part(sw)
            model_ext = part.Extension

            sel_ok = model_ext.SelectByID2("Top Plane", "PLANE", 0, 0, 0, False, 0, None, 0)
            if not sel_ok:
                return text("ERROR: Could not select Top Plane.")

            part.InsertSketch2(True)
            part.ClearSelection2(True)

            part.SketchManager.CreateCircleByRadius(0, 0, 0, r_hole)

            part.InsertSketch2(True)
            part.ClearSelection2(True)

            # swEndCondThroughAll = 1
            feature = part.FeatureManager.FeatureCut3(
                True, False, False, 1, 0, 0.001, 0.0,
                False, False, False, False, 0.0, 0.0,
                False, False, False, False,
                True, False, True
            )
            if feature is None:
                return text("ERROR: Circle cut failed. Try flipping direction or check sketch.")

            part.ClearSelection2(True)
            return text(f"SUCCESS: Circular hole ⌀{arguments['diameter_mm']} mm cut through all.")

        elif name == "sw_make_hex_nut":
            nominal = int(arguments["nominal_mm"])
            # DIN 934 dimensions: s = across flats, m = height, d1 = bore diameter
            din934 = {
                4:  {"s": 7.0,  "m": 3.2,  "d1": 3.4},
                5:  {"s": 8.0,  "m": 4.0,  "d1": 4.2},
                6:  {"s": 10.0, "m": 5.0,  "d1": 5.0},
                8:  {"s": 13.0, "m": 6.5,  "d1": 6.8},
                10: {"s": 17.0, "m": 8.0,  "d1": 8.5},
                12: {"s": 19.0, "m": 10.0, "d1": 10.2},
            }
            if nominal not in din934:
                return text(f"ERROR: Unsupported size M{nominal}. Choose from: {list(din934)}")

            dims = din934[nominal]
            s_m  = dims["s"]  / 1000.0
            m_m  = dims["m"]  / 1000.0
            d1_m = dims["d1"] / 2 / 1000.0  # radius

            sw = get_sw()
            template = sw.GetUserPreferenceStringValue(9)
            doc = sw.NewDocument(template or "", 0, 0, 0)
            if doc is None:
                return text("ERROR: Could not create a new Part.")

            model_ext = doc.Extension

            # --- hex body ---
            sel_ok = model_ext.SelectByID2("Top Plane", "PLANE", 0, 0, 0, False, 0, None, 0)
            if not sel_ok:
                return text("ERROR: Could not select Top Plane.")

            doc.InsertSketch2(True)
            doc.ClearSelection2(True)

            sketch_mgr = doc.SketchManager
            r_hex = (s_m / 2) / math.cos(math.radians(30))
            angles = [math.radians(30 + i * 60) for i in range(6)]
            verts = [(r_hex * math.cos(a), r_hex * math.sin(a)) for a in angles]
            for i in range(6):
                x1, y1 = verts[i]
                x2, y2 = verts[(i + 1) % 6]
                sketch_mgr.CreateLine(x1, y1, 0, x2, y2, 0)

            doc.InsertSketch2(True)
            doc.ClearSelection2(True)

            feat_hex = doc.FeatureManager.FeatureExtrusion3(
                True, False, False, 0, 0, m_m, 0.0,
                False, False, False, False, 0.0, 0.0,
                False, False, False, False,
                True, True, True, 0, 0, False
            )
            if feat_hex is None:
                return text("ERROR: Hex extrusion failed.")

            doc.ClearSelection2(True)

            # --- bore hole ---
            sel_ok = model_ext.SelectByID2("Top Plane", "PLANE", 0, 0, 0, False, 0, None, 0)
            if not sel_ok:
                return text("ERROR: Could not select Top Plane for bore.")

            doc.InsertSketch2(True)
            doc.ClearSelection2(True)

            doc.SketchManager.CreateCircleByRadius(0, 0, 0, d1_m)

            doc.InsertSketch2(True)
            doc.ClearSelection2(True)

            feat_cut = doc.FeatureManager.FeatureCut3(
                True, False, False, 1, 0, 0.001, 0.0,
                False, False, False, False, 0.0, 0.0,
                False, False, False, False,
                True, False, True
            )
            if feat_cut is None:
                return text(
                    f"ERROR: Bore cut failed. Hex body was created "
                    f"({dims['s']} mm / {dims['m']} mm), but hole ⌀{dims['d1']} mm was not cut."
                )

            doc.ClearSelection2(True)
            doc.ForceRebuild3(False)
            doc.ShowNamedView2("*Isometric", 7)

            return text(
                f"SUCCESS: M{nominal} hex nut (DIN 934) created — "
                f"across flats {dims['s']} mm, height {dims['m']} mm, bore ⌀{dims['d1']} mm."
            )

        else:
            return text(f"ERROR: Unknown tool '{name}'.")

    except RuntimeError as exc:
        return text(f"ERROR: {exc}")
    except Exception as exc:
        log.exception("Unexpected error in tool '%s'", name)
        return text(f"ERROR: {exc}")


# ── Entry point ───────────────────────────────────────────────────────────────

async def main() -> None:
    async with stdio_server() as (read_stream, write_stream):
        await app.run(read_stream, write_stream, app.create_initialization_options())


if __name__ == "__main__":
    asyncio.run(main())
