"""
SOLIDWORKS MCP Server
Connects Claude AI to SOLIDWORKS via the COM API (local MCP, Windows only).
"""

import asyncio
import logging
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
