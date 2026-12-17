# solidworks-claude

Claude AI connected to SOLIDWORKS 2026 via a local MCP server (Windows, no tunnel needed).

## What it does

Gives Claude tools to control a running SOLIDWORKS instance directly:

| Tool | What it does |
|------|-------------|
| `sw_status` | Check whether SOLIDWORKS is running |
| `sw_new_part` | Create a new Part document |
| `sw_new_sketch_rectangle_extrude` | Sketch + Boss-Extrude a rectangle on any plane |
| `sw_hexagon_boss_extrude` | Sketch a regular hexagon on Top Plane and Boss-Extrude it |
| `sw_circle_cut_through_all` | Sketch a circle on Top Plane and cut through all |
| `sw_make_hex_nut` | Create a complete DIN 934 hex nut (M4–M12) in one step |
| `sw_rebuild` | Rebuild the active document |
| `sw_isometric_view` | Switch to isometric view |
| `sw_save` | Save the active document |
| `sw_get_mass_properties` | Return volume and mass |

## Requirements

- Windows 10/11
- SOLIDWORKS 2025 or 2026 installed and licensed
- Claude Desktop (desktop app)
- Python 3.10+

## Install

```powershell
pip install mcp pywin32
```

Then add this to `%APPDATA%\Claude\claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "solidworks": {
      "command": "python",
      "args": ["C:\\Users\\Stan\\Documents\\solidworks-claude\\server.py"]
    }
  }
}
```

Restart Claude Desktop after saving.

## Test

1. Open SOLIDWORKS
2. Restart Claude Desktop
3. In a new chat, click **+** > **Connectors** — `solidworks` tools should appear
4. Ask Claude: *"Create a new SOLIDWORKS part in millimetres. Sketch a 10x10 mm rectangle on the Top Plane, then Boss-Extrude it 10 mm."*
