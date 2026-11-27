# AutoCAD-MCP v1.1

**Let Claude do drafting work in AutoCAD — only with your approval, on your screen.**

Created by **Mohd Yusuf**.

Claude studies your markup and your drawing, explains its plan, draws a preview in AutoCAD,
and you click **Keep** or **Undo**. Nothing changes in your drawing without your Yes.

## The rules it follows

| Rule | How |
|---|---|
| You choose the drawing | Claude can connect only after you click **MCP Allow** in that drawing (valid 10 minutes, one connection) |
| Plan first | Claude must write its strategy and assumptions, then a dry run checks every step. Nothing changes |
| You see it before it is kept | The preview is drawn in AutoCAD (items to erase show red). A box asks **Yes = keep / No = undo everything** |
| Backup first | A copy of the saved drawing goes to `_mcp_backups` beside it before every change |
| Stop at any time | **MCP Pause** blocks every command. Only you can resume |
| Shuts itself off | After 30 minutes idle, 8 hours, or when another drawing becomes active |
| Privacy mode | **MCP Privacy**: no screenshots to Claude, drawing text hidden |
| Everything logged | Every call, Yes, No and backup in `autocad_mcp_log.txt` |
| Fixed commands only | No "run any command" and no "run any LISP" — 16 named commands |

## Requirements

- Windows 10/11
- AutoCAD 2021 or later (full AutoCAD, not AutoCAD LT)
- Claude Desktop

## Install (one line)

Open **PowerShell** (Start > type PowerShell > Enter) and paste:

```powershell
irm https://raw.githubusercontent.com/mohdyus1990-source/autocad-mcp/main/install.ps1 | iex
```

Tip: have AutoCAD open while you run it — the installer can then set up AutoCAD for you (it asks first).

Then:
1. Quit Claude Desktop from the tray icon (right-click > Quit) and open it again.
   **Settings > Developer** should show `autocad-mcp: running`.
2. AutoCAD now has an **MCP** ribbon tab. If the installer could not set up AutoCAD:
   - `OPTIONS` > Files > Trusted Locations > Add `%USERPROFILE%\mcp\autocad-mcp`
   - `CUILOAD` > Browse > `%USERPROFILE%\mcp\autocad-mcp\AutoCAD-MCP.cuix` > Load > Close
3. Open a **saved** drawing, type `MCPALLOW`, and ask Claude: *"connect to my drawing"*.

## Use it

- **With a markup:** attach the markup and say *"work on this markup"*.
- **Direct:** *"draw a 10 x 5 rectangle at 0,0 on layer M-EQPM"*.

Claude always: studies → strategy & assumptions → dry run → preview → **you click Keep or Undo** → verify → reports done.

## P&ID off-page connectors (OPC) — new in v1.1

Open the P&ID sheets in AutoCAD, connect to one, and ask Claude: *"number the OPC connectors"*.

1. `opc_scan` (read-only) reads every open sheet: its own number from the title block, and every OPC
   (target sheet on the left, connector number on the right, description above).
2. Each OPC is paired with its partner on the other sheet. Numbers run **per sheet pair** (01, 02 …),
   the same on both ends; agreed numbers are kept. Missing partners, both-ends-FROM/TO, and
   description mismatches are flagged, and matching descriptions are proposed.
3. An Excel log is written to `_mcp_reports` beside the drawing.
4. `opc_plan` turns the changes for the **connected** sheet into a dry run → preview → **Keep / Undo**.
   Switch to the next sheet, click **MCP Allow**, repeat.

Block and tag names live in `opc_config.json` (created on first use): `opc_blocks`, `sheet_tag`,
`connector_tag`, `description_tag`, `title_block_tags`.

## AutoCAD commands (yours — Claude cannot run them)

| Command | Does |
|---|---|
| `MCPALLOW` | Allow Claude to connect to this drawing (10 min, one connection) |
| `MCPPAUSE` | Pause / resume AutoCAD-MCP |
| `MCPPRIVATE` | Privacy mode on / off |
| `MCPSTATUS` | What AutoCAD-MCP is doing |
| `MCPLOG` / `MCPBACKUPS` / `MCPFOLDER` | Open the log / this drawing's backups / the install folder |

The **MCP ribbon tab** (`AutoCAD-MCP.cuix`, a partial customization file) has a button for each command
and loads `AutoCAD-MCP.lsp` in every drawing. Remove it with `CUIUNLOAD` > AUTOCAD-MCP.

## What Claude can do (v1.0)

Draw: line, polyline, rectangle, circle, arc, text, mtext, insert block (with attributes), aligned dimension, new layer.
Edit: move, copy, rotate, scale, erase, change layer, change text, change text height, offset, change block attribute.
Read: layers, blocks, drawing info, entities in an area, layout QC (text height, upside-down, overlaps), screenshot.

## Know the limits

- **An approval gate, not a sandbox.** The server runs with your Windows rights. Its code is the only limit on Claude,
  so other tools you connect to Claude (a shell, computer use, other AutoCAD servers) can bypass it. Keep those off while drafting.
- What a command returns (layer names, drawing text, screenshots) goes to Claude in the cloud. Privacy mode reduces this.
  Check your company's AI policy before using it on client drawings.
- The backup is the last **saved** version. Save before you start.
- Not yet: leaders, hatch, blocks from an outside library, "undo last job" from chat.

## Update / uninstall

- Update: run the install line again.
- Uninstall: `& "$env:USERPROFILE\mcp\autocad-mcp\uninstall.ps1"`

## License

MIT © 2026 Mohd Yusuf
