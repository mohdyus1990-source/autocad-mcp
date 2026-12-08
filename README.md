# AutoCAD-MCP v1.5

OPC development build. Install on a test Windows profile if you need to retain a core installation on the same PC. Both installers use the same install folder and AutoCAD ribbon.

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
irm https://raw.githubusercontent.com/mohdyus1990-source/autocad-mcp/dev/opc/install.ps1 | iex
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

## One rule for the AI

While you work on a drawing, the AI must use **only the AutoCAD-MCP tools**. The server tells every
client (Claude, Copilot, Codex) this when it starts and again when it connects to a drawing: no Desktop
Commander, shell, scripts or other COM access to drawings. Those would skip your MCP Allow, dry run,
Keep / Undo and privacy gates. If a step is not possible with the tools, the AI must say so and stop.
For full certainty, turn other local tools (e.g. Desktop Commander) off in your AI client while you
work on drawings.

## P&ID off-page connectors (OPC) — v1.5

Each OPC shows **referenced drawing | connector number**, e.g. `A-102 | 07` on A-101 and `A-101 | 07` on A-102.
The connector number (right half) is written for confident pairs. A blank or wrong drawing number (left half) is written only when exactly one drawing fits the line trace (`apply_drawing_suggestions`, on by default; set it to `false` to only report it). Everything goes through dry run → preview → Keep / Undo. Never TO / FROM, never descriptions.

- *"connect the OPCs"* → `opc_connect`: reads the connected drawing (each layout = one drawing; number from the
  title block, or you pick it once on screen), counts lines leaving / entering each drawing from the OPC arrow,
  pairs each OPC with its partner (reciprocal reference + line number / existing number / description / pipe),
  and dry-runs numbers for the connected drawing. Existing valid numbers are kept; ambiguous, one-sided,
  duplicate and conflicting connectors are reported, not changed. The change log is saved first.
- *"review the OPCs"* → `opc_review`, **sheet by sheet**: first a suggested sheet order for the flow (suggestion only). Then per sheet one box with lines IN / OUT, every issue (wrong or missing drawing number, connector numbers that don't match, one-sided lines, arrows) and the suggested fixes as `[drawing | number]` before → after. **Yes** circles the issue OPCs in **red** (numbered), then their partners on the other sheets in **green**; then accept or skip that sheet. The circles are temporary (layer `MCP-REVIEW-TEMP`, removed afterwards). Everything accepted goes into one dry-run plan → one **Keep / Undo**. Say *"done"* when finished and Claude picks up the plan (`opc_review_status`).
- *"show me 3C332"* → `opc_show`: zooms to that OPC and highlights it (view only).
- `preview_and_approve` → **Keep / Undo** on your screen.
- *"verify / check the OPCs"* → `opc_verify`: every issue as ERROR / WARNING / INFORMATION (drawing, handle,
  location, referenced drawing, connector, line number, expected, actual, action) and a **PASS / PASS WITH
  WARNINGS / FAIL** result, plus an Excel report. After a kept plan it also checks the approved changes landed.

Settings in `opc_config.json`: block and tag names, `pair_scope` (`sheet_pair` or `project`), `number_format`
(`02`), `preserve_existing`, `reuse_retired_numbers`, `apply_drawing_suggestions`, `line_tag`, `line_number_regex`. Used numbers are kept in
`_mcp_reports\opc_numbers_ledger.json` so retired numbers are not reused.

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

Reports and the number ledger go to `_mcp_reports` beside the drawing — or, for drawings in ACC / BIM 360 / Autodesk Docs folders, to `%USERPROFILE%\mcp\autocad-mcp\_mcp_reports` so nothing syncs to the project.
