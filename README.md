# AutoCAD MCP

AutoCAD MCP gives Claude Desktop or Codex a set of tools for inspecting and drafting in an open Windows AutoCAD drawing. You choose the drawing and review proposed changes in AutoCAD.

## Install on Windows

Use Windows 10 or 11, full AutoCAD (tested on AutoCAD 2021), and Claude Desktop or Codex. Open AutoCAD with a saved test drawing before setup.

1. Download this repository's [install.ps1](install.ps1) using GitHub's **Download raw file** button. Review it and, using Windows PowerShell in the download folder, run:

   ```powershell
   .\install.ps1
   ```

2. Choose **1 Claude Desktop**, **2 Codex**, or **3 Both**. The script installs the core server and its private Python environment. The server files are pinned to the pre-OPC core revision.
3. Approve the optional AutoCAD ribbon setup if allowed on your PC. For manual setup, add the printed install folder in **OPTIONS > Files > Trusted Locations**, then use **CUILOAD** to load the installed `AutoCAD-MCP.cuix`.
4. Fully quit and reopen the selected client. If the Codex CLI is unavailable or registration fails, add or update the exact TOML entry printed by the installer (typically in `%USERPROFILE%\.codex\config.toml`), then restart Codex.
5. In the saved test drawing, click **MCP Allow** or type `MCPALLOW`. Ask your client to **check AutoCAD MCP status and connect to my drawing**.

## First drawing

Ask the assistant to inspect layers, text, blocks or the screenshot. For a test edit, ask it to preview a simple line, then choose **Undo** in AutoCAD. The workflow uses a dry run, preview and on-screen approval. Save your drawing before editing so the backup reflects the latest saved version. **MCP Pause** lets you stop the connection.

Core tools support model-space drafting and common entity edits such as moving objects or changing text and block attributes. Paper-space schedule editing and reading the active AutoCAD selection remain outside the current core toolset. Use company-approved AI settings on project drawings.

## Update and uninstall

Rerun the core installer to update. Run the installed `uninstall.ps1` to remove the core files and Claude Desktop registration. If you configured Codex, remove the entry with `codex mcp remove autocad-mcp` or remove its TOML section, then restart Codex.

Development of P&ID off-page connectors continues on [dev/opc](../../tree/dev/opc).

Created by Mohd Yusuf. MIT license.
