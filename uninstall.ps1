# uninstall.ps1 - removes AutoCAD-MCP v1.0
# Created by Mohd Yusuf. MIT License.
#
# Run in PowerShell:
#   & "$env:USERPROFILE\mcp\autocad-mcp\uninstall.ps1"
#
# Removes the "autocad-mcp" entry from Claude Desktop's config (a backup copy is saved first),
# then asks before deleting the AutoCAD-MCP folder. Drawings and _mcp_backups folders are not touched.

$ErrorActionPreference = "Stop"
$Dest  = Join-Path $env:USERPROFILE "mcp\autocad-mcp"
$Stamp = Get-Date -Format "yyyyMMdd_HHmmss"

$configs = @()
$configs += Get-ChildItem -Path "$env:APPDATA\Claude\claude_desktop_config.json" -ErrorAction SilentlyContinue | ForEach-Object FullName
$configs += Get-ChildItem -Path "$env:LOCALAPPDATA\Packages\Claude_*\LocalCache\Roaming\Claude\claude_desktop_config.json" -ErrorAction SilentlyContinue | ForEach-Object FullName
$configs += Get-ChildItem -Path "$env:LOCALAPPDATA\Claude-Data\*\claude_desktop_config.json" -ErrorAction SilentlyContinue | ForEach-Object FullName

foreach ($cfg in ($configs | Select-Object -Unique)) {
    $json = [IO.File]::ReadAllText($cfg) | ConvertFrom-Json
    if ($json.mcpServers -and $json.mcpServers.PSObject.Properties["autocad-mcp"]) {
        Copy-Item $cfg "$cfg.before-uninstall-$Stamp"
        $json.mcpServers.PSObject.Properties.Remove("autocad-mcp")
        [IO.File]::WriteAllText($cfg, ($json | ConvertTo-Json -Depth 32), (New-Object Text.UTF8Encoding $false))
        Write-Host "Removed autocad-mcp from $cfg" -ForegroundColor Green
    }
}

foreach ($id in @("AutoCAD.Application.25", "AutoCAD.Application.24")) {
    try {
        $acad = [Runtime.InteropServices.Marshal]::GetActiveObject($id); $groups = $acad.MenuGroups
        for ($i = $groups.Count - 1; $i -ge 0; $i--) { if ($groups.Item($i).Name -eq "AUTOCAD-MCP") { $groups.Item($i).Unload(); Write-Host "MCP ribbon tab unloaded from AutoCAD." -ForegroundColor Green } }
        break
    } catch { }
}

$ans = Read-Host "Delete the folder $Dest ? (Y/N)"
if ($ans -match '^[Yy]') {
    Set-Location $env:USERPROFILE
    Remove-Item -Recurse -Force $Dest
    Write-Host "Folder deleted." -ForegroundColor Green
}
Write-Host ""
Write-Host "If AutoCAD was closed: run CUIUNLOAD, pick AUTOCAD-MCP, Unload. Remove the folder from Trusted Locations."
Write-Host "Then quit Claude Desktop from the tray and open it again."
