# install.ps1 - AutoCAD-MCP v1.0 installer for Windows
# Created by Mohd Yusuf. MIT License.
#
# Run in PowerShell (normal user, not admin):
#   Download install.ps1 from GitHub and run .\install.ps1
#
# What it does (nothing else):
#   1. installs uv (a small Python manager) if it is missing - uv brings its own Python
#   2. puts AutoCAD-MCP in  %USERPROFILE%\mcp\autocad-mcp
#   3. makes a private Python (.venv) there with mcp==1.30.0, pywin32, pillow
#   4. checks the server loads (16 commands)
#   5. adds "autocad-mcp" to Claude Desktop's config (a backup copy is saved first)
#   6. optional, asks first: AutoCAD trusts the folder and loads the MCP ribbon tab + commands
# Run it again to update. uninstall.ps1 removes it.

param([ValidateSet("Claude", "Codex", "Both")][string]$Client)

$ErrorActionPreference = "Stop"
if (-not $Client) {
    $choice = Read-Host "Configure 1 = Claude Desktop, 2 = Codex, 3 = Both"
    $Client = switch ($choice) {
        "1" { "Claude" }
        "2" { "Codex" }
        "3" { "Both" }
        default { throw "Choose 1, 2, or 3, or pass -Client Claude, Codex, or Both." }
    }
}
$Repo = "https://raw.githubusercontent.com/mohdyus1990-source/autocad-mcp/2ab2f292ce99704fd002d8d66ef96c318a1acbbc"
$Dest = Join-Path $env:USERPROFILE "mcp\autocad-mcp"
$Py   = Join-Path $Dest ".venv\Scripts\python.exe"
$Stamp = Get-Date -Format "yyyyMMdd_HHmmss"

function Step($n, $text) { Write-Host ""; Write-Host "[$n/6] $text" -ForegroundColor Cyan }
function Ok($text)   { Write-Host "      OK  $text" -ForegroundColor Green }
function Warn($text) { Write-Host "      !!  $text" -ForegroundColor Yellow }

Write-Host "AutoCAD-MCP v1.0 installer - created by Mohd Yusuf" -ForegroundColor White
Write-Host "Folder: $Dest"

# ---------------------------------------------------------------- 1. uv
Step 1 "uv (Python manager)"
if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
    Write-Host "      uv not found - installing it for this user..."
    Invoke-RestMethod https://astral.sh/uv/install.ps1 | Invoke-Expression
    $env:Path = "$env:USERPROFILE\.local\bin;$env:Path"
}
if (-not (Get-Command uv -ErrorAction SilentlyContinue)) { throw "uv did not install. Close PowerShell, open it again, and re-run." }
Ok (& uv --version)

# ---------------------------------------------------------------- 2. files
Step 2 "Download AutoCAD-MCP files"
New-Item -ItemType Directory -Force -Path $Dest | Out-Null
foreach ($f in @("autocad_mcp.py", "AutoCAD-MCP.lsp", "AutoCAD-MCP.cuix", "uninstall.ps1")) {
    $target = Join-Path $Dest $f
    if (Test-Path $target) { Copy-Item $target "$target.bak-$Stamp" }
    try { Invoke-WebRequest -UseBasicParsing -Uri "$Repo/$f" -OutFile $target; Ok $f }
    catch { if ($f -eq "AutoCAD-MCP.cuix" -and (Test-Path $target)) { Warn "$f is in use by AutoCAD - kept the current one." } else { throw } }
}
# point the AutoCAD commands at this folder
$lsp = Join-Path $Dest "AutoCAD-MCP.lsp"
$lispHome = ($Dest + "\").Replace("\", "\\")
$text = [IO.File]::ReadAllText($lsp)
$text = [regex]::Replace($text, '(?m)^\(setq MCP-HOME .*; MCP-HOME-LINE\r?$', "(setq MCP-HOME `"$lispHome`")  ; MCP-HOME-LINE")
[IO.File]::WriteAllText($lsp, $text, [Text.Encoding]::Default)
Ok "AutoCAD-MCP.lsp points to $Dest"
# the ribbon tab file loads the commands from this PC's own path
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$cuix = Join-Path $Dest "AutoCAD-MCP.cuix"
$zip = [IO.Compression.ZipFile]::Open($cuix, "Update")
try {
    $e = $zip.GetEntry("LSPFiles.cui")
    $r = New-Object IO.StreamReader($e.Open()); $xml = $r.ReadToEnd(); $r.Close()
    $xml = $xml.Replace("MCP_LSP_PATH", [Security.SecurityElement]::Escape($lsp))
    $e.Delete()
    $w = New-Object IO.StreamWriter($zip.CreateEntry("LSPFiles.cui").Open(), (New-Object Text.UTF8Encoding $false)); $w.Write($xml); $w.Close()
} finally { $zip.Dispose() }
Ok "AutoCAD-MCP.cuix (MCP ribbon tab) points to the commands"

# ---------------------------------------------------------------- 3. python
Step 3 "Private Python with the add-ons"
& uv venv --allow-existing --python 3.12 (Join-Path $Dest ".venv")
if ($LASTEXITCODE -ne 0) { throw "uv venv failed." }
& uv pip install --python $Py "mcp==1.30.0" pywin32 pillow
if ($LASTEXITCODE -ne 0) { throw "Installing the add-ons failed." }
Ok "mcp 1.30.0, pywin32, pillow"

# ---------------------------------------------------------------- 4. self-check
Step 4 "Check the server loads"
$count = & $Py -c "import asyncio, sys; sys.path.insert(0, r'$Dest'); import autocad_mcp as a; print(len(asyncio.run(a.mcp.list_tools())))"
if ($LASTEXITCODE -ne 0 -or "$count".Trim() -ne "16") { throw "Server check failed (got '$count', expected 16)." }
Ok "16 commands"

# ---------------------------------------------------------------- 5. Claude config
Step 5 "Configure the selected AI client"
if ($Client -in @("Claude", "Both")) {
$configs = @()
$std = Join-Path $env:APPDATA "Claude\claude_desktop_config.json"
if (Test-Path $std) { $configs += $std }
$configs += Get-ChildItem -Path "$env:LOCALAPPDATA\Packages\Claude_*\LocalCache\Roaming\Claude\claude_desktop_config.json" -ErrorAction SilentlyContinue | ForEach-Object FullName
$configs += Get-ChildItem -Path "$env:LOCALAPPDATA\Claude-Data\*\claude_desktop_config.json" -ErrorAction SilentlyContinue | ForEach-Object FullName
if ($configs.Count -eq 0) {
    if (-not (Test-Path (Join-Path $env:APPDATA "Claude"))) { Warn "Claude Desktop folder not found. Install Claude Desktop, then run this again." }
    New-Item -ItemType Directory -Force -Path (Split-Path $std) | Out-Null
    [IO.File]::WriteAllText($std, "{}", (New-Object Text.UTF8Encoding $false))
    $configs = @($std)
}
foreach ($cfg in ($configs | Select-Object -Unique)) {
    Copy-Item $cfg "$cfg.before-autocad-mcp-$Stamp"
    $raw = [IO.File]::ReadAllText($cfg)
    if ([string]::IsNullOrWhiteSpace($raw)) { $raw = "{}" }
    try { $json = $raw | ConvertFrom-Json } catch { Warn "Could not read $cfg (not valid JSON). Skipped, left unchanged."; continue }
    if (-not $json.PSObject.Properties["mcpServers"]) { $json | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{}) }
    $entry = [pscustomobject]@{ command = $Py; args = [string[]]@((Join-Path $Dest "autocad_mcp.py")) }
    $json.mcpServers | Add-Member -NotePropertyName "autocad-mcp" -NotePropertyValue $entry -Force
    $out = $json | ConvertTo-Json -Depth 32
    $null = $out | ConvertFrom-Json   # must still read back
    [IO.File]::WriteAllText($cfg, $out, (New-Object Text.UTF8Encoding $false))
    Ok "$cfg  (backup: .before-autocad-mcp-$Stamp)"
    foreach ($old in @("autocad", "autocad-safe")) {
        if ($json.mcpServers.PSObject.Properties[$old]) { Warn "This config also has an older server '$old'. Remove it to avoid two AutoCAD servers." }
    }
}

}
if ($Client -in @("Codex", "Both")) {
    $server = Join-Path $Dest "autocad_mcp.py"
    $codex = Get-Command codex -ErrorAction SilentlyContinue
    if ($codex) {
        try {
            & $codex mcp add autocad-mcp -- $Py $server
            if ($LASTEXITCODE -ne 0) { throw "Codex registration returned exit code $LASTEXITCODE." }
            Ok "AutoCAD MCP registered in Codex"
        } catch {
            Warn "Codex registration failed. Use the manual setup below."
            $codex = $null
        }
    }
    if (-not $codex) {
        $codexHome = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $env:USERPROFILE ".codex" }
        Write-Host "Add or update this entry in $(Join-Path $codexHome 'config.toml'):"
        Write-Host "[mcp_servers.autocad-mcp]"
        Write-Host "command = '$Py'"
        Write-Host "args = ['$server']"
    }
}

# ---------------------------------------------------------------- 6. AutoCAD (optional)
Step 6 "AutoCAD setup (optional)"
$acad = $null
foreach ($id in @("AutoCAD.Application.25", "AutoCAD.Application.24", "AutoCAD.Application")) {
    try { $acad = [Runtime.InteropServices.Marshal]::GetActiveObject($id); break } catch { }
}
$manual = $true
function Retry($block) {   # AutoCAD rejects calls while a dialog or command is open
    for ($i = 1; $i -le 15; $i++) {
        try { return & $block } catch { if ($_.Exception.Message -notmatch "rejected") { throw }; Start-Sleep 1 }
    }
    throw "AutoCAD stayed busy. Close any dialog (for example CUI), press Esc, and run the installer again."
}
if ($acad) {
    Write-Host "      AutoCAD is running ($($acad.Version))."
    $ans = Read-Host "      Let this installer add $Dest to AutoCAD's Trusted Locations and load the MCP ribbon tab? (Y/N)"
    if ($ans -match '^[Yy]') {
        try {
            if ((Retry { $acad.Documents.Count }) -eq 0) { throw "No drawing is open in AutoCAD. Open any drawing, then run the installer again" }
            $doc = Retry { $acad.ActiveDocument }
            $trusted = [string](Retry { $doc.GetVariable("TRUSTEDPATHS") })
            if ($trusted -notlike "*$Dest*") { Retry { $doc.SetVariable("TRUSTEDPATHS", ($trusted.TrimEnd(";") + ";" + $Dest).TrimStart(";")) } | Out-Null }
            Ok "Trusted Locations"
            # always go through $acad.MenuGroups: PowerShell splits a COM collection returned from a function
            $n = Retry { $acad.MenuGroups.Count }
            for ($i = $n - 1; $i -ge 0; $i--) {
                if ((Retry { $acad.MenuGroups.Item($i).Name }) -eq "AUTOCAD-MCP") { Retry { $acad.MenuGroups.Item($i).Unload() } | Out-Null }
            }
            Retry { $acad.MenuGroups.Load($cuix) } | Out-Null
            Ok "MCP ribbon tab loaded - its commands load in every drawing"
            $manual = $false
        } catch { Warn "AutoCAD setup failed: $($_.Exception.Message). Do it by hand (see below)." }
    }
} else {
    Write-Host "      AutoCAD is not running - skipped. (Open AutoCAD and run this installer again to automate it.)"
}

# ---------------------------------------------------------------- done
Write-Host ""
Write-Host "Installed AutoCAD-MCP v1.0 in $Dest" -ForegroundColor Green
Write-Host "Created by Mohd Yusuf - AI with your approval, not AI in control."
Write-Host ""
Write-Host "NEXT:"
Write-Host "  1. Fully quit and reopen the AI client you configured."

if ($manual) {
    Write-Host "  2. In AutoCAD: OPTIONS > Files > Trusted Locations > Add: $Dest"
    Write-Host "     CUILOAD > Browse > $cuix > Load > Close   (adds the MCP tab and its commands)"
} else {
    Write-Host "  2. AutoCAD: the MCP tab is on the ribbon. If it is missing, run CUILOAD > $cuix"
}
Write-Host "  3. Open a SAVED drawing, type MCPALLOW, then ask your AI client: 'connect to my drawing'."
