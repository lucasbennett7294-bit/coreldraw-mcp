[CmdletBinding()]
param(
    [string]$Python,
    [string]$EnvironmentDirectory = (Join-Path $PSScriptRoot '.venv'),
    [switch]$RegisterCodex,
    [ValidatePattern('^[A-Za-z0-9_-]+$')]
    [string]$ServerName = 'coreldraw',
    [ValidatePattern('^CorelDRAW\.Application(\.[1-9][0-9]{0,2})?$')]
    [string]$CorelProgId = 'CorelDRAW.Application'
)

$ErrorActionPreference = 'Stop'
$runtime = Join-Path $EnvironmentDirectory 'Scripts\python.exe'
$requirements = Join-Path $PSScriptRoot 'requirements.txt'
$server = Join-Path $PSScriptRoot 'server.py'
$validatePython = 'import struct, sys; print(sys.executable); sys.exit(0 if sys.version_info[:2] == (3, 12) and struct.calcsize("P") == 8 else 1)'

if (!(Test-Path -LiteralPath $runtime -PathType Leaf)) {
    if ($Python) {
        $base = & $Python -c $validatePython
    } else {
        $launcher = Get-Command py.exe -ErrorAction SilentlyContinue
        if ($launcher) {
            $base = & $launcher.Source -3.12 -c $validatePython
        } else {
            $default = Get-Command python.exe -ErrorAction SilentlyContinue
            if (!$default) { throw 'Install 64-bit Python 3.12 or pass its executable with -Python.' }
            $base = & $default.Source -c $validatePython
        }
    }
    if ($LASTEXITCODE -ne 0 -or !$base) { throw 'The installer requires 64-bit Python 3.12.' }
    & $base -m venv $EnvironmentDirectory
    if ($LASTEXITCODE -ne 0) { throw 'Python could not create the virtual environment.' }
}

& $runtime -c $validatePython | Out-Null
if ($LASTEXITCODE -ne 0) { throw 'Choose a new environment folder for 64-bit Python 3.12.' }

$uv = Get-Command uv.exe -ErrorAction SilentlyContinue
if ($uv) {
    & $uv.Source pip install --python $runtime -r $requirements
} else {
    & $runtime -m pip --disable-pip-version-check install -r $requirements
}
if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed. See the package installer output above.' }

if ($RegisterCodex) {
    $codex = Get-Command codex -ErrorAction SilentlyContinue
    if (!$codex) { throw 'The environment is ready. Install the Codex CLI or add this stdio server in your MCP client.' }
    $runtime = (Resolve-Path -LiteralPath $runtime).Path
    & $codex mcp add $ServerName --env "CORELDRAW_PROG_ID=$CorelProgId" -- $runtime -u -B -X utf8 $server
    if ($LASTEXITCODE -ne 0) { throw 'Codex could not register the MCP server.' }
    & $codex mcp get $ServerName
    if ($LASTEXITCODE -ne 0) { throw 'Codex did not return the expected MCP registration.' }
} else {
    Write-Output "MCP command: $runtime"
    Write-Output "MCP arguments: -u -B -X utf8 $server"
    Write-Output "MCP environment: CORELDRAW_PROG_ID=$CorelProgId"
}
