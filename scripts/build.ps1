# Baut Solarit.exe (portabler Ordner) und dist\Solarit-win-x64-v<version>.zip
# Aufruf:  powershell -ExecutionPolicy Bypass -File scripts\build.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$pkg = Get-Content "$root\package.json" -Raw | ConvertFrom-Json
$ver = $pkg.version

# Kurzer Build-Pfad (Windows-Pfadlängen-Grenze)
$B = Join-Path $env:TEMP 'solarit-build'
if (Test-Path $B) { Remove-Item $B -Recurse -Force }
$out = "$B\Solarit"
New-Item -ItemType Directory -Force $out | Out-Null

$electronDist = "$root\node_modules\electron\dist"
if (-not (Test-Path "$electronDist\electron.exe")) { throw "Electron fehlt - erst 'npm install' ausfuehren" }
Copy-Item "$electronDist\*" $out -Recurse -Force
Remove-Item "$out\resources\default_app.asar" -ErrorAction SilentlyContinue
Rename-Item "$out\electron.exe" 'Solarit.exe'

$app = "$out\resources\app"
New-Item -ItemType Directory -Force "$app\node_modules\jszip\dist" | Out-Null
[ordered]@{ name = 'solarit'; productName = 'Solarit'; version = $ver; main = 'main.js'; solarit = $pkg.solarit } |
  ConvertTo-Json -Depth 5 | Set-Content -Encoding ascii "$app\package.json"
Copy-Item "$root\main.js", "$root\preload.js", "$root\updater.js", "$root\agent-bridge.js" $app
Copy-Item "$root\renderer", "$root\assets" $app -Recurse
Copy-Item "$root\node_modules\jszip\dist\jszip.min.js" "$app\node_modules\jszip\dist\"

Push-Location $root
node -e "require('rcedit')(process.argv[1],{icon:'assets/icon.ico','version-string':{ProductName:'Solarit',FileDescription:'Solarit Word-Editor',CompanyName:'Solarit',OriginalFilename:'Solarit.exe',InternalName:'Solarit'},'file-version':process.argv[2],'product-version':process.argv[2]}).catch(e=>{console.error(e);process.exit(1)})" "$out\Solarit.exe" $ver
Pop-Location

New-Item -ItemType Directory -Force "$root\dist" | Out-Null
$zip = "$root\dist\Solarit-win-x64-v$ver.zip"
if (Test-Path $zip) { Remove-Item $zip }
tar.exe -a -c -f $zip -C $B Solarit
if ($LASTEXITCODE) { throw 'ZIP erstellen fehlgeschlagen' }
Write-Host "OK  $out"
Write-Host "OK  $zip  ($([math]::Round((Get-Item $zip).Length / 1MB)) MB)"
