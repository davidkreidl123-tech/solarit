# Installiert den zuletzt gebauten Solarit-Ordner nach %LOCALAPPDATA%\Programs\Solarit
# und legt Verknuepfungen auf dem Desktop und im Startmenue an.
$ErrorActionPreference = 'Stop'
$src = Join-Path $env:TEMP 'solarit-build\Solarit'
if (-not (Test-Path "$src\Solarit.exe")) { throw "Kein Build gefunden - erst scripts\build.ps1 ausfuehren" }
$dst = Join-Path $env:LOCALAPPDATA 'Programs\Solarit'

# Laufendes Solarit sanft schließen (wie ein Klick auf X: es speichert vorher) – niemals hart beenden
$running = Get-Process Solarit -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$dst*" }
if ($running) {
  $running | Where-Object { $_.MainWindowHandle -ne 0 } | ForEach-Object { [void]$_.CloseMainWindow() }
  for ($i = 0; $i -lt 40 -and (Get-Process -Id $running.Id -ErrorAction SilentlyContinue); $i++) { Start-Sleep -Milliseconds 500 }
  if (Get-Process -Id $running.Id -ErrorAction SilentlyContinue) {
    throw 'Solarit ist noch offen (evtl. wartet eine Rückfrage zum Speichern). Bitte Solarit schließen und erneut ausführen.'
  }
}
New-Item -ItemType Directory -Force $dst | Out-Null
robocopy $src $dst /MIR /R:3 /W:1 /NFL /NDL /NJH /NJS /NP | Out-Null
if ($LASTEXITCODE -ge 8) { throw "Kopieren fehlgeschlagen ($LASTEXITCODE)" }

$sh = New-Object -ComObject WScript.Shell
$links = @(
  (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Solarit.lnk'),
  (Join-Path ([Environment]::GetFolderPath('Programs')) 'Solarit.lnk')
)
foreach ($l in $links) {
  $s = $sh.CreateShortcut($l)
  $s.TargetPath = "$dst\Solarit.exe"
  $s.WorkingDirectory = $dst
  $s.IconLocation = "$dst\Solarit.exe,0"
  $s.Description = 'Solarit PDF Reader'
  $s.Save()
}
Write-Host "Installiert: $dst"
Write-Host "Verknuepfungen: $($links -join ', ')"
