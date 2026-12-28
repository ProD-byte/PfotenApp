<#
  Neue Version der Pfoten App veröffentlichen – in einem Schritt.

  Beispiel:
    .\veroeffentlichen.ps1 -Version 1.2.0 -Neuerungen "- Neue Spalte im Excel-Export`n- Fehler beim Drucken behoben"

  Ablauf: Version eintragen -> Selbsttest -> App bauen -> Installer bauen -> Git-Commit + Tag + Push
          -> Release im Download-Repository (alle installierten Apps finden das Update beim nächsten Start)
          -> Installer und Quellcode nach H:\Kreativ und Basteln\Software\PfotenApp sichern.
  Mit -NurBauen wird nichts veröffentlicht (zum Ausprobieren).
#>
param(
    [Parameter(Mandatory = $true)][string]$Version,
    [string]$Neuerungen = "",
    [switch]$NurBauen
)
$ErrorActionPreference = "Continue"   # native Programme schreiben Infos nach stderr; Fehler prüfen wir selbst
Set-Location $PSScriptRoot
$py = ".\.venv\Scripts\python.exe"
$iscc = "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
$download = "ProD-byte/PfotenApp-Download"

function Schritt($text) { Write-Host "`n=== $text ===" -ForegroundColor Cyan }

if ($Version -notmatch '^\d+\.\d+\.\d+$') { throw "Version bitte im Format 1.2.3 angeben." }
$alt = (Select-String pfoten\__init__.py -Pattern '__version__ = "(.+)"').Matches[0].Groups[1].Value
$schonVeroeffentlicht = [bool](git tag --list "v$Version")
if ([version]$Version -lt [version]$alt -or ([version]$Version -eq [version]$alt -and $schonVeroeffentlicht)) {
    throw "Version $Version ist nicht neuer als die aktuelle Version $alt (oder schon veröffentlicht)."
}
if (-not (Test-Path $iscc)) { throw "Inno Setup fehlt: winget install JRSoftware.InnoSetup" }
if (-not $NurBauen -and -not $Neuerungen) { throw "Bitte mit -Neuerungen beschreiben, was neu ist (wird den Nutzern angezeigt)." }

Schritt "Version $alt -> $Version"
$init = "`"`"`"Pfoten App – Tierschutz-Vermittlung mit Word, PDF und Excel.`"`"`"`n__version__ = `"$Version`"`n"
[IO.File]::WriteAllText("$PSScriptRoot\pfoten\__init__.py", $init, (New-Object Text.UTF8Encoding $false))

Schritt "Selbsttest"
$env:QT_QPA_PLATFORM = "windows"
& $py -W ignore tests\selbsttest.py 2>$null | Select-String "FEHL|ALLES"
$testOk = $LASTEXITCODE -eq 0
reg delete "HKCU\Software\PfotenAppSelbsttest" /f 2>$null | Out-Null
if (-not $testOk) { throw "Selbsttest fehlgeschlagen – nichts veröffentlicht." }

Schritt "App bauen"
& $py -m PyInstaller PfotenApp.spec --noconfirm --log-level ERROR 2>$null
if ($LASTEXITCODE -ne 0) { throw "PyInstaller fehlgeschlagen." }
Remove-Item dist\PfotenApp\daten, dist\PfotenApp\_temp -Recurse -Force -ErrorAction SilentlyContinue

Schritt "Installer bauen"
& $iscc /Q "/DAppVersion=$Version" installer\PfotenApp.iss
if ($LASTEXITCODE -ne 0) { throw "Inno Setup fehlgeschlagen." }
$setup = "installer\Ausgabe\PfotenApp-Setup-$Version.exe"
$stabil = "installer\Ausgabe\PfotenApp-Setup.exe"     # gleichbleibender Name -> Download-Link ändert sich nie
Copy-Item $setup $stabil -Force
Write-Host ("Installer: {0} ({1:N0} MB)" -f $setup, ((Get-Item $setup).Length / 1MB))

if ($NurBauen) { Write-Host "`nNur gebaut, nichts veröffentlicht." -ForegroundColor Yellow; exit 0 }

Schritt "Git: Commit, Tag, Push"
git add -A
git commit -q -m "Version $Version`n`n$Neuerungen"   # nichts zu committen ist ok
git tag "v$Version"
git push -q
git push -q origin "v$Version"

Schritt "Release veröffentlichen"
$notizen = "## Neu in Version $Version`n`n$Neuerungen`n`n---`nInstallierte Apps aktualisieren sich selbst (Hinweis beim Start). " +
           "Neuinstallation: **PfotenApp-Setup.exe** herunterladen und starten. Daten in *Dokumente\Pfoten App* bleiben erhalten."
$notizDatei = Join-Path $env:TEMP "pfoten_release_notes.md"
[IO.File]::WriteAllText($notizDatei, $notizen, (New-Object Text.UTF8Encoding $false))
gh release create "v$Version" $stabil --repo $download --title "Pfoten App $Version" --notes-file $notizDatei --latest
if ($LASTEXITCODE -ne 0) { throw "Release im Download-Repository fehlgeschlagen." }
gh release create "v$Version" --title "Pfoten App $Version" --notes-file $notizDatei --latest
Remove-Item $notizDatei -ErrorAction SilentlyContinue

Schritt "Sicherung nach H:"
$sicherung = "H:\Kreativ und Basteln\Software\PfotenApp"     # ältere Versionen bleiben dort liegen
try {
    New-Item -ItemType Directory -Force $sicherung -ErrorAction Stop | Out-Null
    Copy-Item $setup $sicherung -Force -ErrorAction Stop
    $kopie = Join-Path $sicherung (Split-Path $setup -Leaf)
    if ((Get-FileHash $kopie).Hash -ne (Get-FileHash $setup).Hash) { throw "Die Kopie des Installers ist fehlerhaft." }
    git archive --format=zip -o "$sicherung\PfotenApp-Quellcode-$Version.zip" "v$Version"
    if ($LASTEXITCODE -ne 0) { throw "Der Quellcode konnte nicht gesichert werden." }
    Write-Host "Gesichert: $sicherung"
} catch { Write-Host "Sicherung nach H: fehlgeschlagen ($($_.Exception.Message)) – bitte später sichern." -ForegroundColor Yellow }

Write-Host "`nFertig: Version $Version ist veröffentlicht." -ForegroundColor Green
Write-Host "Download: https://github.com/$download/releases/latest/download/PfotenApp-Setup.exe"
