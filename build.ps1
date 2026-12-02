# build.ps1
# Compile le serveur MCP Excel en programme autonome (sans le code source).
# Ne pas lancer directement : double-cliquez sur Compiler.bat.
#
# Résultat : le dossier Distribution\, prêt à installer ou à donner à quelqu'un :
#   Distribution\ExcelVbaMcp\           le programme (ExcelVbaMcp.exe, _internal, config.json)
#   Distribution\Installer_*.bat ...    les 4 fichiers d'installation et de désinstallation
#   Distribution\installation.ps1       (utilisé par ces fichiers .bat)
#   Distribution\Configurer_Excel.txt   comment installer et configurer Excel
#
# PyInstaller : mode --onedir (un dossier) et console (jamais --onefile ni --noconsole).

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$python = Join-Path $PSScriptRoot ".venv\Scripts\python.exe"

# 1. L'environnement Python (créé automatiquement la première fois)
if (-not (Test-Path $python)) {
    Write-Host "Première compilation : création de l'environnement Python (.venv)..." -ForegroundColor Cyan
    if (-not (Get-Command py -ErrorAction SilentlyContinue)) {
        Write-Host "Python est introuvable. Installez Python 3 (64 bits) depuis python.org, puis recommencez." -ForegroundColor Red
        exit 1
    }
    & py -3 -m venv .venv
    & $python -m pip install --quiet -r requirements.txt
    if ($LASTEXITCODE -ne 0) {
        Write-Host "L'installation des bibliothèques Python a échoué (voir ci-dessus)." -ForegroundColor Red
        exit 1
    }
}

# 2. Le programme compilé ne doit pas être en cours d'utilisation
$exe = Join-Path $PSScriptRoot "Distribution\ExcelVbaMcp\ExcelVbaMcp.exe"
if (Get-Process ExcelVbaMcp -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $exe }) {
    Write-Host "Le programme Distribution\ExcelVbaMcp\ExcelVbaMcp.exe est en cours d'utilisation. Fermez-le, puis recommencez." -ForegroundColor Red
    exit 1
}

# 3. La compilation (fichiers de travail dans build\, supprimé à la fin)
Write-Host "Compilation avec PyInstaller (environ 1 minute)..." -ForegroundColor Cyan
& $python -m PyInstaller --noconfirm --clean --onedir --console --log-level WARN `
    --name ExcelVbaMcp --workpath build --specpath build --distpath Distribution `
    server.py
if ($LASTEXITCODE -ne 0) {
    Write-Host "La compilation a échoué (voir les messages ci-dessus)." -ForegroundColor Red
    exit 1
}
Remove-Item build -Recurse -Force

# 4. Les fichiers qui accompagnent le programme
Copy-Item config.json "Distribution\ExcelVbaMcp\config.json" -Force
$fichiers = "Installer_Claude_Code.bat", "Desinstaller_Claude_Code.bat",
            "Installer_Opencode.bat", "Desinstaller_Opencode.bat",
            "installation.ps1", "Configurer_Excel.txt"
foreach ($fichier in $fichiers) {
    Copy-Item $fichier "Distribution\" -Force
}

Write-Host ""
Write-Host "Compilation terminée : dossier Distribution\" -ForegroundColor Green
Write-Host "Pour installer : double-cliquez sur Installer_Claude_Code.bat ou Installer_Opencode.bat"
Write-Host "(ici ou dans le dossier Distribution, que vous pouvez aussi donner à quelqu'un)."
