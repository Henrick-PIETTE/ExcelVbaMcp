# installation.ps1
# Installe ou désinstalle le serveur MCP Excel (« mcp-excel ») dans Claude Code ou opencode.
#
# Ne pas lancer directement : double-cliquez sur un des 4 fichiers .bat
#   Installer_Claude_Code.bat     Desinstaller_Claude_Code.bat
#   Installer_Opencode.bat        Desinstaller_Opencode.bat
#
# Le programme compilé (dossier ExcelVbaMcp, créé par Compiler.bat) est copié dans :
#   %LOCALAPPDATA%\Programs\ExcelVbaMcp
# C'est cette copie installée que Claude Code et opencode utilisent,
# jamais la version en développement.

param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("ClaudeCode", "Opencode")]
    [string]$Client,
    [switch]$Desinstaller
)

$nom = "mcp-excel"
$dossierInstalle = Join-Path $env:LOCALAPPDATA "Programs\ExcelVbaMcp"
$exeInstalle = Join-Path $dossierInstalle "ExcelVbaMcp.exe"
$configOpencode = Join-Path $env:USERPROFILE ".config\opencode\opencode.json"

function Write-Ok($texte) { Write-Host $texte -ForegroundColor Green }
function Write-Erreur($texte) { Write-Host $texte -ForegroundColor Red }


# ===========================================================================
# Le programme installé
# ===========================================================================

function Find-ProgrammeCompile {
    # Dans le dossier Distribution, ExcelVbaMcp\ est à côté de ce script.
    # Dans le dossier du projet, il est dans Distribution\ExcelVbaMcp\.
    $possibles = @((Join-Path $PSScriptRoot "ExcelVbaMcp"),
                   (Join-Path $PSScriptRoot "Distribution\ExcelVbaMcp"))
    foreach ($dossier in $possibles) {
        if (Test-Path (Join-Path $dossier "ExcelVbaMcp.exe")) { return $dossier }
    }
    return $null
}

function Stop-ServeurInstalle {
    # Un programme en cours d'utilisation ne peut être ni remplacé ni supprimé
    $enCours = @(Get-Process ExcelVbaMcp -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $exeInstalle })
    if ($enCours.Count -gt 0) {
        $enCours | Stop-Process -Force
        Start-Sleep -Seconds 1
        Write-Host "$($enCours.Count) serveur(s) mcp-excel en cours arrêté(s) : redémarrez Claude Code et opencode s'ils sont ouverts."
    }
}

function Install-Programme {
    $source = Find-ProgrammeCompile
    if (-not $source) {
        Write-Erreur "Programme compilé introuvable. Double-cliquez d'abord sur Compiler.bat."
        exit 1
    }

    # Même compilation déjà installée (même date et même taille) : rien à copier
    $exeSource = Get-Item (Join-Path $source "ExcelVbaMcp.exe")
    if (Test-Path $exeInstalle) {
        $exeActuel = Get-Item $exeInstalle
        if ($exeActuel.LastWriteTime -eq $exeSource.LastWriteTime -and $exeActuel.Length -eq $exeSource.Length) {
            Write-Host "Programme déjà installé et à jour : $dossierInstalle"
            return
        }
    }

    Stop-ServeurInstalle
    try {
        New-Item -ItemType Directory -Force $dossierInstalle | Out-Null
        # Les réglages déjà présents (config.json) sont gardés lors d'une mise à jour
        $garderConfig = Test-Path (Join-Path $dossierInstalle "config.json")
        Remove-Item (Join-Path $dossierInstalle "_internal") -Recurse -Force -ErrorAction SilentlyContinue
        Get-ChildItem $source |
            Where-Object { -not ($garderConfig -and $_.Name -eq "config.json") } |
            Copy-Item -Destination $dossierInstalle -Recurse -Force -ErrorAction Stop
    } catch {
        Write-Erreur "La copie du programme a échoué : $($_.Exception.Message)"
        Write-Erreur "Fermez Claude Code et opencode, puis recommencez."
        exit 1
    }
    Write-Ok "Programme installé dans : $dossierInstalle"
    if ($garderConfig) { Write-Host "Vos réglages (config.json) ont été conservés." }
}

function Test-UtiliseParClaude {
    if (-not (Get-Command claude -ErrorAction SilentlyContinue)) { return $false }
    $infos = & claude mcp get $nom 2>&1 | Out-String
    return $infos.Contains($exeInstalle)
}

function Test-UtiliseParOpencode {
    $config = Read-ConfigOpencode -Silencieux
    if (-not $config -or -not $config.mcp) { return $false }
    $serveur = $config.mcp.PSObject.Properties[$nom]
    return ($serveur -and ($serveur.Value.command -contains $exeInstalle))
}

function Remove-ProgrammeSiInutile {
    # Le programme est partagé : on ne le supprime que si plus aucun outil ne s'en sert
    if (-not (Test-Path $dossierInstalle)) { return }
    if ((Test-UtiliseParClaude) -or (Test-UtiliseParOpencode)) {
        Write-Host "Le programme reste installé ($dossierInstalle) : l'autre outil s'en sert encore."
        return
    }
    Stop-ServeurInstalle
    try {
        Remove-Item $dossierInstalle -Recurse -Force -ErrorAction Stop
        Write-Ok "Programme supprimé : $dossierInstalle"
    } catch {
        Write-Erreur "Impossible de supprimer $dossierInstalle. Fermez Claude Code et opencode, puis relancez la désinstallation."
    }
}


# ===========================================================================
# Claude Code (commande « claude mcp »)
# ===========================================================================

function Remove-DeclarationClaude {
    $retire = $false
    foreach ($portee in "user", "local") {
        & claude mcp remove $nom -s $portee 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) { $retire = $true }
    }
    return $retire
}

function Install-ClaudeCode {
    if (-not (Get-Command claude -ErrorAction SilentlyContinue)) {
        Write-Erreur "Claude Code est introuvable (commande « claude »). Installez-le, puis recommencez."
        exit 1
    }
    Install-Programme
    Remove-DeclarationClaude | Out-Null   # remplace une ancienne déclaration
    & claude mcp add -s user $nom $exeInstalle 2>&1 | Out-Null
    if ($LASTEXITCODE -ne 0) {
        Write-Erreur "Claude Code a refusé l'installation du serveur."
        exit 1
    }
    Write-Ok "mcp-excel installé dans Claude Code (pour tous vos projets)."
    $etat = (& claude mcp get $nom 2>&1 | Out-String) -split "`n" | Where-Object { $_ -match "Status" }
    if ($etat) { Write-Host "État : $($etat.Trim())" }
    Write-Host "Redémarrez Claude Code, puis tapez /mcp pour voir mcp-excel."
}

function Uninstall-ClaudeCode {
    if (Get-Command claude -ErrorAction SilentlyContinue) {
        if (Remove-DeclarationClaude) {
            Write-Ok "mcp-excel désinstallé de Claude Code."
        } else {
            Write-Host "mcp-excel n'était pas installé dans Claude Code."
        }
    } else {
        Write-Host "Claude Code est introuvable : rien à retirer de sa configuration."
    }
    Remove-ProgrammeSiInutile
    Write-Host "Redémarrez Claude Code pour que ce soit pris en compte."
}


# ===========================================================================
# opencode (fichier opencode.json)
# ===========================================================================

function Read-ConfigOpencode([switch]$Silencieux) {
    if (-not (Test-Path $configOpencode)) { return $null }
    try {
        return (Get-Content -Raw -Encoding UTF8 $configOpencode | ConvertFrom-Json)
    } catch {
        if ($Silencieux) { return $null }
        Write-Erreur "Le fichier $configOpencode est illisible. Rien n'a été modifié."
        exit 1
    }
}

function Save-ConfigOpencode($config) {
    # Copie de sécurité, puis écriture en UTF-8 sans BOM (opencode ne lit pas le BOM)
    if (Test-Path $configOpencode) { Copy-Item $configOpencode "$configOpencode.avant-mcp-excel.bak" -Force }
    $json = ConvertTo-Json -InputObject $config -Depth 50
    [System.IO.File]::WriteAllText($configOpencode, $json, (New-Object System.Text.UTF8Encoding $false))
}

function Install-Opencode {
    Install-Programme
    $config = Read-ConfigOpencode
    if (-not $config) {
        New-Item -ItemType Directory -Force (Split-Path $configOpencode) | Out-Null
        $config = [pscustomobject]@{ '$schema' = "https://opencode.ai/config.json" }
    }
    if (-not $config.mcp) {
        $config | Add-Member -NotePropertyName mcp -NotePropertyValue ([pscustomobject]@{}) -Force
    }
    $serveur = [pscustomobject][ordered]@{ type = "local"; command = @($exeInstalle); enabled = $true }
    $config.mcp | Add-Member -NotePropertyName $nom -NotePropertyValue $serveur -Force
    Save-ConfigOpencode $config
    Write-Ok "mcp-excel installé dans opencode."
    Write-Host "Quittez complètement opencode (y compris l'icône près de l'horloge), puis rouvrez-le."
}

function Uninstall-Opencode {
    $config = Read-ConfigOpencode
    if ($config -and $config.mcp -and ($config.mcp.PSObject.Properties.Name -contains $nom)) {
        $config.mcp.PSObject.Properties.Remove($nom)
        Save-ConfigOpencode $config
        Write-Ok "mcp-excel désinstallé d'opencode."
    } else {
        Write-Host "mcp-excel n'était pas installé dans opencode."
    }
    Remove-ProgrammeSiInutile
    Write-Host "Quittez complètement opencode, puis rouvrez-le pour que ce soit pris en compte."
}


# ===========================================================================
# Ce qui est demandé par le fichier .bat
# ===========================================================================

if ($Client -eq "ClaudeCode") {
    if ($Desinstaller) { Uninstall-ClaudeCode } else { Install-ClaudeCode }
} else {
    if ($Desinstaller) { Uninstall-Opencode } else { Install-Opencode }
}
