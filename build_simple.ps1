# Build script simplifié pour NVDA Add-on Word Accessibility
# Alternative au build SCons pour les utilisateurs sans SCons installé.
# Usage: .\build_simple.ps1

$ErrorActionPreference = "Stop"

$addonName    = "wordAccessibility"
$addonVersion = "0.3.2"
$outputFile   = "$addonName-$addonVersion.nvda-addon"

Write-Host "=== NVDA Add-on Build Script (PowerShell) ===" -ForegroundColor Cyan
Write-Host "Building: $outputFile"
Write-Host ""

# --- 1. Vérifier que addon/manifest.ini existe ---
# En mode SCons, il est généré automatiquement.
# En mode PowerShell, on le génère ici à partir des variables ci-dessus.
$manifestPath = "addon\manifest.ini"
Write-Host "Generating manifest..." -ForegroundColor Yellow

$manifestContent = @"
name = $addonName
summary = "Word Accessibility"
description = """Am`éliore l'accessibilit`é de Microsoft Word avec NVDA.
Annonce automatique des bo`îtes de dialogue Rechercher/Remplacer,
commande de relecture du dernier message de dialogue."""
author = "Mama Sene"
url = None
version = $addonVersion
docFileName = readme.html

minimumNVDAVersion = 2023.1
lastTestedNVDAVersion = 2025.3
updateChannel = None
"@

Set-Content -Path $manifestPath -Value $manifestContent -Encoding UTF8
Write-Host "  $manifestPath generated"

# --- 2. Compiler les fichiers de traduction .po -> .mo ---
Write-Host ""
Write-Host "Compiling translations..." -ForegroundColor Yellow

$poFiles = Get-ChildItem -Path "addon\locale" -Recurse -Filter "nvda.po"
foreach ($po in $poFiles) {
    $moPath = Join-Path $po.DirectoryName "nvda.mo"

    # Essayer msgfmt (gettext) si disponible
    $msgfmt = Get-Command "msgfmt" -ErrorAction SilentlyContinue
    if ($msgfmt) {
        & msgfmt -o $moPath $po.FullName
        Write-Host "  [msgfmt] $($po.FullName) -> $moPath"
    } else {
        # Fallback : générer un .mo minimal vide en pur PowerShell
        # Format GNU gettext little-endian, 0 entrées (28 octets)
        $moBytes = [byte[]](
            0xde, 0x12, 0x04, 0x95,  # magic
            0x00, 0x00, 0x00, 0x00,  # revision
            0x00, 0x00, 0x00, 0x00,  # num strings
            0x1c, 0x00, 0x00, 0x00,  # offset originals
            0x1c, 0x00, 0x00, 0x00,  # offset translations
            0x00, 0x00, 0x00, 0x00,  # hash table size
            0x1c, 0x00, 0x00, 0x00   # hash table offset
        )
        [System.IO.File]::WriteAllBytes($moPath, $moBytes)
        Write-Host "  [powershell-fallback] Generated minimal $moPath"
    }
}

# --- 3. Supprimer l'ancien paquet ---
if (Test-Path $outputFile) {
    Remove-Item $outputFile -Force
}

# --- 4. Créer le ZIP et renommer en .nvda-addon ---
Write-Host ""
Write-Host "Creating package..." -ForegroundColor Yellow
Compress-Archive -Path "addon\*" -DestinationPath "$addonName-$addonVersion.zip" -Force
Rename-Item "$addonName-$addonVersion.zip" $outputFile -Force

Write-Host ""
Write-Host "=== Build Complete ===" -ForegroundColor Green
Write-Host "Output: $outputFile"
Write-Host ""
Write-Host "Pour installer :"
Write-Host "  1. NVDA -> Outils -> Gerer les modules complementaires"
Write-Host "  2. Cliquez sur 'Installer...'"
Write-Host "  3. Selectionnez : $outputFile"
Write-Host "  4. Redemarrez NVDA"
