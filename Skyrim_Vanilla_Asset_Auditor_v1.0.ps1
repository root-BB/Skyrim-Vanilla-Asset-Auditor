# ============================================================
# Skyrim Vanilla Asset Auditor v1.0
# Skyrim Special Edition / Anniversary Edition
# ============================================================

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ------------------------------------------------------------
# Configuration
# ------------------------------------------------------------

$VisualExtensions = @(
    ".dds", ".nif", ".tri", ".tga",
    ".bmp", ".png", ".jpg", ".jpeg",
    ".swf", ".bto", ".btr", ".btt",
    ".btl", ".hkx"
)

# ------------------------------------------------------------
# Folder selection state
# ------------------------------------------------------------

$FolderSelectionState = [ordered]@{
    "textures"  = $true
    "meshes"    = $false
    "interface" = $true
}

function Get-ActiveVisualFolders {
    param(
        [System.Collections.IDictionary]$SelectionState = $FolderSelectionState
    )

    $active = [System.Collections.Generic.List[string]]::new()

    foreach ($folder in $SelectionState.Keys) {
        if ([bool]$SelectionState[$folder]) {
            [void]$active.Add($folder.ToLowerInvariant())
        }
    }

    return @($active)
}

$VisualFolders = Get-ActiveVisualFolders

$CategoryNames = @(
    "Actors",
    "Animations",
    "Architecture",
    "Armor",
    "Clutter",
    "Dungeons",
    "Effects",
    "Interface",
    "Magic",
    "Weapons",
    "World",
    "Miscellaneous",
    "Other"
)

$CategoryKeywords = @{
    "Other" = @(
        "Behaviors"
    )
    "Animations" = @(
        "Animations",
        "Animobjects"
    )
    "Actors" = @(
        "Actors",
        "Character",
        "Critters",
        "Animals",
        "Creatures",
        "Facegendata"
    )
    "Architecture" = @(
        "Architecture",
        "_Byoh"
    )
    "Armor" = @(
        "Armor",
        "Clothes"
    )
    "Miscellaneous" = @(
        "Books",
        "Book",
        "Food",
        "Items",
        "Misc"
    )
    "Clutter" = @(
        "Clutter",
        "Furniture",
        "Attachobjects",
        "Loadscreenart"
    )
    "Dungeons" = @(
        "Dungeons",
        "Caves",
        "Ruins",
        "Traps",
        "Soulcairn",
        "Mines",
        "Ships",
        "Ship"
    )
    "Effects" = @(
        "Effects",
        "Particles",
        "Decals",
        "Impactdecals",
        "Blood"
    )
    "Interface" = @(
        "Interface",
        "Menus"
    )
    "Magic" = @(
        "Magic",
        "Spells"
    )
    "Weapons" = @(
        "Weapons",
        "Weapon"
    )
    "World" = @(
        "Landscape",
        "Terrain",
        "Ground",
        "Plants",
        "Flora",
        "Grass",
        "Trees",
        "Water",
        "Sky",
        "Lod",
        "Cubemaps",
        "World"
    )
}

# Official base-game archive names.
# Creation Club archives are intentionally excluded.

$VanillaArchiveNames = @(
    "Skyrim - Animations.bsa",
    "Skyrim - Interface.bsa",
    "Skyrim - Meshes0.bsa",
    "Skyrim - Meshes1.bsa",
    "Skyrim - Misc.bsa",
    "Skyrim - Shaders.bsa",
    "Skyrim - Sounds.bsa",
    "Skyrim - Textures0.bsa",
    "Skyrim - Textures1.bsa",
    "Skyrim - Textures2.bsa",
    "Skyrim - Textures3.bsa",
    "Skyrim - Textures4.bsa",
    "Skyrim - Textures5.bsa",
    "Skyrim - Textures6.bsa",
    "Skyrim - Textures7.bsa",
    "Skyrim - Textures8.bsa",
    "Skyrim - Voices_en0.bsa"
)

$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"

$DocumentsPath = [Environment]::GetFolderPath("MyDocuments")

$OutputPath = Join-Path $DocumentsPath `
    "Skyrim_Vanilla_Asset_Auditor_$Timestamp"

$VanillaOutputPath = Join-Path $OutputPath `
    "Vanilla_Remaining"

# ------------------------------------------------------------
# Windows dialogs
# ------------------------------------------------------------

function Select-Folder {
    param(
        [string]$Description,
        [string]$InitialPath = ""
    )

    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog

    $dialog.Description = $Description
    $dialog.ShowNewFolderButton = $false

    if (
        -not [string]::IsNullOrWhiteSpace($InitialPath) -and
        (Test-Path -LiteralPath $InitialPath)
    ) {
        $dialog.SelectedPath = $InitialPath
    }

    if ($dialog.ShowDialog() -ne "OK") {
        throw "Folder selection cancelled."
    }

    return $dialog.SelectedPath
}

function Select-File {
    param(
        [string]$Title,
        [string]$Filter
    )

    $dialog = New-Object System.Windows.Forms.OpenFileDialog

    $dialog.Title = $Title
    $dialog.Filter = $Filter

    if ($dialog.ShowDialog() -ne "OK") {
        throw "File selection cancelled."
    }

    return $dialog.FileName
}

# ------------------------------------------------------------
# Skyrim executable selection
# ------------------------------------------------------------

function Select-SkyrimExecutable {

    $DefaultPaths = @(
        "C:\Program Files (x86)\Steam\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "C:\Program Files\Steam\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "D:\SteamLibrary\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "D:\Steam\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "C:\GOG Games\Skyrim Special Edition\SkyrimSE.exe"
    )

    $DefaultDirectory = `
        "C:\Program Files (x86)\Steam\steamapps\common\Skyrim Special Edition"

    $DetectedExecutable = $null

    foreach ($candidate in $DefaultPaths) {

        if (Test-Path -LiteralPath $candidate -PathType Leaf) {

            $DetectedExecutable = $candidate
            break
        }
    }

    $dialog = New-Object System.Windows.Forms.OpenFileDialog

    $dialog.Title = "Select SkyrimSE.exe"
    $dialog.Filter = "Skyrim Executable (SkyrimSE.exe)|SkyrimSE.exe|Executable Files (*.exe)|*.exe"
    $dialog.CheckFileExists = $true
    $dialog.Multiselect = $false

    if ($DetectedExecutable) {

        $dialog.InitialDirectory = Split-Path `
            $DetectedExecutable -Parent

        $dialog.FileName = $DetectedExecutable

    }
    else {

        if (Test-Path -LiteralPath $DefaultDirectory) {

            $dialog.InitialDirectory = $DefaultDirectory

        }
        else {

            $dialog.InitialDirectory = "C:\"
        }

        $dialog.FileName = ""
    }

    if ($dialog.ShowDialog() -ne "OK") {
        throw "Skyrim executable selection cancelled."
    }

    if (
        [IO.Path]::GetFileName($dialog.FileName) -ine "SkyrimSE.exe"
    ) {
        throw "Please select SkyrimSE.exe."
    }

    return $dialog.FileName
}

# ------------------------------------------------------------
# Normalize asset paths
# ------------------------------------------------------------

function Normalize-AssetPath {
    param([string]$Path)

    $p = $Path.Trim()
    $p = $p -replace "/", "\"
    $p = $p.TrimStart("\")

    return $p.ToLowerInvariant()
}

# ------------------------------------------------------------
# Validate visual assets
# ------------------------------------------------------------

function Test-VisualAsset {
    param([string]$RelativePath)

    $normalized = Normalize-AssetPath $RelativePath
    $extension = [IO.Path]::GetExtension($normalized)

    if ($VisualExtensions -notcontains $extension) {
        return $false
    }

    # Exclude test and development assets.
    $excludedPatterns = @(
        '(^|\\)test(\\|$)',
        '(^|\\)shadertests(\\|$)',
        '(^|\\)prototype(\\|$)',
        '(^|\\)mps(\\|$)',
        'testscalerefnpc',
        'test_compression',
        'defaultdiffuse\.dds$',
        'default_n\.dds$',
        'defaultwithspec_n\.dds$',
        'black\.dds$',
        'white\.dds$',
        'white_em\.dds$',
        'gray\.dds$',
        'green\.dds$',
        'brightyellow\.dds$',
        'lightblue\.dds$',
        'greynoise\.dds$',
        'primitivegizmo\.nif$',
        'rotategizmo\.nif$',
        'scalegizmo\.nif$',
        'translategizmo\.nif$',
        '(^|\\)marker[^\\]*\.nif$',
        'markercocheading\.nif$',
        'markerroad01\.nif$',
        '(^|\\)markers(\\|$)',
        '(^|\\)gizmos(\\|$)'
    )

    foreach ($pattern in $excludedPatterns) {
        if ($normalized -match $pattern) {
            return $false
        }
    }

    if ($VisualFolders.Count -eq 0) {
        return $false
    }

    foreach ($folder in $VisualFolders) {
        $root = "$folder\"
        if ($normalized.StartsWith(
            $root,
            [StringComparison]::OrdinalIgnoreCase
        )) {
            return $true
        }
    }

    return $false
}

# ------------------------------------------------------------
# Categorize assets
# ------------------------------------------------------------

function Get-AssetCategory {
    param([string]$AssetPath)

    $path = Normalize-AssetPath $AssetPath

    # Remove the root asset directory.
    $path = $path -replace '^(textures|meshes)\\', ''

    # Remove DLC prefix for classification.
    $path = $path -replace '^dlc\d{2}\\', ''

    # Actors and character-related assets.
    foreach ($kw in $CategoryKeywords["Other"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Other"
        }
    }

    foreach ($kw in $CategoryKeywords["Animations"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Animations"
        }
    }

    foreach ($kw in $CategoryKeywords["Actors"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Actors"
        }
    }

    foreach ($kw in $CategoryKeywords["Architecture"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Architecture"
        }
    }

    foreach ($kw in $CategoryKeywords["Armor"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Armor"
        }
    }

    foreach ($kw in $CategoryKeywords["Miscellaneous"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Miscellaneous"
        }
    }

    foreach ($kw in $CategoryKeywords["Clutter"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Clutter"
        }
    }

    foreach ($kw in $CategoryKeywords["Dungeons"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Dungeons"
        }
    }

    foreach ($kw in $CategoryKeywords["Effects"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Effects"
        }
    }

    foreach ($kw in $CategoryKeywords["Interface"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Interface"
        }
    }

    foreach ($kw in $CategoryKeywords["Magic"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Magic"
        }
    }

    foreach ($kw in $CategoryKeywords["Weapons"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "Weapons"
        }
    }

    foreach ($kw in $CategoryKeywords["World"]) {
        $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
        if ($path -match "(^|\\)$escapedKw(\\|$)") {
            return "World"
        }
    }

    return "Other"
}

# ------------------------------------------------------------
# Sub-Categorize assets
# ------------------------------------------------------------

function ConvertTo-GroupedCsvRows {
    param(
        [AllowEmptyCollection()]
        [object[]]$Items = @(),

        [switch]$IncludeSource,

        [string]$CategoryName = "Other"
    )

    $results = [System.Collections.Generic.List[object]]::new()

    if ($null -eq $Items -or $Items.Count -eq 0) {
        return $results.ToArray()
    }

    $enrichedItems = [System.Collections.Generic.List[psobject]]::new()

    foreach ($item in $Items) {
        $assetPath = Normalize-AssetPath $item.AssetPath
        $matchedLabel = "Other"

        if ($CategoryKeywords.ContainsKey($CategoryName)) {
            foreach ($kw in $CategoryKeywords[$CategoryName]) {
                $escapedKw = [regex]::Escape($kw.ToLowerInvariant())
                if ($assetPath -match "(^|\\)$escapedKw(\\|$)") {
                    $matchedLabel = $kw
                    break
                }
            }
        }

        $enrichedItems.Add([PSCustomObject]@{
            AssetPath       = $assetPath
            MatchedLabel    = $matchedLabel
            DetectionSource = if ($IncludeSource) { [string]$item.DetectionSource } else { "" }
            SourceArchive   = if ($IncludeSource) { [string]$item.SourceArchive } else { "" }
        })
    }

    $sortedItems = @(
        $enrichedItems |
        Sort-Object MatchedLabel, AssetPath, DetectionSource, SourceArchive
    )

    $previousLabel = $null
    $previousFolder = $null

    foreach ($entry in $sortedItems) {
        if ($entry.MatchedLabel -ne $previousLabel) {
            if ($IncludeSource) {
                $results.Add([PSCustomObject]@{
                    Category        = $entry.MatchedLabel
                    Folder          = ""
                    FileName        = ""
                    DetectionSource = ""
                    SourceArchive   = ""
                })
            }
            else {
                $results.Add([PSCustomObject]@{
                    Category = $entry.MatchedLabel
                    Folder   = ""
                    FileName = ""
                })
            }

            $previousLabel = $entry.MatchedLabel
            $previousFolder = $null
        }

        $folder = Split-Path $entry.AssetPath -Parent
        $fileName = Split-Path $entry.AssetPath -Leaf

        if ($folder) {
            $folder = $folder.TrimEnd("\") + "\"
        }

        if ($folder -ne $previousFolder) {
            if ($IncludeSource) {
                $results.Add([PSCustomObject]@{
                    Category        = ""
                    Folder          = $folder
                    FileName        = ""
                    DetectionSource = ""
                    SourceArchive   = ""
                })
            }
            else {
                $results.Add([PSCustomObject]@{
                    Category = ""
                    Folder   = $folder
                    FileName = ""
                })
            }

            $previousFolder = $folder
        }

        if ($IncludeSource) {
            $results.Add([PSCustomObject]@{
                Category        = ""
                Folder          = ""
                FileName        = $fileName
                DetectionSource = $entry.DetectionSource
                SourceArchive   = $entry.SourceArchive
            })
        }
        else {
            $results.Add([PSCustomObject]@{
                Category = ""
                Folder   = ""
                FileName = $fileName
            })
        }
    }

    return $results.ToArray()
}

# ------------------------------------------------------------
# BSArch archive reader
# ------------------------------------------------------------

function Get-ArchiveAssetPaths {
    param(
        [string]$Archive,
        [string]$BSArch
    )

    $output = @(& $BSArch $Archive -list 2>&1)

    if ($LASTEXITCODE -ne 0) {
        return @()
    }

    $results = [System.Collections.Generic.HashSet[string]]::new(
        [StringComparer]::OrdinalIgnoreCase
    )

    if ($VisualFolders.Count -eq 0) {
        return @()
    }

    $escapedFolders = @(
        $VisualFolders | ForEach-Object { [regex]::Escape($_) }
    ) -join "|"

    $pattern = "(?i)(?:$escapedFolders)[\\/].*?\.(?:dds|nif|tri|tga|bmp|png|jpg|jpeg|swf|bto|btr|btt|btl|hkx)"

    foreach ($line in $output) {

        $value = [string]$line

        $match = [regex]::Match($value, $pattern)

        if ($match.Success) {

            $path = Normalize-AssetPath $match.Value

            if (Test-VisualAsset $path) {
                [void]$results.Add($path)
            }
        }
    }

    return @($results)
}

function Export-CsvFolderToExcelWorkbook {
    param(
        [Parameter(Mandatory = $true)]
        [string]$CsvFolderPath,

        [Parameter(Mandatory = $true)]
        [string]$ExcelFilePath,

        [Parameter(Mandatory = $true)]
        [string[]]$SheetOrder
    )

    $excel = $null
    $workbook = $null

    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false

        $workbook = $excel.Workbooks.Add()

        $sheetIndex = 0
        foreach ($sheetName in $SheetOrder) {
            $csvPath = Join-Path $CsvFolderPath "$sheetName.csv"
            if (-not (Test-Path -LiteralPath $csvPath)) {
                continue
            }

            $rows = @(Import-Csv -LiteralPath $csvPath -Encoding UTF8)
            $sheetIndex++

            if ($sheetIndex -eq 1) {
                $sheet = $workbook.Worksheets.Item(1)
            }
            else {
                $sheet = $workbook.Worksheets.Add([System.Reflection.Missing]::Value, $workbook.Worksheets.Item($workbook.Worksheets.Count))
            }

            $safeName = if ($sheetName.Length -gt 31) { $sheetName.Substring(0, 31) } else { $sheetName }
            $sheet.Name = $safeName

            if ($rows.Count -eq 0) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheet)
                continue
            }

            $headers = @($rows[0].PSObject.Properties.Name)
            $colCount = $headers.Count
            $rowCount = $rows.Count + 1

            $grid = New-Object 'object[,]' $rowCount, $colCount

            for ($c = 0; $c -lt $colCount; $c++) {
                $grid[0, $c] = $headers[$c]
            }

            for ($r = 0; $r -lt $rows.Count; $r++) {
                for ($c = 0; $c -lt $colCount; $c++) {
                    $grid[($r + 1), $c] = [string]$rows[$r].($headers[$c])
                }
            }

            $topLeft = $sheet.Cells.Item(1, 1)
            $bottomRight = $sheet.Cells.Item($rowCount, $colCount)
            $range = $sheet.Range($topLeft, $bottomRight)
            $range.Value2 = $grid

            # Top header row -> Bold
            $headerRange = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item(1, $colCount))
            $headerRange.Font.Bold = $true
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($headerRange)

            # Sub-category rows -> Bold
            # Folder rows -> Underline
            for ($r = 0; $r -lt $rows.Count; $r++) {
                $excelRow = $r + 2
                $catVal = [string]$rows[$r].Category
                $folderVal = [string]$rows[$r].Folder

                if (-not [string]::IsNullOrWhiteSpace($catVal)) {
                    $subCatRange = $sheet.Range($sheet.Cells.Item($excelRow, 1), $sheet.Cells.Item($excelRow, $colCount))
                    $subCatRange.Font.Bold = $true
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($subCatRange)
                }

                if (-not [string]::IsNullOrWhiteSpace($folderVal)) {
                    $folderCell = $sheet.Cells.Item($excelRow, 2)
                    $folderCell.Font.Underline = $true
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($folderCell)
                }
            }

            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($bottomRight)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($topLeft)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheet)
        }

        if (Test-Path -LiteralPath $ExcelFilePath) {
            Remove-Item -LiteralPath $ExcelFilePath -Force
        }

        $workbook.SaveAs($ExcelFilePath, 51)
        $workbook.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
        $workbook = $null

        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        $excel = $null

        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
    catch {
        if ($workbook -ne $null) {
            try { $workbook.Close($false) } catch {}
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
        }
        if ($excel -ne $null) {
            try { $excel.Quit() } catch {}
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
        throw
    }
}

# ------------------------------------------------------------
# Audit execution engine
# ------------------------------------------------------------

function Invoke-AssetAuditEngine {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SkyrimExecutable,

        [string]$BSArchExecutable = "",

        [scriptblock]$LogCallback = $null,

        [scriptblock]$ProgressCallback = $null
    )

    function Write-AuditLog {
        param([string]$Message = "")
        if ($null -ne $LogCallback) {
            & $LogCallback $Message
        }
    }

    function Update-AuditProgress {
        param(
            [string]$Activity,
            [string]$Status,
            [int]$Percent
        )
        $clampedPercent = [Math]::Max(0, [Math]::Min(100, $Percent))
        if ($null -ne $ProgressCallback) {
            & $ProgressCallback $Activity $Status $clampedPercent
        }
    }

    # Refresh active visual folders from $FolderSelectionState before every scan
    $script:VisualFolders = Get-ActiveVisualFolders

    $script:Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $script:DocumentsPath = [Environment]::GetFolderPath("MyDocuments")
    $script:OutputPath = Join-Path $script:DocumentsPath "Skyrim_Vanilla_Asset_Auditor_$($script:Timestamp)"
    $script:VanillaOutputPath = Join-Path $script:OutputPath "Vanilla_Remaining"

    Write-AuditLog "=============================================="
    Write-AuditLog "        SKYRIM VANILLA ASSET AUDITOR v1.0"
    Write-AuditLog "=============================================="

    if ([string]::IsNullOrWhiteSpace($SkyrimExecutable) -or !(Test-Path -LiteralPath $SkyrimExecutable -PathType Leaf)) {
        throw "SkyrimSE.exe was not found at the specified path."
    }

    if ([IO.Path]::GetFileName($SkyrimExecutable) -ine "SkyrimSE.exe") {
        throw "Please select SkyrimSE.exe."
    }

    $GamePath = Split-Path $SkyrimExecutable -Parent
    $DataPath = Join-Path $GamePath "Data"

    if (!(Test-Path -LiteralPath $DataPath -PathType Container)) {
        throw "The selected Skyrim installation does not contain a Data directory."
    }

    Write-AuditLog "Selected Skyrim installation: $GamePath"
    Write-AuditLog ("Active visual folders: " + ($(if ($script:VisualFolders.Count -gt 0) { $script:VisualFolders -join ", " } else { "None" })))
    Update-AuditProgress -Activity "Initializing audit" -Status "Locating BSArch.exe..." -Percent 5

    # --------------------------------------------------------
    # Locate BSArch
    # --------------------------------------------------------

    $BSArchPath = $BSArchExecutable

    if ([string]::IsNullOrWhiteSpace($BSArchPath) -or !(Test-Path -LiteralPath $BSArchPath -PathType Leaf)) {
        $baseDir = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) { $PSScriptRoot } else { (Get-Location).Path }
        $candidateLocal = Join-Path $baseDir "BSArch.exe"

        if (Test-Path -LiteralPath $candidateLocal -PathType Leaf) {
            $BSArchPath = $candidateLocal
        }
        else {
            $command = Get-Command "BSArch.exe" -ErrorAction SilentlyContinue
            if ($command) {
                $BSArchPath = $command.Source
            }
            else {
                $BSArchPath = Select-File `
                    "Select BSArch.exe" `
                    "BSArch executable (BSArch.exe)|BSArch.exe|All files (*.*)|*.*"
            }
        }
    }

    if (!(Test-Path -LiteralPath $BSArchPath -PathType Leaf)) {
        throw "BSArch.exe was not found."
    }

    Write-AuditLog ("Using BSArch: " + $BSArchPath)

    # --------------------------------------------------------
    # Identify vanilla archives
    # --------------------------------------------------------

    Write-AuditLog "Identifying vanilla base-game archives..."
    Update-AuditProgress -Activity "Scanning archives" -Status "Identifying vanilla BSA archives..." -Percent 12

    $DataArchives = @(
        Get-ChildItem -LiteralPath $DataPath `
            -File -Filter "*.bsa"
    )

    $VanillaArchives = @(
        $DataArchives | Where-Object {
            $VanillaArchiveNames -contains $_.Name
        }
    )

    if ($VanillaArchives.Count -eq 0) {
        throw "No recognized vanilla archives were found."
    }

    $MissingArchives = @(
        $VanillaArchiveNames | Where-Object {
            $name = $_

            -not (
                $VanillaArchives |
                Where-Object { $_.Name -eq $name }
            )
        }
    )

    Write-AuditLog ("Vanilla archives found: " + $VanillaArchives.Count)

    if ($MissingArchives.Count -gt 0) {
        Write-AuditLog "WARNING: Some expected vanilla archives are missing."
        foreach ($name in $MissingArchives) {
            Write-AuditLog "Missing: $name"
        }
    }

    # --------------------------------------------------------
    # Build vanilla asset inventory
    # --------------------------------------------------------

    Write-AuditLog "Building vanilla visual asset inventory..."

    $VanillaAssets = [System.Collections.Generic.HashSet[string]]::new(
        [StringComparer]::OrdinalIgnoreCase
    )

    $vIdx = 0
    foreach ($archive in $VanillaArchives) {
        $vIdx++
        $pct = 15 + [int](25 * ($vIdx / [Math]::Max(1, $VanillaArchives.Count)))
        Update-AuditProgress -Activity "Building vanilla inventory" -Status ("Reading " + $archive.Name) -Percent $pct
        Write-AuditLog ("Reading archive: " + $archive.Name)

        $entries = Get-ArchiveAssetPaths `
            $archive.FullName `
            $BSArchPath

        foreach ($entry in $entries) {
            [void]$VanillaAssets.Add($entry)
        }
    }

    if ($VanillaAssets.Count -eq 0) {
        throw "No vanilla visual assets were extracted."
    }

    Write-AuditLog ("Vanilla visual assets: " + $VanillaAssets.Count)

    # --------------------------------------------------------
    # Scan all non-vanilla BSA archives
    # --------------------------------------------------------

    Write-AuditLog "Scanning modded BSA archives..."

    $ModdedAssets = @{}
    $VanillaArchiveLookup = @{}

    foreach ($archive in $VanillaArchives) {
        $VanillaArchiveLookup[$archive.FullName.ToLowerInvariant()] = $true
    }

    $ModArchives = @(
        $DataArchives | Where-Object {
            !$VanillaArchiveLookup.ContainsKey($_.FullName.ToLowerInvariant())
        }
    )

    $mIdx = 0
    foreach ($archive in $ModArchives) {
        $mIdx++
        $pct = 40 + [int](20 * ($mIdx / [Math]::Max(1, $ModArchives.Count)))
        Update-AuditProgress -Activity "Scanning modded BSA archives" -Status ("Reading " + $archive.Name) -Percent $pct
        Write-AuditLog ("Reading archive: " + $archive.Name)

        $entries = Get-ArchiveAssetPaths `
            $archive.FullName `
            $BSArchPath

        foreach ($entry in $entries) {
            if (!$ModdedAssets.ContainsKey($entry)) {
                $ModdedAssets[$entry] = @()
            }
            $ModdedAssets[$entry] += $archive.Name
        }
    }

    Write-AuditLog ("Modded BSA asset paths: " + $ModdedAssets.Count)

    # --------------------------------------------------------
    # Scan deployed loose files
    # --------------------------------------------------------

    Write-AuditLog "Scanning deployed loose files..."
    Update-AuditProgress -Activity "Scanning loose files" -Status "Enumerating Data folder..." -Percent 62

    $LooseAssets = [System.Collections.Generic.HashSet[string]]::new(
        [StringComparer]::OrdinalIgnoreCase
    )

    Get-ChildItem -LiteralPath $DataPath `
        -File -Recurse -ErrorAction SilentlyContinue |
        ForEach-Object {
            $relative = $_.FullName.Substring($DataPath.Length).TrimStart("\")
            $normalized = Normalize-AssetPath $relative

            if (Test-VisualAsset $normalized) {
                [void]$LooseAssets.Add($normalized)
            }
        }

    Write-AuditLog ("Loose visual assets: " + $LooseAssets.Count)

    # --------------------------------------------------------
    # Initialize category results
    # --------------------------------------------------------

    $CategoryResults = @{}
    foreach ($category in $CategoryNames) {
        $CategoryResults[$category] = [System.Collections.Generic.List[object]]::new()
    }

    # --------------------------------------------------------
    # Identify vanilla remaining assets
    # --------------------------------------------------------

    Write-AuditLog "Identifying vanilla remaining assets..."

    $ModdedAssetReport = [System.Collections.Generic.List[object]]::new()
    $counter = 0
    $remainingCount = 0

    foreach ($asset in $VanillaAssets) {
        $counter++

        if ($counter % 1000 -eq 0) {
            $pct = 65 + [int](15 * ($counter / [Math]::Max(1, $VanillaAssets.Count)))
            Update-AuditProgress -Activity "Analyzing vanilla visual assets" -Status "$counter / $($VanillaAssets.Count)" -Percent $pct
        }

        $isModded = $false

        if ($LooseAssets.Contains($asset)) {
            $isModded = $true
            $ModdedAssetReport.Add(
                [PSCustomObject]@{
                    AssetPath = $asset
                    DetectionSource = "Modded BSA"
                    SourceArchive = $archiveName
                }
            )
        }

        if ($ModdedAssets.ContainsKey($asset)) {
            $isModded = $true
            foreach ($archiveName in $ModdedAssets[$asset]) {
                $ModdedAssetReport.Add(
                    [PSCustomObject]@{
                        AssetPath = $asset
                        DetectionSource = "Modded BSA"
                        SourceArchive = $archiveName
                    }
                )
            }
        }

        if ($isModded) {
            continue
        }

        $category = Get-AssetCategory $asset
        $CategoryResults[$category].Add([PSCustomObject]@{ AssetPath = $asset })
        $remainingCount++
    }

    # --------------------------------------------------------
    # Export Vanilla_Remaining reports
    # --------------------------------------------------------

    Write-AuditLog "Exporting Vanilla_Remaining reports..."
    Update-AuditProgress -Activity "Exporting reports" -Status "Writing Vanilla_Remaining CSVs..." -Percent 82

    New-Item -ItemType Directory -Path $script:VanillaOutputPath -Force | Out-Null

    foreach ($category in $CategoryNames) {
        $filePath = Join-Path $script:VanillaOutputPath "$category.csv"
        $items = @($CategoryResults[$category])
        $groupedRows = ConvertTo-GroupedCsvRows -Items $items -CategoryName $category

        $groupedRows |
            Export-Csv -LiteralPath $filePath `
                -NoTypeInformation `
                -Encoding UTF8

        Write-AuditLog "Vanilla $category : $($items.Count)"
    }

    # --------------------------------------------------------
    # Export Modded_Assets reports
    # --------------------------------------------------------

    Write-AuditLog "Exporting Modded_Assets reports..."
    Update-AuditProgress -Activity "Exporting reports" -Status "Writing Modded_Assets CSVs..." -Percent 87

    $ModdedOutputPath = Join-Path $script:OutputPath "Modded_Assets"
    New-Item -ItemType Directory -Path $ModdedOutputPath -Force | Out-Null

    $ModdedCategoryResults = @{}
    foreach ($category in $CategoryNames) {
        $ModdedCategoryResults[$category] = [System.Collections.Generic.List[object]]::new()
    }

    foreach ($item in $ModdedAssetReport) {
        $category = Get-AssetCategory $item.AssetPath
        $ModdedCategoryResults[$category].Add(
            [PSCustomObject]@{
                AssetPath = $item.AssetPath
                DetectionSource = $item.DetectionSource
                SourceArchive = $item.SourceArchive
            }
        )
    }

    foreach ($category in $CategoryNames) {
        $filePath = Join-Path $ModdedOutputPath "$category.csv"
        $items = @($ModdedCategoryResults[$category])
        $groupedRows = ConvertTo-GroupedCsvRows -Items $items -IncludeSource -CategoryName $category

        $groupedRows |
            Export-Csv -LiteralPath $filePath `
                -NoTypeInformation `
                -Encoding UTF8

        Write-AuditLog "Modded $category : $($items.Count)"
    }

    Write-AuditLog "All categorized reports exported successfully."

    # --------------------------------------------------------
    # Create Excel Report
    # --------------------------------------------------------

    Update-AuditProgress -Activity "Generating Excel workbooks" -Status "Building Vanilla_Remaining.xlsx and Modded_Assets.xlsx..." -Percent 92
    Write-AuditLog "Building Excel workbooks..."

    $VanillaExcelPath = Join-Path $script:OutputPath "Vanilla_Remaining.xlsx"
    $ModdedExcelPath  = Join-Path $script:OutputPath "Modded_Assets.xlsx"

    Export-CsvFolderToExcelWorkbook `
        -CsvFolderPath $script:VanillaOutputPath `
        -ExcelFilePath $VanillaExcelPath `
        -SheetOrder $CategoryNames

    Export-CsvFolderToExcelWorkbook `
        -CsvFolderPath $ModdedOutputPath `
        -ExcelFilePath $ModdedExcelPath `
        -SheetOrder $CategoryNames

    Remove-Item -LiteralPath $script:VanillaOutputPath -Recurse -Force
    Remove-Item -LiteralPath $ModdedOutputPath -Recurse -Force

    Update-AuditProgress -Activity "Completed" -Status "Audit finished." -Percent 100

    Write-AuditLog "=============================================="
    Write-AuditLog "                 COMPLETED"
    Write-AuditLog "=============================================="
    Write-AuditLog ("Vanilla visual assets: " + $VanillaAssets.Count)
    Write-AuditLog ("Modded BSA asset paths: " + $ModdedAssets.Count)
    Write-AuditLog ("Loose visual assets: " + $LooseAssets.Count)
    Write-AuditLog ("Vanilla remaining: " + $remainingCount)
    Write-AuditLog "Results saved to: $($script:OutputPath)"

    return [PSCustomObject]@{
        OutputPath          = $script:OutputPath
        VanillaExcelPath    = $VanillaExcelPath
        ModdedExcelPath     = $ModdedExcelPath
        VanillaAssetsCount  = $VanillaAssets.Count
        ModdedAssetsCount   = $ModdedAssets.Count
        LooseAssetsCount    = $LooseAssets.Count
        RemainingCount      = $remainingCount
    }
}

# ------------------------------------------------------------
# Borderless WinForms UI
# ------------------------------------------------------------

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;

public static class NativeWindowHelper {
    [DllImport("user32.dll")]
    public static extern bool ReleaseCapture();

    [DllImport("user32.dll")]
    public static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);

    public const int WM_NCLBUTTONDOWN = 0x00A1;
    public const int HTCAPTION = 0x0002;
    public const int HTLEFT = 10;
    public const int HTRIGHT = 11;
    public const int HTTOP = 12;
    public const int HTTOPLEFT = 13;
    public const int HTTOPRIGHT = 14;
    public const int HTBOTTOM = 15;
    public const int HTBOTTOMLEFT = 16;
    public const int HTBOTTOMRIGHT = 17;
}
"@

Add-Type @'
using System;
using System.Runtime.InteropServices;

public class NativeIcon
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    public static extern uint ExtractIconEx(
        string file,
        int index,
        IntPtr[] largeIcons,
        IntPtr[] smallIcons,
        uint iconCount
    );

    [DllImport("user32.dll")]
    public static extern bool DestroyIcon(IntPtr handle);
}
'@

function Show-AuditorMainWindow {
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $bgDark       = [System.Drawing.Color]::FromArgb(24, 28, 35)
    $bgTitleBar   = [System.Drawing.Color]::FromArgb(15, 18, 23)
    $bgCard       = [System.Drawing.Color]::FromArgb(33, 39, 49)
    $bgInput      = [System.Drawing.Color]::FromArgb(20, 24, 30)
    $borderColor  = [System.Drawing.Color]::FromArgb(55, 65, 81)
    $textPrimary  = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $textMuted    = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $accentGold   = [System.Drawing.Color]::FromArgb(217, 167, 96)
    $accentSteel  = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $successGreen = [System.Drawing.Color]::FromArgb(52, 211, 153)
    $dangerRed    = [System.Drawing.Color]::FromArgb(248, 113, 113)
    $closeHover   = [System.Drawing.Color]::FromArgb(185, 28, 28)

    $fontTitle    = New-Object System.Drawing.Font("Segoe UI", 14.5, [System.Drawing.FontStyle]::Bold)
    $fontSubtitle = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Regular)
    $fontBadge    = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Bold)
    $fontSection  = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $fontBody     = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Regular)
    $fontMono     = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Regular)
    $fontStatNum  = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
    $fontStatLbl  = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Regular)
    $fontWinBtn   = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Skyrim Vanilla Asset Auditor v1.0"
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None

    $exePath = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName

    $largeIcons = New-Object 'IntPtr[]' 1
    $smallIcons = New-Object 'IntPtr[]' 1

    $count = [NativeIcon]::ExtractIconEx(
        $exePath, 0, $largeIcons, $smallIcons, 1
    )

    if ($count -gt 0) {
        $hIcon = $largeIcons[0]

        if ($hIcon -eq [IntPtr]::Zero) {
            $hIcon = $smallIcons[0]
        }

        if ($hIcon -ne [IntPtr]::Zero) {
            try {
                $form.Icon = [System.Drawing.Icon]::FromHandle($hIcon).Clone()
            }
            finally {
                if ($largeIcons[0] -ne [IntPtr]::Zero) {
                    [NativeIcon]::DestroyIcon($largeIcons[0]) | Out-Null
                }

                if ($smallIcons[0] -ne [IntPtr]::Zero) {
                    [NativeIcon]::DestroyIcon($smallIcons[0]) | Out-Null
                }
            }
        }
    }

    $form.Size = New-Object System.Drawing.Size(880, 744)
    $form.MinimumSize = New-Object System.Drawing.Size(820, 680)
    $form.StartPosition = "CenterScreen"
    $form.BackColor = $bgDark
    $form.ForeColor = $textPrimary
    $form.Font = $fontBody

    $form.Add_Paint({
        param($sender, $e)
        $pen = New-Object System.Drawing.Pen($borderColor, 1)
        $rect = New-Object System.Drawing.Rectangle(0, 0, ($form.ClientSize.Width - 1), ($form.ClientSize.Height - 1))
        $e.Graphics.DrawRectangle($pen, $rect)
        $pen.Dispose()
    })

    $gripSize = 6
    $startEdgeResize = {
        param($sender, $e)
        if ($e.Button -ne [System.Windows.Forms.MouseButtons]::Left) { return }
        $x = $e.X
        $y = $e.Y
        $w = $form.ClientSize.Width
        $h = $form.ClientSize.Height

        $hit = 0
        if ($x -le $gripSize -and $y -le $gripSize) { $hit = [NativeWindowHelper]::HTTOPLEFT }
        elseif ($x -ge ($w - $gripSize) -and $y -le $gripSize) { $hit = [NativeWindowHelper]::HTTOPRIGHT }
        elseif ($x -le $gripSize -and $y -ge ($h - $gripSize)) { $hit = [NativeWindowHelper]::HTBOTTOMLEFT }
        elseif ($x -ge ($w - $gripSize) -and $y -ge ($h - $gripSize)) { $hit = [NativeWindowHelper]::HTBOTTOMRIGHT }
        elseif ($x -le $gripSize) { $hit = [NativeWindowHelper]::HTLEFT }
        elseif ($x -ge ($w - $gripSize)) { $hit = [NativeWindowHelper]::HTRIGHT }
        elseif ($y -le $gripSize) { $hit = [NativeWindowHelper]::HTTOP }
        elseif ($y -ge ($h - $gripSize)) { $hit = [NativeWindowHelper]::HTBOTTOM }

        if ($hit -ne 0) {
            [void][NativeWindowHelper]::ReleaseCapture()
            [void][NativeWindowHelper]::SendMessage($form.Handle, [NativeWindowHelper]::WM_NCLBUTTONDOWN, $hit, 0)
        }
    }

    $updateResizeCursor = {
        param($sender, $e)
        $x = $e.X
        $y = $e.Y
        $w = $form.ClientSize.Width
        $h = $form.ClientSize.Height

        if (($x -le $gripSize -and $y -le $gripSize) -or ($x -ge ($w - $gripSize) -and $y -ge ($h - $gripSize))) {
            $form.Cursor = [System.Windows.Forms.Cursors]::SizeNWSE
        }
        elseif (($x -ge ($w - $gripSize) -and $y -le $gripSize) -or ($x -le $gripSize -and $y -ge ($h - $gripSize))) {
            $form.Cursor = [System.Windows.Forms.Cursors]::SizeNESW
        }
        elseif ($x -le $gripSize -or $x -ge ($w - $gripSize)) {
            $form.Cursor = [System.Windows.Forms.Cursors]::SizeWE
        }
        elseif ($y -le $gripSize -or $y -ge ($h - $gripSize)) {
            $form.Cursor = [System.Windows.Forms.Cursors]::SizeNS
        }
        else {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
        }
    }

    $form.Add_MouseMove($updateResizeCursor)
    $form.Add_MouseDown($startEdgeResize)

    $headerPanel = New-Object System.Windows.Forms.Panel
    $headerPanel.Location = New-Object System.Drawing.Point(1, 1)
    $headerPanel.Size = New-Object System.Drawing.Size(878, 76)
    $headerPanel.BackColor = $bgTitleBar
    $headerPanel.Anchor = "Top,Left,Right"

    $topGoldStrip = New-Object System.Windows.Forms.Panel
    $topGoldStrip.Location = New-Object System.Drawing.Point(0, 0)
    $topGoldStrip.Size = New-Object System.Drawing.Size(878, 3)
    $topGoldStrip.BackColor = $accentGold
    $topGoldStrip.Anchor = "Top,Left,Right"

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = "SKYRIM VANILLA ASSET AUDITOR"
    $lblTitle.Font = $fontTitle
    $lblTitle.ForeColor = $textPrimary
    $lblTitle.Location = New-Object System.Drawing.Point(22, 13)
    $lblTitle.AutoSize = $true

    $lblSubtitle = New-Object System.Windows.Forms.Label
    $lblSubtitle.Text = "Skyrim Special Edition / Anniversary Edition"
    $lblSubtitle.Font = $fontSubtitle
    $lblSubtitle.ForeColor = $textMuted
    $lblSubtitle.Location = New-Object System.Drawing.Point(24, 43)
    $lblSubtitle.AutoSize = $true

    $lblVersion = New-Object System.Windows.Forms.Label
    $lblVersion.Text = "v1.0"
    $lblVersion.Font = $fontBadge
    $lblVersion.ForeColor = $accentGold
    $lblVersion.BackColor = [System.Drawing.Color]::FromArgb(45, 39, 28)
    $lblVersion.Location = New-Object System.Drawing.Point(710, 25)
    $lblVersion.Size = New-Object System.Drawing.Size(52, 24)
    $lblVersion.TextAlign = "MiddleCenter"
    $lblVersion.Anchor = "Top,Right"

    $btnMinimize = New-Object System.Windows.Forms.Button
    $btnMinimize.Text = "-"
    $btnMinimize.Font = $fontWinBtn
    $btnMinimize.Location = New-Object System.Drawing.Point(776, 22)
    $btnMinimize.Size = New-Object System.Drawing.Size(34, 30)
    $btnMinimize.FlatStyle = "Flat"
    $btnMinimize.BackColor = $bgCard
    $btnMinimize.ForeColor = $textPrimary
    $btnMinimize.FlatAppearance.BorderColor = $borderColor
    $btnMinimize.FlatAppearance.MouseOverBackColor = $accentSteel
    $btnMinimize.Anchor = "Top,Right"

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = "X"
    $btnClose.Font = $fontWinBtn
    $btnClose.Location = New-Object System.Drawing.Point(816, 22)
    $btnClose.Size = New-Object System.Drawing.Size(34, 30)
    $btnClose.FlatStyle = "Flat"
    $btnClose.BackColor = $bgCard
    $btnClose.ForeColor = $textPrimary
    $btnClose.FlatAppearance.BorderColor = $borderColor
    $btnClose.FlatAppearance.MouseOverBackColor = $closeHover
    $btnClose.Anchor = "Top,Right"

    $btnMinimize.Add_Click({
        $form.WindowState = [System.Windows.Forms.FormWindowState]::Minimized
    })

    $btnClose.Add_Click({
        $form.Close()
    })

    $dragTitleBar = {
        param($sender, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Left) {
            [void][NativeWindowHelper]::ReleaseCapture()
            [void][NativeWindowHelper]::SendMessage($form.Handle, [NativeWindowHelper]::WM_NCLBUTTONDOWN, [NativeWindowHelper]::HTCAPTION, 0)
        }
    }

    $headerPanel.Add_MouseDown($dragTitleBar)
    $lblTitle.Add_MouseDown($dragTitleBar)
    $lblSubtitle.Add_MouseDown($dragTitleBar)
    $lblVersion.Add_MouseDown($dragTitleBar)

    $headerPanel.Controls.AddRange(@($topGoldStrip, $lblTitle, $lblSubtitle, $lblVersion, $btnMinimize, $btnClose))
    $form.Controls.Add($headerPanel)

    $pathsCard = New-Object System.Windows.Forms.Panel
    $pathsCard.Location = New-Object System.Drawing.Point(24, 94)
    $pathsCard.Size = New-Object System.Drawing.Size(832, 126)
    $pathsCard.BackColor = $bgCard
    $pathsCard.Anchor = "Top,Left,Right"

    $lblPathsHeader = New-Object System.Windows.Forms.Label
    $lblPathsHeader.Text = "PATHS & EXECUTABLES"
    $lblPathsHeader.Font = $fontSection
    $lblPathsHeader.ForeColor = $accentGold
    $lblPathsHeader.Location = New-Object System.Drawing.Point(16, 12)
    $lblPathsHeader.AutoSize = $true

    $lblSkyrim = New-Object System.Windows.Forms.Label
    $lblSkyrim.Text = "SkyrimSE.exe:"
    $lblSkyrim.ForeColor = $textMuted
    $lblSkyrim.Location = New-Object System.Drawing.Point(16, 44)
    $lblSkyrim.Size = New-Object System.Drawing.Size(95, 22)

    $txtSkyrim = New-Object System.Windows.Forms.TextBox
    $txtSkyrim.Location = New-Object System.Drawing.Point(115, 42)
    $txtSkyrim.Size = New-Object System.Drawing.Size(596, 24)
    $txtSkyrim.BackColor = $bgInput
    $txtSkyrim.ForeColor = $textPrimary
    $txtSkyrim.BorderStyle = "FixedSingle"
    $txtSkyrim.Font = $fontMono
    $txtSkyrim.Anchor = "Top,Left,Right"

    $defaultCandidates = @(
        "C:\Program Files (x86)\Steam\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "C:\Program Files\Steam\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "D:\SteamLibrary\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "D:\Steam\steamapps\common\Skyrim Special Edition\SkyrimSE.exe",
        "C:\GOG Games\Skyrim Special Edition\SkyrimSE.exe"
    )
    foreach ($c in $defaultCandidates) {
        if (Test-Path -LiteralPath $c -PathType Leaf) {
            $txtSkyrim.Text = $c
            break
        }
    }

    $btnBrowseSkyrim = New-Object System.Windows.Forms.Button
    $btnBrowseSkyrim.Text = "Browse..."
    $btnBrowseSkyrim.Location = New-Object System.Drawing.Point(722, 41)
    $btnBrowseSkyrim.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseSkyrim.FlatStyle = "Flat"
    $btnBrowseSkyrim.BackColor = $accentSteel
    $btnBrowseSkyrim.ForeColor = $textPrimary
    $btnBrowseSkyrim.FlatAppearance.BorderColor = $borderColor
    $btnBrowseSkyrim.Anchor = "Top,Right"

    $lblBsArch = New-Object System.Windows.Forms.Label
    $lblBsArch.Text = "BSArch.exe:"
    $lblBsArch.ForeColor = $textMuted
    $lblBsArch.Location = New-Object System.Drawing.Point(16, 80)
    $lblBsArch.Size = New-Object System.Drawing.Size(95, 22)

    $txtBsArch = New-Object System.Windows.Forms.TextBox
    $txtBsArch.Location = New-Object System.Drawing.Point(115, 78)
    $txtBsArch.Size = New-Object System.Drawing.Size(596, 24)
    $txtBsArch.BackColor = $bgInput
    $txtBsArch.ForeColor = $textPrimary
    $txtBsArch.BorderStyle = "FixedSingle"
    $txtBsArch.Font = $fontMono
    $txtBsArch.Anchor = "Top,Left,Right"

    $baseDir = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) { $PSScriptRoot } else { (Get-Location).Path }
    $localBsArch = Join-Path $baseDir "BSArch.exe"
    if (Test-Path -LiteralPath $localBsArch -PathType Leaf) {
        $txtBsArch.Text = $localBsArch
    }
    else {
        $cmdBs = Get-Command "BSArch.exe" -ErrorAction SilentlyContinue
        if ($cmdBs) { $txtBsArch.Text = $cmdBs.Source }
    }

    $btnBrowseBsArch = New-Object System.Windows.Forms.Button
    $btnBrowseBsArch.Text = "Browse..."
    $btnBrowseBsArch.Location = New-Object System.Drawing.Point(722, 77)
    $btnBrowseBsArch.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseBsArch.FlatStyle = "Flat"
    $btnBrowseBsArch.BackColor = $accentSteel
    $btnBrowseBsArch.ForeColor = $textPrimary
    $btnBrowseBsArch.FlatAppearance.BorderColor = $borderColor
    $btnBrowseBsArch.Anchor = "Top,Right"

    $btnBrowseSkyrim.Add_Click({
        $ofd = New-Object System.Windows.Forms.OpenFileDialog
        $ofd.Title = "Select SkyrimSE.exe"
        $ofd.Filter = "Skyrim Executable (SkyrimSE.exe)|SkyrimSE.exe|Executable Files (*.exe)|*.exe"
        $ofd.CheckFileExists = $true
        if (-not [string]::IsNullOrWhiteSpace($txtSkyrim.Text) -and (Test-Path -LiteralPath (Split-Path $txtSkyrim.Text -Parent))) {
            $ofd.InitialDirectory = Split-Path $txtSkyrim.Text -Parent
        }
        if ($ofd.ShowDialog() -eq "OK") {
            $txtSkyrim.Text = $ofd.FileName
        }
    })

    $btnBrowseBsArch.Add_Click({
        $ofd = New-Object System.Windows.Forms.OpenFileDialog
        $ofd.Title = "Select BSArch.exe"
        $ofd.Filter = "BSArch executable (BSArch.exe)|BSArch.exe|All files (*.*)|*.*"
        $ofd.CheckFileExists = $true
        if (-not [string]::IsNullOrWhiteSpace($txtBsArch.Text) -and (Test-Path -LiteralPath (Split-Path $txtBsArch.Text -Parent))) {
            $ofd.InitialDirectory = Split-Path $txtBsArch.Text -Parent
        }
        if ($ofd.ShowDialog() -eq "OK") {
            $txtBsArch.Text = $ofd.FileName
        }
    })

    $pathsCard.Controls.AddRange(@(
        $lblPathsHeader,
        $lblSkyrim, $txtSkyrim, $btnBrowseSkyrim,
        $lblBsArch, $txtBsArch, $btnBrowseBsArch
    ))
    $form.Controls.Add($pathsCard)

    $foldersCard = New-Object System.Windows.Forms.Panel
    $foldersCard.Location = New-Object System.Drawing.Point(24, 232)
    $foldersCard.Size = New-Object System.Drawing.Size(832, 84)
    $foldersCard.BackColor = $bgCard
    $foldersCard.Anchor = "Top,Left,Right"

    $lblFoldersHeader = New-Object System.Windows.Forms.Label
    $lblFoldersHeader.Text = "ROOT ASSET FOLDERS"
    $lblFoldersHeader.Font = $fontSection
    $lblFoldersHeader.ForeColor = $accentGold
    $lblFoldersHeader.Location = New-Object System.Drawing.Point(16, 12)
    $lblFoldersHeader.AutoSize = $true

    $chkTextures = New-Object System.Windows.Forms.CheckBox
    $chkTextures.Text = "Textures"
    $chkTextures.Location = New-Object System.Drawing.Point(20, 44)
    $chkTextures.Size = New-Object System.Drawing.Size(140, 26)
    $chkTextures.Checked = [bool]$FolderSelectionState["textures"]
    $chkTextures.ForeColor = $textPrimary

    $chkMeshes = New-Object System.Windows.Forms.CheckBox
    $chkMeshes.Text = "Meshes"
    $chkMeshes.Location = New-Object System.Drawing.Point(180, 44)
    $chkMeshes.Size = New-Object System.Drawing.Size(140, 26)
    $chkMeshes.Checked = [bool]$FolderSelectionState["meshes"]
    $chkMeshes.ForeColor = $textPrimary

    $chkInterface = New-Object System.Windows.Forms.CheckBox
    $chkInterface.Text = "Interface"
    $chkInterface.Location = New-Object System.Drawing.Point(340, 44)
    $chkInterface.Size = New-Object System.Drawing.Size(140, 26)
    $chkInterface.Checked = [bool]$FolderSelectionState["interface"]
    $chkInterface.ForeColor = $textPrimary

    $syncFolderFlags = {
        $FolderSelectionState["textures"]  = [bool]$chkTextures.Checked
        $FolderSelectionState["meshes"]    = [bool]$chkMeshes.Checked
        $FolderSelectionState["interface"] = [bool]$chkInterface.Checked
        $script:VisualFolders = Get-ActiveVisualFolders
    }

    $chkTextures.Add_CheckedChanged($syncFolderFlags)
    $chkMeshes.Add_CheckedChanged($syncFolderFlags)
    $chkInterface.Add_CheckedChanged($syncFolderFlags)

    $btnRunScan = New-Object System.Windows.Forms.Button
    $btnRunScan.Text = "Run Audit"
    $btnRunScan.Location = New-Object System.Drawing.Point(580, 34)
    $btnRunScan.Size = New-Object System.Drawing.Size(126, 36)
    $btnRunScan.FlatStyle = "Flat"
    $btnRunScan.BackColor = $accentGold
    $btnRunScan.ForeColor = [System.Drawing.Color]::FromArgb(20, 24, 30)
    $btnRunScan.Font = $fontSection
    $btnRunScan.FlatAppearance.BorderSize = 0
    $btnRunScan.Anchor = "Top,Right"

    $btnOpenOutput = New-Object System.Windows.Forms.Button
    $btnOpenOutput.Text = "Open Output"
    $btnOpenOutput.Location = New-Object System.Drawing.Point(716, 34)
    $btnOpenOutput.Size = New-Object System.Drawing.Size(98, 36)
    $btnOpenOutput.FlatStyle = "Flat"
    $btnOpenOutput.BackColor = $accentSteel
    $btnOpenOutput.ForeColor = $textPrimary
    $btnOpenOutput.FlatAppearance.BorderColor = $borderColor
    $btnOpenOutput.Enabled = $false
    $btnOpenOutput.Anchor = "Top,Right"

    $foldersCard.Controls.AddRange(@(
        $lblFoldersHeader,
        $chkTextures, $chkMeshes, $chkInterface,
        $btnRunScan, $btnOpenOutput
    ))
    $form.Controls.Add($foldersCard)

    $statsPanel = New-Object System.Windows.Forms.Panel
    $statsPanel.Location = New-Object System.Drawing.Point(24, 328)
    $statsPanel.Size = New-Object System.Drawing.Size(832, 72)
    $statsPanel.BackColor = $bgCard
    $statsPanel.Anchor = "Top,Left,Right"

    function New-StatBox {
        param([string]$Title, [int]$X, [System.Drawing.Color]$ValueColor)
        $box = New-Object System.Windows.Forms.Panel
        $box.Location = New-Object System.Drawing.Point($X, 8)
        $box.Size = New-Object System.Drawing.Size(196, 56)
        $box.BackColor = $bgInput

        $lblTop = New-Object System.Windows.Forms.Label
        $lblTop.Text = $Title
        $lblTop.Font = $fontStatLbl
        $lblTop.ForeColor = $textMuted
        $lblTop.Location = New-Object System.Drawing.Point(10, 6)
        $lblTop.Size = New-Object System.Drawing.Size(176, 16)

        $lblVal = New-Object System.Windows.Forms.Label
        $lblVal.Text = "-"
        $lblVal.Font = $fontStatNum
        $lblVal.ForeColor = $ValueColor
        $lblVal.Location = New-Object System.Drawing.Point(10, 22)
        $lblVal.Size = New-Object System.Drawing.Size(176, 28)

        $box.Controls.AddRange(@($lblTop, $lblVal))
        return @{ Panel = $box; ValueLabel = $lblVal }
    }

    $statVanilla   = New-StatBox -Title "VANILLA VISUAL ASSETS" -X 10  -ValueColor $textPrimary
    $statModdedBsa = New-StatBox -Title "MODDED BSA PATHS"    -X 214 -ValueColor $accentGold
    $statLoose     = New-StatBox -Title "LOOSE VISUAL ASSETS"   -X 418 -ValueColor $textPrimary
    $statRemaining = New-StatBox -Title "VANILLA REMAINING"     -X 622 -ValueColor $successGreen

    $statsPanel.Controls.AddRange(@(
        $statVanilla.Panel,
        $statModdedBsa.Panel,
        $statLoose.Panel,
        $statRemaining.Panel
    ))
    $form.Controls.Add($statsPanel)

    $logCard = New-Object System.Windows.Forms.Panel
    $logCard.Location = New-Object System.Drawing.Point(24, 412)
    $logCard.Size = New-Object System.Drawing.Size(832, 312)
    $logCard.BackColor = $bgCard
    $logCard.Anchor = "Top,Bottom,Left,Right"

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = "Ready."
    $lblStatus.Font = $fontSection
    $lblStatus.ForeColor = $textPrimary
    $lblStatus.Location = New-Object System.Drawing.Point(16, 12)
    $lblStatus.Size = New-Object System.Drawing.Size(666, 22)

    $lblPercent = New-Object System.Windows.Forms.Label
    $lblPercent.Text = "0%"
    $lblPercent.Font = $fontSection
    $lblPercent.ForeColor = $accentGold
    $lblPercent.Location = New-Object System.Drawing.Point(756, 12)
    $lblPercent.Size = New-Object System.Drawing.Size(60, 22)
    $lblPercent.TextAlign = "MiddleRight"
    $lblPercent.Anchor = "Top,Right"

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Location = New-Object System.Drawing.Point(16, 38)
    $progressBar.Size = New-Object System.Drawing.Size(800, 14)
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $progressBar.Value = 0
    $progressBar.Style = "Continuous"
    $progressBar.Anchor = "Top,Left,Right"

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Location = New-Object System.Drawing.Point(16, 62)
    $txtLog.Size = New-Object System.Drawing.Size(800, 234)
    $txtLog.Multiline = $true
    $txtLog.ReadOnly = $true
    $txtLog.ScrollBars = "Vertical"
    $txtLog.BackColor = $bgInput
    $txtLog.ForeColor = $textPrimary
    $txtLog.BorderStyle = "FixedSingle"
    $txtLog.Font = $fontMono
    $txtLog.Anchor = "Top,Bottom,Left,Right"

    $logCard.Controls.AddRange(@($lblStatus, $lblPercent, $progressBar, $txtLog))
    $form.Controls.Add($logCard)

    $script:LastOutputDirectory = $null

    $btnOpenOutput.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($script:LastOutputDirectory) -and (Test-Path -LiteralPath $script:LastOutputDirectory -PathType Container)) {
            Invoke-Item $script:LastOutputDirectory
        }
    })

    $btnRunScan.Add_Click({
        & $syncFolderFlags

        $txtLog.Clear()
        $progressBar.Value = 0
        $lblPercent.Text = "0%"
        $lblStatus.Text = "Starting audit..."
        $lblStatus.ForeColor = $textPrimary
        $btnRunScan.Enabled = $false
        $btnOpenOutput.Enabled = $false
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

        $logCallback = {
            param([string]$msg)
            $txtLog.AppendText($msg + [Environment]::NewLine)
            $txtLog.ScrollToCaret()
            [System.Windows.Forms.Application]::DoEvents()
        }

        $progressCallback = {
            param([string]$activity, [string]$status, [int]$pct)
            $progressBar.Value = $pct
            $lblPercent.Text = "$pct%"
            $lblStatus.Text = "$activity - $status"
            [System.Windows.Forms.Application]::DoEvents()
        }

        try {
            $summary = Invoke-AssetAuditEngine `
                -SkyrimExecutable $txtSkyrim.Text.Trim() `
                -BSArchExecutable $txtBsArch.Text.Trim() `
                -LogCallback $logCallback `
                -ProgressCallback $progressCallback

            $statVanilla.ValueLabel.Text   = [string]$summary.VanillaAssetsCount
            $statModdedBsa.ValueLabel.Text = [string]$summary.ModdedAssetsCount
            $statLoose.ValueLabel.Text     = [string]$summary.LooseAssetsCount
            $statRemaining.ValueLabel.Text = [string]$summary.RemainingCount

            $script:LastOutputDirectory = $summary.OutputPath
            $btnOpenOutput.Enabled = $true
            $lblStatus.Text = "Completed - Vanilla_Remaining.xlsx & Modded_Assets.xlsx generated."
            $lblStatus.ForeColor = $successGreen

            [System.Windows.Forms.MessageBox]::Show(
                $form,
                "Scan completed successfully!`n`n" +
                "Vanilla remaining assets: $($summary.RemainingCount)`n`n" +
                "Results saved to:`n$($summary.OutputPath)",
                "Skyrim Vanilla Asset Auditor v1.0",
                "OK",
                "Information"
            ) | Out-Null

            Invoke-Item $summary.OutputPath
        }
        catch {
            $lblStatus.Text = "Error: $($_.Exception.Message)"
            $lblStatus.ForeColor = $dangerRed
            $txtLog.AppendText([Environment]::NewLine + "[ERROR] " + $_.Exception.Message + [Environment]::NewLine)

            [System.Windows.Forms.MessageBox]::Show(
                $form,
                $_.Exception.Message,
                "Skyrim Vanilla Asset Auditor v1.0 - Error",
                "OK",
                "Error"
            ) | Out-Null
        }
        finally {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
            $btnRunScan.Enabled = $true
            [System.Windows.Forms.Application]::DoEvents()
        }
    })

    [void]$form.ShowDialog()
}

# Launch UI
Show-AuditorMainWindow