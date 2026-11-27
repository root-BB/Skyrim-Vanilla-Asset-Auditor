# Skyrim Vanilla Asset Auditor

## Description

This is a simple read-only Windows utility for Skyrim Special Edition / Anniversary Edition modders. It uses `BSArch.exe` to check base-game `.bsa` archives against modded `.bsa` archives and loose files in your `Data` folder, sorts matching paths across 13 categories, and writes `Vanilla_Remaining.xlsx` and `Modded_Assets.xlsx` with basic folder and sub-category grouping. It doesn't touch or modify your game files, and it's meant to give a rough overview rather than a strict or complete audit.

---

## Usage Instructions

1. **Launch the Tool:** Run `Skyrim Vanilla Asset Auditor v1.0.exe` (or `Skyrim_Vanilla_Asset_Auditor_v1.0.ps1` with an appropriate PowerShell execution policy).
2. **Verify Paths:** Confirm or browse for `SkyrimSE.exe` and `BSArch.exe`. Default Steam and GOG installation paths—as well as a local `BSArch.exe` next to the tool—are auto-detected when present.
3. **Select Root Folders:** Toggle which root visual directories to audit using the `textures`, `meshes`, and `interface` checkboxes.
4. **Run the Audit:** Click **Run Audit** to monitor real-time progress, live logs, and summary counters (`VANILLA VISUAL ASSETS`, `MODDED BSA PATHS`, `LOOSE VISUAL ASSETS`, and `VANILLA REMAINING`).
5. **Review the Output:** Once completed, the tool creates a timestamped folder under your `Documents` directory (`Skyrim_Vanilla_Asset_Auditor_<timestamp>`) containing `Vanilla_Remaining.xlsx` and `Modded_Assets.xlsx`, and opens the folder automatically (or via **Open Output**).

> **Important Note for Collection Curators:** This tool is provided primarily for informational reference for Collection curators. Because many mods introduce brand-new or differently named files rather than overwriting vanilla filenames one-to-one, and because classification relies on keyword-pool matching across asset paths, the resulting reports may contain inaccurate, incomplete, or misleading data. Always cross-check findings manually before making curation, patch, or mod-list decisions.

---

## Requirements

* **Skyrim Special Edition / Anniversary Edition** installation containing `SkyrimSE.exe` and the `Data` folder.
* **`BSArch.exe`** (`BSArch.exe` is required to read and list file entries inside `.bsa` archives). Place `BSArch.exe` in the same folder as the script/executable, make it available via `PATH`, or select it manually via the **Browse...** button in the UI.
* **Microsoft Excel** (used via COM automation to generate the `.xlsx` workbooks from the temporary categorized CSV exports).

---

## How It Works (Detailed Technical Breakdown)

### 1. Configuration, Root Folder Selection, and Categorization Pools
* **Supported Visual Extensions (`$VisualExtensions`):** Filters candidate assets to visual and mesh/animation/interface formats including `.dds`, `.nif`, `.tri`, `.tga`, `.bmp`, `.png`, `.jpg`, `.jpeg`, `.swf`, `.bto`, `.btr`, `.btt`, `.btl`, and `.hkx`.
* **Root Folder State (`$FolderSelectionState` & `Get-ActiveVisualFolders`):** Tracks `textures` (`$true` by default), `meshes` (`$false` by default), and `interface` (`$true` by default). Before a scan begins, `Get-ActiveVisualFolders` reads the active flags and normalizes folder names to lowercase.
* **13 Categories & Keyword Pools (`$CategoryNames` & `$CategoryKeywords`):** Assets are mapped into `Actors`, `Animations`, `Architecture`, `Armor`, `Clutter`, `Dungeons`, `Effects`, `Interface`, `Magic`, `Weapons`, `World`, `Miscellaneous`, and `Other`. Each category defines a list of path keywords used both for top-level classification and for sub-category grouping.

### 2. Path Normalization and Visual Asset Filtering
* **Path Normalization (`Normalize-AssetPath`):** Trims whitespace, converts forward slashes (`/`) to backslashes (`\`), strips leading backslashes, and normalizes strings to lowercase for consistent comparisons.
* **Asset Validation (`Test-VisualAsset`):** Verifies that the file extension is in `$VisualExtensions`, excludes known test, prototype, shader-test, gizmo, marker, and placeholder/default textures via regex exclusion patterns, and confirms that the normalized path begins with one of the currently selected root folders (`textures\`, `meshes\`, or `interface\`).

### 3. Archive Reading and Inventory Construction
* **Official Vanilla Archives (`$VanillaArchiveNames`):** Targets the 17 official base-game BSA archives (`Skyrim - Animations.bsa`, `Skyrim - Interface.bsa`, `Skyrim - Meshes0.bsa`–`Meshes1.bsa`, `Skyrim - Misc.bsa`, `Skyrim - Shaders.bsa`, `Skyrim - Sounds.bsa`, `Skyrim - Textures0.bsa`–`Textures8.bsa`, and `Skyrim - Voices_en0.bsa`). Creation Club archives are intentionally excluded from the official vanilla archive list and treated as non-vanilla/modded archives during scanning.
* **BSA Inspection (`Get-ArchiveAssetPaths`):** Invokes `& $BSArch $Archive -list`, matches paths under active root folders and supported visual extensions, normalizes each path, validates it with `Test-VisualAsset`, and returns unique paths in a case-insensitive `HashSet[string]`.
* **Modded BSA & Loose File Scans:**
  * Non-vanilla `.bsa` files in `Data` are scanned into `$ModdedAssets`, recording which archive(s) provide each asset path.
  * Deployed loose files under `Data` are recursively enumerated, normalized, validated with `Test-VisualAsset`, and stored in `$LooseAssets`.

### 4. Comparison, Categorization, Grouping, and Excel Export
* **Vanilla Remaining vs. Modded Detection (`Invoke-AssetAuditEngine`):** Iterates through `$VanillaAssets`:
  * If a vanilla asset path appears in `$LooseAssets` or `$ModdedAssets`, it is flagged as modded and recorded in `$ModdedAssetReport`.
  * Otherwise, it is classified via `Get-AssetCategory` (which strips root `textures\`, `meshes\` and `dlcXX\` prefixes before matching keyword pools) and added to `$CategoryResults` as remaining vanilla.
* **Hierarchical Grouping (`ConvertTo-GroupedCsvRows`):** Matches each item against the active category's keyword pool to assign a sub-category label (`MatchedLabel`), sorts rows by sub-category, full asset path, detection source, and source archive, and inserts hierarchical rows for **Sub-Category**, **Folder** (formatted with a trailing `\`), and **File Name** (plus source columns for modded reports).
* **Workbook Generation (`Export-CsvFolderToExcelWorkbook`):** Exports temporary per-category CSVs under `Vanilla_Remaining` and `Modded_Assets`, loads them into Excel via COM automation (`Excel.Application`), writes each category to its own worksheet (`Vanilla_Remaining.xlsx` and `Modded_Assets.xlsx`), applies **Bold** formatting to the top header row and non-empty `Category` (sub-category) rows, applies **Underline** formatting to non-empty `Folder` cells, removes temporary CSV folders, and cleans up COM objects.

### 5. Borderless WinForms Interface (`Show-AuditorMainWindow`)
* Uses a custom borderless (`FormBorderStyle = None`) dark-slate and gold UI with a gold accent strip, `v1.0` badge, minimize (`-`) and close (`X`) controls, title-bar dragging, and edge resizing via `NativeWindowHelper` (`user32.dll`).
* Connects path pickers, folder checkboxes, real-time progress/log callbacks, 4 KPI summary cards, and an output folder launcher directly to `Invoke-AssetAuditEngine`.
