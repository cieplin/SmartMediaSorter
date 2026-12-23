# SmartMediaSorter & Find-MediaDuplicates

A PowerShell toolkit for automated photo sorting, renaming based on **EXIF** capture date (`SmartMediaSorter.ps1`), and media duplicate detection & isolation (`Find-MediaDuplicates.ps1`), backed by a shared hashing module and persistent JSON database (`SmartMediaCommon.ps1` / `.smartmediasorter_db.json`).

> Polska wersja dokumentacji: [README_PL.md](README_PL.md).

---

## Requirements

- **PowerShell 7+** (`pwsh`). Windows PowerShell 5.1 (`powershell.exe`) is **not supported**; running scripts under 5.1 will terminate with a parse error.
- Optional: `ExifTool` in `PATH`, needed only for `SmartMediaSorter.ps1`. When absent, the script falls back to its built-in .NET EXIF reader.

Run scripts in `pwsh`, e.g.:
```powershell
pwsh -File .\Remove-DuplicateFolders.ps1 -WhatIf
```

---

## Architecture Overview

- **`Start-SmartMediaUI.ps1`** – Bilingual (**PL / EN**) interactive Text User Interface (**TUI**) built in pure PowerShell 7 (zero external PSGallery dependencies), unifying all 5 tools with an interactive folder navigator, live CLI command preview, and a global `-WhatIf` safety toggle.
- **`SmartMediaCommon.ps1` + `lib/*.ps1` modules** – Backwards-compatible facade loading focused domain modules from `lib/`:
  - `lib/MediaCore.ps1` (path validation, Recycle Bin / Trash guards, safe iterative directory scanner, logging),
  - `lib/MediaDatabase.ps1` (`.smartmediasorter_db.json` persistence, file & directory hash caching),
  - `lib/MediaImaging.ps1` + `lib/MediaRawPreview.ps1` (TIFF/JPEG parsing, `PayloadSha256`, 64-bit perceptual `dHash`, RAW embedded JPEG extraction and resized previews),
  - `lib/MediaExif.ps1` (EXIF date extraction, persistent `ExifTool -stay_open True` sessions, XMP/IPTC/DNG tag writers),
  - `lib/DuplicateEngine.ps1` (shared duplicate pre-scan & `_Duplicates` subtree measurement engine),
  - `lib/TagVocabulary.ps1` & `lib/AiVisionAndBilling.ps1` (`.smartmediasorter_tags.json` vocabulary, immutable `People|...` protection, GCP Pub/Sub + BigQuery 65% budget cap sync, and Gemini -> PC GPU -> NAS routing),
  - `lib/TuiTranslations.ps1`, `lib/TuiEngine.ps1` & `lib/TuiDirectoryPicker.ps1` (bilingual PL/EN dictionary, console/piped input engine, CLI command preview, and `.smartmediasorter_ui.json` persistence).
- **`SmartMediaSorter.ps1`** – Primary script for sorting and moving (or copying) photos from a source directory (`X:\Photos`) into a structured destination hierarchy (`X:\Pictures\YYYY\YYYY-MM\YYYY-MM-DD_HHMMSS_XXX.<ext>`).
- **`Find-MediaDuplicates.ps1`** – Multi-stage duplicate detection (normalized base name, `PayloadSha256`, `PerceptualHash`, byte length + `SHA-256`, and reference database check) moving confirmed duplicates into a local `_Duplicates` subfolder.
- **`Remove-DuplicateFolders.ps1`** – Recursively removes `_Duplicates` folders to the Windows Recycle Bin (local drives) or to a dated `_DuplicatesTrash` directory (network/removable drives).
- **`Tag-MediaPhotos.ps1`** – AI photo auto-tagging (`JPG + RAW` pairing, central tag vocabulary reuse, file-type filtering, hybrid Cloud -> Local GPU -> NAS routing).
- **`Build-CentralTagsDictionary.ps1`** – Multi-threaded scanner & deduplicator that builds a central `.smartmediasorter_tags.json` vocabulary across all subdirectories and photo/XMP metadata.
- **`Sync-MediaXmpSidecars.ps1`** – Two-way synchronization between `<BaseName>.xmp` and `<FullName>.xmp` sidecars plus `.dng` metadata embedding.

### Interactive Text User Interface (`Start-SmartMediaUI.ps1`)
```powershell
# Launch the interactive TUI (defaults to Polish UI and safe -WhatIf preview enabled)
pwsh -File .\Start-SmartMediaUI.ps1

# Launch directly in English with explicit Source and Target directories
pwsh -File .\Start-SmartMediaUI.ps1 -Language en -SourcePath "X:\Photos" -DestinationPath "X:\Pictures"
```
Key TUI capabilities:
- **Instant `[L]` PL / EN language toggle** on any screen without restarting.
- **Global `[W]` `-WhatIf` safety switch** (enabled by default on first launch) — run a safe `-WhatIf` preview with `[R]`, inspect results, press `[W]` to switch to `LIVE`, and press `[R]` to execute.
- **Interactive Folder Navigator** (`↑`/`↓`, `Enter`, `[S]` select current folder, `[D]` switch drive/mount root, `[E]` paste/type path with directory creation prompt), automatically hiding Recycle Bin, `#recycle`, `_DuplicatesTrash`, and `.dot` directories.
- **Live PowerShell CLI Command Preview** at the bottom of every tool configuration screen and automatic `.smartmediasorter_ui.json` persistence (seamlessly falling back to `/tmp` inside `read_only: true` Docker containers on NAS Ugreen DXP 4800 Plus).

### Automatic Recycle Bin, Trash & Dot-Directory Exclusion
All scripts (`SmartMediaSorter.ps1`, `Find-MediaDuplicates.ps1`, `Remove-DuplicateFolders.ps1`) leverage `SmartMediaCommon.ps1` to automatically ignore:
- **Dot-directories (starting with `.`):** `.git`, `.thumbnails`, `.cache`, `.sync`, `.idea`, `.vscode`, etc.
- **Windows Recycle Bin:** `$RECYCLE.BIN`, `RECYCLER`, `RECYCLED`
- **Network / NAS Recycle Bins:** `#recycle` (Synology DSM), `@Recycle` (QNAP QTS)
- **Unix / macOS Trash:** `.Trash`, `.Trash-*`, `.Trashes`
- **Project Trash Directory:** `_DuplicatesTrash`
- **System Folders:** `System Volume Information`

These folders are skipped during directory tree traversal without descending into them, preventing the processing of deleted files and eliminating Windows permission errors. Passing any such folder directly as an input parameter (`-Path`, `-SourcePath`, `-DestinationPath`) results in a safe and controlled refusal to run.

---

## 1. Photo Sorting Script (`SmartMediaSorter.ps1`)

### Key Features
1. **Target Structure & File Naming:**
   - Source directory (default): `X:\Photos`
   - Destination directory (default): `X:\Pictures`
   - Subfolder structure: `\YYYY\YYYY-MM\`
   - File name format: `YYYY-MM-DD_HHMMSS_XXX.<original_extension>` (lowercase)
   - Example: `X:\Pictures\2015\2015-08\2015-08-30_114023_000.jpg`
2. **Date Extraction (3-tier mechanism):**
   - **Step 1 (ExifTool):** Batch extraction of `DateTimeOriginal`, `CreateDate`, `MediaCreateDate`, `TrackCreateDate` tags via `ExifTool` (supporting JPEG, HEIC, RAW, TIFF, PNG, etc.).
   - **Step 2 (Native .NET EXIF Reader):** If `ExifTool` is not installed, the script directly parses binary EXIF headers (`APP1` / `TIFF`: `DateTimeOriginal 0x9003`, `CreateDate 0x9004`, `ModifyDate 0x0132`).
   - **Step 3 (Fallback):** If a file contains no EXIF metadata, the script falls back to the file modification timestamp (`LastWriteTime`) and logs the occurrence.
3. **Duplicate Detection & Burst Photos (`_XXX`):**
   - If a file with the same timestamp second (`YYYY-MM-DD_HHMMSS_*.ext`) already exists in the destination directory, file size and **SHA-256** checksum are compared:
     - **Identical SHA-256 (Duplicate):** The file is skipped (left in source `X:\Photos`) and logged as `DUPLICATE`.
     - **Different SHA-256 (e.g. burst capture in the same second):** The file receives the next available three-digit sequence number (`_001`, `_002`, etc.).
4. **Directory State & Hash Database (`.smartmediasorter_db.json`):**
   - Creates and updates a database in the destination directory (`<DestinationPath>\.smartmediasorter_db.json`).
   - On subsequent runs, unchanged files and subdirectories reuse cached data (skipping redundant `ExifTool` calls and disk `SHA-256` recalculations).

### Usage Examples (`SmartMediaSorter.ps1`)
```powershell
# Dry run simulation (-WhatIf)
.\SmartMediaSorter.ps1 -WhatIf

# Default move from X:\Photos to X:\Pictures
.\SmartMediaSorter.ps1

# Copy instead of moving
.\SmartMediaSorter.ps1 -CopyOnly

# Force a full database rebuild
.\SmartMediaSorter.ps1 -RebuildDatabase
```

---

## 2. Duplicate Detection Script (`Find-MediaDuplicates.ps1`)

### How It Works
1. **Different Extensions = Different Files:** Files with different extensions (e.g., `.jpg` vs `.png` or `.cr2` vs `.jpg`) are never considered duplicates.
2. **Step 1 – Name-Based Hinting:** Files sharing the same extension are grouped by normalized base name (`Get-NormalizedBaseName`), stripping common copy suffixes and sequence numbers (e.g., `DSC_5000.jpg`, `DSC_5000 (1).jpg`, `DSC_5000 - Copy.jpg`, `DSC_5000_copy.jpg`, as well as `2015-08-30_114023_000.jpg` and `2015-08-30_114023_001.jpg`).
3. **Step 2 – Content Verification (Size + SHA-256):** Within each name group, byte sizes (`Length`) are compared, followed by computing or querying the `SHA-256` checksum from `.smartmediasorter_db.json`.
4. **Step 3 – Move to Local `_Duplicates` Folder:** The file with the cleanest/shortest base name (e.g., `DSC_5000.jpg`) is preserved in place as the original, while all confirmed duplicates are moved to a local `_Duplicates` subfolder created directly in the directory where each duplicate was found (e.g., `X:\Photos\AlbumA\_Duplicates\`).

### Usage Examples (`Find-MediaDuplicates.ps1`)
```powershell
# Dry run simulation (-WhatIf) in default directory X:\Photos
.\Find-MediaDuplicates.ps1 -WhatIf

# Detect and move duplicates in X:\Photos to local _Duplicates folders
.\Find-MediaDuplicates.ps1 -Path "X:\Photos"

# Scan X:\Pictures with a custom duplicate folder name
.\Find-MediaDuplicates.ps1 -Path "X:\Pictures" -DuplicateFolderName "_Duplikaty"
```

### Parameters (`Find-MediaDuplicates.ps1`)

| Parameter | Type | Default | Description |
| :--- | :--- | :--- | :--- |
| `-Path` | `string` | `"X:\Photos"` | Directory to scan for duplicate files. |
| `-DuplicateFolderName` | `string` | `"_Duplicates"` | Subfolder name created in duplicate's directory where duplicates are moved. |
| `-Recurse` | `bool` | `$true` | Recursively scan subdirectories (automatically skipping `_Duplicates` folders). |
| `-DatabasePath` | `string` | `<Path>\.smartmediasorter_db.json` | Path to shared JSON hash database. |
| `-NoDatabase` | `switch` | `$false` | Disables database read and write. |
| `-RebuildDatabase` | `switch` | `$false` | Ignores cached database hashes and recalculates from disk. |
| `-IncludeExtensions` | `string[]` | `@()` (all files) | Optional list of file extensions to filter by. |
| `-ThrottleLimit` | `int` | `8` | Maximum concurrent threads (`RunspacePool`) scanning subdirectories and computing hashes (`1` = single-threaded). |
| `-DirectoryTimeoutSeconds` | `int` | `300` | Maximum processing time per subdirectory in seconds; stuck threads are terminated and logged with the current file name (`0` = no timeout). |
| `-LogPath` | `string` | `FindMediaDuplicates_<timestamp>.log` | Path to log file. |
| `-WhatIf` | `switch` | `$false` | Simulation mode – displays detected duplicates without moving files. |

---

## 3. Duplicate Folders Cleanup Script (`Remove-DuplicateFolders.ps1`)

Recursively discovers all `_Duplicates` folders (created by `Find-MediaDuplicates.ps1`) within a given path and removes them along with their contents in a **recoverable manner**.

### How It Works
1. **Discovery:** Traverses the directory tree without following reparse points (junctions/symlinks). Folder names are matched case-insensitively, and the script does not descend into found `_Duplicates` folders.
2. **Removal Strategy (`-Mode Auto`, default):**
   - **Local Drive (`Fixed`)** – Folders are moved to the **Windows Recycle Bin**.
   - **Network Drive (e.g. `X:`), Removable, or UNC Path** – Windows lacks Recycle Bin support on non-fixed drives (files would be permanently deleted), so folders are safely **moved** (fast volume-local rename) to:
     `<root>\_DuplicatesTrash\<yyyyMMdd_HHmmss>\<relative_path>`, e.g. `X:\_DuplicatesTrash\20261108_142152\Photos\2020\Album\_Duplicates`.
     After verifying the contents, the `X:\_DuplicatesTrash` folder can be deleted manually.
3. **Safety Measures:**
   - Prompts for confirmation before each folder (`ConfirmImpact = High`; answering `A` confirms "Yes to All"). The `-Force` switch suppresses prompts.
   - `-WhatIf` displays the list of candidate folders with file count and total size without deleting anything.
   - The trash directory is excluded from scanning, and `_Duplicates` folders that are symbolic links or junctions are skipped with a warning.
   - Refuses to execute if `-Path` itself is a `_Duplicates` folder.
   - Deleting duplicate folders requires no changes to `.smartmediasorter_db.json`, as `Find-MediaDuplicates.ps1` removes file records immediately upon moving them to `_Duplicates`.

### Usage Examples (`Remove-DuplicateFolders.ps1`)
```powershell
# Preview folders to be removed in X:\Photos (default)
.\Remove-DuplicateFolders.ps1 -WhatIf

# Remove with interactive confirmation for each folder
.\Remove-DuplicateFolders.ps1

# Remove without prompts in another directory
.\Remove-DuplicateFolders.ps1 -Path "X:\Pictures" -Force
```

### Parameters (`Remove-DuplicateFolders.ps1`)

| Parameter | Type | Default | Description |
| :--- | :--- | :--- | :--- |
| `-Path` | `string` | `"X:\Photos"` | Directory to search recursively. |
| `-DuplicateFolderName` | `string` | `"_Duplicates"` | Name of folders to remove. |
| `-Mode` | `Auto` / `RecycleBin` / `TrashFolder` | `Auto` | Deletion mode (`RecycleBin` is only permitted on local drives). |
| `-TrashPath` | `string` | `<root>\_DuplicatesTrash` | Trash directory path for `TrashFolder` mode (must reside on the same volume). |
| `-Force` | `switch` | `$false` | Suppresses confirmation prompts. |
| `-ThrottleLimit` | `int` | `8` | Maximum concurrent threads scanning top-level subdirectories and sizing `_Duplicates` folders. |
| `-LogPath` | `string` | `RemoveDuplicateFolders_<timestamp>.log` | Path to log file. |
| `-PassThru` | `switch` | `$false` | Returns an object containing execution statistics. |
| `-WhatIf` | `switch` | `$false` | Simulation mode. |

---

## 4. AI Photo Auto-Tagging Script (`Tag-MediaPhotos.ps1`)

Automatically analyzes photo content and assigns **up to 8 consistent tags** per photo (or **JPG + RAW pair**), prioritizing reuse of existing library tags (`.smartmediasorter_tags.json`), with hybrid routing **Google Cloud (`gemini-4-hydrogen`) -> Local GPU (`llama.cpp` / `Ollama`) -> NAS CPU (`llama`)**.

### Key Features
1. **JPG + RAW Pairing:** Raster + RAW pairs sharing the same directory and base name (with `PerceptualHash` fallback for burst sequences) are analyzed once and receive the exact same ≤ 8 tags:
   - **JPG / Raster:** Embedded `XMP-dc:Subject`, `IPTC:Keywords` (UTF-8), and `EXIF:XPKeywords`, plus refreshed `Sha256` and `DirectoryHash` in `.smartmediasorter_db.json`.
   - **RAW (`.arw`, `.cr2`, `.cr3`, `.nef`, `.dng`, `.orf`, `.rw2`, `.pef`, `.srw`, `.raf`):** Non-destructive `<BaseName>.xmp` / `<FullName>.xmp` sidecar (preserves ON1/Lightroom edits and leaves RAW `Sha256` untouched).
2. **Central Tags Dictionary & Reuse (`.smartmediasorter_tags.json`):**
   - Defaults to a shared central dictionary at `X:\Pictures\.smartmediasorter_tags.json` (Windows) or `/photos/.smartmediasorter_tags.json` (Linux/Docker), with automatic fallback to `<Path>\.smartmediasorter_tags.json` if the central root is unavailable.
   - Overridable via `-TagsDictionaryPath` (CLI or TUI) or the `SMARTMEDIA_TAGS_DICTIONARY_PATH` environment variable (supports both file and directory paths).
   - Injects top vocabulary tags into the AI prompt and canonicalizes responses (diacritics, simple singular/plural stems, user-defined aliases). Default `-ExistingTagMode Complete` preserves existing manual tags and tops up to 8.
3. **File-Type Filtering & Pre-Flight Magic-Byte / Truncated JPEG Guard:**
   - Filter scanned files with `-FileTypeFilter` (`AllPhotos`, `LocalLlmSafe`, `RasterOnly`, `RawOnly`), `-IncludeExtensions`, and `-ExcludeExtensions` (also configurable in TUI).
   - `Get-ImageBytesFormat` and `Test-JpegHasEoiMarker` inspect magic bytes and require the `FF D9` EOI marker before GDI+ or LLM calls — blocking videos, misnamed non-image files, truncated JPEGs, and formats unsupported by `Ollama`/`llama.cpp` (`HEIC`, `WebP`, `TIFF`) with an explicit `[WARN]` logging the exact file path (`SkippedUnsupportedFormat`).
4. **4-Stage Live Progress & Parallel ExifTool Pool:**
   - Prints a startup configuration banner, `[1/4]..[4/4]` stage updates, `Write-Progress` bars, and periodic `files/s` + `ETA` heartbeats during batch ExifTool reading.
5. **Cross-Project Cloud Billing Budget Sync (65% Cap) & Local Fallback:**
   - Uses `gemini-4-hydrogen` with `thinkingLevel=low` (~$0.003/photo) up to **65% ($6.50)** of the monthly $10 Google AI Pro credit, automatically syncing total cross-project spend from Google Cloud Billing (**Pub/Sub Budget feed** or **BigQuery Export** via native PowerShell `.NET` RS256 JWT Service Account auth — no `gcloud` required) combined with live `usageMetadata` token accounting.
   - Automatically falls back to local PC GPU (`llama-server` / `Ollama`) and optional NAS CPU container once the 65% cap is reached, protecting the remaining 35% for other projects.

### Usage Examples (`Tag-MediaPhotos.ps1`)
```powershell
# Dry run (-WhatIf)
.\Tag-MediaPhotos.ps1 -Path "X:\Pictures\2026\2026-12" -WhatIf -Verbose

# Initial full-library bulk tagging 100% locally on PC GPU ($0 cloud spend), safe formats only for Ollama/llama.cpp
.\Tag-MediaPhotos.ps1 -Path "X:\Pictures" -RoutingMode LocalFirst -LocalProvider Ollama -LocalGpuEndpoint "http://localhost:11434" -FileTypeFilter LocalLlmSafe

# Ongoing incremental tagging: Gemini 4 Hydrogen up to 65% ($6.50) -> PC GPU -> NAS CPU
$env:GEMINI_API_KEY = "your_ai_studio_key"
$env:GOOGLE_APPLICATION_CREDENTIALS = "C:\Keys\gcp-billing-reader.json"
$env:SMARTMEDIA_BUDGET_SUBSCRIPTION = "projects/my-project/subscriptions/billing-spend-sub"

.\Tag-MediaPhotos.ps1 -Path "X:\Pictures\2026\2026-12" `
  -RoutingMode CloudWithLocalFallback `
  -CloudModel "gemini-4-hydrogen" `
  -LocalGpuEndpoint "http://localhost:8080" `
  -NasFallbackEndpoint "http://192.168.1.50:8080"
```

### Building a Central Deduplicated Tags Dictionary (`Build-CentralTagsDictionary.ps1`)
Recursively scans all subdirectories in parallel, merges local `.smartmediasorter_tags.json` files and existing photo/XMP tags (via a multi-threaded persistent `exiftool -stay_open True -fast2` worker pool with live `Write-Progress`, `files/s`, `ETA`, and log heartbeats), deduplicates across case/whitespace/aliases/diacritics (preferring diacritic spelling), and skips binary RAWs when a companion `.xmp` sidecar exists (`-SkipRawWithSidecar`):
```powershell
# Dry run (-WhatIf) showing scanned folders, deduplicated tags, and progress
.\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -WhatIf

# Build central X:\Pictures\.smartmediasorter_tags.json and clean up merged sub-folder dictionaries
.\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -TagsDictionaryPath "X:\Pictures\.smartmediasorter_tags.json" -RemoveLocalDictionaries
```

### Setting Author & Copyright on RAW + Paired JPG Files (`Set-MediaAuthor.ps1`)
Scans for RAW files (`.cr2`, `.cr3`, `.nef`, `.arw`, `.orf`, `.rw2`, `.pef`, `.srw`, `.raf`, `.dng`) and writes Author (`EXIF:Artist`, `XMP-dc:Creator`, plus `IPTC:By-line` on JPG) and optional Copyright (auto-dated `© <Year> <Author>` from `DateTimeOriginal`) directly into RAW files, matching paired `.jpg`/`.jpeg` files, and any existing `.xmp` sidecars (without creating new sidecars). By default only fills empty fields; pass `-Force` to overwrite existing values.
```powershell
# Safe dry run (-WhatIf)
.\Set-MediaAuthor.ps1 -Path "X:\Pictures" -WhatIf

# Fill empty Author & auto-dated Copyright fields (parallel ExifTool workers + SHA-256 DB refresh)
.\Set-MediaAuthor.ps1 -Path "X:\Pictures"

# Overwrite existing author/copyright values
.\Set-MediaAuthor.ps1 -Path "X:\Pictures" -Author "Łukasz Ciepliński" -Force
```

### Cloud Batch Photo Tagging (`Tag-MediaPhotosBatch.ps1`)
Alternative to local/hybrid `Tag-MediaPhotos.ps1` that uses cloud **Batch APIs (50% off)** or paced free-tier queues with checkpoints, while preserving `JPG + RAW` pairing, `.smartmediasorter_tags.json` vocabulary reuse, immutable `People|...` tag protection, and `.env` API key loading.

Copy `.env.example` to `.env` and fill in only the keys you need (`GEMINI_FREE_API_KEY`, `GEMINI_PAID_API_KEY` or shared `GEMINI_API_KEY`, and `OPENCODE_API_KEY`). You can also set the default photo root (`SMARTMEDIA_DEFAULT_PATH`), database path (`SMARTMEDIA_DATABASE_PATH` — `.json` file or directory), and tags dictionary (`SMARTMEDIA_TAGS_DICTIONARY_PATH`) in `.env`. Both `.env` and `.smartmediasorter_batch_jobs.json` are gitignored.

`.smartmediasorter_db.json` stores `TaggedAtUtc` and `TagProviderModel` (e.g. `GeminiBatch:gemini-3.5-flash-lite`) per tagged file, so switching models or providers automatically skips already-tagged unchanged photos unless `-ForceRetag` is passed.

| Mode (`-ProviderMode`) | Mechanism | Default Model (`-Model`) | `.env` Key | Notes |
| :--- | :--- | :--- | :--- | :--- |
| `GooglePaidBatch` | Gemini Batch API (`:batchGenerateContent` + JSONL File API, **50% off**) | `gemini-3.5-flash-lite` | `GEMINI_PAID_API_KEY` (fallback `GEMINI_API_KEY`) | Cheapest billed Google batch mode (`SubmitOnly` / `Collect`) |
| `GoogleFree` | Paced RPM queue on `:generateContent` with `429 Retry-After` & checkpoints | `gemini-3.5-flash-lite` | `GEMINI_FREE_API_KEY` (fallback `GEMINI_API_KEY`) | Google does not expose Batch API on Free Tier (`403`) |
| `OpenCodePaidBatch` | OpenCode Console Batch API (`POST /inference/v1/batches`, **50% off**) | `claude-haiku-5-5` | `OPENCODE_API_KEY` | Cheapest paid OpenCode vision batch (`SubmitOnly` / `Collect`) |
| `OpenCodeFree` | Local queue calling the official `opencode run` CLI | `opencode/nemotron-3.5-super-vl-free` | none | OpenCode free-tier models require the official CLI (direct HTTP returns `403`) |

> **Privacy note:** Free tiers (`GoogleFree`, some `OpenCodeFree` models) may retain or use submitted photos to improve provider models. Use `GooglePaidBatch` or `OpenCodePaidBatch` for sensitive libraries.

```powershell
# Dry run with cost estimate (zero HTTP/CLI calls):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -WhatIf

# Two-phase workflow for large libraries:
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -Action SubmitOnly
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -Action Status
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -Action Collect

# OpenCode paid Batch API:
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode OpenCodePaidBatch -EnvFile ".\.env"

# Google Free Tier (RPM-paced queue with resume):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GoogleFree -RequestsPerMinute 6

# OpenCode Free (via local `opencode` CLI):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode OpenCodeFree

# Via Docker Compose:
PHOTOS_HOST_PATH=/volume1/Pictures docker compose -f docker/docker-compose.yml --profile batch run --rm batch-tagger -Path /photos -ProviderMode GooglePaidBatch -WhatIf
```

---

## Running Automated Tests

The integration test suites verify all tools (`SmartMediaSorter.ps1`, `Find-MediaDuplicates.ps1`, `Remove-DuplicateFolders.ps1`, `Tag-MediaPhotos.ps1`, `Tag-MediaPhotosBatch.ps1`, `Set-MediaAuthor.ps1`, `Start-SmartMediaUI.ps1`) alongside the shared module `SmartMediaCommon.ps1`:

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-SmartMediaSorter.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-TagMediaPhotos.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-TagMediaPhotosBatch.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-SetMediaAuthor.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-SmartMediaUI.ps1
```
