#Requires -Version 7.0
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Bilingual (Polish / English) translation dictionary and lookup helpers for Start-SmartMediaUI.ps1.
#>

$script:CurrentTuiLanguage = "pl"

$script:TuiTranslations = @{
    pl = @{
        AppTitle             = "SmartMediaSorter — Interaktywny Panel Narzędzi (TUI)"
        HeaderSource         = "Katalog startowy (Source)"
        HeaderDest           = "Katalog docelowy (Target)"
        HeaderMode           = "Tryb wykonania (-WhatIf)"
        HeaderLang           = "Język interfejsu [L]"
        LangName             = "Polski (PL)"
        StatusOk             = "OK"
        StatusMissing        = "BRAK"
        DbReady              = "Baza: OK"
        DbNew                = "Baza: nowa"
        WhatIfOn             = "WŁĄCZONY (Bezpieczna symulacja -WhatIf)"
        WhatIfLive           = "NA ŻYWO (Zapis zmian na dysku!)"
        ConfigFallbackNote   = "Tryb tylko do odczytu — ustawienia zapisano w: {0}"
        MainMenuHeader       = "Wybierz funkcję (Strzałki ↑/↓ + Enter lub klawisz skrótu):"
        Menu1Title           = "Sortowanie i zmiana nazw zdjęć EXIF (SmartMediaSorter.ps1)"
        Menu2Title           = "Wykrywanie i izolacja duplikatów (Find-MediaDuplicates.ps1)"
        Menu3Title           = "Usuwanie folderów _Duplicates (Remove-DuplicateFolders.ps1)"
        Menu4Title           = "Automatyczne tagowanie zdjęć AI (Tag-MediaPhotos.ps1)"
        Menu5Title           = "Synchronizacja sidecarów XMP / DNG (Sync-MediaXmpSidecars.ps1)"
        Menu6Title           = "Ustawienie autora i Copyright dla RAW + JPG (Set-MediaAuthor.ps1)"
        Menu7BatchTitle      = "Tagowanie chmurowe Batch API: Google / OpenCode (Tag-MediaPhotosBatch.ps1)"
        Menu8Title           = "Konfiguracja katalogu startowego i docelowego"
        MenuQuit             = "Zapisz ustawienia i zakończ"
        MainMenuFooter       = "[1-8] Wybór  [W] Przełącz -WhatIf  [L] PL/EN  [Q] Wyjście"
        PromptChoice         = "Twój wybór"
        DirScreenTitle       = "Konfiguracja katalogów głównych"
        DirEditSource        = "Wybierz katalog startowy (SourcePath)"
        DirEditDest          = "Wybierz katalog docelowy / bibliotekę (DestinationPath)"
        DirSwapPaths         = "Zamień miejscami katalog startowy i docelowy"
        DirResetDefaults     = "Przywróć domyślne ścieżki systemowe"
        DirScreenFooter      = "[1-4] Wybór  [W] -WhatIf  [L] PL/EN  [B/Esc] Powrót  [Q] Wyjście"
        DirPickerHeader      = "Nawigator katalogów: {0}"
        DirCurrent           = "Bieżący katalog"
        DirParent            = "[..] Katalog nadrzędny"
        DirNoSubfolders      = "(Brak podkatalogów roboczych)"
        DirPickerFooter      = "[↑/↓/Enter] Nawiguj  [S] Wybierz ten katalog  [D] Dysk/Root  [E] Wpisz ścieżkę  [B/Esc] Anuluj"
        DirDrivePrompt       = "Wybierz dysk lub punkt montowania (1-{0}, Enter = anuluj)"
        DirManualPrompt      = "Podaj pełną ścieżkę katalogu (Enter = anuluj)"
        DirTrashBlocked      = "Odmowa: ścieżka wskazuje na Kosz lub folder usuniętych plików!"
        DirCreatePrompt      = "Katalog '{0}' nie istnieje. [Y] Utwórz teraz, [U] Użyj bez tworzenia, [N] Anuluj"
        DirCreatedOk         = "Utworzono katalog: {0}"
        ToolOptionsHeader    = "Opcje narzędzia (↑/↓ + Enter/Spacja lub numer pozycji, aby zmienić):"
        ToolPreviewHeader    = "Podgląd komendy PowerShell CLI:"
        ToolFooter           = "[R] Uruchom  [W] -WhatIf  [L] PL/EN  [B/Esc] Powrót  [Q] Wyjście"
        BoolYes              = "TAK"
        BoolNo               = "NIE"
        UnsetValue           = "(brak)"
        TargetDestLabel      = "Katalog docelowy (Target)"
        TargetSourceLabel    = "Katalog startowy (Source)"
        TargetCustomLabel    = "Własny katalog"
        PromptIntRange       = "Podaj liczbę całkowitą ({0}..{1}) [obecnie: {2}]"
        PromptString         = "Podaj wartość dla '{0}' (Enter = zachowaj '{1}'{2})"
        PromptClearHint      = ", '-' = wyczyść"
        InvalidNumber        = "Nieprawidłowa wartość! Wymagana liczba z zakresu {0}..{1}."
        RunStarting          = "Uruchamianie: {0}"
        RunFinishedOk        = "Wykonanie zakończone pomyślnie."
        RunFailed            = "Błąd podczas wykonywania: {0}"
        PressEnterContinue   = "Naciśnij Enter, aby wrócić do ekranu narzędzia..."
        Goodbye              = "Zapisano konfigurację TUI. Do zobaczenia!"
        FldSourcePath        = "Katalog startowy (-SourcePath)"
        FldDestPath          = "Katalog docelowy (-DestinationPath)"
        FldCopyOnly          = "Tylko kopiuj pliki (-CopyOnly, NIE = przenoś)"
        FldRecurse           = "Skanuj podkatalogi (-Recurse)"
        FldDatabaseMode      = "Tryb bazy hashy (.smartmediasorter_db.json)"
        FldTargetScope       = "Źródło ścieżki roboczej (Docelowy / Startowy / Własny)"
        FldBrowseTarget      = "Ścieżka skanowania (-Path) [Nawigator]"
        FldReferencePath     = "Biblioteka referencyjna (-ReferencePath)"
        FldNameMatchOnly     = "Tylko etap nazw plików (-NameMatchOnly)"
        FldMaxPerceptual     = "Maks. dystans percepcyjny dHash (-MaxPerceptualDistance 0..16)"
        FldThrottleLimit     = "Wątki równoległe (-ThrottleLimit 1..64)"
        FldDupFolderName     = "Nazwa podfolderu duplikatów (-DuplicateFolderName)"
        FldRemoveMode        = "Tryb usuwania (-Mode: Auto / RecycleBin / TrashFolder)"
        FldForce             = "Pomiń pytania o potwierdzenie (-Force)"
        FldRoutingMode       = "Tryb routingu AI (-RoutingMode)"
        FldCloudModel        = "Model chmurowy Gemini (-CloudModel)"
        FldLocalProvider     = "Lokalny serwer AI (-LocalProvider)"
        FldLocalGpuUrl       = "Adres GPU PC (-LocalGpuEndpoint)"
        FldNasUrl            = "Adres fallbacku NAS (-NasFallbackEndpoint)"
        FldTagLang           = "Język generowanych tagów (-Language: pl/en/de)"
        FldMaxTags           = "Maks. liczba tagów na zdjęcie (-MaxTags 1..20)"
        FldExistingTagMode   = "Obsługa istniejących tagów (-ExistingTagMode)"
        FldRawSidecarNaming  = "Nazewnictwo XMP dla RAW (-RawSidecarNaming)"
        FldFileTypeFilter    = "Filtr typów plików (-FileTypeFilter)"
        FldIncludeExts       = "Tylko rozszerzenia (-IncludeExtensions, np. .jpg,.png)"
        FldExcludeExts       = "Wyklucz rozszerzenia (-ExcludeExtensions, np. .heic,.webp)"
        FldTagsDictPath      = "Centralny słownik tagów (-TagsDictionaryPath)"
        FldForceRetag        = "Wymuś ponowne tagowanie (-ForceRetag)"
        FldSyncMode          = "Kierunek synchronizacji XMP (-Mode)"
        FldEmbedDng          = "Osadź tagi z XMP w plikach .dng (-EmbedDngFromSidecar)"
        FldRemoveSrcXmp      = "Usuń źródłowy XMP po konwersji (-RemoveSourceSidecar)"
        FldAuthorName        = "Autor zdjęć (-Author)"
        FldIncludeCopyright  = "Dopisuj pole Copyright (-IncludeCopyright)"
        FldCopyrightText     = "Własny Copyright (-Copyright, puste = © <rok> <Autor>)"
        FldForceAuthor       = "Nadpisuj istniejącego autora/Copyright (-Force)"
        FldUpdatePairedJpg   = "Aktualizuj powiązane pliki JPG (-UpdatePairedJpg)"
        FldUpdateExistingXmp = "Aktualizuj istniejące sidecary XMP (-UpdateExistingXmp)"
        FldBatchProviderMode = "Tryb chmurowy (-ProviderMode)"
        FldBatchAction       = "Akcja batch (-Action)"
        FldBatchModel        = "Model chmurowy (-Model, puste = najtańszy domyślny)"
        FldEnvFile           = "Ścieżka pliku z kluczami (.env, -EnvFile)"
        FldBatchChunkSize    = "Rozmiar paczki batch (-BatchChunkSize)"
        FldRequestsPerMinute = "Limit zapytań/min dla trybu Free (-RequestsPerMinute)"
        FldMaxRequestsPerRun = "Maks. zdjęć na uruchomienie (0 = bez limitu)"
    }
    en = @{
        AppTitle             = "SmartMediaSorter — Interactive Toolkit (TUI)"
        HeaderSource         = "Source Directory (Start)"
        HeaderDest           = "Target Directory (Library)"
        HeaderMode           = "Execution Mode (-WhatIf)"
        HeaderLang           = "UI Language [L]"
        LangName             = "English (EN)"
        StatusOk             = "OK"
        StatusMissing        = "MISSING"
        DbReady              = "DB: OK"
        DbNew                = "DB: new"
        WhatIfOn             = "ENABLED (Safe -WhatIf preview)"
        WhatIfLive           = "LIVE (Writes changes to disk!)"
        ConfigFallbackNote   = "Read-only filesystem — settings saved to: {0}"
        MainMenuHeader       = "Select an action (↑/↓ Arrows + Enter or hotkey):"
        Menu1Title           = "Sort & rename photos by EXIF date (SmartMediaSorter.ps1)"
        Menu2Title           = "Detect & isolate duplicate media (Find-MediaDuplicates.ps1)"
        Menu3Title           = "Remove _Duplicates folders (Remove-DuplicateFolders.ps1)"
        Menu4Title           = "AI photo auto-tagging (Tag-MediaPhotos.ps1)"
        Menu5Title           = "Synchronize XMP / DNG sidecars (Sync-MediaXmpSidecars.ps1)"
        Menu6Title           = "Set Author & Copyright for RAW + JPG (Set-MediaAuthor.ps1)"
        Menu7BatchTitle      = "Cloud Batch AI tagging: Google / OpenCode (Tag-MediaPhotosBatch.ps1)"
        Menu8Title           = "Configure Source & Target directories"
        MenuQuit             = "Save settings & exit"
        MainMenuFooter       = "[1-8] Select  [W] Toggle -WhatIf  [L] PL/EN  [Q] Quit"
        PromptChoice         = "Your choice"
        DirScreenTitle       = "Primary Directories Configuration"
        DirEditSource        = "Select Source directory (SourcePath)"
        DirEditDest          = "Select Target / Library directory (DestinationPath)"
        DirSwapPaths         = "Swap Source and Target directories"
        DirResetDefaults     = "Reset to platform default paths"
        DirScreenFooter      = "[1-4] Select  [W] -WhatIf  [L] PL/EN  [B/Esc] Back  [Q] Quit"
        DirPickerHeader      = "Directory Navigator: {0}"
        DirCurrent           = "Current folder"
        DirParent            = "[..] Parent directory"
        DirNoSubfolders      = "(No subdirectories found)"
        DirPickerFooter      = "[↑/↓/Enter] Navigate  [S] Select current folder  [D] Drive/Root  [E] Enter path  [B/Esc] Cancel"
        DirDrivePrompt       = "Select drive or mount root (1-{0}, Enter = cancel)"
        DirManualPrompt      = "Enter full directory path (Enter = cancel)"
        DirTrashBlocked      = "Blocked: path points to a Recycle Bin or trash folder!"
        DirCreatePrompt      = "Directory '{0}' does not exist. [Y] Create now, [U] Use without creating, [N] Cancel"
        DirCreatedOk         = "Created directory: {0}"
        ToolOptionsHeader    = "Tool options (↑/↓ + Enter/Space or item number to edit):"
        ToolPreviewHeader    = "PowerShell CLI Command Preview:"
        ToolFooter           = "[R] Run  [W] -WhatIf  [L] PL/EN  [B/Esc] Back  [Q] Quit"
        BoolYes              = "YES"
        BoolNo               = "NO"
        UnsetValue           = "(none)"
        TargetDestLabel      = "Target directory (Library)"
        TargetSourceLabel    = "Source directory (Start)"
        TargetCustomLabel    = "Custom directory"
        PromptIntRange       = "Enter an integer ({0}..{1}) [current: {2}]"
        PromptString         = "Enter value for '{0}' (Enter = keep '{1}'{2})"
        PromptClearHint      = ", '-' = clear"
        InvalidNumber        = "Invalid value! Expected an integer between {0}..{1}."
        RunStarting          = "Running: {0}"
        RunFinishedOk        = "Execution completed successfully."
        RunFailed            = "Execution error: {0}"
        PressEnterContinue   = "Press Enter to return to the tool screen..."
        Goodbye              = "TUI configuration saved. Goodbye!"
        FldSourcePath        = "Source directory (-SourcePath)"
        FldDestPath          = "Destination directory (-DestinationPath)"
        FldCopyOnly          = "Copy files only (-CopyOnly, NO = move)"
        FldRecurse           = "Scan subdirectories (-Recurse)"
        FldDatabaseMode      = "Hash database mode (.smartmediasorter_db.json)"
        FldTargetScope       = "Working path source (Target / Source / Custom)"
        FldBrowseTarget      = "Scan directory (-Path) [Navigator]"
        FldReferencePath     = "Reference library (-ReferencePath)"
        FldNameMatchOnly     = "Filename match stage only (-NameMatchOnly)"
        FldMaxPerceptual     = "Max perceptual dHash distance (-MaxPerceptualDistance 0..16)"
        FldThrottleLimit     = "Parallel threads (-ThrottleLimit 1..64)"
        FldDupFolderName     = "Duplicate subfolder name (-DuplicateFolderName)"
        FldRemoveMode        = "Removal mode (-Mode: Auto / RecycleBin / TrashFolder)"
        FldForce             = "Skip confirmation prompts (-Force)"
        FldRoutingMode       = "AI routing mode (-RoutingMode)"
        FldCloudModel        = "Gemini cloud model (-CloudModel)"
        FldLocalProvider     = "Local AI provider (-LocalProvider)"
        FldLocalGpuUrl       = "PC GPU endpoint (-LocalGpuEndpoint)"
        FldNasUrl            = "NAS fallback endpoint (-NasFallbackEndpoint)"
        FldTagLang           = "Photo tag language (-Language: pl/en/de)"
        FldMaxTags           = "Max tags per photo (-MaxTags 1..20)"
        FldExistingTagMode   = "Existing tag handling (-ExistingTagMode)"
        FldRawSidecarNaming  = "RAW XMP sidecar naming (-RawSidecarNaming)"
        FldFileTypeFilter    = "File type filter (-FileTypeFilter)"
        FldIncludeExts       = "Include extensions only (-IncludeExtensions, e.g. .jpg,.png)"
        FldExcludeExts       = "Exclude extensions (-ExcludeExtensions, e.g. .heic,.webp)"
        FldTagsDictPath      = "Central tags dictionary (-TagsDictionaryPath)"
        FldForceRetag        = "Force re-tagging (-ForceRetag)"
        FldSyncMode          = "XMP synchronization direction (-Mode)"
        FldEmbedDng          = "Embed XMP sidecar tags into .dng (-EmbedDngFromSidecar)"
        FldRemoveSrcXmp      = "Remove source XMP after conversion (-RemoveSourceSidecar)"
        FldAuthorName        = "Photo author (-Author)"
        FldIncludeCopyright  = "Write Copyright field (-IncludeCopyright)"
        FldCopyrightText     = "Custom Copyright (-Copyright, empty = © <year> <Author>)"
        FldForceAuthor       = "Overwrite existing Author/Copyright (-Force)"
        FldUpdatePairedJpg   = "Update paired JPG files (-UpdatePairedJpg)"
        FldUpdateExistingXmp = "Update existing XMP sidecars (-UpdateExistingXmp)"
        FldBatchProviderMode = "Cloud provider mode (-ProviderMode)"
        FldBatchAction       = "Batch action (-Action)"
        FldBatchModel        = "Cloud model (-Model, empty = cheapest default)"
        FldEnvFile           = "API keys .env file path (-EnvFile)"
        FldBatchChunkSize    = "Batch chunk size (-BatchChunkSize)"
        FldRequestsPerMinute = "Rate limit req/min for Free modes (-RequestsPerMinute)"
        FldMaxRequestsPerRun = "Max photos per run (0 = unlimited)"
    }
}

function Get-TuiTranslationTable {
    return $script:TuiTranslations
}

function Get-TuiLanguage {
    return $script:CurrentTuiLanguage
}

function Set-TuiLanguage {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet("pl", "en")]
        [string]$Lang
    )
    $script:CurrentTuiLanguage = $Lang.ToLowerInvariant()
    return $script:CurrentTuiLanguage
}

function Switch-TuiLanguage {
    $next = if ($script:CurrentTuiLanguage -eq "pl") { "en" } else { "pl" }
    return (Set-TuiLanguage -Lang $next)
}

function Get-TuiText {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$Key,

        [Parameter()]
        [string]$Lang = "",

        [Parameter()]
        [object[]]$FormatArgs = @()
    )

    $effectiveLang = if ([string]::IsNullOrWhiteSpace($Lang)) {
        $script:CurrentTuiLanguage
    }
    else {
        $Lang.ToLowerInvariant()
    }

    if (-not $script:TuiTranslations.ContainsKey($effectiveLang)) {
        $effectiveLang = "pl"
    }

    $table = $script:TuiTranslations[$effectiveLang]
    $template = if ($table.ContainsKey($Key)) {
        [string]$table[$Key]
    }
    elseif ($script:TuiTranslations["en"].ContainsKey($Key)) {
        [string]$script:TuiTranslations["en"][$Key]
    }
    else {
        "[$Key]"
    }

    if ($null -ne $FormatArgs -and $FormatArgs.Count -gt 0) {
        return [string]::Format([System.Globalization.CultureInfo]::InvariantCulture, $template, $FormatArgs)
    }

    return $template
}
