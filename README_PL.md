# SmartMediaSorter & Find-MediaDuplicates

Zestaw narzędzi w PowerShellu do automatycznego sortowania, zmiany nazw zdjęć na podstawie daty wykonania z metadanych **EXIF** (`SmartMediaSorter.ps1`) oraz wykrywania i izolowania duplikatów plików (`Find-MediaDuplicates.ps1`), współdzielących wspólny moduł hashowania i bazę danych (`SmartMediaCommon.ps1` / `.smartmediasorter_db.json`).

---

## Wymagania

- **PowerShell 7+** (`pwsh`). Windows PowerShell 5.1 (`powershell.exe`) **nie jest obsługiwany**, a skrypty uruchomione w nim kończą się błędem parsowania.
- Opcjonalnie `ExifTool` w `PATH`, potrzebny tylko `SmartMediaSorter.ps1`. Bez niego skrypt używa wbudowanego czytnika EXIF.

Skrypty uruchamiaj w `pwsh`, np. `pwsh -File .\Remove-DuplicateFolders.ps1 -WhatIf`.

---

## Architektura projektu

- **`Start-SmartMediaUI.ps1`** – interaktywny, dwujęzyczny (**PL / EN**) tekstowy interfejs użytkownika (**TUI**) w czystym PowerShellu 7 (zero zewnętrznych zależności z PSGallery), łączący wszystkie 5 narzędzi w jednym menu z nawigatorem katalogów, podglądem komendy CLI i bezpiecznym przełącznikiem `-WhatIf`.
- **`SmartMediaCommon.ps1` + moduły `lib/*.ps1`** – lekka fasada wstecznie kompatybilna ładująca wyspecjalizowane moduły z katalogu `lib/`:
  - `lib/MediaCore.ps1` (walidacja ścieżek, ochrona Kosza, bezpieczny skaner drzewa katalogów, logowanie),
  - `lib/MediaDatabase.ps1` (baza `.smartmediasorter_db.json`, cache hashy plików i katalogów),
  - `lib/MediaImaging.ps1` (parsowanie TIFF/JPEG, `PayloadSha256`, percepcyjny `dHash` 64-bit, ekstrakcja podglądów RAW),
  - `lib/MediaExif.ps1` (odczyt dat EXIF, trwałe sesje `ExifTool -stay_open True`, odczyt/zapis tagów XMP/IPTC/DNG),
  - `lib/DuplicateEngine.ps1` (wspólny silnik wykrywania duplikatów i zliczania folderów `_Duplicates`),
  - `lib/TagVocabulary.ps1` i `lib/AiVisionAndBilling.ps1` (słownik `.smartmediasorter_tags.json`, ochrona tagów osób `People|...`, biling GCP Pub/Sub + BigQuery z limitem 65% oraz routing Gemini -> GPU -> NAS),
  - `lib/TuiTranslations.ps1` i `lib/TuiEngine.ps1` (słownik PL/EN, silnik nawigacji, podgląd CLI i zapis `.smartmediasorter_ui.json`).
- **`SmartMediaSorter.ps1`** – główny skrypt sortujący i przenoszący (lub kopiujący) zdjęcia z katalogu źródłowego (`X:\Photos`) do struktury docelowej (`X:\Pictures\YYYY\YYYY-MM\YYYY-MM-DD_HHMMSS_XXX.<ext>`).
- **`Find-MediaDuplicates.ps1`** – skrypt do wieloetapowego wykrywania duplikatów (znormalizowana nazwa, `PayloadSha256`, `PerceptualHash`, rozmiar + `SHA-256` oraz baza referencyjna) i przenoszenia ich do lokalnego podfolderu `_Duplicates`.
- **`Remove-DuplicateFolders.ps1`** – skrypt rekurencyjnie usuwający foldery `_Duplicates` do Kosza Windows (dyski lokalne) lub do datowanego katalogu `_DuplicatesTrash` (dyski sieciowe/wymienne).
- **`Tag-MediaPhotos.ps1`** – automatyczne tagowanie zdjęć AI (pary `JPG + RAW`, centralny słownik tagów, filtrowanie typów plików, hybrydowy routing Chmura -> PC GPU -> NAS).
- **`Build-CentralTagsDictionary.ps1`** – wielowątkowy skaner i deduplikator budujący centralny słownik `.smartmediasorter_tags.json` ze wszystkich podkatalogów i metadanych zdjęć/XMP.
- **`Sync-MediaXmpSidecars.ps1`** – dwukierunkowa synchronizacja sidecarów `<BaseName>.xmp` <-> `<FullName>.xmp` oraz osadzanie tagów w `.dng`.

### Interaktywny interfejs tekstowy (`Start-SmartMediaUI.ps1`)
```powershell
# Uruchomienie interaktywnego panelu TUI (domyślnie po polsku i z włączonym bezpiecznym trybem -WhatIf)
pwsh -File .\Start-SmartMediaUI.ps1

# Uruchomienie od razu w języku angielskim z podanymi katalogami
pwsh -File .\Start-SmartMediaUI.ps1 -Language en -SourcePath "X:\Photos" -DestinationPath "X:\Pictures"
```
Najważniejsze funkcje TUI:
- **Natychmiastowe przełączanie języka `[L]` (`PL` <-> `EN`)** na każdym ekranie bez restartu skryptu.
- **Globalny bezpiecznik `-WhatIf` `[W]`** (domyślnie **WŁĄCZONY** przy pierwszym uruchomieniu) — pozwala najpierw obejrzeć symulację `[R]`, a następnie jednym klawiszem `[W]` przełączyć na tryb `NA ŻYWO` i powtórzyć wykonanie `[R]`.
- **Nawigator dysków i katalogów** (`↑`/`↓`, `Enter`, `[S]` wybór bieżącego folderu, `[D]` zmiana dysku/woluminu, `[E]` ręczne wpisanie ścieżki z opcją utworzenia katalogu), automatycznie ukrywający Kosz, `#recycle`, `_DuplicatesTrash` i foldery `.ukryte`.
- **Podgląd komendy PowerShell CLI** na dole każdego ekranu narzędzia oraz trwały zapis ostatnich ustawień w `.smartmediasorter_ui.json` (z automatycznym fallbackiem do `/tmp` w kontenerach Docker `read_only: true` na NAS Ugreen DXP 4800 Plus).

### Automatyczne ignorowanie Kosza, folderów systemowych i katalogów zaczynających się od kropki
Wszystkie skrypty (`SmartMediaSorter.ps1`, `Find-MediaDuplicates.ps1`, `Remove-DuplicateFolders.ps1`) w oparciu o wspólny moduł `SmartMediaCommon.ps1` automatycznie ignorują:
- **Katalogi ukryte/konfiguracyjne (zaczynające się od `.`):** `.git`, `.thumbnails`, `.cache`, `.sync`, `.idea`, `.vscode` itp.
- **Kosz Windows:** `$RECYCLE.BIN`, `RECYCLER`, `RECYCLED`
- **Kosz sieciowy / NAS:** `#recycle` (Synology DSM), `@Recycle` (QNAP QTS)
- **Kosz uniksowy / macOS:** `.Trash`, `.Trash-*`, `.Trashes`
- **Folder kosza projektu:** `_DuplicatesTrash`
- **Foldery systemowe:** `System Volume Information`

Foldery te są pomijane na poziomie drzewa katalogów (skrypty nie wchodzą do nich, co zapobiega sortowaniu plików usuniętych i błędom uprawnień). Próba podania takiego katalogu bezpośrednio jako parametru wejściowego (`-Path`, `-SourcePath`, `-DestinationPath`) kończy się kontrolowaną odmową uruchomienia.

---

## 1. Skrypt sortujący zdjęcia (`SmartMediaSorter.ps1`)

### Główne funkcje
1. **Struktura docelowa i nazewnictwo:**
   - Katalog źródłowy (domyślnie): `X:\Photos`
   - Katalog docelowy (domyślnie): `X:\Pictures`
   - Struktura podkatalogów: `\YYYY\YYYY-MM\`
   - Format nazwy pliku: `YYYY-MM-DD_HHMMSS_XXX.<oryginalne_rozszerzenie>` (małymi literami)
   - Przykład: `X:\Pictures\2015\2015-08\2015-08-30_114023_000.jpg`
2. **Odczyt daty wykonania (3-stopniowy mechanizm):**
   - **Krok 1 (ExifTool):** Wsadowy odczyt tagów `DateTimeOriginal`, `CreateDate`, `MediaCreateDate`, `TrackCreateDate` przez `ExifTool` (obsługa formatów JPEG, HEIC, RAW, TIFF, PNG itd.).
   - **Krok 2 (Natywny czytnik EXIF .NET):** Jeśli `ExifTool` nie jest dostępny w systemie, skrypt automatycznie odczytuje binarne nagłówki EXIF (`APP1` / `TIFF`: `DateTimeOriginal 0x9003`, `CreateDate 0x9004`, `ModifyDate 0x0132`).
   - **Krok 3 (Fallback):** Jeśli plik nie posiada metadanych EXIF, skrypt używa daty modyfikacji pliku (`LastWriteTime`) i odnotowuje ten fakt w logu.
3. **Wykrywanie duplikatów i obsługa zdjęć seryjnych (`_XXX`):**
   - Jeśli w docelowym katalogu istnieje już plik z tej samej sekundy (`YYYY-MM-DD_HHMMSS_*.ext`), skrypt porównuje rozmiar pliku oraz sumę kontrolną **SHA-256**:
     - **Identyczna suma SHA-256 (Duplikat):** Plik jest pomijany (pozostaje w katalogu źródłowym `X:\Photos`), a zdarzenie jest zapisywane w logu jako `DUPLICATE`.
     - **Różna suma SHA-256 (np. seria zdjęć w tej samej sekundzie):** Plik otrzymuje kolejny wolny trzycyfrowy numer sekwencyjny (`_001`, `_002`, itd.).
4. **Baza danych hashy katalogów źródłowych i docelowych (`.smartmediasorter_db.json`):**
   - Skrypt domyślnie tworzy i aktualizuje plik bazy danych w katalogu docelowym (`<DestinationPath>\.smartmediasorter_db.json`).
   - Przy ponownym uruchomieniu niezmienione pliki i podkatalogi korzystają z zapisanych w bazie danych informacji (pomijając ponowne wywołanie `ExifTool` oraz ponowne obliczanie `SHA-256` z dysku).

### Przykłady użycia (`SmartMediaSorter.ps1`)
```powershell
# Symulacja działania (-WhatIf)
.\SmartMediaSorter.ps1 -WhatIf

# Domyślne przenoszenie z X:\Photos do X:\Pictures
.\SmartMediaSorter.ps1

# Kopiowanie zamiast przenoszenia
.\SmartMediaSorter.ps1 -CopyOnly

# Wymuszenie pełnej przebudowy bazy danych hashy
.\SmartMediaSorter.ps1 -RebuildDatabase
```

---

## 2. Skrypt wykrywania duplikatów (`Find-MediaDuplicates.ps1`)

### Zasada działania
1. **Różne rozszerzenia = różne pliki:** Pliki o różnych rozszerzeniach (np. `.jpg` vs `.png` lub `.cr2` vs `.jpg`) nigdy nie są uznawane za duplikaty.
2. **Krok 1 – Podpowiedź z nazwy pliku:** Pliki o tym samym rozszerzeniu są grupowane według znormalizowanej nazwy bazowej (`Get-NormalizedBaseName`), która łączy oryginał z typowymi przyrostkami kopii i serii (np. `DSC_5000.jpg`, `DSC_5000 (1).jpg`, `DSC_5000 - kopia.jpg`, `DSC_5000_copy.jpg`, a także `2015-08-30_114023_000.jpg` i `2015-08-30_114023_001.jpg`).
3. **Krok 2 – Weryfikacja zawartości (Rozmiar + SHA-256):** Wewnątrz grupy o pasującej nazwie porównywany jest rozmiar w bajtach (`Length`), a następnie obliczana lub pobierana z bazy danych `.smartmediasorter_db.json` suma kontrolna `SHA-256`.
4. **Krok 3 – Przeniesienie do folderu `_Duplicates` w tym samym katalogu:** Plik o najczystszej/najkrótszej nazwie (np. `DSC_5000.jpg`) zostaje zachowany na swoim miejscu jako oryginał, natomiast wszystkie potwierdzone duplikaty są przenoszone do podfolderu `_Duplicates` utworzonego bezpośrednio w katalogu, w którym znajdował się dany duplikat (np. `X:\Photos\AlbumA\_Duplicates\`).

### Przykłady użycia (`Find-MediaDuplicates.ps1`)
```powershell
# Symulacja wykrywania duplikatów (-WhatIf) w domyślnym katalogu X:\Photos
.\Find-MediaDuplicates.ps1 -WhatIf

# Wykrycie i przeniesienie duplikatów w X:\Photos do lokalnych podfolderów _Duplicates
.\Find-MediaDuplicates.ps1 -Path "X:\Photos"

# Skanowanie katalogu X:\Pictures z własną nazwą podfolderu na duplikaty
.\Find-MediaDuplicates.ps1 -Path "X:\Pictures" -DuplicateFolderName "_Duplikaty"
```

### Parametry `Find-MediaDuplicates.ps1`

| Parametr | Typ | Wartość domyślna | Opis |
| :--- | :--- | :--- | :--- |
| `-Path` | `string` | `"X:\Photos"` | Katalog do przeskanowania pod kątem duplikatów. |
| `-DuplicateFolderName` | `string` | `"_Duplicates"` | Nazwa podfolderu tworzonego w katalogu duplikatu, do którego przenoszone są duplikaty. |
| `-Recurse` | `bool` | `$true` | Przeszukuje również podkatalogi (z automatycznym pominięciem folderów `_Duplicates`). |
| `-DatabasePath` | `string` | `<Path>\.smartmediasorter_db.json` | Ścieżka do współdzielonej bazy danych hashy JSON. |
| `-NoDatabase` | `switch` | `$false` | Wyłącza odczyt i zapis bazy danych hashy. |
| `-RebuildDatabase` | `switch` | `$false` | Ignoruje zapisane w bazie hashe i przelicza je na nowo. |
| `-IncludeExtensions` | `string[]` | `@()` (wszystkie pliki) | Opcjonalna lista rozszerzeń plików do filtrowania. |
| `-ThrottleLimit` | `int` | `8` | Maksymalna liczba równoległych wątków (`RunspacePool`) skanujących i wyliczających hashe dla poszczególnych podkatalogów (`1` = tryb jednowątkowy). |
| `-DirectoryTimeoutSeconds` | `int` | `300` | Maksymalny czas przetwarzania pojedynczego podkatalogu (w sekundach), po którym zawieszony wątek jest przerywany i logowany z nazwą pliku (`0` = brak limitu). |
| `-LogPath` | `string` | `FindMediaDuplicates_<timestamp>.log` | Ścieżka do pliku logu. |
| `-WhatIf` | `switch` | `$false` | Tryb symulacji – pokazuje wykryte duplikaty bez przenoszenia plików. |

---

## 3. Skrypt usuwania folderów duplikatów (`Remove-DuplicateFolders.ps1`)

Rekurencyjnie wyszukuje w podanym katalogu wszystkie foldery `_Duplicates` (utworzone przez `Find-MediaDuplicates.ps1`) i usuwa je razem z zawartością **w sposób umożliwiający odzyskanie**.

### Zasada działania
1. **Wyszukiwanie:** przejście drzewa katalogów bez wchodzenia w dowiązania (junction/symlink). Nazwa folderu porównywana jest bez rozróżniania wielkości liter, a skrypt nie wchodzi do wnętrza znalezionych folderów `_Duplicates`.
2. **Sposób usuwania (`-Mode Auto`, domyślnie):**
   - **Dysk lokalny (`Fixed`)** – foldery trafiają do **Kosza Windows**.
   - **Dysk sieciowy (np. `X:`), wymienny lub ścieżka UNC** – Windows nie ma na nich Kosza (pliki zostałyby usunięte trwale), więc foldery są **przenoszone** (szybka zmiana nazwy w obrębie woluminu) do:
     `<root>\_DuplicatesTrash\<yyyyMMdd_HHmmss>\<ścieżka względem roota>`, np. `X:\_DuplicatesTrash\20261108_142152\Photos\2020\Album\_Duplicates`.
     Po sprawdzeniu zawartości folder `X:\_DuplicatesTrash` usuwa się ręcznie.
3. **Bezpieczeństwo:**
   - Przed każdym folderem skrypt pyta o potwierdzenie (`ConfirmImpact = High`; odpowiedź `A` oznacza „Tak dla wszystkich”). Przełącznik `-Force` pomija pytania.
   - `-WhatIf` wyświetla listę folderów z liczbą plików i rozmiarem, niczego nie usuwając.
   - Folder kosza jest pomijany przy skanowaniu, a foldery `_Duplicates` będące dowiązaniami są pomijane z ostrzeżeniem.
   - Skrypt odmawia działania, jeśli sam `-Path` jest folderem `_Duplicates`.
   - Usunięcie tych folderów nie wymaga zmian w bazie `.smartmediasorter_db.json`, bo `Find-MediaDuplicates.ps1` usuwa rekordy plików już w chwili przenoszenia ich do `_Duplicates`.

### Przykłady użycia (`Remove-DuplicateFolders.ps1`)
```powershell
# Podgląd folderów do usunięcia w X:\Photos (domyślnie)
.\Remove-DuplicateFolders.ps1 -WhatIf

# Usunięcie z potwierdzeniem dla każdego folderu
.\Remove-DuplicateFolders.ps1

# Usunięcie bez pytań w innym katalogu
.\Remove-DuplicateFolders.ps1 -Path "X:\Pictures" -Force
```

### Parametry `Remove-DuplicateFolders.ps1`

| Parametr | Typ | Wartość domyślna | Opis |
| :--- | :--- | :--- | :--- |
| `-Path` | `string` | `"X:\Photos"` | Katalog przeszukiwany rekurencyjnie. |
| `-DuplicateFolderName` | `string` | `"_Duplicates"` | Nazwa folderów do usunięcia. |
| `-Mode` | `Auto` / `RecycleBin` / `TrashFolder` | `Auto` | Sposób usuwania (`RecycleBin` jest dozwolony tylko na dyskach lokalnych). |
| `-TrashPath` | `string` | `<root>\_DuplicatesTrash` | Katalog kosza dla trybu `TrashFolder` (musi leżeć na tym samym woluminie). |
| `-Force` | `switch` | `$false` | Pomija pytania o potwierdzenie. |
| `-ThrottleLimit` | `int` | `8` | Maksymalna liczba równoległych wątków skanujących podkatalogi pierwszego poziomu i zliczających rozmiar folderów `_Duplicates`. |
| `-LogPath` | `string` | `RemoveDuplicateFolders_<timestamp>.log` | Ścieżka do pliku logu. |
| `-PassThru` | `switch` | `$false` | Zwraca obiekt ze statystykami. |
| `-WhatIf` | `switch` | `$false` | Tryb symulacji. |

---

## 4. Skrypt automatycznego tagowania zdjęć AI (`Tag-MediaPhotos.ps1`)

Automatycznie rozpoznaje zawartość zdjęć i nadaje im **do 8 spójnych tagów** z priorytetem ponownego użycia już istniejących tagów ze słownika biblioteki (`.smartmediasorter_tags.json`), pełną spójnością dla par **JPG + RAW** oraz hybrydowym routingiem **Chmura Google (`gemini-4-hydrogen`) -> lokalne GPU (RX 9070 XT) -> NAS CPU (`llama`)**.

### Zasada działania
1. **Parowanie JPG + RAW:** Pliki z tym samym rdzeniem nazwy w katalogu (np. `DSC_0001.JPG` + `DSC_0001.ARW` lub `2026-12-01_100000_000.jpg` + `.arw`, z fallbackiem przez `PerceptualHash`) są łączone w jedną jednostkę. Model AI analizuje tylko 1 zmniejszony w pamięci podgląd JPG (≤ 1024 px), a identyczny zestaw ≤ 8 tagów trafia do obu plików:
   - **JPG / PNG / WebP / TIFF / HEIC:** zapis bezpośrednio w metadanych pliku (`XMP-dc:Subject`, `IPTC:Keywords` UTF-8, `EXIF:XPKeywords`) + odświeżenie `Sha256` i `DirectoryHash` w `.smartmediasorter_db.json`.
   - **RAW (`.arw`, `.cr2`, `.cr3`, `.nef`, `.dng`, `.orf`, `.rw2`, `.pef`, `.srw`, `.raf`):** bezpieczny, niedestrukcyjny zapis do sidecara `<nazwa>.xmp` / `<nazwa>.<ext>.xmp` (zachowuje obróbkę z ON1 / Lightrooma i nie zmienia sumy `Sha256` pliku RAW).
2. **Centralny słownik tagów i ponowne użycie (`.smartmediasorter_tags.json`):**
   - Domyślnie używa wspólnego centralnego słownika `X:\Pictures\.smartmediasorter_tags.json` (Windows) lub `/photos/.smartmediasorter_tags.json` (Linux/Docker), z automatycznym fallbackiem do `<Path>\.smartmediasorter_tags.json`, gdy katalog centralny nie jest dostępny.
   - Ścieżkę można nadpisać parametrem `-TagsDictionaryPath` (w CLI lub TUI) albo zmienną środowiskową `SMARTMEDIA_TAGS_DICTIONARY_PATH` (akceptuje plik lub katalog).
   - Wstrzykuje najpopularniejsze tagi do promptu AI, a zwrócone propozycje ujednolica (polskie znaki diakrytyczne, odmiana/liczba mnoga, własne aliasy w sekcji `Aliases`). Domyślny tryb `-ExistingTagMode Complete` zachowuje ręczne tagi i dopełnia brakujące do limitu 8.
3. **Filtrowanie typów plików i ochrona przed uszkodzonymi plikami / wideo:**
   - Parametry `-FileTypeFilter` (`AllPhotos`, `LocalLlmSafe`, `RasterOnly`, `RawOnly`), `-IncludeExtensions` oraz `-ExcludeExtensions` (dostępne również w TUI) pozwalają ograniczyć skanowane formaty — np. `LocalLlmSafe` wysyła do lokalnej Ollamy/llama.cpp wyłącznie bezpieczne JPG/PNG oraz podglądy z RAW.
   - `Get-ImageBytesFormat` i `Test-JpegHasEoiMarker` sprawdzają magic-bytes oraz znacznik końca `FF D9` przed GDI+ i wywołaniami LLM — blokują pliki wideo, pliki niebędące obrazami, ucięte pliki JPEG oraz formaty nieobsługiwane przez `Ollama`/`llama.cpp` (`HEIC`, `WebP`, `TIFF`), logując `[WARN]` z dokładną ścieżką pominiętego pliku (`SkippedUnsupportedFormat`).
4. **4-etapowy postęp na żywo i wielowątkowy odczyt ExifTool:**
   - Na starcie wypisuje podsumowanie konfiguracji, komunikaty etapów `[1/4]..[4/4]`, paski `Write-Progress` oraz okresowe raporty `files/s` i `ETA` podczas odczytu metadanych.
5. **Kaskadowy routing AI i automatyczny bezpiecznik 65% budżetu (\$6,50 z \$10):**
   - **Chmura (`gemini-4-hydrogen`, `thinkingLevel=low`):** Koszt ok. \$0,003/zdjęcie (~2 100 zdjęć w progu \$6,50).
   - **Automatyczne śledzenie wydatków ze wszystkich projektów:** Jeśli podasz klucz tylko-do-odczytu konta serwisowego Google Cloud (`-GcpServiceAccountKeyPath`) oraz subskrypcję Pub/Sub budżetu (`-GcpBudgetPubSubSubscription`) lub tabelę BigQuery (`-GcpBigQueryBillingTable`), skrypt natywnie w `.NET` (bez `gcloud`) pobiera łączne miesięczne zużycie ze wszystkich Twoich projektów i dolicza bieżące tokeny z `usageMetadata`. Po osiągnięciu **65% (\$6,50)** automatycznie przełącza się na lokalne GPU, zostawiając pozostałe **35% (\$3,50)** dla innych Twoich projektów.
   - **Lokalne GPU / NAS (`LlamaCpp` / `Ollama`):** Domyślny fallback na lokalny serwer `llama-server` na PC (np. **Radeon RX 9070 XT 16 GB** z Vulkan/ROCm) oraz opcjonalny fallback drugiego poziomu na kontener `llama` na **NAS UGREEN DXP4800 Plus**.

### Przykłady użycia (`Tag-MediaPhotos.ps1`)
```powershell
# 1. Symulacja działania (-WhatIf) bez zapisu do plików
.\Tag-MediaPhotos.ps1 -Path "X:\Pictures\2026\2026-12" -WhatIf -Verbose

# 2. Tagowanie 100% lokalnie na Ollama — tylko formaty bezpieczne dla lokalnych dekoderów (JPG, PNG + RAW)
.\Tag-MediaPhotos.ps1 -Path "X:\Pictures" -RoutingMode LocalFirst -LocalProvider Ollama -LocalGpuEndpoint "http://localhost:11434" -FileTypeFilter LocalLlmSafe

# 3. Bieżące serie zdjęć — Chmura Gemini 4 Hydrogen do 65% ($6.50) z automatyczną synchronizacją salda + fallback na GPU i NAS
$env:GEMINI_API_KEY = "twój_klucz_ai_studio"
$env:GOOGLE_APPLICATION_CREDENTIALS = "C:\Keys\gcp-billing-reader.json"
$env:SMARTMEDIA_BUDGET_SUBSCRIPTION = "projects/moj-projekt/subscriptions/billing-spend-sub"

.\Tag-MediaPhotos.ps1 -Path "X:\Pictures\2026\2026-12" `
  -RoutingMode CloudWithLocalFallback `
  -CloudModel "gemini-4-hydrogen" `
  -LocalGpuEndpoint "http://localhost:8080" `
  -NasFallbackEndpoint "http://192.168.1.50:8080"
```

### Budowanie centralnego, zdeduplikowanego słownika tagów (`Build-CentralTagsDictionary.ps1`)
Rekurencyjnie i wielowątkowo skanuje wszystkie podkatalogi, scala lokalne pliki `.smartmediasorter_tags.json` oraz tagi z metadanych zdjęć/XMP (przez równoległą pulę trwałych procesów `exiftool -stay_open True -fast2` z paskiem `Write-Progress`, `files/s`, `ETA` i heartbeatem w `.log`), deduplikuje wielkość liter, białe znaki, aliasy i polskie znaki (preferując wersję z diakrytykami) oraz pomija ciężkie binarne pliki RAW posiadające sidecar `.xmp` (`-SkipRawWithSidecar`):
```powershell
# Symulacja (-WhatIf) z podglądem liczby przeskanowanych katalogów, zdjęć i scalonych duplikatów
.\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -WhatIf

# Zbudowanie centralnego X:\Pictures\.smartmediasorter_tags.json i usunięcie starych słowników z podfolderów
.\Build-CentralTagsDictionary.ps1 -Path "X:\Pictures" -TagsDictionaryPath "X:\Pictures\.smartmediasorter_tags.json" -RemoveLocalDictionaries
```

### Jak w 3 minuty skonfigurować automatyczne pobieranie salda ze wszystkich projektów (Google Cloud Pub/Sub)
1. W **Google Cloud Console -> Pub/Sub -> Topics** utwórz temat np. `billing-spend`, a w nim domyślną subskrypcję Pull: `billing-spend-sub` (w całości mieści się w darmowym Free Tier).
2. W **Google Cloud Console -> Billing -> Budgets & alerts** utwórz budżet na **Wszystkie projekty**, kwota `10 USD` (miesięcznie), w filtrze kredytów wybierz **Exclude discounts & promotions** (aby raportować koszt brutto schodzący z Twojego kredytu AI Pro) i podepnij temat Pub/Sub `billing-spend`. Google co ok. 20 minut wyśle tam aktualne łączne zużycie `costAmount`.
3. W **IAM & Admin -> Service Accounts** utwórz konto serwisowe np. `billing-reader`, nadaj mu wyłącznie rolę `Pub/Sub Subscriber` na subskrypcji `billing-spend-sub`, pobierz klucz JSON i wskaż go w `GOOGLE_APPLICATION_CREDENTIALS`.

### Uruchamianie lokalnego serwera GPU (Windows 11 + RX 9070 XT) oraz Dockera (`docker/docker-compose.yml`)
- **Windows 11 (Radeon RX 9070 XT — natywny Vulkan, bez Dockera):** Docker Desktop na Windows (WSL2) nie udostępnia urządzenia `/dev/dri`, dlatego na Windowsie uruchom natywny serwer Vulkan (działa najszybciej na RDNA 4):
```powershell
# Jednorazowa instalacja oficjalnej kompilacji Vulkan:
winget install ggml.llamacpp

# Uruchomienie serwera wizyjnego na RX 9070 XT (otwórz nowy terminal po instalacji):
llama-server -hf ggml-org/Qwen2.5-VL-7B-Instruct-GGUF:Q4_K_M --host 127.0.0.1 --port 8080 -ngl 99 -c 4096
# (alternatywnie: -hf ggml-org/gemma-3-12b-it-GGUF:Q4_K_M)
```
- **Linux / NAS UGREEN DXP4800 Plus (Docker Compose):**
```bash
# Serwer llama.cpp Vulkan na hoście Linux (wymaga /dev/dri):
docker compose -f docker/docker-compose.yml --profile pc-gpu up -d llama-gpu

# Uruchomienie taggera na żądanie (np. na NAS UGREEN DXP4800 Plus):
PHOTOS_HOST_PATH=/volume1/Pictures docker compose -f docker/docker-compose.yml --profile runner run --rm tagger -Path /photos -RoutingMode LocalFirst -LocalGpuEndpoint http://host.docker.internal:8080
```

### Synchronizacja i konwersja plików sidecar XMP (`Sync-MediaXmpSidecars.ps1`)
Jeśli korzystasz równolegle z **ON1 Photo RAW / Lightroom** (`<nazwa>.xmp` + osadzanie w `.dng`) oraz **digiKam / darktable / Immich** (`<nazwa>.orf.xmp`), możesz wielowątkowo (`RunspacePool`, domyślnie `-ThrottleLimit 8`, sesje ExifTool restartowane co `-ExifToolRecycleAfter 200` poleceń) przepisać lub wyrównać wszystkie istniejące pliki XMP w bibliotece:
```powershell
# Symulacja synchronizacji w obu kierunkach + wbudowania tagów z sidecara do .dng:
.\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures\2026\2026-11" -Mode SyncBoth -WhatIf

# Wyrównanie obu wariantów XMP (scala tagi bez utraty People|..., 8 równoległych wątków):
.\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures" -Mode SyncBoth -ThrottleLimit 8

# Przepisanie tylko z *.orf.xmp -> *.xmp (dla ON1 Photo RAW):
.\Sync-MediaXmpSidecars.ps1 -Path "X:\Pictures" -Mode FullNameToBaseName
```
Przy późniejszym retagowaniu w `Tag-MediaPhotos.ps1` (domyślny `-RawSidecarNaming Auto` lub `-RawSidecarNaming Both`) skrypt automatycznie uaktualnia **oba** pliki XMP oraz zapisuje tagi bezpośrednio wewnątrz `.dng`.

### Ustawianie autora i Copyright dla plików RAW + odpowiadających JPG (`Set-MediaAuthor.ps1`)
Skrypt skanuje katalog w poszukiwaniu plików RAW (`.cr2`, `.cr3`, `.nef`, `.arw`, `.orf`, `.rw2`, `.pef`, `.srw`, `.raf`, `.dng`) i wpisuje autora (`EXIF:Artist`, `XMP-dc:Creator`, na JPG także `IPTC:By-line`) oraz opcjonalne pole `Copyright` (domyślnie `© <rok_zdjęcia> <Autor>` na podstawie `DateTimeOriginal`) bezpośrednio do plików RAW, ich odpowiadających plików `.jpg`/`.jpeg` oraz ewentualnych istniejących sidecarów `.xmp` (bez tworzenia nowych sidecarów). Domyślnie uzupełnia wyłącznie puste pola — nadpisanie istniejących wymaga przełącznika `-Force`.
```powershell
# Bezpieczna symulacja (-WhatIf) z domyślnym autorem ("Łukasz Ciepliński") i automatycznym rokiem w Copyright:
.\Set-MediaAuthor.ps1 -Path "X:\Pictures" -WhatIf

# Zapis na żywo (uzupełnia puste pola, 8 wątków równoległych, odświeża SHA-256 w .smartmediasorter_db.json):
.\Set-MediaAuthor.ps1 -Path "X:\Pictures"

# Nadpisanie istniejących wpisów autora i własny tekst Copyright:
.\Set-MediaAuthor.ps1 -Path "X:\Pictures" -Author "Łukasz Ciepliński" -Force
```

### Tagowanie zdjęć w chmurze w trybie wsadowym / Batch (`Tag-MediaPhotosBatch.ps1`)
Alternatywa dla lokalnego/hybrydowego `Tag-MediaPhotos.ps1`, wykorzystująca chmurowe przetwarzanie **Batch API (-50% ceny)** lub kolejki Free Tier z checkpointami, z pełną obsługą par `JPG + RAW`, słownika `.smartmediasorter_tags.json`, ochrony tagów `People|...` i kluczy API w pliku `.env`.

Skopiuj `.env.example` jako `.env` i uzupełnij wybrane klucze (`GEMINI_FREE_API_KEY`, `GEMINI_PAID_API_KEY` lub wspólny `GEMINI_API_KEY`, oraz `OPENCODE_API_KEY`). W `.env` możesz też ustawić domyślny katalog startowy (`SMARTMEDIA_DEFAULT_PATH`), lokalizację bazy (`SMARTMEDIA_DATABASE_PATH` — plik `.json` lub katalog) oraz słownika tagów (`SMARTMEDIA_TAGS_DICTIONARY_PATH`). Plik `.env` oraz stan zadań `.smartmediasorter_batch_jobs.json` są ignorowane przez Git.

Baza `.smartmediasorter_db.json` zapisuje dla każdego otagowanego pliku znacznik `TaggedAtUtc` oraz użyty model (`TagProviderModel`, np. `GeminiBatch:gemini-3.5-flash-lite`), dzięki czemu po zmianie modelu/dostawcy już otagowane i niezmienione zdjęcia są automatycznie pomijane (chyba że podasz `-ForceRetag`).

| Tryb (`-ProviderMode`) | Mechanizm | Domyślny model (`-Model`) | Klucz w `.env` | Uwagi |
| :--- | :--- | :--- | :--- | :--- |
| `GooglePaidBatch` | Gemini Batch API (`:batchGenerateContent` + JSONL File API, **-50%**) | `gemini-3.5-flash-lite` | `GEMINI_PAID_API_KEY` (fallback `GEMINI_API_KEY`) | Najtańszy płatny batch Google (obsługuje `SubmitOnly` / `Collect`) |
| `GoogleFree` | Kolejka RPM na `:generateContent` z `429 Retry-After` i checkpointami | `gemini-3.5-flash-lite` | `GEMINI_FREE_API_KEY` (fallback `GEMINI_API_KEY`) | Google nie udostępnia Batch API w Free Tier (`403`) |
| `OpenCodePaidBatch` | OpenCode Console Batch API (`POST /inference/v1/batches`, **-50%**) | `claude-haiku-5-5` | `OPENCODE_API_KEY` | Najtańszy płatny batch vision w OpenCode (obsługuje `SubmitOnly` / `Collect`) |
| `OpenCodeFree` | Lokalna kolejka przez oficjalne CLI `opencode run` | `opencode/nemotron-3.5-super-vl-free` | brak | Darmowe modele OpenCode wymagają lokalnego CLI `opencode` (HTTP zwraca `403`) |

> **Uwaga o prywatności:** w trybach darmowych (`GoogleFree`, część modeli `OpenCodeFree`) dostawcy mogą wykorzystywać przesyłane obrazy do ulepszania swoich modeli. Dla wrażliwych zdjęć użyj trybów płatnych (`GooglePaidBatch` / `OpenCodePaidBatch`).

```powershell
# Symulacja z szacowaniem kosztu (0 wywołań HTTP/CLI):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -WhatIf

# Praca dwuetapowa dla dużych kolekcji (wyślij batch -> odbierz po zakończeniu):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -Action SubmitOnly
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -Action Status
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GooglePaidBatch -Action Collect

# OpenCode płatny Batch API (klucz OPENCODE_API_KEY z .env):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode OpenCodePaidBatch -EnvFile ".\.env"

# Google Free Tier (kontrolowane tempo RPM + automatyczne wznawianie):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode GoogleFree -RequestsPerMinute 6

# OpenCode Free (przez zainstalowane CLI `opencode`):
.\Tag-MediaPhotosBatch.ps1 -Path "X:\Pictures\2026" -ProviderMode OpenCodeFree

# Uruchomienie przez Docker Compose:
PHOTOS_HOST_PATH=/volume1/Pictures docker compose -f docker/docker-compose.yml --profile batch run --rm batch-tagger -Path /photos -ProviderMode GooglePaidBatch -WhatIf
```

---

## Uruchamianie testów automatycznych

Skrypty testów integracyjnych weryfikują wszystkie narzędzia (`SmartMediaSorter.ps1`, `Find-MediaDuplicates.ps1`, `Remove-DuplicateFolders.ps1`, `Tag-MediaPhotos.ps1`, `Tag-MediaPhotosBatch.ps1`, `Set-MediaAuthor.ps1`, `Start-SmartMediaUI.ps1`) wraz ze wspólnym modułem `SmartMediaCommon.ps1`:

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-SmartMediaSorter.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-TagMediaPhotos.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-TagMediaPhotosBatch.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-SetMediaAuthor.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-SmartMediaUI.ps1
```
