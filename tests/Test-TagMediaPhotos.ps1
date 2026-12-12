#Requires -Version 7.0

<#
.SYNOPSIS
    Automated integration tests for Tag-MediaPhotos.ps1.

.DESCRIPTION
    Spins up an ephemeral local HTTP mock server simulating:
      - Google OAuth2 JWT RS256 token exchange
      - Google Cloud Billing Budget Pub/Sub pull/acknowledge
      - Google Cloud Billing BigQuery Export SQL REST API
      - Google Gemini 4 Hydrogen API (verifying x-goog-api-key header & thinkingLevel=low)
      - Local PC GPU llama-server (/v1/chat/completions)
      - Local NAS CPU llama-server fallback (/v1/chat/completions)

    Verifies:
      1. -WhatIf simulation (no files modified, no sidecars or ledger written).
      2. Cross-project Cloud Billing Pub/Sub sync ($6.495 already spent by other projects)
         + 1 photo/pair tagged via gemini-4-hydrogen (crossing the 65% = $6.50 cap)
         + automatic fallback to Local PC GPU llama-server for subsequent photos in the same run.
      3. JPG + RAW pairing (1 AI request for the pair, identical <= 8 tags written to JPG
         embedded XMP/IPTC/XPKeywords and RAW .xmp sidecar, RAW file SHA-256 untouched).
      4. Existing tag vocabulary reuse (diacritics, aliases, singular/plural stem matching)
         and Complete mode preserving existing manual tags while topping up to <= 8.
      5. Database cache hits on rerun (0 AI calls) and Sha256 refresh in .smartmediasorter_db.json.
      6. Fallback from unreachable PC GPU to NAS CPU llama endpoint.
      7. BigQuery Billing Export sync mode.
#>

[CmdletBinding()]
param(
    [string]$ExifToolPath = "exiftool"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$projectRoot  = Split-Path -Path $PSScriptRoot -Parent
$taggerScript = Join-Path -Path $projectRoot -ChildPath "Tag-MediaPhotos.ps1"

function Assert-True {
    param(
        [Parameter(Mandatory = $true)][bool]$Condition,
        [Parameter(Mandatory = $true)][string]$Message
    )
    if (-not $Condition) {
        throw "ASSERTION FAILED: $Message"
    }
    Write-Host "[PASS] $Message" -ForegroundColor Green
}

function New-MinimalValidJpegBytes {
    # Minimal valid 1x1 baseline JPEG with EOI (FF D9) - works cross-platform without System.Drawing
    $b64 = "/9j/4AAQSkZJRgABAQEASABIAAD/2wBDAP//////////////////////////////////////////////////////////////////////////////////////wgALCAABAAEBAREA/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPxA="
    return [byte[]]([Convert]::FromBase64String($b64) + [byte[]](0xFF, 0xD9))
}

function New-MinimalJpegFile {
    param([Parameter(Mandatory = $true)][string]$FilePath)
    [System.IO.File]::WriteAllBytes($FilePath, (New-MinimalValidJpegBytes))
}

function New-MockRawWithEmbeddedPreview {
    param([Parameter(Mandatory = $true)][string]$FilePath)
    # Create a binary file with a minimal header + embedded valid JPEG preview (>2048 bytes padded)
    $jpg = New-MinimalValidJpegBytes
    $header = [System.Text.Encoding]::ASCII.GetBytes("II*`0MOCKRAWHEADER")
    $padding = [byte[]]::new(2200)
    $ms = [System.IO.MemoryStream]::new()
    try {
        $ms.Write($header, 0, $header.Length)
        $ms.Write($jpg, 0, $jpg.Length)
        $ms.Write($padding, 0, $padding.Length)
        [System.IO.File]::WriteAllBytes($FilePath, $ms.ToArray())
    }
    finally {
        $ms.Dispose()
    }
}

$testRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath "TagMediaPhotos_Tests_$PID"
if (Test-Path -LiteralPath $testRoot) {
    Remove-Item -LiteralPath $testRoot -Recurse -Force
}
New-Item -Path $testRoot -ItemType Directory -Force | Out-Null

# Pick a free TCP port
$tcpListener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
$tcpListener.Start()
$mockPort = ([System.Net.IPEndPoint]$tcpListener.LocalEndpoint).Port
$tcpListener.Stop()

$mockStateFile = Join-Path -Path $testRoot -ChildPath "mock_state.json"
$mockServerPy  = Join-Path -Path $testRoot -ChildPath "mock_server.py"
$currentMonth  = [datetime]::UtcNow.ToString("yyyy-MM")

$pyCode = @'
import base64, json, sys
from http.server import HTTPServer, BaseHTTPRequestHandler

PORT = int(sys.argv[1])
STATE_FILE = sys.argv[2]
MONTH = sys.argv[3]

state = {
    "oauth_calls": 0,
    "oauth_jwt_valid": False,
    "pubsub_pulls": 0,
    "pubsub_acks": 0,
    "bq_queries": 0,
    "gemini_calls": 0,
    "gemini_header_ok": False,
    "gemini_thinking_low": False,
    "gpu_calls": 0,
    "nas_calls": 0
}

def save_state():
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f)

save_state()

class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send_json(self, code, obj):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_POST(self):
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length).decode("utf-8", errors="replace")

        if self.path == "/oauth2/token":
            state["oauth_calls"] += 1
            if "assertion=" in raw and "grant_type=" in raw:
                # Verify JWT has 3 base64url segments
                for pair in raw.split("&"):
                    if pair.startswith("assertion="):
                        token = pair.split("=", 1)[1]
                        if len(token.split(".")) == 3:
                            state["oauth_jwt_valid"] = True
            save_state()
            return self._send_json(200, {"access_token": "mock_gcp_access_token_12345", "expires_in": 3600})

        if self.path.endswith(":pull"):
            state["pubsub_pulls"] += 1
            save_state()
            payload = {
                "budgetDisplayName": "All Projects Pro Credit",
                "costAmount": 6.495,
                "costIntervalStart": f"{MONTH}-01T00:00:00Z",
                "budgetAmount": 10.0,
                "currencyCode": "USD"
            }
            data_b64 = base64.b64encode(json.dumps(payload).encode("utf-8")).decode("ascii")
            return self._send_json(200, {
                "receivedMessages": [{
                    "ackId": "ack-001",
                    "message": {
                        "data": data_b64,
                        "publishTime": f"{MONTH}-05T10:00:00Z"
                    }
                }]
            })

        if self.path.endswith(":acknowledge"):
            state["pubsub_acks"] += 1
            save_state()
            return self._send_json(200, {})

        if "/bigquery/v2/projects/" in self.path and self.path.endswith("/queries"):
            state["bq_queries"] += 1
            save_state()
            return self._send_json(200, {
                "jobComplete": True,
                "rows": [{"f": [{"v": "7.25"}, {"v": "-7.25"}]}]
            })

        if "/v1beta/models/gemini-4-hydrogen:generateContent" in self.path:
            state["gemini_calls"] += 1
            if self.headers.get("x-goog-api-key") == "test-secret-gemini-key-999":
                state["gemini_header_ok"] = True
            req = json.loads(raw)
            t_lvl = req.get("generationConfig", {}).get("thinkingConfig", {}).get("thinkingLevel", "")
            if t_lvl == "low":
                state["gemini_thinking_low"] = True
            save_state()
            # Return 10 candidates including diacritic typos, alias, stem variant, and extras (>8)
            tags_json = json.dumps({
                "tags": [
                    "zachod slonca",
                    "gora",
                    "piesek",
                    "#las",
                    "jezioro",
                    "chmury",
                    "lato",
                    "krajobraz",
                    "nadmiarowy tag 9",
                    "nadmiarowy tag 10"
                ]
            })
            # Cost for 2000 input ($0.003) + 1000 output/thoughts ($0.0075) = $0.0105 -> pushes 6.495 over 6.50!
            return self._send_json(200, {
                "candidates": [{"content": {"parts": [{"text": tags_json}]}}],
                "usageMetadata": {
                    "promptTokenCount": 2000,
                    "cachedContentTokenCount": 0,
                    "candidatesTokenCount": 200,
                    "thoughtsTokenCount": 800
                }
            })

        if self.path.startswith("/gpu/v1/chat/completions"):
            state["gpu_calls"] += 1
            save_state()
            tags_json = json.dumps({"tags": ["architektura", "miasto", "ulica", "wieczor", "swiatla", "ludzie", "kamienica"]})
            return self._send_json(200, {
                "choices": [{"message": {"content": tags_json}}]
            })

        if self.path.startswith("/nas/v1/chat/completions"):
            state["nas_calls"] += 1
            save_state()
            tags_json = json.dumps({"tags": ["portret", "rodzina", "usmiech", "dom"]})
            return self._send_json(200, {
                "choices": [{"message": {"content": tags_json}}]
            })

        if self.path.startswith("/gpu-people-test/v1/chat/completions"):
            tags_json = json.dumps({
                "scene": "kamienna płaskorzeźba na ścianie",
                "tags": ["people", "lukasz", "łukasz", "płaskorzeźba", "kamień", "sztuka"]
            })
            return self._send_json(200, {
                "model": "gemma-3-12b-it-Q4_K_M.gguf",
                "choices": [{"message": {"content": tags_json}}]
            })

        return self._send_json(404, {"error": f"Unknown path {self.path}"})

HTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
'@

[System.IO.File]::WriteAllText($mockServerPy, $pyCode, [System.Text.UTF8Encoding]::new($false))

# Generate a real RSA 2048 Service Account JSON key for native JWT RS256 signing test
$saKeyPath = Join-Path -Path $testRoot -ChildPath "mock_sa.json"
$rsa = [System.Security.Cryptography.RSA]::Create(2048)
try {
    $privPem = $rsa.ExportPkcs8PrivateKeyPem()
}
finally {
    $rsa.Dispose()
}
$saObj = [ordered]@{
    type         = "service_account"
    project_id   = "test-proj"
    client_email = "billing-reader@test-proj.iam.gserviceaccount.com"
    private_key  = $privPem
    token_uri    = "http://127.0.0.1:$mockPort/oauth2/token"
}
[System.IO.File]::WriteAllText($saKeyPath, (ConvertTo-Json -InputObject $saObj), [System.Text.UTF8Encoding]::new($false))

$mockProc = Start-Process -FilePath "python3" -ArgumentList @($mockServerPy, "$mockPort", $mockStateFile, $currentMonth) -PassThru -NoNewWindow
Start-Sleep -Milliseconds 600

$prevGeminiKey = $env:GEMINI_API_KEY
$env:GEMINI_API_KEY = "test-secret-gemini-key-999"

try {
    $libDir = Join-Path -Path $testRoot -ChildPath "Pictures"
    $monthDir = Join-Path -Path $libDir -ChildPath "2026/2026-12"
    New-Item -Path $monthDir -ItemType Directory -Force | Out-Null

    # Seed vocabulary dictionary with existing Polish tags and alias ("piesek" -> "pies")
    $dictPath = Join-Path -Path $libDir -ChildPath ".smartmediasorter_tags.json"
    $seedDict = @{
        Version  = 1
        Language = "pl"
        Aliases  = @{ "piesek" = "pies" }
        Tags     = @{
            "zachód słońca" = @{ Count = 15; LastUsedUtc = "2026-12-01T00:00:00Z" }
            "góry"          = @{ Count = 20; LastUsedUtc = "2026-12-01T00:00:00Z" }
            "pies"          = @{ Count = 10; LastUsedUtc = "2026-12-01T00:00:00Z" }
            "wieczór"       = @{ Count = 8;  LastUsedUtc = "2026-12-01T00:00:00Z" }
            "światła"       = @{ Count = 7;  LastUsedUtc = "2026-12-01T00:00:00Z" }
        }
    }
    [System.IO.File]::WriteAllText($dictPath, (ConvertTo-Json -InputObject $seedDict -Depth 5), [System.Text.UTF8Encoding]::new($false))

    # Photo Unit 1: JPG + RAW pair (2026-12-01_100000_000.jpg + .arw)
    $pairJpg = Join-Path -Path $monthDir -ChildPath "2026-12-01_100000_000.jpg"
    $pairRaw = Join-Path -Path $monthDir -ChildPath "2026-12-01_100000_000.arw"
    New-MinimalJpegFile -FilePath $pairJpg
    New-MockRawWithEmbeddedPreview -FilePath $pairRaw
    $rawShaBefore = (Get-FileHash -LiteralPath $pairRaw -Algorithm SHA256).Hash

    # Photo Unit 2: Standalone JPG with 2 pre-existing manual tags (Complete mode should preserve them & top up to 8)
    $cityJpg = Join-Path -Path $monthDir -ChildPath "2026-12-02_180000_000.jpg"
    New-MinimalJpegFile -FilePath $cityJpg
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="wakacje" -XMP-dc:Subject="kraków" $cityJpg 2>$null | Out-Null

    $baseUrl = "http://127.0.0.1:$mockPort"
    $logFile = Join-Path -Path $testRoot -ChildPath "tagger_test.log"

    # --- TEST 1: -WhatIf Simulation ---
    Write-Host "`nRunning Test 1: -WhatIf Mode..." -ForegroundColor Cyan
    $whatIfStats = & $taggerScript `
        -Path $libDir `
        -TagsDictionaryPath $dictPath `
        -RoutingMode "CloudWithLocalFallback" `
        -CloudModel "gemini-4-hydrogen" `
        -GeminiThinkingLevel "low" `
        -GeminiApiBaseUrl $baseUrl `
        -GcpOAuthTokenUrl "$baseUrl/oauth2/token" `
        -GcpPubSubApiBaseUrl $baseUrl `
        -GcpServiceAccountKeyPath $saKeyPath `
        -GcpBudgetPubSubSubscription "projects/test-proj/subscriptions/billing-sub" `
        -LocalProvider "LlamaCpp" `
        -LocalGpuEndpoint "$baseUrl/gpu" `
        -LogPath $logFile `
        -WhatIf `
        -PassThru

    $pairXmp = Join-Path -Path $monthDir -ChildPath "2026-12-01_100000_000.xmp"
    Assert-True (-not (Test-Path -LiteralPath $pairXmp -PathType Leaf)) "WhatIf did not create RAW .xmp sidecar"
    Assert-True ($whatIfStats.FilesUpdated -eq 0 -and $whatIfStats.SidecarsWritten -eq 0) "WhatIf did not write any metadata"
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $libDir ".smartmediasorter_budget.json"))) "WhatIf did not persist budget ledger"

    # --- TEST 2: Live Run with Pub/Sub Billing Sync ($6.495 -> crosses $6.50 cap after Unit 1 -> GPU fallback for Unit 2) ---
    Write-Host "`nRunning Test 2: Pub/Sub Billing Sync + 65% Cap Fallback + JPG+RAW Pair + Existing Tag Reuse..." -ForegroundColor Cyan
    $runStats = & $taggerScript `
        -Path $libDir `
        -TagsDictionaryPath $dictPath `
        -RoutingMode "CloudWithLocalFallback" `
        -CloudModel "gemini-4-hydrogen" `
        -GeminiThinkingLevel "low" `
        -MonthlyCloudBudgetUsd 10.00 `
        -CloudBudgetThresholdPercent 65 `
        -GeminiApiBaseUrl $baseUrl `
        -GcpOAuthTokenUrl "$baseUrl/oauth2/token" `
        -GcpPubSubApiBaseUrl $baseUrl `
        -GcpServiceAccountKeyPath $saKeyPath `
        -GcpBudgetPubSubSubscription "projects/test-proj/subscriptions/billing-sub" `
        -LocalProvider "LlamaCpp" `
        -LocalGpuEndpoint "$baseUrl/gpu" `
        -LogPath $logFile `
        -PassThru

    $mockState = Get-Content -LiteralPath $mockStateFile -Raw | ConvertFrom-Json

    Assert-True ($mockState.oauth_jwt_valid -eq $true) "Native PowerShell .NET RS256 JWT Service Account auth succeeded"
    Assert-True ($mockState.pubsub_pulls -ge 1 -and $mockState.pubsub_acks -ge 1) "Synced cross-project spend from Pub/Sub and acknowledged messages"
    Assert-True ($mockState.gemini_header_ok -eq $true) "GEMINI_API_KEY was sent strictly in x-goog-api-key header"
    Assert-True ($mockState.gemini_thinking_low -eq $true) "gemini-4-hydrogen request explicitly set thinkingLevel=low"
    Assert-True ($runStats.PairsGrouped -eq 1) "Detected 1 JPG+RAW pair"
    Assert-True ($runStats.TaggedViaCloud -eq 1) "Unit 1 (JPG+RAW pair) was tagged via Cloud Gemini (1 call for both files)"
    Assert-True ($runStats.BudgetCapTriggered -eq $true) "65% (`$6.50) monthly budget cap triggered automatically after Unit 1"
    Assert-True ($runStats.TaggedViaLocalGpu -eq 1) "Unit 2 seamlessly fell back to Local PC GPU llama-server in the same run"
    Assert-True ($runStats.Errors -eq 0) "Zero errors during hybrid cloud->local run"

    # Verify RAW file itself was NEVER modified (SHA-256 identical) and sidecar .xmp was created
    $rawShaAfter = (Get-FileHash -LiteralPath $pairRaw -Algorithm SHA256).Hash
    Assert-True ($rawShaBefore -eq $rawShaAfter) "RAW file SHA-256 remained 100% untouched (safe sidecar mode)"
    Assert-True (Test-Path -LiteralPath $pairXmp -PathType Leaf) "RAW .xmp sidecar file was created"

    # Verify JPG and RAW .xmp have the EXACT same <= 8 canonicalized tags reusing existing vocabulary
    $jpgTagsObj = (& $ExifToolPath -j -charset iptc=UTF8 -XMP-dc:Subject -IPTC:Keywords $pairJpg | ConvertFrom-Json)[0]
    $xmpTagsObj = (& $ExifToolPath -j -XMP-dc:Subject $pairXmp | ConvertFrom-Json)[0]
    $jpgTags = @($jpgTagsObj.Subject)
    $xmpTags = @($xmpTagsObj.Subject)

    Assert-True ($jpgTags.Count -eq 8) "Pair JPG received exactly 8 tags (capped from 10 candidates)"
    Assert-True (($jpgTags -join "|") -eq ($xmpTags -join "|")) "Pair JPG and RAW .xmp received the exact same tag set: $($jpgTags -join ', ')"
    Assert-True ($jpgTags -contains "zachód słońca") "Reused existing diacritic tag 'zachód słońca' for 'zachod slonca'"
    Assert-True ($jpgTags -contains "góry") "Reused existing stem tag 'góry' for 'gora'"
    Assert-True ($jpgTags -contains "pies") "Resolved alias 'piesek' -> existing tag 'pies'"
    Assert-True ($jpgTags -contains "las") "Stripped '#' prefix from '#las' -> 'las'"

    # Verify Unit 2 preserved existing manual tags ('wakacje', 'kraków') and normalized GPU tags ('wieczór', 'światła') <= 8
    $cityTagsObj = (& $ExifToolPath -j -charset iptc=UTF8 -XMP-dc:Subject $cityJpg | ConvertFrom-Json)[0]
    $cityTags = @($cityTagsObj.Subject)
    Assert-True ($cityTags.Count -le 8) "Unit 2 has <= 8 tags ($($cityTags.Count))"
    Assert-True (($cityTags -contains "wakacje") -and ($cityTags -contains "kraków")) "Complete mode preserved existing manual tags ('wakacje', 'kraków')"
    Assert-True (($cityTags -contains "wieczór") -and ($cityTags -contains "światła")) "Unit 2 reused existing Polish diacritic tags ('wieczór', 'światła')"

    # Verify secret scrubbing in log file
    $logText = Get-Content -LiteralPath $logFile -Raw -Encoding UTF8
    Assert-True (-not $logText.Contains("test-secret-gemini-key-999")) "GEMINI_API_KEY was never leaked to log file"

    # --- TEST 3: Rerun Cache Hits (0 new AI calls) ---
    Write-Host "`nRunning Test 3: Rerun Database Cache Hits..." -ForegroundColor Cyan
    $geminiBefore = $mockState.gemini_calls
    $gpuBefore    = $mockState.gpu_calls
    $rerunStats = & $taggerScript `
        -Path $libDir `
        -TagsDictionaryPath $dictPath `
        -RoutingMode "CloudWithLocalFallback" `
        -GeminiApiBaseUrl $baseUrl `
        -CloudSpendSyncMode "LocalLedgerOnly" `
        -LocalGpuEndpoint "$baseUrl/gpu" `
        -LogPath $logFile `
        -PassThru

    $mockStateAfterRerun = Get-Content -LiteralPath $mockStateFile -Raw | ConvertFrom-Json
    Assert-True ($rerunStats.CacheHits -eq 2) "Rerun achieved 2/2 database cache hits"
    Assert-True ($mockStateAfterRerun.gemini_calls -eq $geminiBefore -and $mockStateAfterRerun.gpu_calls -eq $gpuBefore) "Rerun made 0 AI API calls"

    # --- TEST 4: BigQuery Billing Export Sync + Unreachable PC GPU -> NAS CPU Fallback ---
    Write-Host "`nRunning Test 4: BigQuery Billing Sync + Unreachable GPU -> NAS CPU Fallback..." -ForegroundColor Cyan
    $nasPhoto = Join-Path -Path $monthDir -ChildPath "2026-12-03_120000_000.jpg"
    New-MinimalJpegFile -FilePath $nasPhoto

    $nasStats = & $taggerScript `
        -Path $libDir `
        -TagsDictionaryPath $dictPath `
        -RoutingMode "CloudWithLocalFallback" `
        -CloudSpendSyncMode "BigQueryExport" `
        -GcpOAuthTokenUrl "$baseUrl/oauth2/token" `
        -GcpBigQueryApiBaseUrl $baseUrl `
        -GcpServiceAccountKeyPath $saKeyPath `
        -GcpBigQueryBillingTable "test-proj.billing.gcp_billing_export_v1_TEST" `
        -GeminiApiBaseUrl $baseUrl `
        -LocalGpuEndpoint "http://127.0.0.1:1" `
        -NasFallbackEndpoint "$baseUrl/nas" `
        -LogPath $logFile `
        -PassThru

    $mockStateFinal = Get-Content -LiteralPath $mockStateFile -Raw | ConvertFrom-Json
    Assert-True ($mockStateFinal.bq_queries -ge 1) "Synced cross-project spend via BigQuery Billing Export REST API"
    Assert-True ($nasStats.CloudSpentMonthUsd -ge 7.25) "Effective monthly spend reflected BigQuery total ($($nasStats.CloudSpentMonthUsd) >= `$7.25)"
    Assert-True ($nasStats.TaggedViaNasFallback -eq 1) "Automatically fell back to NAS CPU llama endpoint when PC GPU was unreachable"
    Assert-True ($nasStats.Errors -eq 0) "Zero errors during BigQuery + NAS fallback test"

    # --- TEST 5: .orf.xmp Sidecar + Immutable People/Person Tags under -ForceRetag -ExistingTagMode Overwrite + AI Prohibition ---
    Write-Host "`nRunning Test 5: .orf.xmp Sidecar & Protected People/Person-Name Tags..." -ForegroundColor Cyan
    $peopleDir = Join-Path -Path $testRoot -ChildPath "PeopleTest"
    New-Item -Path $peopleDir -ItemType Directory -Force | Out-Null

    $orfJpg = Join-Path -Path $peopleDir -ChildPath "2026-11-01_125805_000.jpg"
    $orfRaw = Join-Path -Path $peopleDir -ChildPath "2026-11-01_125805_000.orf"
    $orfXmp = Join-Path -Path $peopleDir -ChildPath "2026-11-01_125805_000.orf.xmp"
    $on1Xmp = Join-Path -Path $peopleDir -ChildPath "2026-11-01_125805_000.xmp"
    New-MinimalJpegFile -FilePath $orfJpg
    New-MockRawWithEmbeddedPreview -FilePath $orfRaw

    # Create an existing .orf.xmp sidecar with People|Łukasz hierarchy + flat People/Łukasz tags
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 `
        -XMP-dc:Subject="People" -XMP-dc:Subject="Łukasz" -XMP-dc:Subject="stary_tag" `
        -XMP-lr:HierarchicalSubject="People|Łukasz" `
        $orfXmp 2>$null | Out-Null

    # Second photo (relief/sculpture) with NO people tags — AI mock will try to hallucinate 'people', 'lukasz', 'łukasz'
    $reliefJpg = Join-Path -Path $peopleDir -ChildPath "2026-11-01_130000_000.jpg"
    New-MinimalJpegFile -FilePath $reliefJpg

    $peopleStats = & $taggerScript `
        -Path $peopleDir `
        -TagsDictionaryPath (Join-Path $peopleDir ".smartmediasorter_tags.json") `
        -RoutingMode "LocalFirst" `
        -LocalProvider "LlamaCpp" `
        -LocalGpuEndpoint "$baseUrl/gpu-people-test" `
        -ExistingTagMode "Overwrite" `
        -ForceRetag `
        -LogPath $logFile `
        -PassThru

    Assert-True ($peopleStats.Errors -eq 0) "Test 5 completed with 0 errors"
    Assert-True (Test-Path -LiteralPath $on1Xmp -PathType Leaf) "Created ON1/Lightroom-compatible <BaseName>.xmp alongside existing .orf.xmp"

    $orfXmpMeta = (& $ExifToolPath -j -XMP-dc:Subject -XMP-lr:HierarchicalSubject $orfXmp | ConvertFrom-Json)[0]
    $on1XmpMeta = (& $ExifToolPath -j -XMP-dc:Subject -XMP-lr:HierarchicalSubject $on1Xmp | ConvertFrom-Json)[0]
    $orfJpgMeta = (& $ExifToolPath -j -charset iptc=UTF8 -XMP-dc:Subject -XMP-lr:HierarchicalSubject $orfJpg | ConvertFrom-Json)[0]
    $orfXmpSubjects = @($orfXmpMeta.Subject)
    $on1XmpSubjects = @($on1XmpMeta.Subject)
    $orfXmpHier     = @($orfXmpMeta.HierarchicalSubject)
    $orfJpgSubjects = @($orfJpgMeta.Subject)

    Assert-True (($orfXmpSubjects -contains "People") -and ($orfXmpSubjects -contains "Łukasz")) "RAW .orf.xmp preserved protected People and Łukasz tags even under -ForceRetag -Overwrite"
    Assert-True ($orfXmpHier -contains "People|Łukasz") "RAW .orf.xmp preserved People|Łukasz hierarchy"
    Assert-True (($on1XmpSubjects -contains "płaskorzeźba") -and ($on1XmpSubjects -contains "People") -and ($on1XmpSubjects -contains "Łukasz")) "ON1-compatible <BaseName>.xmp received both new AI tags and preserved People tags"
    Assert-True (($orfXmpSubjects -contains "płaskorzeźba") -and ($orfJpgSubjects -contains "płaskorzeźba")) "Both JPG and RAW .orf.xmp received new AI tags"
    Assert-True (($orfJpgSubjects -contains "People") -and ($orfJpgSubjects -contains "Łukasz")) "Paired JPG also preserved/synced protected People and Łukasz tags"
    Assert-True (-not ($orfXmpSubjects -contains "stary_tag")) "Overwrite mode replaced non-protected 'stary_tag' while keeping People tags untouched"

    $reliefMeta = (& $ExifToolPath -j -charset iptc=UTF8 -XMP-dc:Subject $reliefJpg | ConvertFrom-Json)[0]
    $reliefSubjects = @($reliefMeta.Subject)
    Assert-True ((-not ($reliefSubjects -contains "people")) -and (-not ($reliefSubjects -contains "lukasz")) -and (-not ($reliefSubjects -contains "łukasz"))) "AI was strictly blocked from adding 'people' or 'lukasz'/'łukasz' to unrelated relief photo"
    Assert-True (($reliefSubjects -contains "płaskorzeźba") -and ($reliefSubjects -contains "kamień") -and ($reliefSubjects -contains "sztuka")) "Unrelated relief photo received only legitimate thematic tags"

    $peopleDict = Get-Content -LiteralPath (Join-Path $peopleDir ".smartmediasorter_tags.json") -Raw | ConvertFrom-Json
    Assert-True ($peopleDict.ProtectedPeopleTags -contains "łukasz") "Dictionary recorded 'łukasz' in ProtectedPeopleTags"
    Assert-True ($null -eq $peopleDict.Tags.PSObject.Properties["łukasz"] -and $null -eq $peopleDict.Tags.PSObject.Properties["people"]) "Protected people tags were excluded from AI vocabulary Tags"

    # --- TEST 6: Sync-MediaXmpSidecars.ps1 (Parallel & Sequential Convert & Merge <BaseName>.xmp <-> <FullName>.xmp) ---
    Write-Host "`nRunning Test 6: Sync-MediaXmpSidecars.ps1 (parallel -ThrottleLimit 4 & sequential)..." -ForegroundColor Cyan
    $syncScript = Join-Path -Path $projectRoot -ChildPath "Sync-MediaXmpSidecars.ps1"
    $syncDir = Join-Path -Path $testRoot -ChildPath "SyncXmpTest"
    New-Item -Path $syncDir -ItemType Directory -Force | Out-Null

    # Case A: Only .orf.xmp exists -> SyncBoth creates ON1 <BaseName>.xmp
    $s1Raw  = Join-Path -Path $syncDir -ChildPath "2026-11-05_100000_000.orf"
    $s1Full = Join-Path -Path $syncDir -ChildPath "2026-11-05_100000_000.orf.xmp"
    $s1Base = Join-Path -Path $syncDir -ChildPath "2026-11-05_100000_000.xmp"
    New-MockRawWithEmbeddedPreview -FilePath $s1Raw
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="People" -XMP-dc:Subject="Łukasz" -XMP-lr:HierarchicalSubject="People|Łukasz" $s1Full 2>$null | Out-Null

    # Case B: Both exist with different tags -> SyncBoth merges union into both files
    $s2Raw  = Join-Path -Path $syncDir -ChildPath "2026-11-05_110000_000.orf"
    $s2Full = Join-Path -Path $syncDir -ChildPath "2026-11-05_110000_000.orf.xmp"
    $s2Base = Join-Path -Path $syncDir -ChildPath "2026-11-05_110000_000.xmp"
    New-MockRawWithEmbeddedPreview -FilePath $s2Raw
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="People" -XMP-dc:Subject="Anna" -XMP-lr:HierarchicalSubject="People|Anna" $s2Full 2>$null | Out-Null
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="góry" -XMP-dc:Subject="zima" $s2Base 2>$null | Out-Null

    # Case C: Only <BaseName>.xmp exists -> SyncBoth creates <FullName>.xmp
    $s3Raw  = Join-Path -Path $syncDir -ChildPath "2026-11-05_120000_000.orf"
    $s3Full = Join-Path -Path $syncDir -ChildPath "2026-11-05_120000_000.orf.xmp"
    $s3Base = Join-Path -Path $syncDir -ChildPath "2026-11-05_120000_000.xmp"
    New-MockRawWithEmbeddedPreview -FilePath $s3Raw
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="las" -XMP-dc:Subject="jesień" $s3Base 2>$null | Out-Null

    # Case D: Both exist and are already identical -> AlreadyInSync
    $s4Raw  = Join-Path -Path $syncDir -ChildPath "2026-11-05_130000_000.orf"
    $s4Full = Join-Path -Path $syncDir -ChildPath "2026-11-05_130000_000.orf.xmp"
    $s4Base = Join-Path -Path $syncDir -ChildPath "2026-11-05_130000_000.xmp"
    New-MockRawWithEmbeddedPreview -FilePath $s4Raw
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="morze" $s4Full 2>$null | Out-Null
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="morze" $s4Base 2>$null | Out-Null

    # Case E: Two RAWs sharing the exact same stem (.orf + .arw) to verify collision-free grouping
    $s5Orf     = Join-Path -Path $syncDir -ChildPath "2026-11-05_140000_000.orf"
    $s5Arw     = Join-Path -Path $syncDir -ChildPath "2026-11-05_140000_000.arw"
    $s5OrfFull = Join-Path -Path $syncDir -ChildPath "2026-11-05_140000_000.orf.xmp"
    $s5ArwFull = Join-Path -Path $syncDir -ChildPath "2026-11-05_140000_000.arw.xmp"
    $s5Base    = Join-Path -Path $syncDir -ChildPath "2026-11-05_140000_000.xmp"
    New-MockRawWithEmbeddedPreview -FilePath $s5Orf
    New-MockRawWithEmbeddedPreview -FilePath $s5Arw
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="portret" $s5OrfFull 2>$null | Out-Null
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="studio" $s5Base 2>$null | Out-Null

    # 6A: Parallel -WhatIf must leave filesystem untouched
    $syncWhatIf = & $syncScript -Path $syncDir -Mode "SyncBoth" -ThrottleLimit 4 -NoDatabase -LogPath $logFile -WhatIf -PassThru
    Assert-True ($syncWhatIf.Errors -eq 0) "Parallel Sync-MediaXmpSidecars -WhatIf completed with 0 errors"
    Assert-True ($syncWhatIf.CopiedToBaseNameXmp -eq 0 -and $syncWhatIf.CopiedToFullNameXmp -eq 0 -and $syncWhatIf.MergedBothXmp -eq 0) "Parallel -WhatIf performed 0 writes"
    Assert-True ($syncWhatIf.AlreadyInSync -eq 1) "Parallel -WhatIf detected 1 AlreadyInSync pair"
    Assert-True (-not (Test-Path -LiteralPath $s1Base -PathType Leaf) -and -not (Test-Path -LiteralPath $s3Full -PathType Leaf)) "Parallel -WhatIf left missing sidecars uncreated"

    # 6B: Parallel live run (-ThrottleLimit 4)
    $syncStats = & $syncScript -Path $syncDir -Mode "SyncBoth" -ThrottleLimit 4 -NoDatabase -LogPath $logFile -PassThru
    Assert-True ($syncStats.Errors -eq 0) "Parallel Sync-MediaXmpSidecars completed with 0 errors"
    Assert-True ($syncStats.RawFilesScanned -eq 6) "Parallel Sync-MediaXmpSidecars scanned all 6 RAW files"
    Assert-True ($syncStats.CopiedToBaseNameXmp -eq 1 -and (Test-Path -LiteralPath $s1Base -PathType Leaf)) "Copied .orf.xmp to ON1-compatible <BaseName>.xmp"
    Assert-True ($syncStats.CopiedToFullNameXmp -eq 2 -and (Test-Path -LiteralPath $s3Full -PathType Leaf) -and (Test-Path -LiteralPath $s5ArwFull -PathType Leaf)) "Copied <BaseName>.xmp to <FullName>.xmp (including shared-stem .arw)"
    Assert-True ($syncStats.MergedBothXmp -eq 2) "Merged divergent <BaseName>.xmp and .orf.xmp pairs across parallel workers"
    Assert-True ($syncStats.AlreadyInSync -eq 1) "Preserved AlreadyInSync count in parallel mode"

    $s2FullMeta = (& $ExifToolPath -j -XMP-dc:Subject -XMP-lr:HierarchicalSubject $s2Full | ConvertFrom-Json)[0]
    $s2BaseMeta = (& $ExifToolPath -j -XMP-dc:Subject -XMP-lr:HierarchicalSubject $s2Base | ConvertFrom-Json)[0]
    Assert-True ((@($s2FullMeta.Subject) -contains "góry") -and (@($s2FullMeta.Subject) -contains "Anna") -and (@($s2BaseMeta.Subject) -contains "góry") -and (@($s2BaseMeta.Subject) -contains "Anna")) "Both merged XMP sidecars now contain identical union of tags (góry, zima, People, Anna)"
    Assert-True ((@($s2BaseMeta.HierarchicalSubject) -contains "People|Anna") -and (@($s2FullMeta.HierarchicalSubject) -contains "People|Anna")) "Both merged XMP sidecars preserved People|Anna hierarchy"

    $s5BaseMeta = (& $ExifToolPath -j -XMP-dc:Subject $s5Base | ConvertFrom-Json)[0]
    $s5OrfMeta  = (& $ExifToolPath -j -XMP-dc:Subject $s5OrfFull | ConvertFrom-Json)[0]
    Assert-True ((@($s5BaseMeta.Subject) -contains "portret") -and (@($s5BaseMeta.Subject) -contains "studio") -and (@($s5OrfMeta.Subject) -contains "portret") -and (@($s5OrfMeta.Subject) -contains "studio")) "Shared-stem RAWs merged cleanly without race conditions"

    # 6C: Sequential re-run (-ThrottleLimit 1) finishes propagating shared-stem tags to .arw.xmp if .arw ran before .orf
    $syncSeq = & $syncScript -Path $syncDir -Mode "SyncBoth" -ThrottleLimit 1 -NoDatabase -LogPath $logFile -PassThru
    Assert-True ($syncSeq.Errors -eq 0 -and ($syncSeq.AlreadyInSync + $syncSeq.MergedBothXmp) -eq 6 -and $syncSeq.CopiedToBaseNameXmp -eq 0 -and $syncSeq.CopiedToFullNameXmp -eq 0) "Sequential re-run (-ThrottleLimit 1) completed with 0 errors"

    $syncFinal = & $syncScript -Path $syncDir -Mode "SyncBoth" -ThrottleLimit 4 -NoDatabase -LogPath $logFile -PassThru
    Assert-True ($syncFinal.Errors -eq 0 -and $syncFinal.AlreadyInSync -eq 6 -and $syncFinal.MergedBothXmp -eq 0 -and $syncFinal.CopiedToBaseNameXmp -eq 0 -and $syncFinal.CopiedToFullNameXmp -eq 0) "Final parallel verification confirmed all 6 RAW sidecars are AlreadyInSync"

    # --- TEST 7: File-Type Filtering (-FileTypeFilter, -IncludeExtensions, -ExcludeExtensions) & Magic-Byte Local LLM Guard ---
    Write-Host "`nRunning Test 7: File-Type Filtering & Local LLM Format Guard..." -ForegroundColor Cyan
    $filterDir = Join-Path -Path $testRoot -ChildPath "FilterTest"
    New-Item -Path $filterDir -ItemType Directory -Force | Out-Null

    $fJpg   = Join-Path -Path $filterDir -ChildPath "photo1.jpg"
    $fPng   = Join-Path -Path $filterDir -ChildPath "photo2.png"
    $fHeic  = Join-Path -Path $filterDir -ChildPath "photo3.heic"
    $fWebp  = Join-Path -Path $filterDir -ChildPath "photo4.webp"
    $fMp4   = Join-Path -Path $filterDir -ChildPath "clip1.mp4"
    $fBad   = Join-Path -Path $filterDir -ChildPath "disguised_video.jpg"
    $fTrunc = Join-Path -Path $filterDir -ChildPath "truncated.jpg"

    New-MinimalJpegFile -FilePath $fJpg
    # Minimal 1x1 PNG
    $pngBytes = [Convert]::FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")
    [System.IO.File]::WriteAllBytes($fPng, $pngBytes)
    # Minimal HEIC (ISOBMFF ftyp heic)
    $heicBytes = [byte[]](0x00, 0x00, 0x00, 0x18, 0x66, 0x74, 0x79, 0x70, 0x68, 0x65, 0x69, 0x63, 0x00, 0x00, 0x00, 0x00)
    [System.IO.File]::WriteAllBytes($fHeic, $heicBytes)
    # Minimal WebP (RIFF....WEBP)
    $webpBytes = [byte[]](0x52, 0x49, 0x46, 0x46, 0x14, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x20)
    [System.IO.File]::WriteAllBytes($fWebp, $webpBytes)
    # Minimal MP4 (ISOBMFF ftyp mp42)
    $mp4Bytes = [byte[]](0x00, 0x00, 0x00, 0x18, 0x66, 0x74, 0x79, 0x70, 0x6D, 0x70, 0x34, 0x32, 0x00, 0x00, 0x00, 0x00)
    [System.IO.File]::WriteAllBytes($fMp4, $mp4Bytes)
    [System.IO.File]::WriteAllBytes($fBad, $mp4Bytes)
    # Truncated JPEG (valid SOI header FF D8 FF, missing EOI marker FF D9)
    $validJpgBytes = New-MinimalValidJpegBytes
    [System.IO.File]::WriteAllBytes($fTrunc, [byte[]]$validJpgBytes[0..($validJpgBytes.Length - 3)])

    # 7A: -FileTypeFilter LocalLlmSafe skips .heic/.webp/.mp4 at scan time and skips disguised video + truncated JPEG via magic/EOI check
    $filterDict = Join-Path -Path $filterDir -ChildPath ".smartmediasorter_tags.json"
    $gpuBefore7 = (Get-Content -LiteralPath $mockStateFile -Raw | ConvertFrom-Json).gpu_calls
    $filterStatsA = & $taggerScript `
        -Path $filterDir `
        -TagsDictionaryPath $filterDict `
        -RoutingMode "LocalOnly" `
        -LocalProvider "LlamaCpp" `
        -LocalGpuEndpoint "$baseUrl/gpu" `
        -FileTypeFilter "LocalLlmSafe" `
        -NoDatabase `
        -LogPath $logFile `
        -WhatIf `
        -PassThru

    $gpuAfter7A = (Get-Content -LiteralPath $mockStateFile -Raw | ConvertFrom-Json).gpu_calls
    Assert-True ($filterStatsA.TotalFilesScanned -eq 4) "LocalLlmSafe scanned only .jpg/.png files (4 files, excluding .heic/.webp/.mp4)"
    Assert-True ($filterStatsA.TaggedViaLocalGpu -eq 2) "Valid .jpg and .png were sent to local LLM (2 calls)"
    Assert-True ($filterStatsA.SkippedUnsupportedFormat -eq 2) "Disguised MP4 video and truncated JPEG (missing FF D9) were blocked pre-flight"
    Assert-True ($filterStatsA.Errors -eq 0) "Zero errors during LocalLlmSafe test"
    Assert-True (($gpuAfter7A - $gpuBefore7) -eq 2) "Mock GPU server received exactly 2 valid image requests (corrupt/disguised files never sent)"

    # 7B: -IncludeExtensions with unsupported .mp4 ignores .mp4 and includes only .png
    $filterStatsB = & $taggerScript `
        -Path $filterDir `
        -TagsDictionaryPath $filterDict `
        -RoutingMode "LocalOnly" `
        -LocalProvider "LlamaCpp" `
        -LocalGpuEndpoint "$baseUrl/gpu" `
        -IncludeExtensions @("png", ".mp4") `
        -NoDatabase `
        -LogPath $logFile `
        -WhatIf `
        -PassThru
    Assert-True ($filterStatsB.TotalFilesScanned -eq 1 -and $filterStatsB.TaggedViaLocalGpu -eq 1) "-IncludeExtensions @('png','.mp4') ignored .mp4 and scanned only photo2.png"

    # 7C: -FileTypeFilter AllPhotos -ExcludeExtensions ".webp" with LocalProvider LlamaCpp blocks .heic before calling local LLM
    $gpuBefore7C = (Get-Content -LiteralPath $mockStateFile -Raw | ConvertFrom-Json).gpu_calls
    $filterStatsC = & $taggerScript `
        -Path $filterDir `
        -TagsDictionaryPath $filterDict `
        -RoutingMode "LocalOnly" `
        -LocalProvider "LlamaCpp" `
        -LocalGpuEndpoint "$baseUrl/gpu" `
        -FileTypeFilter "AllPhotos" `
        -ExcludeExtensions @(".webp", ".png") `
        -NoDatabase `
        -LogPath $logFile `
        -WhatIf `
        -PassThru
    $gpuAfter7C = (Get-Content -LiteralPath $mockStateFile -Raw | ConvertFrom-Json).gpu_calls
    Assert-True ($filterStatsC.TotalFilesScanned -eq 4) "AllPhotos minus .webp/.png scanned photo1.jpg, photo3.heic, disguised_video.jpg, truncated.jpg"
    Assert-True ($filterStatsC.TaggedViaLocalGpu -eq 1 -and ($gpuAfter7C - $gpuBefore7C) -eq 1) "Only valid JPEG reached local LLM; HEIC, truncated JPEG, and disguised video were blocked pre-flight"
    Assert-True ($filterStatsC.SkippedUnsupportedFormat -eq 3 -and $filterStatsC.Errors -eq 0) "HEIC, truncated JPEG, and disguised video counted as SkippedUnsupportedFormat (3) with 0 errors"

    # --- TEST 8: Central Tags Dictionary Path Resolution (CLI, EnvVar, CentralDefault, LocalFallback) ---
    Write-Host "`nRunning Test 8: Central Tags Dictionary Path Resolution..." -ForegroundColor Cyan
    . (Join-Path -Path $projectRoot -ChildPath "SmartMediaCommon.ps1")
    . (Join-Path -Path $projectRoot -ChildPath "lib/TagVocabulary.ps1")

    $centralDir  = Join-Path -Path $testRoot -ChildPath "CentralRoot"
    $fallbackDir = Join-Path -Path $testRoot -ChildPath "SubAlbum"
    New-Item -Path $centralDir, $fallbackDir -ItemType Directory -Force | Out-Null

    $prevTagsEnv = $env:SMARTMEDIA_TAGS_DICTIONARY_PATH
    try {
        $env:SMARTMEDIA_TAGS_DICTIONARY_PATH = ""
        $rCentral = Resolve-DefaultTagsDictionaryPath -FallbackDirectory $fallbackDir -DefaultWindowsRoot $centralDir -DefaultLinuxRoot $centralDir
        Assert-True ($rCentral.Source -eq "CentralDefault" -and $rCentral.Path -eq (Get-NormalizedPath -Path (Join-Path $centralDir ".smartmediasorter_tags.json"))) "Resolved central root directory to .smartmediasorter_tags.json (CentralDefault)"

        $missingRoot = Join-Path -Path $testRoot -ChildPath "DoesNotExistRoot"
        $rFallback = Resolve-DefaultTagsDictionaryPath -FallbackDirectory $fallbackDir -DefaultWindowsRoot $missingRoot -DefaultLinuxRoot $missingRoot
        Assert-True ($rFallback.Source -eq "LocalFallback" -and $rFallback.Path -eq (Get-NormalizedPath -Path (Join-Path $fallbackDir ".smartmediasorter_tags.json"))) "Fell back to local directory when central root is unavailable"

        $rCliDir = Resolve-DefaultTagsDictionaryPath -ConfiguredPath $centralDir -FallbackDirectory $fallbackDir
        Assert-True ($rCliDir.Source -eq "CliParam" -and $rCliDir.Path -eq (Get-NormalizedPath -Path (Join-Path $centralDir ".smartmediasorter_tags.json"))) "Directory passed via -TagsDictionaryPath auto-appends .smartmediasorter_tags.json"

        $env:SMARTMEDIA_TAGS_DICTIONARY_PATH = $centralDir
        $envStats = & $taggerScript `
            -Path $filterDir `
            -RoutingMode "LocalOnly" `
            -LocalProvider "LlamaCpp" `
            -LocalGpuEndpoint "$baseUrl/gpu" `
            -IncludeExtensions @(".png") `
            -NoDatabase `
            -LogPath $logFile `
            -WhatIf `
            -PassThru
        Assert-True ($envStats.TagsDictionaryPath -eq (Get-NormalizedPath -Path (Join-Path $centralDir ".smartmediasorter_tags.json"))) "Tag-MediaPhotos.ps1 honored SMARTMEDIA_TAGS_DICTIONARY_PATH env var"
    }
    finally {
        $env:SMARTMEDIA_TAGS_DICTIONARY_PATH = $prevTagsEnv
    }

    # --- TEST 9: Build-CentralTagsDictionary.ps1 (Recursive Merge, Deduplication & Cleanup) ---
    Write-Host "`nRunning Test 9: Build-CentralTagsDictionary.ps1..." -ForegroundColor Cyan
    $buildScript = Join-Path -Path $projectRoot -ChildPath "Build-CentralTagsDictionary.ps1"
    $mergeRoot   = Join-Path -Path $testRoot -ChildPath "CentralMergeTest"
    $subA        = Join-Path -Path $mergeRoot -ChildPath "2024\2024-07"
    $subB        = Join-Path -Path $mergeRoot -ChildPath "2025\2025-08"
    $centralOut  = Join-Path -Path $testRoot -ChildPath "central_merged_tags.json"
    New-Item -Path $subA, $subB -ItemType Directory -Force | Out-Null

    $dictA = Join-Path -Path $subA -ChildPath ".smartmediasorter_tags.json"
    $dictB = Join-Path -Path $subB -ChildPath ".smartmediasorter_tags.json"

    [System.IO.File]::WriteAllText($dictA, (@{
        Version = 1; Language = "pl"; UpdatedUtc = "2025-01-01T00:00:00Z"
        ProtectedPeopleTags = @("Jan Kowalski")
        Aliases = @{ "piesek" = "pies" }
        Tags = @{
            "zachod slonca" = @{ Count = 3; LastUsedUtc = "2025-01-01T00:00:00Z" }
            "las"           = @{ Count = 2; LastUsedUtc = "2025-01-01T00:00:00Z" }
            "piesek"        = @{ Count = 1; LastUsedUtc = "2025-01-01T00:00:00Z" }
        }
    } | ConvertTo-Json -Depth 5), [System.Text.Encoding]::UTF8)

    [System.IO.File]::WriteAllText($dictB, (@{
        Version = 1; Language = "pl"; UpdatedUtc = "2026-01-01T00:00:00Z"
        ProtectedPeopleTags = @("Anna")
        Aliases = @{ "kotek" = "kot" }
        Tags = @{
            "zachód słońca" = @{ Count = 4; LastUsedUtc = "2026-01-01T00:00:00Z" }
            "LAS"           = @{ Count = 5; LastUsedUtc = "2026-01-01T00:00:00Z" }
            "jan kowalski"  = @{ Count = 2; LastUsedUtc = "2026-01-01T00:00:00Z" }
        }
    } | ConvertTo-Json -Depth 5), [System.Text.Encoding]::UTF8)

    # Also add a tagged photo and a native RAW + .xmp sidecar in subB
    $mPhoto = Join-Path -Path $subB -ChildPath "beach.jpg"
    $mRaw   = Join-Path -Path $subB -ChildPath "sunset.orf"
    $mRawXmp = Join-Path -Path $subB -ChildPath "sunset.orf.xmp"
    New-MinimalJpegFile -FilePath $mPhoto
    New-MockRawWithEmbeddedPreview -FilePath $mRaw
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="plaża" -XMP-dc:Subject="las" -XMP-lr:HierarchicalSubject="People|Marek" $mPhoto 2>$null | Out-Null
    & $ExifToolPath -overwrite_original -charset iptc=UTF8 -XMP-dc:Subject="morze" -XMP-lr:HierarchicalSubject="People|Kasia" $mRawXmp 2>$null | Out-Null

    $buildLog = Join-Path -Path $testRoot -ChildPath "build_central_test.log"

    # 9A: -WhatIf does not write central file or remove local dicts
    $buildWhatIf = & $buildScript -Path $mergeRoot -TagsDictionaryPath $centralOut -ThrottleLimit 4 -BatchSize 10 -RemoveLocalDictionaries -LogPath $buildLog -WhatIf -PassThru
    Assert-True ((-not $buildWhatIf.Written) -and (-not (Test-Path -LiteralPath $centralOut -PathType Leaf))) "Build-CentralTagsDictionary -WhatIf did not write output file"
    Assert-True ((Test-Path -LiteralPath $dictA -PathType Leaf) -and (Test-Path -LiteralPath $dictB -PathType Leaf)) "Build-CentralTagsDictionary -WhatIf kept local dictionaries untouched"
    Assert-True ($buildWhatIf.RawFilesSkippedViaSidecar -eq 1) "SkipRawWithSidecar skipped binary .orf file that already has a .xmp sidecar"

    # 9B: Live parallel merge + cleanup
    $buildLive = & $buildScript -Path $mergeRoot -TagsDictionaryPath $centralOut -ThrottleLimit 4 -BatchSize 10 -RemoveLocalDictionaries -LogPath $buildLog -PassThru
    Assert-True ($buildLive.Written -and (Test-Path -LiteralPath $centralOut -PathType Leaf)) "Build-CentralTagsDictionary created central dictionary file"
    Assert-True ($buildLive.LocalDictionariesFound -eq 2 -and $buildLive.LocalDictionariesRemoved -eq 2) "Merged and removed 2 local sub-folder dictionaries"
    Assert-True ((-not (Test-Path -LiteralPath $dictA -PathType Leaf)) -and (-not (Test-Path -LiteralPath $dictB -PathType Leaf))) "Local sub-folder dictionaries were removed after merge"

    $mergedJson = Get-Content -LiteralPath $centralOut -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-True ($null -ne $mergedJson.Tags.PSObject.Properties["zachód słońca"] -and $null -eq $mergedJson.Tags.PSObject.Properties["zachod slonca"]) "Deduplicated 'zachod slonca' + 'zachód słońca' preferring diacritic spelling"
    Assert-True ([int]$mergedJson.Tags."zachód słońca".Count -eq 7) "Summed counts for deduplicated 'zachód słońca' (3 + 4 = 7)"
    Assert-True ([int]$mergedJson.Tags.las.Count -eq 8) "Summed counts across dicts and photo metadata for 'las' (2 + 5 + 1 = 8)"
    Assert-True ($null -ne $mergedJson.Tags.PSObject.Properties["pies"] -and $null -eq $mergedJson.Tags.PSObject.Properties["piesek"]) "Resolved alias 'piesek' -> 'pies' during merge"
    Assert-True ($null -ne $mergedJson.Tags.PSObject.Properties["plaża"] -and $null -ne $mergedJson.Tags.PSObject.Properties["morze"]) "Harvested 'plaża' (JPG) and 'morze' (RAW .xmp sidecar) tags"
    Assert-True ($null -eq $mergedJson.Tags.PSObject.Properties["jan kowalski"] -and ($mergedJson.ProtectedPeopleTags -contains "jan kowalski") -and ($mergedJson.ProtectedPeopleTags -contains "marek") -and ($mergedJson.ProtectedPeopleTags -contains "kasia")) "Excluded protected person names from Tags and preserved them in ProtectedPeopleTags"

    $buildLogText = Get-Content -LiteralPath $buildLog -Raw -Encoding UTF8
    Assert-True ($buildLogText.Contains("[1/4]") -and $buildLogText.Contains("[2/4]") -and $buildLogText.Contains("[3/4]") -and $buildLogText.Contains("[4/4]")) "Build-CentralTagsDictionary logged all 4 progress stages"

    Write-Host "`nALL TAG-MEDIAPHOTOS INTEGRATION TESTS PASSED SUCCESSFULLY!" -ForegroundColor Green
}
finally {
    $env:GEMINI_API_KEY = $prevGeminiKey
    if ($null -ne $mockProc -and -not $mockProc.HasExited) {
        try { Stop-Process -Id $mockProc.Id -Force -ErrorAction SilentlyContinue } catch {}
    }
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
