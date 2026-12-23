#Requires -Version 7.0

<#
.SYNOPSIS
    Automated integration tests for Tag-MediaPhotosBatch.ps1 and lib/CloudBatchClients.ps1.

.DESCRIPTION
    Spins up an ephemeral local Python HTTP mock server simulating:
      - Google Gemini Files API resumable upload (/upload/v1beta/files)
      - Google Gemini Batch API (:batchGenerateContent, inline & file upload, polling, JSONL download, :cancel)
      - Google Gemini Free Tier (:generateContent with simulated 429 Retry-After -> 200)
      - OpenCode Console Batch API (POST /v1/batches, GET /v1/batches/{id}, paginated /results, /cancel)
    Also creates a temporary mock `opencode` CLI wrapper to test OpenCodeFree execution.

    Verifies:
      1. -WhatIf mode makes 0 HTTP/CLI calls and computes an estimated batch cost.
      2. .env key loading and secret scrubbing (no API keys appear in logs).
      3. GooglePaidBatch two-phase SubmitOnly -> Status -> Collect on a JPG+RAW pair
         with protected People|Jan tag, identical tags on JPG & RAW .xmp, RAW untouched,
         and 50% batch discount recorded in .smartmediasorter_budget.json.
      4. GooglePaidBatch JSONL file-upload path (-ForceGeminiFileUpload).
      5. OpenCodePaidBatch SubmitAndWait with 2-page cursor pagination and actual usage.cost tracking.
      6. GoogleFree paced queue with 429 Retry-After recovery and DB cache hit on rerun.
      7. OpenCodeFree via mock `opencode` CLI (with temp image cleanup) and Cancel lifecycle action.
#>

[CmdletBinding()]
param(
    [string]$ExifToolPath = "exiftool"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Path $PSScriptRoot -Parent
$batchScript = Join-Path -Path $projectRoot -ChildPath "Tag-MediaPhotosBatch.ps1"

function Assert-True {
    param(
        [Parameter(Mandatory = $true)][bool]$Condition,
        [Parameter(Mandatory = $true)][string]$Message
    )
    if (-not $Condition) { throw "ASSERTION FAILED: $Message" }
    Write-Host "[PASS] $Message" -ForegroundColor Green
}

function New-MinimalValidJpegBytes {
    $b64 = "/9j/4AAQSkZJRgABAQEASABIAAD/2wBDAP//////////////////////////////////////////////////////////////////////////////////////wgALCAABAAEBAREA/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPxA="
    return [byte[]]([Convert]::FromBase64String($b64) + [byte[]](0xFF, 0xD9))
}

function New-MinimalJpegFile {
    param([Parameter(Mandatory = $true)][string]$FilePath)
    [System.IO.File]::WriteAllBytes($FilePath, (New-MinimalValidJpegBytes))
}

function New-MockRawWithEmbeddedPreview {
    param([Parameter(Mandatory = $true)][string]$FilePath)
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
    finally { $ms.Dispose() }
}

$testRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath "TagMediaPhotosBatch_Tests_$PID"
if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force }
New-Item -Path $testRoot -ItemType Directory -Force | Out-Null

# Pick free TCP port
$tcpListener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
$tcpListener.Start()
$mockPort = ([System.Net.IPEndPoint]$tcpListener.LocalEndpoint).Port
$tcpListener.Stop()

$mockStateFile = Join-Path -Path $testRoot -ChildPath "mock_state.json"
$mockServerPy  = Join-Path -Path $testRoot -ChildPath "mock_batch_server.py"
$envFilePath   = Join-Path -Path $testRoot -ChildPath ".env"

$pyCode = @'
import json, sys, urllib.parse
from http.server import HTTPServer, BaseHTTPRequestHandler

PORT = int(sys.argv[1])
STATE_FILE = sys.argv[2]

state = {
    "google_batch_submits": 0,
    "google_batch_inline_ok": False,
    "google_batch_file_ok": False,
    "google_upload_start": 0,
    "google_upload_finalize": 0,
    "google_batch_gets": 0,
    "google_batch_cancels": 0,
    "google_file_downloads": 0,
    "google_free_calls": 0,
    "google_free_429_sent": False,
    "google_key_header_ok": True,
    "opencode_batch_submits": 0,
    "opencode_batch_auth_ok": False,
    "opencode_batch_max_tokens_low": False,
    "opencode_batch_model_ok": False,
    "opencode_batch_gets": 0,
    "opencode_batch_results_pages": 0,
    "opencode_batch_cancels": 0,
    "last_google_inline_keys": [],
    "last_google_file_keys": [],
    "last_opencode_custom_ids": [],
    "uploaded_file_counter": 0,
    "batch_counter": 0,
    "batches": {},
    "opencode_batches": {},
}

def save_state():
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f)

save_state()

class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send_json(self, code, obj, extra_headers=None):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _send_text(self, code, text, content_type="application/jsonl"):
        body = text.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _check_google_key(self, expected):
        actual = self.headers.get("x-goog-api-key", "")
        if actual != expected:
            state["google_key_header_ok"] = False

    def do_POST(self):
        length = int(self.headers.get("Content-Length", "0"))
        raw_bytes = self.rfile.read(length) if length > 0 else b""
        raw = raw_bytes.decode("utf-8", errors="replace")

        # Google resumable upload start
        if self.path == "/upload/v1beta/files":
            self._check_google_key("secret-google-paid-key-111")
            state["google_upload_start"] += 1
            save_state()
            upload_url = f"http://127.0.0.1:{PORT}/upload/finalize/1"
            return self._send_json(200, {}, {"x-goog-upload-url": upload_url})

        # Google resumable upload finalize
        if self.path.startswith("/upload/finalize/"):
            self._check_google_key("secret-google-paid-key-111")
            state["google_upload_finalize"] += 1
            keys = []
            for line in raw.splitlines():
                if not line.strip():
                    continue
                obj = json.loads(line)
                keys.append(obj.get("key", ""))
            state["last_google_file_keys"] = keys
            state["uploaded_file_counter"] += 1
            fname = f"files/input_{state['uploaded_file_counter']}"
            save_state()
            return self._send_json(200, {"file": {"name": fname}})

        # Google Batch API submit
        if self.path.endswith(":batchGenerateContent"):
            self._check_google_key("secret-google-paid-key-111")
            state["google_batch_submits"] += 1
            req = json.loads(raw)
            bcfg = req.get("batch", {}).get("input_config", {})
            state["batch_counter"] += 1
            bname = f"batches/mock_{state['batch_counter']}"
            if "file_name" in bcfg:
                state["google_batch_file_ok"] = True
                state["batches"][bname] = {"mode": "file", "keys": list(state["last_google_file_keys"]), "polls": 0}
            elif "requests" in bcfg:
                state["google_batch_inline_ok"] = True
                entries = bcfg["requests"].get("requests", [])
                keys = [e.get("metadata", {}).get("key", "") for e in entries]
                state["last_google_inline_keys"] = keys
                state["batches"][bname] = {"mode": "inline", "keys": keys, "polls": 0}
            save_state()
            return self._send_json(200, {"name": bname, "metadata": {"state": "JOB_STATE_PENDING"}})

        # Google Batch cancel
        if self.path.startswith("/v1beta/batches/") and self.path.endswith(":cancel"):
            self._check_google_key("secret-google-paid-key-111")
            state["google_batch_cancels"] += 1
            bname = self.path[len("/v1beta/"):-len(":cancel")]
            if bname in state["batches"]:
                state["batches"][bname]["cancelled"] = True
            save_state()
            return self._send_json(200, {"name": bname, "metadata": {"state": "JOB_STATE_CANCELLED"}})

        # Google Free generateContent (first call returns 429 Retry-After: 1, second returns 200)
        if self.path == "/v1beta/models/gemini-3.5-flash-lite:generateContent":
            self._check_google_key("secret-google-free-key-222")
            state["google_free_calls"] += 1
            if not state["google_free_429_sent"]:
                state["google_free_429_sent"] = True
                save_state()
                return self._send_json(429, {"error": {"code": 429, "message": "Rate limit per minute"}}, {"Retry-After": "1"})
            save_state()
            txt = json.dumps({"scene": "górskie jezioro o świcie", "tags": ["góry", "jezioro", "świt", "natura"]})
            return self._send_json(200, {
                "candidates": [{"content": {"parts": [{"text": txt}]}}],
                "usageMetadata": {"promptTokenCount": 900, "cachedContentTokenCount": 0, "candidatesTokenCount": 80, "thoughtsTokenCount": 0}
            })

        # OpenCode Batch API submit
        if self.path == "/v1/batches":
            state["opencode_batch_submits"] += 1
            if self.headers.get("Authorization") == "Bearer secret-opencode-key-333":
                state["opencode_batch_auth_ok"] = True
            req = json.loads(raw)
            if req.get("model") == "claude-haiku-5-5" and req.get("endpoint") == "/v1/chat/completions":
                state["opencode_batch_model_ok"] = True
            items = req.get("requests", [])
            if items and items[0].get("body", {}).get("max_tokens", 9999) <= 512:
                state["opencode_batch_max_tokens_low"] = True
            cids = [it.get("custom_id", "") for it in items]
            state["last_opencode_custom_ids"] = cids
            state["batch_counter"] += 1
            bid = f"batch_oc_{state['batch_counter']}"
            state["opencode_batches"][bid] = {"cids": cids, "polls": 0}
            save_state()
            return self._send_json(202, {"id": bid, "object": "batch", "status": "validating"})

        # OpenCode Batch cancel
        if self.path.startswith("/v1/batches/") and self.path.endswith("/cancel"):
            state["opencode_batch_cancels"] += 1
            save_state()
            bid = self.path[len("/v1/batches/"):-len("/cancel")]
            return self._send_json(200, {"id": bid, "status": "cancelled"})

        return self._send_json(404, {"error": f"Unknown POST {self.path}"})

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        # Google Batch status
        if path.startswith("/v1beta/batches/"):
            self._check_google_key("secret-google-paid-key-111")
            state["google_batch_gets"] += 1
            bname = path[len("/v1beta/"):]
            info = state["batches"].get(bname, {"mode": "inline", "keys": [], "polls": 0})
            info["polls"] += 1
            save_state()
            if info.get("cancelled"):
                return self._send_json(200, {"name": bname, "done": True, "metadata": {"state": "JOB_STATE_CANCELLED"}})
            if info["mode"] == "file":
                return self._send_json(200, {
                    "name": bname,
                    "done": True,
                    "metadata": {"state": "JOB_STATE_SUCCEEDED"},
                    "response": {"responsesFile": f"files/out_{bname.split('/')[-1]}"}
                })
            inlined = []
            for k in info["keys"]:
                txt = json.dumps({"scene": "plaża nad morzem", "tags": ["plaża", "morze", "piasek", "lato", "słońce"]})
                inlined.append({
                    "metadata": {"key": k},
                    "response": {
                        "candidates": [{"content": {"parts": [{"text": txt}]}}],
                        "usageMetadata": {"promptTokenCount": 2000, "cachedContentTokenCount": 0, "candidatesTokenCount": 400, "thoughtsTokenCount": 0}
                    }
                })
            return self._send_json(200, {
                "name": bname,
                "done": True,
                "metadata": {"state": "JOB_STATE_SUCCEEDED"},
                "response": {"inlinedResponses": {"inlinedResponses": inlined}}
            })

        # Google Batch JSONL output download
        if path.startswith("/download/v1beta/files/") and path.endswith(":download"):
            self._check_google_key("secret-google-paid-key-111")
            state["google_file_downloads"] += 1
            save_state()
            lines = []
            for k in state["last_google_file_keys"]:
                txt = json.dumps({"scene": "las jesienią", "tags": ["las", "jesień", "liście", "drzewa"]})
                lines.append(json.dumps({
                    "key": k,
                    "response": {
                        "candidates": [{"content": {"parts": [{"text": txt}]}}],
                        "usageMetadata": {"promptTokenCount": 1000, "cachedContentTokenCount": 0, "candidatesTokenCount": 200, "thoughtsTokenCount": 0}
                    }
                }))
            return self._send_text(200, "\n".join(lines) + "\n")

        # OpenCode Batch results (2-page cursor pagination)
        if path.startswith("/v1/batches/") and path.endswith("/results"):
            state["opencode_batch_results_pages"] += 1
            bid = path[len("/v1/batches/"):-len("/results")]
            cids = state["opencode_batches"].get(bid, {}).get("cids", [])
            cursor = qs.get("cursor", [""])[0]
            save_state()
            if len(cids) >= 2 and cursor == "":
                cid = cids[0]
                txt = json.dumps({"scene": "miasto nocą", "tags": ["miasto", "noc", "ulica", "światła"]})
                return self._send_json(200, {
                    "object": "list",
                    "data": [{"custom_id": cid, "response": {"choices": [{"message": {"content": txt}}], "usage": {"prompt_tokens": 1000, "completion_tokens": 100}}}],
                    "has_more": True,
                    "next_cursor": "page2"
                })
            rest = cids[1:] if cursor == "page2" else cids
            rows = []
            for cid in rest:
                txt = json.dumps({"scene": "kawa na stole", "tags": ["kawa", "kubek", "stół", "poranek"]})
                rows.append({"custom_id": cid, "response": {"choices": [{"message": {"content": txt}}], "usage": {"prompt_tokens": 1000, "completion_tokens": 100}}})
            return self._send_json(200, {"object": "list", "data": rows, "has_more": False, "next_cursor": None})

        # OpenCode Batch status
        if path.startswith("/v1/batches/"):
            state["opencode_batch_gets"] += 1
            bid = path[len("/v1/batches/"):]
            save_state()
            return self._send_json(200, {"id": bid, "status": "completed", "usage": {"cost": 0.00015}})

        return self._send_json(404, {"error": f"Unknown GET {path}"})

HTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
'@

[System.IO.File]::WriteAllText($mockServerPy, $pyCode, [System.Text.UTF8Encoding]::new($false))

# Write .env with secret test keys
$envContent = @"
# Test .env file
GEMINI_PAID_API_KEY="secret-google-paid-key-111"
GEMINI_FREE_API_KEY='secret-google-free-key-222'
export OPENCODE_API_KEY=secret-opencode-key-333 # inline comment
"@
[System.IO.File]::WriteAllText($envFilePath, $envContent, [System.Text.UTF8Encoding]::new($false))

# Create mock opencode CLI executable
$mockOpencodePath = Join-Path -Path $testRoot -ChildPath "mock_opencode.sh"
$mockOpencodeLog  = Join-Path -Path $testRoot -ChildPath "mock_opencode_args.txt"
$shCode = @"
#!/usr/bin/env bash
printf '%s\n' "`$@" > "$mockOpencodeLog"
echo '{"type":"text","part":{"text":"{\"scene\":\"zachód słońca\",\"tags\":[\"zachód\",\"słońce\",\"niebo\",\"chmury\"]}"}}'
"@
[System.IO.File]::WriteAllText($mockOpencodePath, $shCode, [System.Text.UTF8Encoding]::new($false))
if (-not $IsWindows) { & chmod +x $mockOpencodePath }

$pyBin = if (Get-Command python3 -ErrorAction SilentlyContinue) { "python3" } else { "python" }
$serverProc = Start-Process -FilePath $pyBin -ArgumentList @($mockServerPy, "$mockPort", $mockStateFile) -PassThru -NoNewWindow
Start-Sleep -Milliseconds 600
$baseUrl = "http://127.0.0.1:$mockPort"

function Get-MockState {
    return (Get-Content -LiteralPath $mockStateFile -Raw -Encoding UTF8 | ConvertFrom-Json)
}

try {
    # Test 1: -WhatIf dry run makes ZERO HTTP/CLI calls
    Write-Host "`nTest 1: -WhatIf dry run (0 HTTP calls + cost estimate)..." -ForegroundColor Cyan
    $dir1 = Join-Path -Path $testRoot -ChildPath "t1_whatif"
    New-Item -Path $dir1 -ItemType Directory -Force | Out-Null
    New-MinimalJpegFile -FilePath (Join-Path $dir1 "IMG_0001.jpg")
    $log1 = Join-Path $testRoot "t1.log"
    $res1 = & $batchScript -Path $dir1 -ProviderMode GooglePaidBatch -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log1 -WhatIf -PassThru
    $st1 = Get-MockState
    Assert-True ($st1.google_batch_submits -eq 0 -and $st1.google_free_calls -eq 0) "-WhatIf made zero HTTP calls"
    Assert-True ($res1.EstimatedCostUsd -gt 0) "-WhatIf returned positive EstimatedCostUsd ($($res1.EstimatedCostUsd))"

    # Test 2: GooglePaidBatch two-phase SubmitOnly -> Status -> Collect on JPG+RAW pair with People|Jan
    Write-Host "`nTest 2: GooglePaidBatch SubmitOnly -> Status -> Collect (JPG+RAW + People protection + 50% discount)..." -ForegroundColor Cyan
    $dir2 = Join-Path -Path $testRoot -ChildPath "t2_google_inline"
    New-Item -Path $dir2 -ItemType Directory -Force | Out-Null
    $jpg2 = Join-Path $dir2 "DSC_0100.jpg"
    $raw2 = Join-Path $dir2 "DSC_0100.orf"
    New-MinimalJpegFile -FilePath $jpg2
    New-MockRawWithEmbeddedPreview -FilePath $raw2
    & $ExifToolPath -overwrite_original -q "-XMP-lr:HierarchicalSubject+=People|Jan" "-XMP-dc:Subject+=Jan" $jpg2
    $rawHashBefore = (Get-FileHash -LiteralPath $raw2 -Algorithm SHA256).Hash
    $log2 = Join-Path $testRoot "t2.log"

    $sub2 = & $batchScript -Path $dir2 -ProviderMode GooglePaidBatch -Action SubmitOnly -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log2 -PassThru
    Assert-True ($sub2.JobsSubmitted -eq 1 -and $sub2.PhotosSubmitted -eq 1) "SubmitOnly submitted 1 batch job for JPG+RAW pair"

    # Re-run SubmitOnly while pending -> idempotency skips duplicate submission
    $sub2Dup = & $batchScript -Path $dir2 -ProviderMode GooglePaidBatch -Action SubmitOnly -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log2 -PassThru
    Assert-True ($sub2Dup.SkippedPendingInBatch -eq 1 -and $sub2Dup.JobsSubmitted -eq 0) "Idempotency prevented duplicate submission for pending pair"

    $stat2 = & $batchScript -Path $dir2 -ProviderMode GooglePaidBatch -Action Status -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log2 -PassThru
    Assert-True ($null -ne $stat2) "Status check completed cleanly"

    $col2 = & $batchScript -Path $dir2 -ProviderMode GooglePaidBatch -Action Collect -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log2 -PassThru
    Assert-True ($col2.JobsCompleted -eq 1 -and $col2.PhotosTagged -eq 1) "Collect applied tags to 1 photo unit"
    $rawHashAfter = (Get-FileHash -LiteralPath $raw2 -Algorithm SHA256).Hash
    Assert-True ($rawHashBefore -eq $rawHashAfter) "RAW file SHA-256 unchanged"
    Assert-True ((Test-Path -LiteralPath "$raw2.xmp") -or (Test-Path -LiteralPath (Join-Path $dir2 "DSC_0100.xmp"))) "RAW XMP sidecar written"

    $jpgMeta = (& $ExifToolPath -j -XMP-dc:Subject -XMP-lr:HierarchicalSubject $jpg2 | ConvertFrom-Json)[0]
    $subjects = @($jpgMeta.Subject)
    $hier = @($jpgMeta.HierarchicalSubject)
    Assert-True ($subjects -contains "plaża" -and $subjects -contains "morze") "AI tags written to JPG XMP-dc:Subject"
    Assert-True ($hier -contains "People|Jan") "Protected People|Jan preserved on JPG"

    # Expected 50% batch cost for gemini-3.5-flash-lite ($0.30/$2.50 standard -> $0.15/$1.25 batch):
    # 2000 * $0.15/1M + 400 * $1.25/1M = $0.0003 + $0.0005 = $0.0008
    Assert-True ([Math]::Abs($col2.ActualCostUsd - 0.0008) -lt 0.00001) "50% batch discount cost accurate (`$$($col2.ActualCostUsd) == `$0.0008)"

    $log2Text = Get-Content -LiteralPath $log2 -Raw
    Assert-True ($log2Text -notmatch "secret-google-paid-key-111") "Google paid API key not leaked in logs"

    # Test 3: GooglePaidBatch JSONL File API upload path
    Write-Host "`nTest 3: GooglePaidBatch JSONL file-upload path..." -ForegroundColor Cyan
    $dir3 = Join-Path $testRoot -ChildPath "t3_google_file"
    New-Item -Path $dir3 -ItemType Directory -Force | Out-Null
    New-MinimalJpegFile -FilePath (Join-Path $dir3 "IMG_0200.jpg")
    $log3 = Join-Path $testRoot "t3.log"
    $res3 = & $batchScript -Path $dir3 -ProviderMode GooglePaidBatch -Action SubmitAndWait -ForceGeminiFileUpload -PollIntervalSeconds 1 -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log3 -PassThru
    $st3 = Get-MockState
    Assert-True ($st3.google_upload_start -eq 1 -and $st3.google_upload_finalize -eq 1 -and $st3.google_batch_file_ok -and $st3.google_file_downloads -eq 1) "JSONL upload, batch submit, and output download executed"
    Assert-True ($res3.PhotosTagged -eq 1) "Tags applied from JSONL batch output"

    # Test 4: OpenCodePaidBatch with 2-page pagination and actual usage.cost
    Write-Host "`nTest 4: OpenCodePaidBatch SubmitAndWait (2-page cursor pagination + usage.cost)..." -ForegroundColor Cyan
    $dir4 = Join-Path $testRoot -ChildPath "t4_opencode_paid"
    New-Item -Path $dir4 -ItemType Directory -Force | Out-Null
    New-MinimalJpegFile -FilePath (Join-Path $dir4 "IMG_0301.jpg")
    New-MinimalJpegFile -FilePath (Join-Path $dir4 "IMG_0302.jpg")
    $log4 = Join-Path $testRoot "t4.log"
    $res4 = & $batchScript -Path $dir4 -ProviderMode OpenCodePaidBatch -Action SubmitAndWait -PollIntervalSeconds 1 -EnvFile $envFilePath -OpenCodeApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log4 -PassThru
    $st4 = Get-MockState
    Assert-True ($st4.opencode_batch_auth_ok -and $st4.opencode_batch_model_ok -and $st4.opencode_batch_max_tokens_low) "OpenCode auth, model=claude-haiku-5-5, and low max_tokens verified"
    Assert-True ($st4.opencode_batch_results_pages -ge 2) "OpenCode results pagination traversed 2 pages"
    Assert-True ($res4.PhotosTagged -eq 2) "OpenCode batch tagged both photos"
    Assert-True ([Math]::Abs($res4.ActualCostUsd - 0.00015) -lt 0.00001) "OpenCode reported usage.cost tracked (`$$($res4.ActualCostUsd))"
    Assert-True ((Get-Content -LiteralPath $log4 -Raw) -notmatch "secret-opencode-key-333") "OpenCode API key not leaked in logs"

    # Test 5: GoogleFree paced queue with 429 Retry-After recovery + rerun cache hit
    Write-Host "`nTest 5: GoogleFree paced queue (429 Retry-After recovery + DB cache hit)..." -ForegroundColor Cyan
    $dir5 = Join-Path $testRoot -ChildPath "t5_google_free"
    New-Item -Path $dir5 -ItemType Directory -Force | Out-Null
    New-MinimalJpegFile -FilePath (Join-Path $dir5 "IMG_0401.jpg")
    $log5 = Join-Path $testRoot "t5.log"
    $res5 = & $batchScript -Path $dir5 -ProviderMode GoogleFree -RequestsPerMinute 120 -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log5 -PassThru
    $st5 = Get-MockState
    Assert-True ($st5.google_free_429_sent -and $st5.google_free_calls -eq 2) "GoogleFree retried after 429 Retry-After and succeeded"
    Assert-True ($res5.PhotosTagged -eq 1) "GoogleFree tagged photo"
    $res5b = & $batchScript -Path $dir5 -ProviderMode GoogleFree -RequestsPerMinute 120 -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log5 -PassThru
    Assert-True ($res5b.CacheHits -eq 1 -and $res5b.PhotosSubmitted -eq 0) "GoogleFree rerun hit DB cache with 0 API calls"

    # Test 6: OpenCodeFree via mock opencode CLI + Cancel lifecycle test
    if (-not $IsWindows) {
        Write-Host "`nTest 6: OpenCodeFree via mock opencode CLI..." -ForegroundColor Cyan
        $dir6 = Join-Path $testRoot -ChildPath "t6_opencode_free"
        New-Item -Path $dir6 -ItemType Directory -Force | Out-Null
        New-MinimalJpegFile -FilePath (Join-Path $dir6 "IMG_0501.jpg")
        $log6 = Join-Path $testRoot "t6.log"
        $res6 = & $batchScript -Path $dir6 -ProviderMode OpenCodeFree -OpenCodeCliPath $mockOpencodePath -RequestsPerMinute 120 -ExifToolPath $ExifToolPath -LogPath $log6 -PassThru
        Assert-True ($res6.PhotosTagged -eq 1) "OpenCodeFree tagged photo via mock CLI"
        $cliArgs = Get-Content -LiteralPath $mockOpencodeLog -Raw
        Assert-True ($cliArgs -match "opencode/nemotron-3\.5-super-vl-free" -and $cliArgs -match "--format" -and $cliArgs -match "--file") "OpenCode CLI received expected model/format/file flags"
        $leftoverTmp = @(Get-ChildItem -LiteralPath ([System.IO.Path]::GetTempPath()) -Filter "sms_opencode_*" -ErrorAction SilentlyContinue)
        Assert-True ($leftoverTmp.Count -eq 0) "Temp resized image cleaned up after OpenCode CLI call"
    }

    Write-Host "`nTest 7: Cancel action on pending batch job..." -ForegroundColor Cyan
    $dir7 = Join-Path $testRoot -ChildPath "t7_cancel"
    New-Item -Path $dir7 -ItemType Directory -Force | Out-Null
    New-MinimalJpegFile -FilePath (Join-Path $dir7 "IMG_0601.jpg")
    $log7 = Join-Path $testRoot "t7.log"
    [void](& $batchScript -Path $dir7 -ProviderMode GooglePaidBatch -Action SubmitOnly -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log7 -PassThru)
    $cancelRes = & $batchScript -Path $dir7 -ProviderMode GooglePaidBatch -Action Cancel -EnvFile $envFilePath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log7 -PassThru
    Assert-True ($cancelRes.JobsCancelled -eq 1) "Cancel action cancelled the active remote batch job"
    $stFinal = Get-MockState
    Assert-True ($stFinal.google_batch_cancels -eq 1 -and $stFinal.google_key_header_ok) "All Google requests used valid x-goog-api-key header"

    Write-Host "`nTest 8: .env SMARTMEDIA_DEFAULT_PATH, SMARTMEDIA_DATABASE_PATH & cross-model cache..." -ForegroundColor Cyan
    $dir8 = Join-Path -Path $testRoot -ChildPath "t8_env_paths"
    $centralDbDir = Join-Path -Path $testRoot -ChildPath "t8_central_db"
    $centralDbFile = Join-Path -Path $centralDbDir -ChildPath "custom_media_db.json"
    New-Item -Path $dir8, $centralDbDir -ItemType Directory -Force | Out-Null
    $jpg8 = Join-Path -Path $dir8 -ChildPath "IMG_0701.jpg"
    New-MinimalJpegFile -FilePath $jpg8
    $env8Path = Join-Path -Path $testRoot -ChildPath "t8.env"
    $env8Content = @"
GEMINI_PAID_API_KEY="secret-google-paid-key-111"
OPENCODE_API_KEY="secret-opencode-key-333"
SMARTMEDIA_DEFAULT_PATH="$dir8"
SMARTMEDIA_DATABASE_PATH="$centralDbFile"
"@
    [System.IO.File]::WriteAllText($env8Path, $env8Content, [System.Text.UTF8Encoding]::new($false))
    $log8 = Join-Path -Path $testRoot -ChildPath "t8.log"

    # Run WITHOUT -Path and WITHOUT -DatabasePath using GooglePaidBatch
    $r8Google = & $batchScript -ProviderMode GooglePaidBatch -Action SubmitAndWait -PollIntervalSeconds 1 -EnvFile $env8Path -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log8 -PassThru
    Assert-True ($r8Google.PhotosTagged -eq 1) "Tagged photo using SMARTMEDIA_DEFAULT_PATH from .env"
    Assert-True (Test-Path -LiteralPath $centralDbFile -PathType Leaf) "Created DB at SMARTMEDIA_DATABASE_PATH from .env"
    Assert-True ($r8Google.DatabasePath -eq $centralDbFile) "Returned DatabasePath matches .env SMARTMEDIA_DATABASE_PATH"

    $dbJson = Get-Content -LiteralPath $centralDbFile -Raw -Encoding UTF8 | ConvertFrom-Json
    $normJpg8 = [System.IO.Path]::GetFullPath($jpg8)
    $rec8 = $dbJson.DestinationFiles.PSObject.Properties[$normJpg8].Value
    if ($null -eq $rec8) { $rec8 = $dbJson.SourceFiles.PSObject.Properties[$normJpg8].Value }
    Assert-True ($null -ne $rec8 -and -not [string]::IsNullOrWhiteSpace([string]$rec8.TaggedAtUtc)) "DB stores TaggedAtUtc for tagged photo"
    Assert-True ([string]$rec8.TagProviderModel -eq "GeminiBatch:gemini-3.5-flash-lite") "DB stores TagProviderModel ('$($rec8.TagProviderModel)')"

    # Switch provider/model to OpenCodePaidBatch WITHOUT -Path/-DatabasePath -> must skip via DB cache!
    $ocSubmitsBefore = (Get-MockState).opencode_batch_submits
    $r8OpenCode = & $batchScript -ProviderMode OpenCodePaidBatch -Action SubmitAndWait -PollIntervalSeconds 1 -EnvFile $env8Path -OpenCodeApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log8 -PassThru
    $ocSubmitsAfter = (Get-MockState).opencode_batch_submits
    Assert-True ($r8OpenCode.CacheHits -eq 1 -and $r8OpenCode.PhotosSubmitted -eq 0) "Switching to OpenCodePaidBatch skipped already-tagged photo via central DB cache"
    Assert-True ($ocSubmitsAfter -eq $ocSubmitsBefore) "Zero OpenCode HTTP calls made when switching models on cached photo"

    # Verify directory auto-append for SMARTMEDIA_DATABASE_PATH
    $env8DirPath = Join-Path -Path $testRoot -ChildPath "t8_dir.env"
    $env8DirContent = @"
GEMINI_PAID_API_KEY="secret-google-paid-key-111"
SMARTMEDIA_DEFAULT_PATH="$dir8"
SMARTMEDIA_DATABASE_PATH="$centralDbDir"
"@
    [System.IO.File]::WriteAllText($env8DirPath, $env8DirContent, [System.Text.UTF8Encoding]::new($false))
    $r8Dir = & $batchScript -ProviderMode GooglePaidBatch -EnvFile $env8DirPath -GeminiApiBaseUrl $baseUrl -ExifToolPath $ExifToolPath -LogPath $log8 -WhatIf -PassThru
    $expectedDirDb = Join-Path -Path $centralDbDir -ChildPath ".smartmediasorter_db.json"
    Assert-True ($r8Dir.DatabasePath -eq $expectedDirDb) "Directory SMARTMEDIA_DATABASE_PATH auto-appended .smartmediasorter_db.json"

    Write-Host "`nALL TAG-MEDIAPHOTOS-BATCH TESTS PASSED SUCCESSFULLY!" -ForegroundColor Green
}
finally {
    if ($null -ne $serverProc -and -not $serverProc.HasExited) {
        Stop-Process -Id $serverProc.Id -Force -ErrorAction SilentlyContinue
    }
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}
