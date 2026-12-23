#Requires -Version 7.0
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Cloud batch clients, .env secret loader, and persistent batch job state helpers
    for Tag-MediaPhotosBatch.ps1.

.DESCRIPTION
    Supports four provider modes:
      - GooglePaidBatch   : Native Gemini Batch API (:batchGenerateContent, inline or JSONL File API, 50% off)
      - GoogleFree        : Paced queue on Gemini :generateContent with 429 Retry-After backoff & checkpoints
      - OpenCodePaidBatch : Native OpenCode Console Batch API (POST /inference/v1/batches, 50% off)
      - OpenCodeFree      : Local queue invoking the official `opencode run` CLI (no key needed)
#>

$script:Utf8NoBom = [System.Text.UTF8Encoding]::new($false)

function Import-DotEnvFile {
    param(
        [Parameter()][string]$EnvFilePath = ""
    )
    $result = [System.Collections.Hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ([string]::IsNullOrWhiteSpace($EnvFilePath) -or -not (Test-Path -LiteralPath $EnvFilePath -PathType Leaf)) {
        return $result
    }

    $lines = [System.IO.File]::ReadAllLines($EnvFilePath, [System.Text.Encoding]::UTF8)
    foreach ($rawLine in $lines) {
        $line = $rawLine.Trim()
        if ([string]::IsNullOrWhiteSpace($line) -or $line.StartsWith('#')) { continue }
        if ($line -match '^export\s+(.+)$') {
            $line = $Matches[1].Trim()
        }
        $eqIdx = $line.IndexOf('=')
        if ($eqIdx -le 0) { continue }

        $key = $line.Substring(0, $eqIdx).Trim()
        if ([string]::IsNullOrWhiteSpace($key) -or $key -notmatch '^[A-Za-z_][A-Za-z0-9_]*$') { continue }

        $val = $line.Substring($eqIdx + 1).Trim()
        if ($val.Length -ge 2 -and $val.StartsWith('"') -and $val.EndsWith('"')) {
            $inner = $val.Substring(1, $val.Length - 2)
            $inner = $inner.Replace('\"', '"').Replace('\\', '\').Replace('\n', "`n").Replace('\r', "`r")
            $val = $inner
        }
        elseif ($val.Length -ge 2 -and $val.StartsWith("'") -and $val.EndsWith("'")) {
            $val = $val.Substring(1, $val.Length - 2)
        }
        else {
            # Strip trailing inline comment preceded by whitespace for unquoted values
            $commentMatch = [regex]::Match($val, '\s+#.*$')
            if ($commentMatch.Success) {
                $val = $val.Substring(0, $commentMatch.Index).TrimEnd()
            }
        }

        $result[$key] = $val
        if (-not [string]::IsNullOrWhiteSpace($val) -and $key -match '(?i)(KEY|TOKEN|SECRET|PASSWORD)') {
            Register-SecretForScrubbing -SecretValue $val
        }
    }
    return $result
}

function Resolve-EnvFilePath {
    param(
        [Parameter()][string]$ConfiguredEnvFile = "",
        [Parameter()][string]$ScriptRoot = "",
        [Parameter()][string]$TargetPath = ""
    )
    if (-not [string]::IsNullOrWhiteSpace($ConfiguredEnvFile)) {
        return (Get-NormalizedPath -Path $ConfiguredEnvFile)
    }
    $candidates = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($ScriptRoot)) {
        $candidates.Add((Join-Path -Path $ScriptRoot -ChildPath ".env"))
    }
    if (-not [string]::IsNullOrWhiteSpace($TargetPath)) {
        $candidates.Add((Join-Path -Path $TargetPath -ChildPath ".env"))
    }
    foreach ($c in $candidates) {
        if (Test-Path -LiteralPath $c -PathType Leaf) { return (Get-NormalizedPath -Path $c) }
    }
    return ""
}

function Get-SecretValueFromMapOrEnv {
    param(
        [Parameter(Mandatory = $true)][string[]]$VarNames,
        [Parameter()][System.Collections.IDictionary]$DotEnvMap = $null
    )
    foreach ($name in $VarNames) {
        if ($null -ne $DotEnvMap -and $DotEnvMap.Contains($name)) {
            $v = [string]$DotEnvMap[$name]
            if (-not [string]::IsNullOrWhiteSpace($v)) {
                return [PSCustomObject]@{ Value = $v; Source = ".env:$name" }
            }
        }
        $envVal = [Environment]::GetEnvironmentVariable($name)
        if (-not [string]::IsNullOrWhiteSpace($envVal)) {
            return [PSCustomObject]@{ Value = $envVal; Source = "env:$name" }
        }
    }
    return [PSCustomObject]@{ Value = ""; Source = "" }
}

function Get-ConfigValueFromMapOrEnv {
    param(
        [Parameter(Mandatory = $true)][string[]]$VarNames,
        [Parameter()][System.Collections.IDictionary]$DotEnvMap = $null
    )
    return (Get-SecretValueFromMapOrEnv -VarNames $VarNames -DotEnvMap $DotEnvMap)
}

function Resolve-DatabaseFilePath {
    param(
        [Parameter()][string]$ConfiguredPath = "",
        [Parameter()][System.Collections.IDictionary]$DotEnvMap = $null,
        [Parameter(Mandatory = $true)][string]$FallbackDirectory
    )
    $rawPath = ""
    $source = "Default"
    if (-not [string]::IsNullOrWhiteSpace($ConfiguredPath)) {
        $rawPath = $ConfiguredPath.Trim()
        $source = "CliParam"
    }
    else {
        $envRes = Get-ConfigValueFromMapOrEnv -VarNames @("SMARTMEDIA_DATABASE_PATH") -DotEnvMap $DotEnvMap
        if (-not [string]::IsNullOrWhiteSpace($envRes.Value)) {
            $rawPath = $envRes.Value.Trim()
            $source = $envRes.Source
        }
        else {
            $rawPath = Join-Path -Path $FallbackDirectory -ChildPath ".smartmediasorter_db.json"
            $source = "Default"
        }
    }

    $endsWithSep = $rawPath.EndsWith('\') -or $rawPath.EndsWith('/')
    $isExistingDir = Test-Path -LiteralPath $rawPath -PathType Container
    $ext = [System.IO.Path]::GetExtension($rawPath)
    if ($endsWithSep -or $isExistingDir -or [string]::IsNullOrWhiteSpace($ext) -or $ext.ToLowerInvariant() -ne ".json") {
        if (-not $ext -or $endsWithSep -or $isExistingDir) {
            $rawPath = Join-Path -Path $rawPath -ChildPath ".smartmediasorter_db.json"
        }
    }

    return [PSCustomObject]@{
        Path   = (Get-NormalizedPath -Path $rawPath)
        Source = $source
    }
}

function Resolve-CloudApiKey {
    param(
        [Parameter(Mandatory = $true)][ValidateSet("GoogleFree", "GooglePaidBatch", "OpenCodeFree", "OpenCodePaidBatch")][string]$ProviderMode,
        [Parameter()][System.Collections.IDictionary]$DotEnvMap = $null
    )
    $res = switch ($ProviderMode) {
        "GoogleFree"        { Get-SecretValueFromMapOrEnv -VarNames @("GEMINI_FREE_API_KEY", "GEMINI_API_KEY") -DotEnvMap $DotEnvMap }
        "GooglePaidBatch"   { Get-SecretValueFromMapOrEnv -VarNames @("GEMINI_PAID_API_KEY", "GEMINI_API_KEY") -DotEnvMap $DotEnvMap }
        "OpenCodePaidBatch" { Get-SecretValueFromMapOrEnv -VarNames @("OPENCODE_API_KEY") -DotEnvMap $DotEnvMap }
        "OpenCodeFree"      { [PSCustomObject]@{ Value = ""; Source = "none (local opencode CLI)" } }
    }
    if (-not [string]::IsNullOrWhiteSpace($res.Value)) {
        Register-SecretForScrubbing -SecretValue $res.Value
    }
    return $res
}

function Get-DefaultCloudBatchModel {
    param(
        [Parameter(Mandatory = $true)][ValidateSet("GoogleFree", "GooglePaidBatch", "OpenCodeFree", "OpenCodePaidBatch")][string]$ProviderMode
    )
    switch ($ProviderMode) {
        "GoogleFree"        { return "gemini-3.5-flash-lite" }
        "GooglePaidBatch"   { return "gemini-3.5-flash-lite" }
        "OpenCodeFree"      { return "opencode/nemotron-3.5-super-vl-free" }
        "OpenCodePaidBatch" { return "claude-haiku-5-5" }
    }
}

function Get-OptionalJsonProperty {
    param(
        [AllowNull()][object]$Object,
        [Parameter(Mandatory = $true)][string]$PropertyName,
        [AllowNull()][object]$DefaultValue = $null
    )
    if ($null -eq $Object) { return $DefaultValue }
    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($PropertyName)) { return $Object[$PropertyName] }
        return $DefaultValue
    }
    if ($Object.PSObject.Properties.Match($PropertyName).Count -gt 0) {
        $val = $Object.$PropertyName
        if ($null -ne $val) { return $val }
    }
    return $DefaultValue
}

function ConvertFrom-JsonHashtable {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [System.Management.Automation.PSCustomObject]) {
        $ht = [ordered]@{}
        foreach ($p in $Value.PSObject.Properties) {
            $ht[$p.Name] = ConvertFrom-JsonHashtable -Value $p.Value
        }
        return $ht
    }
    if ($Value -is [System.Collections.IList] -and -not ($Value -is [string])) {
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($item in $Value) {
            $list.Add((ConvertFrom-JsonHashtable -Value $item))
        }
        return ,$list.ToArray()
    }
    return $Value
}

function New-EmptyBatchJobState {
    return [ordered]@{
        Version    = 1
        UpdatedUtc = [datetime]::UtcNow.ToString("o")
        Jobs       = [System.Collections.Generic.List[object]]::new()
    }
}

function Import-BatchJobState {
    param(
        [Parameter(Mandatory = $true)][string]$StatePath,
        [Parameter(Mandatory = $true)][string]$LogFile
    )
    $state = New-EmptyBatchJobState
    if (-not (Test-Path -LiteralPath $StatePath -PathType Leaf)) { return $state }
    try {
        $raw = [System.IO.File]::ReadAllText($StatePath, [System.Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($raw)) { return $state }
        $parsed = ConvertFrom-Json -InputObject $raw
        if ($null -eq $parsed) { return $state }
        $rawJobs = Get-OptionalJsonProperty -Object $parsed -PropertyName "Jobs" -DefaultValue @()
        foreach ($rj in @($rawJobs)) {
            if ($null -eq $rj) { continue }
            $jobDict = ConvertFrom-JsonHashtable -Value $rj
            if ($jobDict -is [System.Collections.IDictionary]) {
                $state["Jobs"].Add($jobDict)
            }
        }
    }
    catch {
        Write-SorterLog -Message "Failed to load batch job state '$StatePath': $(Protect-SecretText $_.Exception.Message). Starting empty state." -Level "WARN" -LogFile $LogFile
    }
    return $state
}

function Export-BatchJobState {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$State,
        [Parameter(Mandatory = $true)][string]$StatePath,
        [Parameter(Mandatory = $true)][string]$LogFile
    )
    try {
        $State["UpdatedUtc"] = [datetime]::UtcNow.ToString("o")
        $parentDir = Split-Path -Path $StatePath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            New-Item -Path $parentDir -ItemType Directory -Force -WhatIf:$false | Out-Null
        }
        $serializable = [ordered]@{
            Version    = 1
            UpdatedUtc = $State["UpdatedUtc"]
            Jobs       = @($State["Jobs"].ToArray())
        }
        $json = ConvertTo-Json -InputObject $serializable -Depth 12
        $tmpPath = "$StatePath.tmp.$PID"
        [System.IO.File]::WriteAllText($tmpPath, $json, $script:Utf8NoBom)
        Move-Item -LiteralPath $tmpPath -Destination $StatePath -Force -WhatIf:$false
    }
    catch {
        Write-SorterLog -Message "Failed to save batch job state '$StatePath': $(Protect-SecretText $_.Exception.Message)" -Level "WARN" -LogFile $LogFile
    }
}

function Get-HttpErrorDetails {
    param([Parameter(Mandatory = $true)][System.Management.Automation.ErrorRecord]$ErrorRecord)
    $statusCode = 0
    $retryAfterSeconds = 0
    $bodyText = ""

    $ex = $ErrorRecord.Exception
    if ($null -ne $ex.PSObject.Properties["Response"] -and $null -ne $ex.Response) {
        try { $statusCode = [int]$ex.Response.StatusCode } catch { }
        try {
            if ($null -ne $ex.Response.Headers) {
                $raHeader = $null
                if ($ex.Response.Headers.PSObject.Methods.Match("TryGetValues").Count -gt 0) {
                    $vals = $null
                    if ($ex.Response.Headers.TryGetValues("Retry-After", [ref]$vals)) {
                        $raHeader = @($vals) | Select-Object -First 1
                    }
                }
                elseif ($null -ne $ex.Response.Headers["Retry-After"]) {
                    $raHeader = [string]$ex.Response.Headers["Retry-After"]
                }
                if (-not [string]::IsNullOrWhiteSpace([string]$raHeader)) {
                    $parsedInt = 0
                    if ([int]::TryParse(([string]$raHeader).Trim(), [ref]$parsedInt)) {
                        $retryAfterSeconds = [Math]::Max(1, $parsedInt)
                    }
                }
            }
        } catch { }
    }
    if ($null -ne $ErrorRecord.ErrorDetails -and -not [string]::IsNullOrWhiteSpace($ErrorRecord.ErrorDetails.Message)) {
        $bodyText = $ErrorRecord.ErrorDetails.Message
    }
    $combinedMsg = Protect-SecretText -Text ("{0} {1}" -f $ex.Message, $bodyText).Trim()
    if ($statusCode -eq 0 -and $combinedMsg -match '\b(400|401|402|403|404|409|413|429|500|502|503|504)\b') {
        $statusCode = [int]$Matches[1]
    }
    return [PSCustomObject]@{
        StatusCode        = $statusCode
        RetryAfterSeconds = $retryAfterSeconds
        BodyText          = (Protect-SecretText -Text $bodyText)
        Message           = $combinedMsg
    }
}

function Get-MimeTypeImageExtension {
    param([Parameter()][string]$MimeType = "image/jpeg")
    switch ($MimeType.ToLowerInvariant()) {
        "image/png"  { return ".png" }
        "image/webp" { return ".webp" }
        "image/gif"  { return ".gif" }
        "image/bmp"  { return ".bmp" }
        default      { return ".jpg" }
    }
}

function New-GeminiGenerateContentRequestBody {
    param(
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter()][string]$ThinkingLevel = "low",
        [Parameter(Mandatory = $true)][string]$PromptText,
        [Parameter(Mandatory = $true)][string]$ImageBase64,
        [Parameter(Mandatory = $true)][string]$MimeType
    )
    $genConfig = [ordered]@{
        maxOutputTokens  = 512
        responseMimeType = "application/json"
        responseSchema   = [ordered]@{
            type       = "OBJECT"
            properties = [ordered]@{
                scene = [ordered]@{ type = "STRING" }
                tags  = [ordered]@{ type = "ARRAY"; items = [ordered]@{ type = "STRING" } }
            }
            required   = @("scene", "tags")
        }
    }
    $mLower = $ModelName.ToLowerInvariant()
    # Gemini 4 and 3.6+ ignore sampling parameters like temperature and support thinkingConfig
    if ($mLower -notmatch 'gemini-4|gemini-3\.[6-9]') {
        $genConfig["temperature"] = 0.1
    }
    if ($mLower -like "*gemini-4*" -or $mLower -like "*gemini-3*") {
        $genConfig["thinkingConfig"] = [ordered]@{ thinkingLevel = $ThinkingLevel.ToLowerInvariant() }
    }
    return [ordered]@{
        contents = @(
            [ordered]@{
                role  = "user"
                parts = @(
                    [ordered]@{ text = $PromptText },
                    [ordered]@{ inlineData = [ordered]@{ mimeType = $MimeType; data = $ImageBase64 } }
                )
            }
        )
        generationConfig = $genConfig
    }
}

function Invoke-GeminiFileUpload {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string]$DisplayName,
        [Parameter()][string]$MimeType = "application/jsonl",
        [Parameter()][int]$TimeoutSeconds = 300
    )
    $fileBytes = [System.IO.File]::ReadAllBytes($FilePath)
    $startUri = "$($ApiBaseUrl.TrimEnd('/'))/upload/v1beta/files"
    $startHeaders = @{
        "x-goog-api-key"                      = $ApiKey
        "X-Goog-Upload-Protocol"              = "resumable"
        "X-Goog-Upload-Command"               = "start"
        "X-Goog-Upload-Header-Content-Length" = [string]$fileBytes.Length
        "X-Goog-Upload-Header-Content-Type"   = $MimeType
        "Content-Type"                        = "application/json"
    }
    $metaBody = ConvertTo-Json -InputObject ([ordered]@{
        file = [ordered]@{ display_name = $DisplayName }
    }) -Compress

    $startResp = Invoke-WebRequest -Uri $startUri -Method Post -Headers $startHeaders -Body $metaBody -TimeoutSec $TimeoutSeconds
    $uploadUrl = ""
    foreach ($hdrKey in $startResp.Headers.Keys) {
        if ($hdrKey -ieq "x-goog-upload-url") {
            $uploadUrl = (@($startResp.Headers[$hdrKey]) | Select-Object -First 1)
            break
        }
    }
    if ([string]::IsNullOrWhiteSpace($uploadUrl)) {
        throw "Gemini Files API did not return an 'x-goog-upload-url' header."
    }

    $uploadHeaders = @{
        "x-goog-api-key"        = $ApiKey
        "X-Goog-Upload-Command" = "upload, finalize"
        "X-Goog-Upload-Offset"  = "0"
    }
    $finalResp = Invoke-RestMethod -Uri $uploadUrl -Method Post -Headers $uploadHeaders -Body $fileBytes -ContentType $MimeType -TimeoutSec $TimeoutSeconds
    $fileObj = Get-OptionalJsonProperty -Object $finalResp -PropertyName "file" -DefaultValue $finalResp
    $fileName = [string](Get-OptionalJsonProperty -Object $fileObj -PropertyName "name" -DefaultValue "")
    if ([string]::IsNullOrWhiteSpace($fileName)) {
        throw "Gemini Files API finalize response did not include file.name."
    }
    return $fileName
}

function Normalize-GeminiBatchState {
    param([AllowEmptyString()][string]$RawState, [bool]$IsDone = $false, [bool]$HasError = $false)
    switch ($RawState.ToUpperInvariant()) {
        "JOB_STATE_PENDING"   { return "Pending" }
        "BATCH_STATE_PENDING" { return "Pending" }
        "JOB_STATE_RUNNING"   { return "Running" }
        "BATCH_STATE_RUNNING" { return "Running" }
        "JOB_STATE_SUCCEEDED" { return "Succeeded" }
        "BATCH_STATE_SUCCEEDED" { return "Succeeded" }
        "JOB_STATE_FAILED"    { return "Failed" }
        "BATCH_STATE_FAILED"  { return "Failed" }
        "JOB_STATE_CANCELLED" { return "Cancelled" }
        "BATCH_STATE_CANCELLED" { return "Cancelled" }
        "JOB_STATE_EXPIRED"   { return "Expired" }
        "BATCH_STATE_EXPIRED" { return "Expired" }
        default {
            if ($HasError) { return "Failed" }
            if ($IsDone)   { return "Succeeded" }
            return "Running"
        }
    }
}

function Submit-GeminiPaidBatchJob {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][object[]]$BatchItems,
        [Parameter()][string]$ThinkingLevel = "low",
        [Parameter()][string]$DisplayName = "smartmediasorter-batch",
        [Parameter()][long]$UseInlineThresholdBytes = 15728640,
        [Parameter()][switch]$ForceFileUpload,
        [Parameter()][int]$TimeoutSeconds = 300
    )
    if ($BatchItems.Count -eq 0) { throw "Cannot submit an empty Gemini batch job." }

    $inlineEntries = [System.Collections.Generic.List[object]]::new()
    $jsonlSb = [System.Text.StringBuilder]::new()
    foreach ($item in $BatchItems) {
        $reqBody = New-GeminiGenerateContentRequestBody -ModelName $ModelName -ThinkingLevel $ThinkingLevel `
            -PromptText $item.PromptText -ImageBase64 $item.ImageBase64 -MimeType $item.MimeType
        $inlineEntries.Add([ordered]@{
            request  = $reqBody
            metadata = [ordered]@{ key = [string]$item.CustomId }
        })
        $jsonlLine = ConvertTo-Json -InputObject ([ordered]@{
            key     = [string]$item.CustomId
            request = $reqBody
        }) -Depth 12 -Compress
        [void]$jsonlSb.AppendLine($jsonlLine)
    }

    $inlinePayloadObj = [ordered]@{
        batch = [ordered]@{
            display_name = $DisplayName
            input_config = [ordered]@{
                requests = [ordered]@{
                    requests = @($inlineEntries.ToArray())
                }
            }
        }
    }
    $inlineJson = ConvertTo-Json -InputObject $inlinePayloadObj -Depth 14 -Compress
    $inlineByteCount = $script:Utf8NoBom.GetByteCount($inlineJson)

    $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1beta/models/${ModelName}:batchGenerateContent"
    $headers = @{ "x-goog-api-key" = $ApiKey; "Content-Type" = "application/json" }
    $inputFileName = ""
    $submitMode = "Inline"

    if (-not $ForceFileUpload -and $inlineByteCount -lt $UseInlineThresholdBytes) {
        $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $inlineJson -TimeoutSec $TimeoutSeconds
    }
    else {
        $submitMode = "FileUpload"
        $tmpJsonl = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("sms_gemini_batch_{0}.jsonl" -f ([guid]::NewGuid().ToString("N")))
        try {
            [System.IO.File]::WriteAllText($tmpJsonl, $jsonlSb.ToString(), $script:Utf8NoBom)
            $inputFileName = Invoke-GeminiFileUpload -ApiBaseUrl $ApiBaseUrl -ApiKey $ApiKey -FilePath $tmpJsonl `
                -DisplayName "$DisplayName.jsonl" -MimeType "application/jsonl" -TimeoutSeconds $TimeoutSeconds
        }
        finally {
            if (Test-Path -LiteralPath $tmpJsonl) { Remove-Item -LiteralPath $tmpJsonl -Force -ErrorAction SilentlyContinue }
        }
        $filePayloadJson = ConvertTo-Json -InputObject ([ordered]@{
            batch = [ordered]@{
                display_name = $DisplayName
                input_config = [ordered]@{
                    file_name = $inputFileName
                }
            }
        }) -Depth 8 -Compress
        $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $filePayloadJson -TimeoutSec $TimeoutSeconds
    }

    $remoteName = [string](Get-OptionalJsonProperty -Object $resp -PropertyName "name" -DefaultValue "")
    if ([string]::IsNullOrWhiteSpace($remoteName)) {
        throw "Gemini batchGenerateContent response did not contain a job 'name'."
    }
    $metaObj = Get-OptionalJsonProperty -Object $resp -PropertyName "metadata" -DefaultValue $null
    $rawState = [string](Get-OptionalJsonProperty -Object $metaObj -PropertyName "state" -DefaultValue (Get-OptionalJsonProperty -Object $resp -PropertyName "state" -DefaultValue "JOB_STATE_PENDING"))
    $isDone = [bool](Get-OptionalJsonProperty -Object $resp -PropertyName "done" -DefaultValue $false)

    return [PSCustomObject]@{
        RemoteJobName = $remoteName
        InputFileName = $inputFileName
        SubmitMode    = $submitMode
        State         = (Normalize-GeminiBatchState -RawState $rawState -IsDone $isDone)
        RawState      = $rawState
        RawResponse   = $resp
    }
}

function Get-GeminiPaidBatchJobStatus {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][string]$RemoteJobName,
        [Parameter()][int]$TimeoutSeconds = 120
    )
    $cleanName = $RemoteJobName.TrimStart('/')
    $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1beta/$cleanName"
    $resp = Invoke-RestMethod -Uri $uri -Method Get -Headers @{ "x-goog-api-key" = $ApiKey } -TimeoutSec $TimeoutSeconds

    $metaObj = Get-OptionalJsonProperty -Object $resp -PropertyName "metadata" -DefaultValue $null
    $errObj  = Get-OptionalJsonProperty -Object $resp -PropertyName "error" -DefaultValue $null
    $isDone  = [bool](Get-OptionalJsonProperty -Object $resp -PropertyName "done" -DefaultValue $false)
    $rawState = [string](Get-OptionalJsonProperty -Object $metaObj -PropertyName "state" -DefaultValue (Get-OptionalJsonProperty -Object $resp -PropertyName "state" -DefaultValue ""))
    $normState = Normalize-GeminiBatchState -RawState $rawState -IsDone $isDone -HasError ($null -ne $errObj)

    $responseObj = Get-OptionalJsonProperty -Object $resp -PropertyName "response" -DefaultValue $null
    $destObj     = Get-OptionalJsonProperty -Object $resp -PropertyName "dest" -DefaultValue $null
    if ($null -eq $destObj) { $destObj = Get-OptionalJsonProperty -Object $metaObj -PropertyName "output" -DefaultValue $null }

    $responsesFile = [string](Get-OptionalJsonProperty -Object $responseObj -PropertyName "responsesFile" -DefaultValue "")
    if ([string]::IsNullOrWhiteSpace($responsesFile)) {
        $responsesFile = [string](Get-OptionalJsonProperty -Object $destObj -PropertyName "responsesFile" -DefaultValue "")
    }
    if ([string]::IsNullOrWhiteSpace($responsesFile)) {
        $responsesFile = [string](Get-OptionalJsonProperty -Object $destObj -PropertyName "fileName" -DefaultValue "")
    }
    if ([string]::IsNullOrWhiteSpace($responsesFile)) {
        $responsesFile = [string](Get-OptionalJsonProperty -Object $destObj -PropertyName "file_name" -DefaultValue "")
    }

    $inlinedObj = Get-OptionalJsonProperty -Object $responseObj -PropertyName "inlinedResponses" -DefaultValue $null
    if ($null -eq $inlinedObj) {
        $inlinedObj = Get-OptionalJsonProperty -Object $destObj -PropertyName "inlinedResponses" -DefaultValue $null
    }
    $inlinedList = $null
    if ($null -ne $inlinedObj) {
        $nested = Get-OptionalJsonProperty -Object $inlinedObj -PropertyName "inlinedResponses" -DefaultValue $null
        if ($null -ne $nested) { $inlinedList = @($nested) }
        elseif ($inlinedObj -is [System.Collections.IList]) { $inlinedList = @($inlinedObj) }
        else { $inlinedList = @($inlinedObj) }
    }

    $errorMsg = ""
    if ($null -ne $errObj) {
        $errorMsg = Protect-SecretText -Text ([string](Get-OptionalJsonProperty -Object $errObj -PropertyName "message" -DefaultValue (ConvertTo-Json -InputObject $errObj -Compress)))
    }

    return [PSCustomObject]@{
        RemoteJobName    = $cleanName
        State            = $normState
        RawState         = $rawState
        ResponsesFile    = $responsesFile
        InlinedResponses = $inlinedList
        ErrorMessage     = $errorMsg
        CostUsd          = $null
        RawResponse      = $resp
    }
}

function ConvertFrom-GeminiGenerateContentResponse {
    param(
        [Parameter()][string]$CustomId = "",
        [AllowNull()][object]$ResponseObj = $null,
        [AllowNull()][object]$ErrorObj = $null
    )
    if ($null -ne $ErrorObj) {
        $errTxt = [string](Get-OptionalJsonProperty -Object $ErrorObj -PropertyName "message" -DefaultValue (ConvertTo-Json -InputObject $ErrorObj -Compress))
        return [PSCustomObject]@{
            CustomId = $CustomId; Tags = @(); PromptTokens = [long]0; CachedTokens = [long]0
            CandidatesTokens = [long]0; ThoughtsTokens = [long]0; CostUsd = $null; Error = (Protect-SecretText -Text $errTxt)
        }
    }
    $rawText = ""
    $candidates = Get-OptionalJsonProperty -Object $ResponseObj -PropertyName "candidates" -DefaultValue @()
    foreach ($c in @($candidates)) {
        $content = Get-OptionalJsonProperty -Object $c -PropertyName "content" -DefaultValue $null
        $parts = Get-OptionalJsonProperty -Object $content -PropertyName "parts" -DefaultValue @()
        foreach ($p in @($parts)) {
            $t = [string](Get-OptionalJsonProperty -Object $p -PropertyName "text" -DefaultValue "")
            if (-not [string]::IsNullOrWhiteSpace($t)) { $rawText += $t }
        }
        if (-not [string]::IsNullOrWhiteSpace($rawText)) { break }
    }
    $u = Get-OptionalJsonProperty -Object $ResponseObj -PropertyName "usageMetadata" -DefaultValue $null
    return [PSCustomObject]@{
        CustomId         = $CustomId
        Tags             = @(Parse-TagsFromModelResponseText -RawText $rawText)
        PromptTokens     = [long](Get-OptionalJsonProperty -Object $u -PropertyName "promptTokenCount" -DefaultValue 0)
        CachedTokens     = [long](Get-OptionalJsonProperty -Object $u -PropertyName "cachedContentTokenCount" -DefaultValue 0)
        CandidatesTokens = [long](Get-OptionalJsonProperty -Object $u -PropertyName "candidatesTokenCount" -DefaultValue 0)
        ThoughtsTokens   = [long](Get-OptionalJsonProperty -Object $u -PropertyName "thoughtsTokenCount" -DefaultValue 0)
        CostUsd          = $null
        Error            = ""
    }
}

function Get-GeminiPaidBatchJobResults {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][object]$JobStatusObj,
        [Parameter()][object[]]$SubmittedItems = @(),
        [Parameter()][int]$TimeoutSeconds = 300
    )
    $results = [System.Collections.Generic.List[object]]::new()

    if (-not [string]::IsNullOrWhiteSpace($JobStatusObj.ResponsesFile)) {
        $fileRef = $JobStatusObj.ResponsesFile.TrimStart('/')
        $dlUri = "$($ApiBaseUrl.TrimEnd('/'))/download/v1beta/${fileRef}:download?alt=media"
        $dlResp = Invoke-WebRequest -Uri $dlUri -Method Get -Headers @{ "x-goog-api-key" = $ApiKey } -TimeoutSec $TimeoutSeconds
        $rawContent = if ($dlResp.Content -is [byte[]]) { [System.Text.Encoding]::UTF8.GetString($dlResp.Content) } else { [string]$dlResp.Content }

        $lineIdx = 0
        foreach ($line in ($rawContent -split '\r?\n')) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            $row = ConvertFrom-Json -InputObject $line
            $rowKey = [string](Get-OptionalJsonProperty -Object $row -PropertyName "key" -DefaultValue "")
            if ([string]::IsNullOrWhiteSpace($rowKey)) {
                $meta = Get-OptionalJsonProperty -Object $row -PropertyName "metadata" -DefaultValue $null
                $rowKey = [string](Get-OptionalJsonProperty -Object $meta -PropertyName "key" -DefaultValue "")
            }
            if ([string]::IsNullOrWhiteSpace($rowKey) -and $lineIdx -lt $SubmittedItems.Count) {
                $rowKey = [string]$SubmittedItems[$lineIdx]["CustomId"]
            }
            $rowResp = Get-OptionalJsonProperty -Object $row -PropertyName "response" -DefaultValue $null
            $rowErr  = Get-OptionalJsonProperty -Object $row -PropertyName "error" -DefaultValue (Get-OptionalJsonProperty -Object $row -PropertyName "status" -DefaultValue $null)
            if ($null -ne $rowResp) { $rowErr = $null }
            $results.Add((ConvertFrom-GeminiGenerateContentResponse -CustomId $rowKey -ResponseObj $rowResp -ErrorObj $rowErr))
            $lineIdx++
        }
        return ,$results.ToArray()
    }

    if ($null -ne $JobStatusObj.InlinedResponses) {
        $idx = 0
        foreach ($item in @($JobStatusObj.InlinedResponses)) {
            $meta = Get-OptionalJsonProperty -Object $item -PropertyName "metadata" -DefaultValue $null
            $rowKey = [string](Get-OptionalJsonProperty -Object $meta -PropertyName "key" -DefaultValue "")
            if ([string]::IsNullOrWhiteSpace($rowKey) -and $idx -lt $SubmittedItems.Count) {
                $rowKey = [string]$SubmittedItems[$idx]["CustomId"]
            }
            $rowResp = Get-OptionalJsonProperty -Object $item -PropertyName "response" -DefaultValue $null
            $rowErr  = Get-OptionalJsonProperty -Object $item -PropertyName "error" -DefaultValue $null
            $results.Add((ConvertFrom-GeminiGenerateContentResponse -CustomId $rowKey -ResponseObj $rowResp -ErrorObj $rowErr))
            $idx++
        }
    }
    return ,$results.ToArray()
}

function Stop-GeminiPaidBatchJob {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][string]$RemoteJobName,
        [Parameter()][int]$TimeoutSeconds = 60
    )
    $cleanName = $RemoteJobName.TrimStart('/')
    $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1beta/${cleanName}:cancel"
    return (Invoke-RestMethod -Uri $uri -Method Post -Headers @{ "x-goog-api-key" = $ApiKey; "Content-Type" = "application/json" } -Body '{}' -TimeoutSec $TimeoutSeconds)
}

function Normalize-OpenCodeBatchState {
    param([AllowEmptyString()][string]$RawState)
    switch ($RawState.ToLowerInvariant()) {
        "validating"  { return "Running" }
        "in_progress" { return "Running" }
        "finalizing"  { return "Running" }
        "completed"   { return "Succeeded" }
        "failed"      { return "Failed" }
        "cancelling"  { return "Cancelled" }
        "cancelled"   { return "Cancelled" }
        "expired"     { return "Expired" }
        default       { return "Running" }
    }
}

function Submit-OpenCodePaidBatchJob {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][object[]]$BatchItems,
        [Parameter()][int]$MaxOutputTokens = 384,
        [Parameter()][int]$TimeoutSeconds = 300
    )
    if ($BatchItems.Count -eq 0) { throw "Cannot submit an empty OpenCode batch job." }

    $requestsList = [System.Collections.Generic.List[object]]::new()
    foreach ($item in $BatchItems) {
        $requestsList.Add([ordered]@{
            custom_id = [string]$item.CustomId
            body      = [ordered]@{
                max_tokens            = $MaxOutputTokens
                max_completion_tokens = $MaxOutputTokens
                temperature           = 0.1
                response_format       = [ordered]@{ type = "json_object" }
                messages              = @(
                    [ordered]@{
                        role    = "user"
                        content = @(
                            [ordered]@{ type = "text"; text = [string]$item.PromptText },
                            [ordered]@{ type = "image_url"; image_url = [ordered]@{ url = "data:$($item.MimeType);base64,$($item.ImageBase64)" } }
                        )
                    }
                )
            }
        })
    }

    $payloadObj = [ordered]@{
        endpoint          = "/v1/chat/completions"
        model             = $ModelName
        completion_window = "24h"
        requests          = @($requestsList.ToArray())
    }
    $bodyJson = ConvertTo-Json -InputObject $payloadObj -Depth 14 -Compress
    $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1/batches"
    $headers = @{
        "Authorization" = "Bearer $ApiKey"
        "Content-Type"  = "application/json"
    }
    $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $bodyJson -TimeoutSec $TimeoutSeconds
    $batchId = [string](Get-OptionalJsonProperty -Object $resp -PropertyName "id" -DefaultValue "")
    if ([string]::IsNullOrWhiteSpace($batchId)) {
        throw "OpenCode Batch API did not return a batch 'id'."
    }
    $rawState = [string](Get-OptionalJsonProperty -Object $resp -PropertyName "status" -DefaultValue "validating")
    return [PSCustomObject]@{
        RemoteJobName = $batchId
        InputFileName = ""
        SubmitMode    = "OpenCodeBatch"
        State         = (Normalize-OpenCodeBatchState -RawState $rawState)
        RawState      = $rawState
        RawResponse   = $resp
    }
}

function Get-OpenCodePaidBatchJobStatus {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][string]$BatchId,
        [Parameter()][int]$TimeoutSeconds = 120
    )
    $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1/batches/$BatchId"
    $resp = Invoke-RestMethod -Uri $uri -Method Get -Headers @{ "Authorization" = "Bearer $ApiKey" } -TimeoutSec $TimeoutSeconds
    $rawState = [string](Get-OptionalJsonProperty -Object $resp -PropertyName "status" -DefaultValue "in_progress")
    $errObj = Get-OptionalJsonProperty -Object $resp -PropertyName "error" -DefaultValue $null
    $errorMsg = ""
    if ($null -ne $errObj) {
        $errorMsg = Protect-SecretText -Text ([string](Get-OptionalJsonProperty -Object $errObj -PropertyName "message" -DefaultValue (ConvertTo-Json -InputObject $errObj -Compress)))
    }
    $usageObj = Get-OptionalJsonProperty -Object $resp -PropertyName "usage" -DefaultValue $null
    $costVal = Get-OptionalJsonProperty -Object $usageObj -PropertyName "cost" -DefaultValue $null
    $costUsd = if ($null -ne $costVal) { [decimal]$costVal } else { $null }

    return [PSCustomObject]@{
        RemoteJobName    = $BatchId
        State            = (Normalize-OpenCodeBatchState -RawState $rawState)
        RawState         = $rawState
        ResponsesFile    = ""
        InlinedResponses = $null
        ErrorMessage     = $errorMsg
        CostUsd          = $costUsd
        RawResponse      = $resp
    }
}

function Get-OpenCodePaidBatchJobResults {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][string]$BatchId,
        [Parameter()][int]$PageSize = 500,
        [Parameter()][int]$TimeoutSeconds = 180
    )
    $results = [System.Collections.Generic.List[object]]::new()
    $cursor = ""
    $headers = @{ "Authorization" = "Bearer $ApiKey" }

    while ($true) {
        $qs = "limit=$PageSize"
        if (-not [string]::IsNullOrWhiteSpace($cursor)) {
            $qs += "&cursor=$([Uri]::EscapeDataString($cursor))"
        }
        $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1/batches/$BatchId/results?$qs"
        $page = Invoke-RestMethod -Uri $uri -Method Get -Headers $headers -TimeoutSec $TimeoutSeconds
        $rows = Get-OptionalJsonProperty -Object $page -PropertyName "data" -DefaultValue @()
        foreach ($row in @($rows)) {
            $customId = [string](Get-OptionalJsonProperty -Object $row -PropertyName "custom_id" -DefaultValue "")
            $rowErr = Get-OptionalJsonProperty -Object $row -PropertyName "error" -DefaultValue $null
            if ($null -ne $rowErr) {
                $errMsg = [string](Get-OptionalJsonProperty -Object $rowErr -PropertyName "message" -DefaultValue (ConvertTo-Json -InputObject $rowErr -Compress))
                $results.Add([PSCustomObject]@{
                    CustomId = $customId; Tags = @(); PromptTokens = [long]0; CachedTokens = [long]0
                    CandidatesTokens = [long]0; ThoughtsTokens = [long]0; CostUsd = $null; Error = (Protect-SecretText -Text $errMsg)
                })
                continue
            }

            $respBody = Get-OptionalJsonProperty -Object $row -PropertyName "response" -DefaultValue $null
            $rawText = ""
            # OpenAI Chat Completions shape
            $choices = Get-OptionalJsonProperty -Object $respBody -PropertyName "choices" -DefaultValue $null
            if ($null -ne $choices -and @($choices).Count -gt 0) {
                $msg = Get-OptionalJsonProperty -Object (@($choices)[0]) -PropertyName "message" -DefaultValue $null
                $msgContent = Get-OptionalJsonProperty -Object $msg -PropertyName "content" -DefaultValue ""
                if ($msgContent -is [string]) { $rawText = $msgContent }
                elseif ($msgContent -is [System.Collections.IList]) {
                    foreach ($part in $msgContent) {
                        $rawText += [string](Get-OptionalJsonProperty -Object $part -PropertyName "text" -DefaultValue "")
                    }
                }
            }
            # Anthropic Messages fallback shape
            if ([string]::IsNullOrWhiteSpace($rawText)) {
                $contentBlocks = Get-OptionalJsonProperty -Object $respBody -PropertyName "content" -DefaultValue $null
                if ($null -ne $contentBlocks) {
                    foreach ($blk in @($contentBlocks)) {
                        $t = [string](Get-OptionalJsonProperty -Object $blk -PropertyName "text" -DefaultValue "")
                        if (-not [string]::IsNullOrWhiteSpace($t)) { $rawText += $t }
                    }
                }
            }

            $usage = Get-OptionalJsonProperty -Object $respBody -PropertyName "usage" -DefaultValue $null
            $inTok = [long](Get-OptionalJsonProperty -Object $usage -PropertyName "prompt_tokens" -DefaultValue (Get-OptionalJsonProperty -Object $usage -PropertyName "input_tokens" -DefaultValue 0))
            $outTok = [long](Get-OptionalJsonProperty -Object $usage -PropertyName "completion_tokens" -DefaultValue (Get-OptionalJsonProperty -Object $usage -PropertyName "output_tokens" -DefaultValue 0))
            $costVal = Get-OptionalJsonProperty -Object $usage -PropertyName "cost" -DefaultValue $null

            $results.Add([PSCustomObject]@{
                CustomId         = $customId
                Tags             = @(Parse-TagsFromModelResponseText -RawText $rawText)
                PromptTokens     = $inTok
                CachedTokens     = [long]0
                CandidatesTokens = $outTok
                ThoughtsTokens   = [long]0
                CostUsd          = $(if ($null -ne $costVal) { [decimal]$costVal } else { $null })
                Error            = ""
            })
        }

        $hasMore = [bool](Get-OptionalJsonProperty -Object $page -PropertyName "has_more" -DefaultValue $false)
        $nextCursor = [string](Get-OptionalJsonProperty -Object $page -PropertyName "next_cursor" -DefaultValue "")
        if (-not $hasMore -or [string]::IsNullOrWhiteSpace($nextCursor)) { break }
        $cursor = $nextCursor
    }
    return ,$results.ToArray()
}

function Stop-OpenCodePaidBatchJob {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter(Mandatory = $true)][string]$BatchId,
        [Parameter()][int]$TimeoutSeconds = 60
    )
    $uri = "$($ApiBaseUrl.TrimEnd('/'))/v1/batches/$BatchId/cancel"
    return (Invoke-RestMethod -Uri $uri -Method Post -Headers @{ "Authorization" = "Bearer $ApiKey" } -TimeoutSec $TimeoutSeconds)
}

function Invoke-GoogleFreeQueuedItem {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl,
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][string]$ApiKey,
        [Parameter()][string]$ThinkingLevel = "low",
        [Parameter(Mandatory = $true)][string]$PromptText,
        [Parameter(Mandatory = $true)][string]$ImageBase64,
        [Parameter(Mandatory = $true)][string]$MimeType,
        [Parameter()][int]$MaxRetries = 4,
        [Parameter()][int]$TimeoutSeconds = 120,
        [Parameter()][string]$LogFile = ""
    )
    $attempt = 0
    while ($true) {
        $attempt++
        try {
            $res = Invoke-GeminiVisionTagging -ApiBaseUrl $ApiBaseUrl -ModelName $ModelName -ApiKey $ApiKey `
                -ThinkingLevel $ThinkingLevel -PromptText $PromptText -ImageBase64 $ImageBase64 -MimeType $MimeType -TimeoutSeconds $TimeoutSeconds
            return [PSCustomObject]@{
                Success        = $true
                Tags           = $res.Tags
                PromptTokens   = $res.PromptTokens
                CachedTokens   = $res.CachedTokens
                CandidatesTokens = $res.CandidatesTokens
                ThoughtsTokens = $res.ThoughtsTokens
                ProviderLabel  = "GeminiFree:$ModelName"
                QuotaExhausted = $false
                Error          = ""
            }
        }
        catch {
            $errInfo = Get-HttpErrorDetails -ErrorRecord $_
            $isDailyQuota = ($errInfo.StatusCode -eq 429 -and $errInfo.Message -match '(?i)(per.?day|daily|quota exceeded.*day|RPD)')
            if ($isDailyQuota) {
                return [PSCustomObject]@{
                    Success = $false; Tags = @(); PromptTokens = [long]0; CachedTokens = [long]0
                    CandidatesTokens = [long]0; ThoughtsTokens = [long]0; ProviderLabel = "GeminiFree:$ModelName"
                    QuotaExhausted = $true; Error = $errInfo.Message
                }
            }
            if (($errInfo.StatusCode -in @(429, 503)) -and $attempt -le $MaxRetries) {
                $waitSec = if ($errInfo.RetryAfterSeconds -gt 0) {
                    $errInfo.RetryAfterSeconds
                }
                else {
                    [Math]::Min(120, [int](10 * [Math]::Pow(2, $attempt - 1)))
                }
                if (-not [string]::IsNullOrWhiteSpace($LogFile)) {
                    Write-SorterLog -Message "GoogleFree HTTP $($errInfo.StatusCode) (attempt $attempt/$MaxRetries). Waiting ${waitSec}s before retry..." -Level "WARN" -LogFile $LogFile
                }
                Start-Sleep -Seconds $waitSec
                continue
            }
            return [PSCustomObject]@{
                Success = $false; Tags = @(); PromptTokens = [long]0; CachedTokens = [long]0
                CandidatesTokens = [long]0; ThoughtsTokens = [long]0; ProviderLabel = "GeminiFree:$ModelName"
                QuotaExhausted = ($errInfo.StatusCode -eq 429); Error = $errInfo.Message
            }
        }
    }
}

function Resolve-OpenCodeCliBinary {
    param([Parameter()][string]$ConfiguredPath = "opencode")
    if ([string]::IsNullOrWhiteSpace($ConfiguredPath)) { $ConfiguredPath = "opencode" }
    $cmd = Get-Command -Name $ConfiguredPath -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($null -ne $cmd) { return $cmd.Source }
    if (Test-Path -LiteralPath $ConfiguredPath -PathType Leaf) { return (Resolve-Path -LiteralPath $ConfiguredPath).Path }
    return $null
}

function Extract-TextFromOpenCodeCliOutput {
    param([AllowEmptyString()][string]$RawOutput)
    if ([string]::IsNullOrWhiteSpace($RawOutput)) { return "" }
    $sb = [System.Text.StringBuilder]::new()
    $parsedAnyJson = $false

    foreach ($line in ($RawOutput -split '\r?\n')) {
        $trimmed = $line.Trim()
        if ([string]::IsNullOrWhiteSpace($trimmed)) { continue }
        if ($trimmed.StartsWith('{') -and $trimmed.EndsWith('}')) {
            try {
                $ev = ConvertFrom-Json -InputObject $trimmed -ErrorAction Stop
                $parsedAnyJson = $true
                $part = Get-OptionalJsonProperty -Object $ev -PropertyName "part" -DefaultValue $null
                $partText = [string](Get-OptionalJsonProperty -Object $part -PropertyName "text" -DefaultValue "")
                if (-not [string]::IsNullOrWhiteSpace($partText)) { [void]$sb.AppendLine($partText); continue }
                $directText = [string](Get-OptionalJsonProperty -Object $ev -PropertyName "text" -DefaultValue "")
                if (-not [string]::IsNullOrWhiteSpace($directText)) { [void]$sb.AppendLine($directText); continue }
                $content = Get-OptionalJsonProperty -Object $ev -PropertyName "content" -DefaultValue $null
                if ($content -is [string] -and -not [string]::IsNullOrWhiteSpace($content)) { [void]$sb.AppendLine($content); continue }
                # Handle direct {"scene": ..., "tags": [...]} JSON line
                $tagsProp = Get-OptionalJsonProperty -Object $ev -PropertyName "tags" -DefaultValue $null
                if ($null -ne $tagsProp) { [void]$sb.AppendLine($trimmed); continue }
            }
            catch {
                # Not valid JSON event line
            }
        }
    }
    if ($parsedAnyJson -and $sb.Length -gt 0) {
        return $sb.ToString().Trim()
    }
    return $RawOutput.Trim()
}

function Invoke-OpenCodeFreeCliTagging {
    param(
        [Parameter(Mandatory = $true)][string]$CliBinary,
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][string]$PromptText,
        [Parameter(Mandatory = $true)][string]$ImageBase64,
        [Parameter()][string]$MimeType = "image/jpeg",
        [Parameter()][int]$TimeoutSeconds = 180
    )
    $effectiveModel = if ($ModelName.Contains('/')) { $ModelName } else { "opencode/$ModelName" }
    $ext = Get-MimeTypeImageExtension -MimeType $MimeType
    $tmpImg = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("sms_opencode_{0}{1}" -f ([guid]::NewGuid().ToString("N")), $ext)

    try {
        [System.IO.File]::WriteAllBytes($tmpImg, [Convert]::FromBase64String($ImageBase64))
        $psi = [System.Diagnostics.ProcessStartInfo]::new()
        $psi.FileName = $CliBinary
        $psi.UseShellExecute = $false
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.CreateNoWindow = $true
        $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
        $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8

        foreach ($arg in @("run", "--model", $effectiveModel, "--format", "json", "--file", $tmpImg, $PromptText)) {
            $psi.ArgumentList.Add($arg)
        }

        $proc = [System.Diagnostics.Process]::Start($psi)
        $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
        $stderrTask = $proc.StandardError.ReadToEndAsync()

        $exited = $proc.WaitForExit($TimeoutSeconds * 1000)
        if (-not $exited) {
            try { $proc.Kill($true) } catch { }
            throw "OpenCode CLI timed out after ${TimeoutSeconds}s for model '$effectiveModel'."
        }
        $stdout = $stdoutTask.GetAwaiter().GetResult()
        $stderr = $stderrTask.GetAwaiter().GetResult()

        if ($proc.ExitCode -ne 0) {
            $safeErr = Protect-SecretText -Text ("{0} {1}" -f $stderr, $stdout).Trim()
            throw "OpenCode CLI exited with code $($proc.ExitCode): $safeErr"
        }

        $extracted = Extract-TextFromOpenCodeCliOutput -RawOutput $stdout
        $tags = @(Parse-TagsFromModelResponseText -RawText $extracted)
        return [PSCustomObject]@{
            Success        = ($tags.Count -gt 0)
            Tags           = $tags
            PromptTokens   = [long]0
            CachedTokens   = [long]0
            CandidatesTokens = [long]0
            ThoughtsTokens = [long]0
            ProviderLabel  = "OpenCodeFree:$effectiveModel"
            QuotaExhausted = $false
            Error          = $(if ($tags.Count -eq 0) { "No valid tags extracted from OpenCode CLI output." } else { "" })
        }
    }
    finally {
        if (Test-Path -LiteralPath $tmpImg) {
            Remove-Item -LiteralPath $tmpImg -Force -ErrorAction SilentlyContinue
        }
    }
}
