#Requires -Version 7.0
# Secret scrubbing, Gemini token pricing, .smartmediasorter_budget.json ledger,
# pure-.NET RS256 Service Account OAuth2, Google Cloud Billing sync (Pub/Sub + BigQuery),
# and AI vision clients (Gemini 4 Hydrogen + Ollama / LlamaCpp / OpenAICompatible).

$script:SecretValuesToScrub = [System.Collections.Generic.List[string]]::new()

function Register-SecretForScrubbing {
    param([AllowEmptyString()][string]$SecretValue)
    if (-not [string]::IsNullOrWhiteSpace($SecretValue) -and $SecretValue.Length -ge 6 -and -not $script:SecretValuesToScrub.Contains($SecretValue)) {
        $script:SecretValuesToScrub.Add($SecretValue)
    }
}

function Protect-SecretText {
    param([AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    $clean = $Text
    foreach ($sec in $script:SecretValuesToScrub) {
        if (-not [string]::IsNullOrEmpty($sec)) { $clean = $clean.Replace($sec, "[REDACTED]") }
    }
    $clean = [regex]::Replace($clean, '(?i)(x-goog-api-key|authorization|bearer)\s*[:=]\s*[^\s,;''"]+', '$1: [REDACTED]')
    return [regex]::Replace($clean, '(?i)([?&](?:key|api_key|token)=)[^&\s]+', '$1[REDACTED]')
}

function ConvertTo-Base64Url {
    param([Parameter(Mandatory = $true)][byte[]]$Bytes)
    return ([Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_'))
}

function Get-GeminiModelPricingPerMillion {
    param([Parameter(Mandatory = $true)][string]$ModelName, [Parameter()][System.Collections.IDictionary]$CustomRates = $null)
    $m = $ModelName.ToLowerInvariant().Trim()
    if ($null -ne $CustomRates -and $CustomRates.ContainsKey($m)) { return $CustomRates[$m] }
    $is2027OrLater = ([datetime]::UtcNow.Year -ge 2027)
    if ($m -like "*gemini-4-hydrogen*") { return @{ Input = 1.50; CachedInput = 0.075; Output = 7.50 } }
    if ($m -like "*gemini-4-neon*")     { return @{ Input = 3.00; CachedInput = 0.15;  Output = 15.00 } }
    if ($m -like "*gemini-4-carbon*")   { return @{ Input = 4.00; CachedInput = 0.20;  Output = 20.00 } }
    if ($m -like "*gemini-3.8-flash*" -or $m -like "*gemini-3.7-flash*" -or $m -like "*gemini-3.6-flash*") {
        if ($is2027OrLater) { return @{ Input = 1.50; CachedInput = 0.15; Output = 7.50 } }
        return @{ Input = 0.75; CachedInput = 0.075; Output = 3.75 }
    }
    if ($m -like "*-free*" -or $m -like "*/free*" -or $m -eq "free") { return @{ Input = 0.0; CachedInput = 0.0; Output = 0.0 } }
    if ($m -like "*gemini-2.5-flash-lite*") { return @{ Input = 0.10; CachedInput = 0.01; Output = 0.40 } }
    if ($m -like "*gemini-3.5-flash-lite*" -or $m -like "*flash-lite*") { return @{ Input = 0.30; CachedInput = 0.03; Output = 2.50 } }
    if ($m -like "*gemini-2.5-flash*")                                  { return @{ Input = 0.30; CachedInput = 0.03; Output = 2.50 } }
    if ($m -like "*claude-haiku-5-5*" -or $m -like "*claude-haiku-5.5*") { return @{ Input = 0.10; CachedInput = 0.01; Output = 0.50 } }
    if ($m -like "*claude-haiku-4-5*" -or $m -like "*claude-haiku-4.5*") { return @{ Input = 0.80; CachedInput = 0.08; Output = 4.00 } }
    if ($m -like "*gpt-5-nano*" -or $m -like "*gpt-5.4-nano*")           { return @{ Input = 0.10; CachedInput = 0.01; Output = 0.40 } }
    return @{ Input = 1.50; CachedInput = 0.075; Output = 7.50 }
}

function Get-GeminiRequestCostUsd {
    param(
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter()][long]$PromptTokens = 0, [Parameter()][long]$CachedTokens = 0,
        [Parameter()][long]$CandidatesTokens = 0, [Parameter()][long]$ThoughtsTokens = 0,
        [Parameter()][System.Collections.IDictionary]$CustomRates = $null,
        [Parameter()][bool]$IsBatch = $false
    )
    $rates = Get-GeminiModelPricingPerMillion -ModelName $ModelName -CustomRates $CustomRates
    $nonCachedPrompt = [Math]::Max(0L, $PromptTokens - $CachedTokens)
    $billableOutput  = [Math]::Max(0L, $CandidatesTokens + $ThoughtsTokens)
    [decimal]$cost =
        ([decimal]$nonCachedPrompt / 1000000.0) * [decimal]$rates["Input"] +
        ([decimal]$CachedTokens / 1000000.0)    * [decimal]$rates["CachedInput"] +
        ([decimal]$billableOutput / 1000000.0)  * [decimal]$rates["Output"]
    if ($IsBatch) {
        $cost = $cost * [decimal]0.5
    }
    return [Math]::Round($cost, 6)
}

function Get-CloudBatchEstimatedCostUsd {
    param(
        [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][int]$PhotoCount,
        [Parameter()][bool]$IsBatch = $true,
        [Parameter()][long]$AvgPromptTokensPerPhoto = 1100,
        [Parameter()][long]$AvgOutputTokensPerPhoto = 140,
        [Parameter()][System.Collections.IDictionary]$CustomRates = $null
    )
    if ($PhotoCount -le 0) { return [decimal]0.0 }
    $totalIn  = [long]$PhotoCount * $AvgPromptTokensPerPhoto
    $totalOut = [long]$PhotoCount * $AvgOutputTokensPerPhoto
    return (Get-GeminiRequestCostUsd -ModelName $ModelName -PromptTokens $totalIn -CandidatesTokens $totalOut -CustomRates $CustomRates -IsBatch $IsBatch)
}

function New-EmptyBudgetLedger {
    param([decimal]$BudgetUsd = 10.00, [int]$ThresholdPct = 65)
    return [ordered]@{
        Version = 1; Currency = "USD"; MonthlyBudgetUsd = [double]$BudgetUsd; ThresholdPercent = $ThresholdPct
        CustomModelRates = @{}; Months = @{}; UpdatedUtc = [datetime]::UtcNow.ToString("o")
    }
}

function Import-BudgetLedger {
    param(
        [Parameter(Mandatory = $true)][string]$LedgerPath, [Parameter(Mandatory = $true)][decimal]$BudgetUsd,
        [Parameter(Mandatory = $true)][int]$ThresholdPct, [Parameter(Mandatory = $true)][string]$LogFile
    )
    $ledger = New-EmptyBudgetLedger -BudgetUsd $BudgetUsd -ThresholdPct $ThresholdPct
    if (-not (Test-Path -LiteralPath $LedgerPath -PathType Leaf)) { return $ledger }
    try {
        $raw = Get-Content -LiteralPath $LedgerPath -Raw -Encoding UTF8
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $parsed = ConvertFrom-Json -InputObject $raw
            if ($null -ne $parsed) {
                if ($null -ne $parsed.PSObject.Properties["CustomModelRates"] -and $null -ne $parsed.CustomModelRates) {
                    foreach ($p in $parsed.CustomModelRates.PSObject.Properties) {
                        $rateHash = @{}; foreach ($rp in $p.Value.PSObject.Properties) { $rateHash[$rp.Name] = [double]$rp.Value }
                        $ledger["CustomModelRates"][$p.Name.ToLowerInvariant()] = $rateHash
                    }
                }
                if ($null -ne $parsed.PSObject.Properties["Months"] -and $null -ne $parsed.Months) {
                    foreach ($mp in $parsed.Months.PSObject.Properties) {
                        $mHash = @{}; foreach ($fp in $mp.Value.PSObject.Properties) { $mHash[$fp.Name] = $fp.Value }
                        $ledger["Months"][$mp.Name] = $mHash
                    }
                }
            }
        }
    }
    catch { Write-SorterLog -Message "Failed to load budget ledger '$LedgerPath': $($_.Exception.Message). Reinitializing." -Level "WARN" -LogFile $LogFile }
    $ledger["MonthlyBudgetUsd"] = [double]$BudgetUsd; $ledger["ThresholdPercent"] = $ThresholdPct
    return $ledger
}

function Export-BudgetLedger {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Ledger, [Parameter(Mandatory = $true)][string]$LedgerPath, [Parameter(Mandatory = $true)][string]$LogFile)
    try {
        $Ledger["UpdatedUtc"] = [datetime]::UtcNow.ToString("o")
        $parentDir = Split-Path -Path $LedgerPath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            New-Item -Path $parentDir -ItemType Directory -Force -WhatIf:$false | Out-Null
        }
        [System.IO.File]::WriteAllText($LedgerPath, (ConvertTo-Json -InputObject $Ledger -Depth 6), [System.Text.Encoding]::UTF8)
    }
    catch { Write-SorterLog -Message "Failed to save budget ledger '$LedgerPath': $($_.Exception.Message)" -Level "WARN" -LogFile $LogFile }
}

function Get-OrCreateMonthBudgetRecord {
    param([Parameter(Mandatory = $true)][System.Collections.IDictionary]$Ledger, [Parameter()][string]$MonthKey = ([datetime]::UtcNow.ToString("yyyy-MM")))
    if (-not $Ledger["Months"].ContainsKey($MonthKey)) {
        $Ledger["Months"][$MonthKey] = @{
            PromptTokens = [long]0; CachedTokens = [long]0; OutputAndThoughtTokens = [long]0
            LocalTrackedSpentUsd = [double]0.0; CloudReportedSpentUsd = [double]0.0; CloudReportedAtUtc = ""
            CloudSyncSource = "LocalLedgerOnly"; EffectiveSpentUsd = [double]0.0
            CloudPhotosTagged = 0; LocalGpuPhotosTagged = 0; NasFallbackPhotosTagged = 0
            UpdatedUtc = [datetime]::UtcNow.ToString("o")
        }
    }
    return $Ledger["Months"][$MonthKey]
}

function Get-GcpAccessTokenFromServiceAccount {
    param(
        [Parameter(Mandatory = $true)][string]$KeyFilePath, [Parameter(Mandatory = $true)][string]$Scope,
        [Parameter(Mandatory = $true)][string]$TokenUri, [Parameter()][hashtable]$TokenCache = $null, [Parameter()][int]$TimeoutSeconds = 30
    )
    $cacheKey = "$KeyFilePath|$Scope"
    if ($null -ne $TokenCache -and $TokenCache.ContainsKey($cacheKey)) {
        $entry = $TokenCache[$cacheKey]
        if ([datetime]::UtcNow -lt $entry.ExpiresUtc.AddSeconds(-60)) { return $entry.AccessToken }
    }
    if (-not (Test-Path -LiteralPath $KeyFilePath -PathType Leaf)) { throw "GCP Service Account key file not found: '$KeyFilePath'" }

    $sa = Get-Content -LiteralPath $KeyFilePath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ([string]::IsNullOrWhiteSpace($sa.client_email) -or [string]::IsNullOrWhiteSpace($sa.private_key)) {
        throw "Invalid GCP Service Account JSON (missing client_email or private_key)."
    }
    $effectiveTokenUri = if (-not [string]::IsNullOrWhiteSpace($TokenUri)) { $TokenUri }
        elseif ($null -ne $sa.PSObject.Properties["token_uri"] -and -not [string]::IsNullOrWhiteSpace($sa.token_uri)) { [string]$sa.token_uri }
        else { "https://oauth2.googleapis.com/token" }

    $nowEpoch  = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $claimJson = ConvertTo-Json -InputObject ([ordered]@{
        iss = [string]$sa.client_email; scope = $Scope; aud = $effectiveTokenUri; iat = $nowEpoch; exp = $nowEpoch + 3600
    }) -Compress
    $unsignedJwt = "$(ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes('{"alg":"RS256","typ":"JWT"}'))).$(ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes($claimJson)))"

    $rsa = [System.Security.Cryptography.RSA]::Create()
    try {
        $rsa.ImportFromPem(([string]$sa.private_key).ToCharArray())
        $sigBytes = $rsa.SignData([System.Text.Encoding]::UTF8.GetBytes($unsignedJwt), [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    } finally { $rsa.Dispose() }

    $formBody = @{ grant_type = "urn:ietf:params:oauth:grant-type:jwt-bearer"; assertion = "$unsignedJwt.$(ConvertTo-Base64Url -Bytes $sigBytes)" }
    $resp     = Invoke-RestMethod -Uri $effectiveTokenUri -Method Post -Body $formBody -ContentType "application/x-www-form-urlencoded" -TimeoutSec $TimeoutSeconds
    if ([string]::IsNullOrWhiteSpace($resp.access_token)) { throw "GCP OAuth2 token endpoint did not return an access_token." }

    Register-SecretForScrubbing -SecretValue ([string]$resp.access_token)
    $expiresIn = if ($null -ne $resp.PSObject.Properties["expires_in"] -and [int]$resp.expires_in -gt 0) { [int]$resp.expires_in } else { 3600 }
    if ($null -ne $TokenCache) {
        $TokenCache[$cacheKey] = [PSCustomObject]@{ AccessToken = [string]$resp.access_token; ExpiresUtc = [datetime]::UtcNow.AddSeconds($expiresIn) }
    }
    return [string]$resp.access_token
}

function Sync-CloudBillingSpend {
    param(
        [Parameter(Mandatory = $true)][System.Collections.IDictionary]$MonthRecord,
        [Parameter(Mandatory = $true)][string]$MonthKey, [Parameter(Mandatory = $true)][string]$SyncMode,
        [Parameter()][string]$ServiceAccountKeyPath = "", [Parameter()][string]$PubSubSubscription = "", [Parameter()][string]$BigQueryTable = "",
        [Parameter()][string]$OAuthTokenUrl = "https://oauth2.googleapis.com/token",
        [Parameter()][string]$PubSubBaseUrl = "https://pubsub.googleapis.com",
        [Parameter()][string]$BigQueryBaseUrl = "https://bigquery.googleapis.com",
        [Parameter()][hashtable]$TokenCache = $null, [Parameter()][System.Collections.Generic.List[object]]$SessionCostEvents = $null,
        [Parameter()][int]$TimeoutSeconds = 30, [Parameter(Mandatory = $true)][string]$LogFile
    )
    $effectiveMode = $SyncMode
    if ($effectiveMode -eq "Auto") {
        if (-not [string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -and -not [string]::IsNullOrWhiteSpace($PubSubSubscription)) { $effectiveMode = "PubSubBudget" }
        elseif (-not [string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -and -not [string]::IsNullOrWhiteSpace($BigQueryTable))  { $effectiveMode = "BigQueryExport" }
        else { $effectiveMode = "LocalLedgerOnly" }
    }

    $cloudSpent = $null; $cloudTimestampUtc = $null
    if ($effectiveMode -eq "PubSubBudget") {
        if ([string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -or [string]::IsNullOrWhiteSpace($PubSubSubscription)) {
            Write-SorterLog -Message "PubSubBudget sync requested, but GcpServiceAccountKeyPath or GcpBudgetPubSubSubscription is empty. Falling back to local ledger." -Level "WARN" -LogFile $LogFile
        } else {
            try {
                $token    = Get-GcpAccessTokenFromServiceAccount -KeyFilePath $ServiceAccountKeyPath -Scope "https://www.googleapis.com/auth/pubsub" -TokenUri $OAuthTokenUrl -TokenCache $TokenCache -TimeoutSeconds $TimeoutSeconds
                $subPath  = $PubSubSubscription.TrimStart('/')
                $headers  = @{ Authorization = "Bearer $token" }
                $pullResp = Invoke-RestMethod -Uri "$($PubSubBaseUrl.TrimEnd('/'))/v1/${subPath}:pull" -Method Post -Headers $headers -Body '{"maxMessages":50}' -ContentType "application/json" -TimeoutSec $TimeoutSeconds

                if ($null -ne $pullResp -and $null -ne $pullResp.PSObject.Properties["receivedMessages"] -and $null -ne $pullResp.receivedMessages) {
                    $ackIds = [System.Collections.Generic.List[string]]::new()
                    $latestPublishTime = [datetime]::MinValue
                    foreach ($rm in $pullResp.receivedMessages) {
                        if ($null -ne $rm.PSObject.Properties["ackId"] -and -not [string]::IsNullOrWhiteSpace($rm.ackId)) { $ackIds.Add([string]$rm.ackId) }
                        if ($null -eq $rm.message -or [string]::IsNullOrWhiteSpace($rm.message.data)) { continue }

                        $payload = ConvertFrom-Json -InputObject ([System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([string]$rm.message.data)))
                        if ($null -ne $payload.PSObject.Properties["costIntervalStart"] -and $null -ne $payload.costIntervalStart) {
                            $rawInterval = $payload.costIntervalStart
                            $intervalMonth = if ($rawInterval -is [datetime]) { $rawInterval.ToUniversalTime().ToString("yyyy-MM") }
                                else { $s = [string]$rawInterval; if ($s.Length -ge 7) { $s.Substring(0, 7) } else { $s } }
                            if ($intervalMonth -ne $MonthKey) { continue }
                        }

                        $pubTime = [datetime]::UtcNow
                        if ($null -ne $rm.message.PSObject.Properties["publishTime"] -and $null -ne $rm.message.publishTime) {
                            $rawPub = $rm.message.publishTime
                            if ($rawPub -is [datetime]) { $pubTime = $rawPub.ToUniversalTime() }
                            elseif (-not [string]::IsNullOrWhiteSpace([string]$rawPub)) {
                                [void][datetime]::TryParse([string]$rawPub, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$pubTime)
                            }
                        }
                        if ($null -ne $payload.PSObject.Properties["costAmount"] -and $pubTime -ge $latestPublishTime) {
                            $latestPublishTime = $pubTime; $cloudSpent = [decimal]$payload.costAmount; $cloudTimestampUtc = $pubTime
                        }
                    }
                    if ($ackIds.Count -gt 0) {
                        $ackBody = ConvertTo-Json -InputObject @{ ackIds = $ackIds.ToArray() } -Compress
                        try { [void](Invoke-RestMethod -Uri "$($PubSubBaseUrl.TrimEnd('/'))/v1/${subPath}:acknowledge" -Method Post -Headers $headers -Body $ackBody -ContentType "application/json" -TimeoutSec $TimeoutSeconds) }
                        catch { Write-SorterLog -Message "Pub/Sub acknowledge warning: $(Protect-SecretText $_.Exception.Message)" -Level "WARN" -LogFile $LogFile }
                    }
                }
            }
            catch { Write-SorterLog -Message "Failed to sync Google Cloud Pub/Sub billing spend: $(Protect-SecretText $_.Exception.Message). Using cached ledger." -Level "WARN" -LogFile $LogFile }
        }
    }
    elseif ($effectiveMode -eq "BigQueryExport") {
        if ([string]::IsNullOrWhiteSpace($ServiceAccountKeyPath) -or [string]::IsNullOrWhiteSpace($BigQueryTable)) {
            Write-SorterLog -Message "BigQueryExport sync requested, but GcpServiceAccountKeyPath or GcpBigQueryBillingTable is empty. Falling back to local ledger." -Level "WARN" -LogFile $LogFile
        } else {
            try {
                $token        = Get-GcpAccessTokenFromServiceAccount -KeyFilePath $ServiceAccountKeyPath -Scope "https://www.googleapis.com/auth/bigquery.readonly" -TokenUri $OAuthTokenUrl -TokenCache $TokenCache -TimeoutSeconds $TimeoutSeconds
                $tableClean   = $BigQueryTable.Trim('`', ' ')
                $bqProjectId  = ($tableClean -split '\.')[0]
                $invoiceMonth = $MonthKey -replace '-', ''
                $sql          = "SELECT COALESCE(SUM(cost), 0) AS gross_cost, COALESCE(SUM((SELECT SUM(c.amount) FROM UNNEST(credits) c)), 0) AS total_credits FROM ``$tableClean`` WHERE invoice.month = '$invoiceMonth'"
                $bqBody       = ConvertTo-Json -InputObject @{ query = $sql; useLegacySql = $false } -Compress
                $bqResp       = Invoke-RestMethod -Uri "$($BigQueryBaseUrl.TrimEnd('/'))/bigquery/v2/projects/$bqProjectId/queries" -Method Post -Headers @{ Authorization = "Bearer $token" } -Body $bqBody -ContentType "application/json" -TimeoutSec $TimeoutSeconds

                if ($null -ne $bqResp -and $null -ne $bqResp.PSObject.Properties["rows"] -and $bqResp.rows.Count -gt 0) {
                    $rawGross = $bqResp.rows[0].f[0].v
                    if ($null -ne $rawGross -and -not [string]::IsNullOrWhiteSpace([string]$rawGross)) {
                        $cloudSpent = [decimal]::Parse([string]$rawGross, [System.Globalization.CultureInfo]::InvariantCulture); $cloudTimestampUtc = [datetime]::UtcNow
                    }
                }
            }
            catch { Write-SorterLog -Message "Failed to sync Google Cloud BigQuery billing spend: $(Protect-SecretText $_.Exception.Message). Using cached ledger." -Level "WARN" -LogFile $LogFile }
        }
    }

    if ($null -ne $cloudSpent) {
        $MonthRecord["CloudReportedSpentUsd"] = [double][Math]::Round($cloudSpent, 6)
        $MonthRecord["CloudReportedAtUtc"]    = $cloudTimestampUtc.ToString("o")
        $MonthRecord["CloudSyncSource"]       = $effectiveMode
        Write-SorterLog -Message "Synced Google Cloud Billing spend ($effectiveMode) for ${MonthKey}: `$$([Math]::Round($cloudSpent, 4)) USD across all projects." -Level "INFO" -LogFile $LogFile
    }

    [decimal]$postReportDelta = 0
    $cutoffUtc = [datetime]::MinValue
    if (-not [string]::IsNullOrWhiteSpace([string]$MonthRecord["CloudReportedAtUtc"])) {
        [void][datetime]::TryParse([string]$MonthRecord["CloudReportedAtUtc"], [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$cutoffUtc)
    }
    if ($null -ne $SessionCostEvents) {
        foreach ($ev in $SessionCostEvents) { if ($ev.TimestampUtc -gt $cutoffUtc) { $postReportDelta += [decimal]$ev.CostUsd } }
    }

    [decimal]$cloudBasedTotal = [decimal]$MonthRecord["CloudReportedSpentUsd"] + $postReportDelta
    [decimal]$localBasedTotal = [decimal]$MonthRecord["LocalTrackedSpentUsd"]
    [decimal]$effectiveTotal  = [Math]::Max([decimal]$MonthRecord["EffectiveSpentUsd"], [Math]::Max($cloudBasedTotal, $localBasedTotal))
    $MonthRecord["EffectiveSpentUsd"] = [double][Math]::Round($effectiveTotal, 6)
    $MonthRecord["UpdatedUtc"]        = [datetime]::UtcNow.ToString("o")
    return $effectiveTotal
}

function Build-TaggingPrompt {
    param(
        [Parameter(Mandatory = $true)][string]$Lang, [Parameter(Mandatory = $true)][int]$TargetTotalTags,
        [Parameter()][AllowNull()][AllowEmptyCollection()][string[]]$ExistingPhotoTags = @(),
        [Parameter()][AllowNull()][AllowEmptyCollection()][string[]]$TopVocabularyTags = @(),
        [Parameter()][bool]$OnlyVocabulary = $false
    )
    $existingList = @($ExistingPhotoTags | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $vocabList    = @($TopVocabularyTags | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $langLabel = switch ($Lang.ToLowerInvariant()) {
        "pl" { "Polish (język polski, lowercase, proper Polish diacritics)" }
        "en" { "English (lowercase)" }
        "de" { "German (Deutsch, lowercase)" }
        default { "$Lang (lowercase)" }
    }
    $neededCount = [Math]::Max(1, $TargetTotalTags - $existingList.Count)
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine("Look carefully at this photograph. First write a brief, factual 1-sentence visual description of what is literally visible in the image (""scene""), and THEN list between 3 and $neededCount concise, concrete, searchable tags (""tags"") strictly grounded in what you actually see.")
    [void]$sb.AppendLine("Strict rules:")
    [void]$sb.AppendLine("- Language: $langLabel.")
    [void]$sb.AppendLine("- Output ONLY valid JSON in the exact format: {""scene"": ""krótki opis"", ""tags"": [""tag1"", ""tag2""]}")
    [void]$sb.AppendLine("- ONLY tag objects, subjects, places, or lighting that are UNAMBIGUOUSLY visible in the image. Returning 3-5 accurate tags is MUCH better than padding to $neededCount with guesses.")
    [void]$sb.AppendLine("- NEVER guess or invent personal names (e.g. first/last names). NEVER tag living people or portraits when the image shows a sculpture, bas-relief (płaskorzeźba), statue, painting, or monument — tag it as art/sculpture/architecture instead.")
    [void]$sb.AppendLine("- Each tag must be 1 to 3 words, lowercase, no hashtags (#), no generic filler like 'photo', 'image', 'picture', 'zdjęcie', 'fotografia'.")
    [void]$sb.AppendLine("- Do not output near-duplicates or morphological variants of the same concept (e.g. do not include both 'wewnątrz' and 'wnętrze').")
    if ($OnlyVocabulary) { [void]$sb.AppendLine("- STRICT VOCABULARY MODE: You MUST ONLY choose tags from the Existing Library Vocabulary list below that accurately match the image.") }
    else { [void]$sb.AppendLine("- Reuse a tag from the Existing Library Vocabulary below ONLY if that exact concept is clearly visible in this photo. NEVER force an unrelated vocabulary tag onto the photo.") }
    if ($existingList.Count -gt 0) { [void]$sb.AppendLine("- This photo ALREADY has these tags (do NOT repeat them): $($existingList -join ', '). Provide up to $neededCount NEW complementary tags describing other clearly visible elements of the scene.") }
    if ($vocabList.Count -gt 0) {
        [void]$sb.AppendLine("Existing Library Vocabulary (use ONLY if directly applicable to this photo):")
        [void]$sb.AppendLine(($vocabList -join ", "))
    }
    return $sb.ToString()
}

function Parse-TagsFromModelResponseText {
    param([AllowEmptyString()][string]$RawText)
    $tags = [System.Collections.Generic.List[string]]::new()
    if ([string]::IsNullOrWhiteSpace($RawText)) { return @() }
    $text = $RawText.Trim()
    if ($text -match '(?s)```(?:json)?\s*(\{.*?\})\s*```') { $text = $Matches[1] }
    elseif ($text -match '(?s)(\{.*"tags".*\})')           { $text = $Matches[1] }

    try {
        $parsed = ConvertFrom-Json -InputObject $text
        if ($null -ne $parsed -and $null -ne $parsed.PSObject.Properties["tags"] -and $null -ne $parsed.tags) {
            foreach ($item in $parsed.tags) { $clean = Format-CleanTag -RawTag ([string]$item); if ($clean) { $tags.Add($clean) } }
            return $tags.ToArray()
        }
    }
    catch {
        foreach ($part in ($RawText -split '[,;\r\n]+')) { $clean = Format-CleanTag -RawTag $part; if ($clean) { $tags.Add($clean) } }
    }
    return $tags.ToArray()
}

function Invoke-GeminiVisionTagging {
    param(
        [Parameter(Mandatory = $true)][string]$ApiBaseUrl, [Parameter(Mandatory = $true)][string]$ModelName,
        [Parameter(Mandatory = $true)][string]$ApiKey, [Parameter(Mandatory = $true)][string]$ThinkingLevel,
        [Parameter(Mandatory = $true)][string]$PromptText, [Parameter(Mandatory = $true)][string]$ImageBase64,
        [Parameter(Mandatory = $true)][string]$MimeType, [Parameter()][int]$TimeoutSeconds = 120
    )
    $uri     = "$($ApiBaseUrl.TrimEnd('/'))/v1beta/models/${ModelName}:generateContent"
    $headers = @{ "x-goog-api-key" = $ApiKey; "Content-Type" = "application/json" }
    $genConfig = [ordered]@{
        temperature = 0.1; maxOutputTokens = 512; responseMimeType = "application/json"
        responseSchema = [ordered]@{
            type = "OBJECT"
            properties = [ordered]@{ scene = [ordered]@{ type = "STRING" }; tags = [ordered]@{ type = "ARRAY"; items = [ordered]@{ type = "STRING" } } }
            required = @("scene", "tags")
        }
    }
    if ($ModelName -like "*gemini-4*" -or $ModelName -like "*gemini-3*") {
        $genConfig["thinkingConfig"] = [ordered]@{ thinkingLevel = $ThinkingLevel.ToLowerInvariant() }
    }
    $bodyObj = [ordered]@{
        contents = @([ordered]@{ role = "user"; parts = @([ordered]@{ text = $PromptText }, [ordered]@{ inlineData = [ordered]@{ mimeType = $MimeType; data = $ImageBase64 } }) })
        generationConfig = $genConfig
    }
    $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body (ConvertTo-Json -InputObject $bodyObj -Depth 10 -Compress) -TimeoutSec $TimeoutSeconds

    $rawText = ""
    if ($null -ne $resp.candidates -and $resp.candidates.Count -gt 0 -and $null -ne $resp.candidates[0].content.parts) {
        foreach ($p in $resp.candidates[0].content.parts) {
            if ($null -ne $p.PSObject.Properties["text"] -and -not [string]::IsNullOrWhiteSpace([string]$p.text)) { $rawText += [string]$p.text }
        }
    }
    $promptTokens = [long]0; $cachedTokens = [long]0; $candidatesTokens = [long]0; $thoughtsTokens = [long]0
    if ($null -ne $resp.PSObject.Properties["usageMetadata"] -and $null -ne $resp.usageMetadata) {
        $u = $resp.usageMetadata
        if ($null -ne $u.PSObject.Properties["promptTokenCount"]        -and $null -ne $u.promptTokenCount)        { $promptTokens     = [long]$u.promptTokenCount }
        if ($null -ne $u.PSObject.Properties["cachedContentTokenCount"] -and $null -ne $u.cachedContentTokenCount) { $cachedTokens     = [long]$u.cachedContentTokenCount }
        if ($null -ne $u.PSObject.Properties["candidatesTokenCount"]    -and $null -ne $u.candidatesTokenCount)    { $candidatesTokens = [long]$u.candidatesTokenCount }
        if ($null -ne $u.PSObject.Properties["thoughtsTokenCount"]      -and $null -ne $u.thoughtsTokenCount)      { $thoughtsTokens   = [long]$u.thoughtsTokenCount }
    }
    return [PSCustomObject]@{
        Tags = @(Parse-TagsFromModelResponseText -RawText $rawText); PromptTokens = $promptTokens
        CachedTokens = $cachedTokens; CandidatesTokens = $candidatesTokens; ThoughtsTokens = $thoughtsTokens; ProviderLabel = "Gemini:$ModelName"
    }
}

function Invoke-LocalVisionTagging {
    param(
        [Parameter(Mandatory = $true)][string]$ProviderType, [Parameter(Mandatory = $true)][string]$Endpoint,
        [Parameter(Mandatory = $true)][string]$ModelName, [Parameter(Mandatory = $true)][string]$PromptText,
        [Parameter(Mandatory = $true)][string]$ImageBase64, [Parameter(Mandatory = $true)][string]$MimeType,
        [Parameter()][string]$ApiKey = "", [Parameter()][int]$TimeoutSeconds = 120
    )
    $base    = $Endpoint.TrimEnd('/')
    $headers = @{ "Content-Type" = "application/json" }
    if (-not [string]::IsNullOrWhiteSpace($ApiKey)) { $headers["Authorization"] = "Bearer $ApiKey" }

    if ($ProviderType -eq "Ollama") {
        $bodyObj = [ordered]@{
            model = $ModelName; stream = $false; format = "json"; options = @{ temperature = 0.1 }
            messages = @([ordered]@{ role = "user"; content = $PromptText; images = @($ImageBase64) })
        }
        $resp    = Invoke-RestMethod -Uri "$base/api/chat" -Method Post -Headers $headers -Body (ConvertTo-Json -InputObject $bodyObj -Depth 8 -Compress) -TimeoutSec $TimeoutSeconds
        $rawText = if ($null -ne $resp.message -and $null -ne $resp.message.content) { [string]$resp.message.content } else { "" }
        return [PSCustomObject]@{ Tags = @(Parse-TagsFromModelResponseText -RawText $rawText); ProviderLabel = "Ollama:$ModelName" }
    }

    $bodyObj = [ordered]@{
        model = $ModelName; temperature = 0.1; max_tokens = 320; response_format = @{ type = "json_object" }
        messages = @([ordered]@{
            role = "user"
            content = @([ordered]@{ type = "text"; text = $PromptText }, [ordered]@{ type = "image_url"; image_url = [ordered]@{ url = "data:$MimeType;base64,$ImageBase64" } })
        })
    }
    $resp    = Invoke-RestMethod -Uri "$base/v1/chat/completions" -Method Post -Headers $headers -Body (ConvertTo-Json -InputObject $bodyObj -Depth 10 -Compress) -TimeoutSec $TimeoutSeconds
    $rawText = if ($null -ne $resp.choices -and $resp.choices.Count -gt 0 -and $null -ne $resp.choices[0].message) { [string]$resp.choices[0].message.content } else { "" }
    $reportedModel = if ($null -ne $resp.PSObject.Properties["model"] -and -not [string]::IsNullOrWhiteSpace([string]$resp.model)) { [System.IO.Path]::GetFileName([string]$resp.model) } else { $ModelName }
    return [PSCustomObject]@{ Tags = @(Parse-TagsFromModelResponseText -RawText $rawText); ProviderLabel = "${ProviderType}:$reportedModel" }
}
