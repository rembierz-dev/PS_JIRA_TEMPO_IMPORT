[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$CsvPath = (Join-Path $PSScriptRoot 'tempo_import_2026-11-16.csv'),

    [Parameter(Mandatory = $false)]
    [string]$AccountId = '6357d21ef7ad721e784da0a7',

    [Parameter(Mandatory = $false)]
    [switch]$Import
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$TempoBaseUrl = 'https://api.tempo.io/4'

# Improves display of umlauts in Windows PowerShell consoles.
try { [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false) } catch {}
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)

function Get-PlainTextFromSecureString {
    param([Parameter(Mandatory)][Security.SecureString]$SecureString)
    $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr) }
    finally {
        if ($ptr -ne [IntPtr]::Zero) {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
        }
    }
}

function Invoke-TempoApi {
    param(
        [Parameter(Mandatory)][ValidateSet('GET','POST')][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        [object]$Body
    )

    $params = @{
        Method      = $Method
        Uri         = $Uri
        Headers     = $script:Headers
        ErrorAction = 'Stop'
    }
    if ($PSBoundParameters.ContainsKey('Body')) {
        $params.ContentType = 'application/json; charset=utf-8'
        $params.Body = $Body | ConvertTo-Json -Depth 10 -Compress
    }

    try {
        Invoke-RestMethod @params
    }
    catch {
        $status = $null
        $details = $_.Exception.Message
        if ($_.Exception.Response) {
            try { $status = [int]$_.Exception.Response.StatusCode } catch {}
            try {
                $reader = [IO.StreamReader]::new($_.Exception.Response.GetResponseStream())
                $responseText = $reader.ReadToEnd()
                if ($responseText) { $details = $responseText }
            } catch {}
        }
        throw "Tempo API-Aufruf fehlgeschlagen${status}: $details"
    }
}

function Convert-ToIsoDate {
    param([Parameter(Mandatory)][string]$Date)
    $culture = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    $parsed = [datetime]::ParseExact($Date.Trim(), 'dd.MM.yyyy', $culture)
    return $parsed.ToString('yyyy-MM-dd')
}

function Get-Signature {
    param(
        [Parameter(Mandatory)][string]$Date,
        [Parameter(Mandatory)][string]$IssueId,
        [Parameter(Mandatory)][int]$Seconds,
        [Parameter(Mandatory)][string]$Description
    )
    $normalizedDescription = (($Description -replace '\s+', ' ').Trim()).ToLowerInvariant()
    return "$Date|$IssueId|$Seconds|$normalizedDescription"
}

function Resolve-IssueId {
    param([Parameter(Mandatory)][string]$IssueKey)

    Write-Host "  Suche $IssueKey ..." -NoNewline

    $offset = 0
    $limit  = 1000

    do {
        $uri = "$TempoBaseUrl/worklogs?offset=$offset&limit=$limit"
        $response = Invoke-TempoApi -Method GET -Uri $uri
        $worklogs = @($response.results)

        foreach ($worklog in $worklogs) {
            $issueKeyFromDescription = $null

            if ($worklog.issue.key) {
                $issueKeyFromDescription = [string]$worklog.issue.key
            }
            elseif ($worklog.description -match [regex]::Escape($IssueKey)) {
                $issueKeyFromDescription = $IssueKey
            }

            if ($issueKeyFromDescription -eq $IssueKey) {
                Write-Host " gefunden: $($worklog.issue.id)" `
                    -ForegroundColor Green

                return [string]$worklog.issue.id
            }
        }

        $offset += $worklogs.Count

        $hasNextPage =
            $response.metadata -and
            $response.metadata.next -and
            $worklogs.Count -gt 0

    } while ($hasNextPage)

    throw "Für ${IssueKey} wurde in Tempo keine numerische Jira-Issue-ID gefunden."
}

if (-not (Test-Path -LiteralPath $CsvPath)) {
    throw "CSV-Datei nicht gefunden: $CsvPath"
}

$secureToken = Read-Host 'Tempo API Token' -AsSecureString
$token = Get-PlainTextFromSecureString -SecureString $secureToken
if ([string]::IsNullOrWhiteSpace($token)) { throw 'Es wurde kein Token eingegeben.' }
$script:Headers = @{ Authorization = "Bearer $token" }

try {
    $rows = @(Import-Csv -LiteralPath $CsvPath -Delimiter ';' -Encoding UTF8)
    if ($rows.Count -eq 0) { throw 'Die CSV enthält keine Buchungen.' }

    $requiredColumns = @('Datum','Startzeit','JiraTicket','DauerSekunden','Beschreibung')
    $columns = @($rows[0].PSObject.Properties.Name)
    foreach ($column in $requiredColumns) {
        if ($column -notin $columns) { throw "Pflichtspalte fehlt: $column" }
    }

    $prepared = foreach ($row in $rows) {
        $date = Convert-ToIsoDate -Date $row.Datum
        $ticket = ([string]$row.JiraTicket).Trim().ToUpperInvariant()
        if ($ticket -notmatch '^RIGHTS-\d+$') { throw "Ungültiges Jira-Ticket: $ticket" }

        $seconds = 0
        if (-not [int]::TryParse(([string]$row.DauerSekunden).Trim(), [ref]$seconds) -or $seconds -le 0) {
            throw "Ungültige DauerSekunden für ${ticket}: $($row.DauerSekunden)"
        }

        $startTime = ([string]$row.Startzeit).Trim()
        if ($startTime -notmatch '^([01]\d|2[0-3]):[0-5]\d$') {
            throw "Ungültige Startzeit für ${ticket}: $startTime"
        }

        [pscustomobject]@{
            Date        = $date
            StartTime   = "$startTime`:00"
            Ticket      = $ticket
            IssueId     = $null
            Seconds     = $seconds
            Description = ([string]$row.Beschreibung).Trim()
        }
    }

    Write-Host 'Jira-Issue-IDs werden über Tempo aufgelöst ...' -ForegroundColor Cyan
    $issueMap = @{}
    foreach ($ticket in @($prepared.Ticket | Sort-Object -Unique)) {
        $issueMap[$ticket] = Resolve-IssueId -IssueKey $ticket
        Write-Host ("  {0} -> {1}" -f $ticket, $issueMap[$ticket])
    }
    foreach ($item in $prepared) { $item.IssueId = $issueMap[$item.Ticket] }

    $from = ($prepared.Date | Sort-Object | Select-Object -First 1)
    $to   = ($prepared.Date | Sort-Object | Select-Object -Last 1)
    $existingUri = "$TempoBaseUrl/worklogs/user/$AccountId?from=$from&to=$to&limit=1000"
    $existingResponse = Invoke-TempoApi -Method GET -Uri $existingUri
    $existing = @($existingResponse.results)

    # Use occurrence counts, so multiple legitimate identical rows in one CSV remain possible.
    $existingCounts = @{}
    foreach ($worklog in $existing) {
        $signature = Get-Signature -Date ([string]$worklog.startDate) `
                                   -IssueId ([string]$worklog.issue.id) `
                                   -Seconds ([int]$worklog.timeSpentSeconds) `
                                   -Description ([string]$worklog.description)
        if (-not $existingCounts.ContainsKey($signature)) { $existingCounts[$signature] = 0 }
        $existingCounts[$signature]++
    }

    $seenCsvCounts = @{}
    $plan = foreach ($item in $prepared) {
        $signature = Get-Signature -Date $item.Date -IssueId $item.IssueId `
                                   -Seconds $item.Seconds -Description $item.Description
        if (-not $seenCsvCounts.ContainsKey($signature)) { $seenCsvCounts[$signature] = 0 }
        $seenCsvCounts[$signature]++
        $existingCount = if ($existingCounts.ContainsKey($signature)) { $existingCounts[$signature] } else { 0 }
        $status = if ($seenCsvCounts[$signature] -le $existingCount) { 'VORHANDEN' } else { 'NEU' }

        [pscustomobject]@{
            Status       = $status
            Datum        = $item.Date
            Start        = $item.StartTime
            Ticket       = $item.Ticket
            Stunden      = [math]::Round($item.Seconds / 3600, 2)
            Beschreibung = $item.Description
            Item         = $item
        }
    }

    Write-Host ''
    $plan | Select-Object Status, Datum, Start, Ticket, Stunden, Beschreibung | Format-Table -AutoSize
    $newItems = @($plan | Where-Object Status -eq 'NEU')
    $existingItems = @($plan | Where-Object Status -eq 'VORHANDEN')
    $newHours = [math]::Round((($newItems | ForEach-Object { $_.Item.Seconds } | Measure-Object -Sum).Sum / 3600), 2)

    Write-Host ("Vorhanden: {0} | Neu: {1} | Neu zu buchen: {2} h" -f $existingItems.Count, $newItems.Count, $newHours) -ForegroundColor Yellow

    if (-not $Import) {
        Write-Host ''
        Write-Host 'TESTMODUS: Es wurde nichts in Tempo geschrieben.' -ForegroundColor Green
        Write-Host 'Für den echten Import erneut mit -Import starten.'
        return
    }

    if ($newItems.Count -eq 0) {
        Write-Host 'Keine neuen Buchungen vorhanden.' -ForegroundColor Green
        return
    }

    Write-Host ''
    Write-Host 'Import wird ausgeführt ...' -ForegroundColor Cyan
    $results = foreach ($entry in $newItems) {
        $item = $entry.Item
        $body = @{
            authorAccountId = $AccountId
            description = $item.Description
            issueId = [long]$item.IssueId
            startDate = $item.Date
            startTime = $item.StartTime
            timeSpentSeconds = $item.Seconds
        }
        try {
            $created = Invoke-TempoApi -Method POST -Uri "$TempoBaseUrl/worklogs" -Body $body
            [pscustomobject]@{
                Status = 'ERFOLG'
                Ticket = $item.Ticket
                Datum = $item.Date
                Stunden = [math]::Round($item.Seconds / 3600, 2)
                TempoWorklogId = $created.tempoWorklogId
                Meldung = ''
            }
        }
        catch {
            [pscustomobject]@{
                Status = 'FEHLER'
                Ticket = $item.Ticket
                Datum = $item.Date
                Stunden = [math]::Round($item.Seconds / 3600, 2)
                TempoWorklogId = $null
                Meldung = $_.Exception.Message
            }
        }
    }

    Write-Host ''
    $results | Format-Table -AutoSize
    $logPath = Join-Path (Split-Path -Parent $CsvPath) ("TempoImport-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $results | Export-Csv -LiteralPath $logPath -Delimiter ';' -NoTypeInformation -Encoding UTF8
    Write-Host "Protokoll: $logPath"

    if (@($results | Where-Object Status -eq 'FEHLER').Count -gt 0) {
        throw 'Mindestens eine Buchung ist fehlgeschlagen. Details stehen im Protokoll.'
    }
}
finally {
    $token = $null
    $script:Headers = $null
}
