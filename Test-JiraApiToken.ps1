[CmdletBinding()]
param(
    [string]$IssueKey = 'RIGHTS-11891'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-PlainTextFromSecureString {
    param([Parameter(Mandatory)][Security.SecureString]$SecureString)
    $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
    try {
        return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr)
    }
    finally {
        if ($ptr -ne [IntPtr]::Zero) {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
        }
    }
}

$email = Read-Host 'Atlassian E-Mail-Adresse'
$secureToken = Read-Host 'Jira API Token' -AsSecureString
$token = (Get-PlainTextFromSecureString -SecureString $secureToken).Trim()

if ([string]::IsNullOrWhiteSpace($email)) { throw 'Keine Atlassian E-Mail-Adresse eingegeben.' }
if ([string]::IsNullOrWhiteSpace($token)) { throw 'Kein Jira API Token eingegeben.' }
if ($IssueKey -notmatch '^[A-Z][A-Z0-9_]*-[0-9]+$') { throw "Ungueltiger Issue-Key: $IssueKey" }

try {
    $credentials = "${email}:${token}"
    $bytes = [Text.Encoding]::UTF8.GetBytes($credentials)
    $basic = [Convert]::ToBase64String($bytes)

    $headers = @{
        Authorization = "Basic $basic"
        Accept        = 'application/json'
    }

    # String pieces avoid chat clients turning the URL into copied HTML markup.
    $scheme = 'ht' + 'tps' + [char]58 + [char]47 + [char]47
    $hostName = 'rtltech' + '.atlassian.net'
    $encodedIssueKey = [uri]::EscapeDataString($IssueKey)
    $uri = $scheme + $hostName + '/rest/api/3/issue/' + $encodedIssueKey + '?fields=summary'

    Write-Host "`nTeste Jira-Zugriff fuer $IssueKey ..." -ForegroundColor Cyan
    $response = Invoke-RestMethod -Uri $uri -Method Get -Headers $headers

    Write-Host 'Erfolg.' -ForegroundColor Green
    [pscustomobject]@{
        Id      = $response.id
        Key     = $response.key
        Summary = $response.fields.summary
    } | Format-List
}
catch {
    $status = $null
    if ($_.Exception.Response) {
        try { $status = [int]$_.Exception.Response.StatusCode } catch {}
    }
    if ($status) {
        Write-Host "Jira-Aufruf fehlgeschlagen. HTTP-Status: $status" -ForegroundColor Red
        if ($status -eq 401) { Write-Host 'E-Mail-Adresse oder API-Token wurden nicht akzeptiert.' }
        elseif ($status -eq 403) { Write-Host 'Authentifizierung funktioniert, aber die Berechtigung fuer den Vorgang fehlt.' }
        elseif ($status -eq 404) { Write-Host 'Vorgang nicht gefunden oder fuer dieses Konto nicht sichtbar.' }
    }
    throw
}
finally {
    $token = $null
    $credentials = $null
    $basic = $null
    $headers = $null
}
