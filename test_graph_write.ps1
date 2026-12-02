param([Parameter(Mandatory)][string] $ModulePath)

$ErrorActionPreference = 'Stop'
$fixture = @{ Calls = [System.Collections.Generic.List[string]]::new(); Version = 'W/"v1"'; Organizer = $true }

function Connect-MgGraph {
    param($TenantId, $LoginHint, $Scopes, $ContextScope, [switch]$NoWelcome)
    if ($Scopes -ne 'Calendars.ReadWrite' -or $LoginHint -ne 'work@example.com') { throw 'Unexpected permission or account.' }
}
function Get-MgContext { @{ Scopes = @('Calendars.ReadWrite') } }

function Invoke-MgGraphRequest {
    param($Method, $Uri, $Headers, $OutputType, $Body, $ContentType)
    if ($Uri -eq 'https://graph.microsoft.com/v1.0/me/calendar?$select=owner') {
        return [pscustomobject]@{ owner = @{ address = 'work@example.com' } }
    }
    if ($Method -eq 'GET') {
        if ($Uri -like '*calendarView?*') {
            if ($Uri -notmatch 'changeKey' -or $Uri -notmatch 'transactionId') { throw 'Missing sync metadata.' }
            return @{ value = @([pscustomobject]@{ id = 'id'; attendees = @(@{ emailAddress = @{ name = 'Sample Guest' } }) }) }
        }
        if (-not $Uri.StartsWith('https://graph.microsoft.com/v1.0/me/calendar/events/id?')) {
            throw 'Unexpected target calendar.'
        }
        return [pscustomobject]@{ '@odata.etag' = $fixture.Version; isCancelled = $false;
            sensitivity = 'normal'; isOrganizer = $fixture.Organizer; type = 'singleInstance'; attendees = @() }
    }
    if ($Uri -notlike 'https://graph.microsoft.com/v1.0/me/calendar/events*' -or $Headers.Prefer -notmatch 'ImmutableId') {
        throw 'Unexpected write target.'
    }
    if ($Uri -ne 'https://graph.microsoft.com/v1.0/me/calendar/events' -and $Headers['If-Match'] -cne $fixture.Version) {
        throw 'Missing version precondition.'
    }
    if ($Body) {
        $payload = $Body | ConvertFrom-Json -AsHashtable
        if ($payload.attendees) { throw 'Unexpected invited guest.' }
        if ($Uri.EndsWith('/accept') -and $payload.sendResponse -ne $true) { throw 'Wrong response setting.' }
    }
    $fixture.Calls.Add("$Method $Uri")
    return [pscustomobject]@{ id = 'id' }
}

$infile = [IO.Path]::GetTempFileName()
$outfile = [IO.Path]::GetTempFileName()
$run = @{ Tenant = 'demo'; Account = 'work@example.com'; Start = '2026-12-01'; End = '2026-12-04';
          OutputFile = $outfile; ModulePath = $ModulePath; ChangesFile = $infile; WriteAccess = $true }
function Test-Operation($change, $expected) {
    ConvertTo-Json -InputObject @($change) -Depth 8 | Set-Content $infile
    & (Join-Path $PSScriptRoot 'graph.ps1') @run
    $reply = Get-Content -Raw $outfile | ConvertFrom-Json
    if ([bool]$reply[0].ok -ne $expected) { throw "Unexpected result for $($change.op)." }
}
try {
    $reader = $run.Clone()
    $reader.Remove('ChangesFile')
    & (Join-Path $PSScriptRoot 'graph.ps1') @reader
    $rows = Get-Content -Raw $outfile | ConvertFrom-Json -NoEnumerate
    if (-not $rows[0].bridgeHasGuests -or $rows[0].PSObject.Properties['attendees']) {
        throw 'Calendar read should retain only whether the event has guests.'
    }
    Test-Operation @{ op='create'; key='draft'; body=@{ subject='Appointment'; transactionId='unique' }} $true
    $base = @{ key='copy'; id='id'; version=$fixture.Version; kind='appointment' }
    Test-Operation ($base + @{ op='patch'; body=@{subject='Edited'} }) $true
    Test-Operation ($base + @{ op='delete' }) $true
    $fixture.Version = 'W/"v2"'
    Test-Operation ($base + @{ op='patch'; body=@{subject='Too late'} }) $false
    $base.version = $fixture.Version
    $fixture.Organizer = $false
    Test-Operation ($base + @{ op='patch'; body=@{subject='Not my meeting'} }) $false
    Test-Operation ($base + @{ op='accept' }) $true
    if ($fixture.Calls.Count -ne 4) { throw 'An unexpected mutation was attempted.' }
    Write-Output 'Verified appointment creation, edit, deletion, RSVP, and stale-version and organizer checks.'
} finally {
    Remove-Item -LiteralPath $infile,$outfile
}
