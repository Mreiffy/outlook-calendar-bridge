param([Parameter(Mandatory)][string] $ModulePath)

$ErrorActionPreference = 'Stop'
$fixture = @{ Calls = [System.Collections.Generic.List[string]]::new(); Version = 'W/"v1"'; Organizer = $true
              Token = [guid]::NewGuid().ToString(); Guests = @(); Attached = $false }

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
            if ($fixture.Availability) {
                if ($Uri -notmatch 'iCalUId' -or $Uri -notmatch 'transactionId' -or $Uri -match 'attendees|bodyPreview') {
                    throw 'Unexpected availability fields.'
                }
                if (($Uri -match 'webLink,onlineMeeting,isReminderOn,reminderMinutesBeforeStart') -ne $fixture.Mirror) {
                    throw 'Mirror metadata should be included only on a shared read.'
                }
                return @{ value = @([pscustomobject]@{ id = 'id' }) }
            }
            if ($Uri -notmatch 'changeKey' -or $Uri -notmatch 'transactionId') { throw 'Missing sync metadata.' }
            return @{ value = @([pscustomobject]@{ id = 'id'; attendees = @(@{ emailAddress = @{ name = 'Sample Guest' } }) }) }
        }
        if (-not $Uri.StartsWith('https://graph.microsoft.com/v1.0/me/calendar/events/id?')) {
            throw 'Unexpected target calendar.'
        }
        if ($fixture.Availability) {
            if ($Uri -notmatch 'hasAttachments') { throw 'Missing attachment status.' }
            return [pscustomobject]@{ '@odata.etag' = $fixture.Version; transactionId = $fixture.Token; subject = 'Busy'
                sensitivity = 'private'; showAs = 'busy'; isReminderOn = $false; isCancelled = $false
                isOrganizer = $true; type = 'singleInstance'; attendees = $fixture.Guests; bodyPreview = $fixture.Note
                hasAttachments = $fixture.Attached }
        }
        return [pscustomobject]@{ '@odata.etag' = $fixture.Version; isCancelled = $false;
            sensitivity = 'normal'; isOrganizer = $fixture.Organizer; type = 'singleInstance'; attendees = $fixture.Guests
            id = 'id'; transactionId = $fixture.Token }
    }
    if ($Uri -notlike 'https://graph.microsoft.com/v1.0/me/calendar/events*' -or $Headers.Prefer -notmatch 'ImmutableId') {
        throw 'Unexpected write target.'
    }
    if ($Uri -ne 'https://graph.microsoft.com/v1.0/me/calendar/events' -and $Headers['If-Match'] -cne $fixture.Version) {
        throw 'Missing version precondition.'
    }
    if ($Body) {
        $payload = $Body | ConvertFrom-Json -AsHashtable
        if ($fixture.Availability) {
            $allowed = @('start','end')
            if ($Method -eq 'POST') {
                $allowed += @('subject','showAs','sensitivity','isReminderOn','transactionId')
                if ($payload.subject -cne 'Busy' -or $payload.showAs -ne 'busy' -or $payload.sensitivity -ne 'private' -or
                    $payload.isReminderOn -ne $false -or $payload.transactionId -cne $fixture.Token) { throw 'Invalid privacy settings.' }
            }
            if ($payload.start.timeZone -ne 'UTC' -or $payload.end.timeZone -ne 'UTC' -or
                (Compare-Object ($allowed | Sort-Object) ($payload.Keys | Sort-Object))) { throw 'Unexpected availability payload.' }
        }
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
    $fixture.Organizer = $true
    $probe = $base + @{probe=$fixture.Token}
    Test-Operation ($probe + @{op='inspect'}) $true
    $actual = (Get-Content -Raw $outfile | ConvertFrom-Json)[0]
    if ($actual.event.transactionId -ne $fixture.Token) { throw 'The probe could not verify its remote identity.' }
    Test-Operation @{op='create'; key=$fixture.Token; probe=$fixture.Token;
        body=@{subject='Test'; transactionId=$fixture.Token; showAs='free'; isReminderOn=$false}} $true
    Test-Operation ($probe + @{op='patch'; body=@{location=@{displayName='Checked in Outlook'}}}) $true
    $fixture.Guests = @(@{ emailAddress=@{ name='Sample guest' } })
    Test-Operation ($probe + @{op='inspect'}) $false
    Test-Operation ($probe + @{op='delete'}) $false
    $fixture.Guests = @()
    $fixture.Token = [guid]::NewGuid().ToString()
    Test-Operation ($probe + @{op='delete'}) $false
    if ($fixture.Calls.Count -ne 6) { throw 'A protected test appointment was changed.' }
    $run.Remove('WriteAccess')
    $run.Availability = $true
    $fixture.Availability = $true
    $reader = $run.Clone()
    $reader.Remove('ChangesFile')
    foreach ($mirror in @($false, $true)) {
        $fixture.Mirror = $mirror
        & (Join-Path $PSScriptRoot 'graph.ps1') @reader -IncludeMirror:$mirror
    }
    $slot = @{ key=$fixture.Token; start='2026-12-20T12:00:00'; end='2026-12-20T13:00:00' }
    Test-Operation ($slot + @{op='create'}) $true
    Test-Operation ($slot + @{op='ensure';id='id'}) $true
    Test-Operation @{op='delete';key=$fixture.Token;id='id'} $true
    Test-Operation ($slot + @{op='create';body=@{subject='Personal'}}) $false
    Test-Operation @{op='delete';key=[guid]::NewGuid().ToString();id='id'} $false
    $fixture.Guests = @(@{emailAddress=@{name='Test'}})
    Test-Operation @{op='delete';key=$fixture.Token;id='id'} $false
    $fixture.Guests = @()
    $fixture.Note = 'An Outlook edit'
    Test-Operation ($slot + @{op='ensure';id='id'}) $false
    $fixture.Note = ''
    foreach ($attached in @($true, $null)) {
        $fixture.Attached = $attached
        Test-Operation @{op='delete';key=$fixture.Token;id='id'} $false
        Test-Operation ($slot + @{op='ensure';id='id'}) $false
        if (-not (Get-Content -Raw $outfile | ConvertFrom-Json)[0].protected) { throw 'Expected a protected appointment.' }
    }
    if ($fixture.Calls.Count -ne 9) { throw 'A protected Busy appointment was changed.' }
    Write-Output 'Verified calendar writes, private times-only payloads, Busy block ownership and guest protection.'
} finally {
    Remove-Item -LiteralPath $infile,$outfile
}
