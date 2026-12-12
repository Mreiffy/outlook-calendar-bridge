param([string] $ModulePath = (Join-Path $PSScriptRoot 'tools/graph/Microsoft.Graph.Authentication.psd1'))

$ErrorActionPreference = 'Stop'
$fixture = @{ PageCount = 0; AuthModes = [System.Collections.Generic.List[bool]]::new() }

function Connect-MgGraph {
    param($TenantId, $LoginHint, $Scopes, $ContextScope, [switch] $UseDeviceCode, [switch] $NoWelcome)
    if ($TenantId -ne 'demo-tenant' -or $LoginHint -ne 'demo@example.com' -or $Scopes -ne 'Calendars.ReadBasic' -or
        $ContextScope -ne 'CurrentUser') {
        throw 'Unexpected authentication settings.'
    }
    $fixture.AuthModes.Add($UseDeviceCode.IsPresent)
}

function Get-MgContext { return @{ Account = "demo@example.com" } }

function Invoke-MgGraphRequest {
    param($Method, $Uri, $Headers, $OutputType)
    if ($Method -ne 'GET') {
        throw 'Graph requests must be read-only.'
    }
    if ($Uri.StartsWith('https://graph.microsoft.com/v1.0/me/calendar?')) {
        return @{ owner = @{ address = 'demo@example.com' } }
    }
    if ($Headers.Prefer -notmatch 'ImmutableId' -or $OutputType -ne 'PSObject') {
        throw 'Calendar fetch is missing the expected settings.'
    }
    $fixture.PageCount++
    if ($Uri -like '*/calendarView/delta?*') {
        if ($fixture.PageCount -eq 1) {
            $item = [pscustomobject]@{ id = 'changed'; type = 'singleInstance'; subject = 'Moved'; body = 'hidden'; attendees = @('private') }
            return @{ value = @($item); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/me/calendarView/delta?page' }
        }
        $removed = [pscustomobject]@{ id = 'removed'; '@removed' = @{reason = 'deleted'} }
        return @{ value = @($removed); '@odata.deltaLink' = 'https://graph.microsoft.com/v1.0/me/calendarView/delta?done' }
    }
    if ($fixture.PageCount -eq 1) {
        if ($Uri -notlike '*$select=id,subject*' -or $Uri -notlike '*$top=1000*' -or
            $Uri -notlike '*,webLink,onlineMeeting*' -or $Uri -notlike '*,isReminderOn*' -or
            $Uri -notlike '*,reminderMinutesBeforeStart*') {
            throw 'Calendar query did not include correct paging and field selection.'
        }
        return @{ value = @(@{ id = 'first' }); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/me/calendarView?next' }
    }
    return @{ value = @(@{ id = 'second' }) }
}

$temp = [IO.Path]::GetTempFileName()
try {
    $arguments = @{ Tenant = 'demo-tenant'; Account = 'demo@example.com'; OutputFile = $temp; ModulePath = $ModulePath;
                   Start = '2026-12-01T00:00:00+00:00'; End = '2026-12-04T00:00:00+00:00' }
    foreach ($attempt in 1..2) {
        $fixture.PageCount = 0
        & (Join-Path $PSScriptRoot 'graph.ps1') @arguments
        $items = Get-Content -Raw $temp | ConvertFrom-Json
        if (($items.id -join ',') -ne 'first,second') {
            throw 'Graph pages were not collected.'
        }
    }
    if ($fixture.AuthModes.Count -ne 2 -or $fixture.AuthModes.Contains($true)) {
        throw 'Setup and refresh must use the same account-hinted browser credential.'
    }
    "Verified account-hinted sign-in, reuse on refresh, and paged reads."
    $delta = [IO.Path]::GetTempFileName()
    try {
        $fixture.PageCount = 0
        '{"cursor":"https://graph.microsoft.com/v1.0/me/calendarView/delta?start"}' | Set-Content -LiteralPath $delta
        & (Join-Path $PSScriptRoot 'graph.ps1') @arguments -DeltaFile $delta
        $reply = Get-Content -Raw $temp | ConvertFrom-Json
        if ($reply.reset -or $reply.rows.Count -ne 2 -or $reply.rows[0].subject -ne 'Moved' -or
            $reply.rows[0].body -or $reply.rows[0].attendees -or !$reply.rows[1].'@removed' -or $reply.cursor -notlike '*?done') {
            throw 'Unexpected incremental calendar response.'
        }
        "Verified incremental paging, removal markers and field minimization."
    } finally { Remove-Item -LiteralPath $delta }

} finally {
    Remove-Item -LiteralPath $temp
}
