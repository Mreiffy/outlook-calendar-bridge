param(
    [Parameter(Mandatory)][string] $Tenant,
    [Parameter(Mandatory)][string] $Account,
    [Parameter(Mandatory)][string] $OutputFile,
    [Parameter(Mandatory)][string] $Start,
    [Parameter(Mandatory)][string] $End,
    [string] $ModulePath = (Join-Path $PSScriptRoot 'tools/graph/Microsoft.Graph.Authentication.psd1'),
    [switch] $WriteAccess,
    [switch] $Availability,
    [switch] $IncludeMirror,
    [switch] $IncludeTransactions,
    [string] $DeltaFile,
    [string] $ChangesFile
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$stage = 'Sign-in'
$graph = 'https://graph.microsoft.com/v1.0'
$headers = @{ Prefer = 'outlook.timezone="UTC", IdType="ImmutableId"' }

function Invoke-BusyChange($change) {
    $token = $change.key
    $op = $change.op
    if ($token -cnotmatch '^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$' -or $op -notin @('create','ensure','delete')) {
        throw 'Invalid Busy block operation.'
    }
    foreach ($key in $change.Keys) {
        if ($key -notin @('key','op','id','start','end')) { throw 'Unexpected Busy block field.' }
    }
    $params = @{ Headers = $headers.Clone(); OutputType = 'PSObject' }
    $uri = "$graph/me/calendar/events"
    if ($op -ne 'delete') {
        $format = 'yyyy-MM-ddTHH:mm:ss'
        $a = [datetime]::ParseExact($change.start, $format, [cultureinfo]::InvariantCulture)
        $b = [datetime]::ParseExact($change.end, $format, [cultureinfo]::InvariantCulture)
        if ($b -le $a) { throw 'Invalid Busy block interval.' }
        $body = @{ start = @{ dateTime = $change.start; timeZone = 'UTC' }
            end = @{ dateTime = $change.end; timeZone = 'UTC' } }
    }
    if ($op -eq 'create') {
        $body += @{ subject = 'Busy'; showAs = 'busy'; sensitivity = 'private'; isReminderOn = $false; transactionId = $token }
        $method = 'POST'
    } else {
        if (-not $change.id) { throw 'Missing Busy block identifier.' }
        $uri += '/' + [Uri]::EscapeDataString($change.id)
        $fields = '?$select=id,transactionId,changeKey,subject,sensitivity,showAs,isReminderOn,isCancelled,isOrganizer,type,attendees,bodyPreview,location,hasAttachments'
        $current = Invoke-MgGraphRequest -Method GET -Uri ($uri + $fields) @params
        if ($current.transactionId -cne $token -or $current.subject -cne 'Busy' -or $current.sensitivity -ne 'private' -or
            $current.showAs -ne 'busy' -or $current.isReminderOn -ne $false -or $current.isCancelled -ne $false -or
            $current.isOrganizer -ne $true -or $current.type -ne 'singleInstance' -or $null -eq $current.attendees -or
            $current.attendees.Count -ne 0 -or $current.bodyPreview -or $current.location.displayName -or
            $current.hasAttachments -ne $false) {
            return @{ protected = $true }
        }
        $version = $current.'@odata.etag'
        if (-not $version -and $current.changeKey) { $version = 'W/"' + $current.changeKey + '"' }
        if (-not $version) { return @{ protected = $true } }
        $params.Headers['If-Match'] = $version
        $method = if ($op -eq 'ensure') { 'PATCH' } else { 'DELETE' }
    }
    if ($op -ne 'delete') {
        $params.Body = ConvertTo-Json -InputObject $body -Depth 4 -Compress
        $params.ContentType = 'application/json'
    }
    $response = Invoke-MgGraphRequest -Method $method -Uri $uri @params
    if ($op -eq 'create' -and -not $response.id) { throw 'Missing Busy block receipt.' }
    return @{ ok = $true; id = $response.id }
}

function Invoke-CalendarChange($change) {
    $op = $change.op
    $argsForGraph = @{ Headers = $headers.Clone(); OutputType = 'PSObject' }
    $probe = $change.probe
    if ($probe -and ($probe -notmatch '^[0-9a-f-]{36}$' -or $op -notin @('create','inspect','patch','delete'))) {
        throw 'Invalid connection test operation.'
    }
    if ($op -eq 'create') {
        if (-not $change.body.transactionId -or $change.body.ContainsKey('attendees')) {
            throw 'Invalid appointment.'
        }
        if ($probe -and ($change.body.transactionId -cne $probe -or $change.body.isReminderOn -ne $false -or
                $change.body.showAs -ne 'free')) { throw 'Invalid test appointment.' }
        $method = 'POST'
        $uri = "$graph/me/calendar/events"
        $body = $change.body
    } else {
        $inspecting = $op -eq 'inspect' -and $probe
        if ((-not $inspecting -and ($op -notin @('patch','delete','accept','tentativelyAccept','decline') -or
                -not $change.version)) -or -not $change.id) { throw 'Invalid event operation.' }
        $uri = "$graph/me/calendar/events/" + [Uri]::EscapeDataString($change.id)
        $fields = '?$select=id,changeKey,isOrganizer,attendees,type,sensitivity,responseStatus,isCancelled'
        if ($probe) { $fields += ',transactionId,subject,start,end,isAllDay,location,showAs' }
        $current = Invoke-MgGraphRequest -Method GET -Uri ($uri + $fields) @argsForGraph
        if ($probe -and ($current.transactionId -cne $probe -or $current.type -ne 'singleInstance' -or
                $current.isOrganizer -ne $true -or $null -eq $current.attendees -or $current.attendees.Count -ne 0 -or
                $current.sensitivity -ne 'normal' -or $current.isCancelled -ne $false)) {
            return @{ protected = $true }
        }
        if ($inspecting) { return @{ ok = $true; event = $current } }
        $version = $current.'@odata.etag'
        if (-not $version -and $current.changeKey) { $version = 'W/"' + $current.changeKey + '"' }
        if ($version -cne $change.version -or $current.isCancelled) { return @{ stale = $true } }
        $argsForGraph.Headers['If-Match'] = $version
        if ($op -in @('accept','tentativelyAccept','decline')) {
            if ($current.isOrganizer -ne $false -or $current.sensitivity -ne 'normal') {
                return @{ stale = $true }
            }
            $uri += "/$op"
            $method = 'POST'
            $body = @{ sendResponse = $true }
        } else {
            if ($current.type -ne 'singleInstance' -or $current.sensitivity -ne 'normal' -or
                $current.isOrganizer -ne $true -or
                ($current.attendees.Count -gt 0 -and $change.kind -ne 'organizedMeeting')) {
                return @{ stale = $true }
            }
            $method = if ($op -eq 'patch') { 'PATCH' } else { 'DELETE' }
            $body = $change.body
        }
    }
    if ($null -ne $body) {
        if ($op -in @('patch','create')) {
            $allowed = @('subject','start','end','isAllDay','location','showAs')
            if ($op -eq 'create') { $allowed += 'transactionId' }
            if ($probe -and $op -eq 'create') { $allowed += 'isReminderOn' }
            foreach ($key in $body.Keys) {
                if ($key -notin $allowed) { throw 'Invalid event field.' }
            }
        }
        $argsForGraph.Body = ConvertTo-Json -InputObject $body -Depth 8 -Compress
        $argsForGraph.ContentType = 'application/json'
    }
    $response = Invoke-MgGraphRequest -Method $method -Uri $uri @argsForGraph
    if ($op -eq 'create' -and -not $response.id) { throw 'Missing appointment identifier.' }
    return @{ ok = $true; id = $response.id }
}

try {
    Import-Module $ModulePath -Global
    $scope = if ($WriteAccess -or $Availability) { 'Calendars.ReadWrite' } else { 'Calendars.ReadBasic' }
    # Use the same cached, account-hinted credential on setup and subsequent refreshes.
    $connection = @{ TenantId = $Tenant; LoginHint = $Account; Scopes = $scope; ContextScope = 'CurrentUser'; NoWelcome = $true }
    Connect-MgGraph @connection -ErrorAction Stop
    $context = Get-MgContext
    if (-not $context -or (($WriteAccess -or $Availability) -and $context.Scopes -notcontains $scope)) {
        throw 'Calendar consent is required.'
    }
    $stage = 'Calendar read'
    $calendar = Invoke-MgGraphRequest -Method GET -Uri ($graph + '/me/calendar?$select=owner') -OutputType PSObject
    if ($calendar.owner.address -ine $Account) {
        $stage = 'Account mismatch'
        throw 'The primary Outlook calendar does not match this account.'
    }
    $result = [System.Collections.Generic.List[object]]::new()
    if ($DeltaFile) {
        if ($ChangesFile -or $WriteAccess) { throw 'Invalid read mode.' }
        $request = Get-Content -Raw -LiteralPath $DeltaFile | ConvertFrom-Json -DateKind String
        $uri = $request.cursor
        $reset = !$uri
        if (!$uri) {
            $a = [Uri]::EscapeDataString($Start)
            $b = [Uri]::EscapeDataString($End)
            $uri = "$graph/me/calendarView/delta?startDateTime=$a&endDateTime=$b"
        }
        $headers.Prefer += ', odata.maxpagesize=1000'
        $headers['Accept-Encoding'] = 'gzip'
        $visited = [System.Collections.Generic.HashSet[string]]::new()
        $fields = 'id,subject,start,end,isAllDay,isCancelled,location,sensitivity,showAs,originalStartTimeZone,originalEndTimeZone,webLink,onlineMeeting,isReminderOn,reminderMinutesBeforeStart,iCalUId,type,isOrganizer,transactionId'.Split(',')
        try {
            do {
                $parsed = [Uri] $uri
                if ($parsed.Scheme -ne 'https' -or $parsed.Authority -ne 'graph.microsoft.com' -or $parsed.UserInfo -or
                    $parsed.AbsolutePath -ine '/v1.0/me/calendarView/delta' -or -not $parsed.Query -or
                    -not $visited.Add($uri) -or $visited.Count -gt 200) { throw 'Invalid calendar changes link.' }
                $page = Invoke-MgGraphRequest -Method GET -Uri $uri -Headers $headers -OutputType PSObject
                if ($null -eq $page.value) { throw 'Incomplete calendar changes.' }
                if (!$reset) {
                    foreach ($event in $page.value) {
                        if ($event.'@removed') {
                            $result.Add(@{id = $event.id; '@removed' = $true})
                        } elseif ($event.type -eq 'singleInstance') {
                            $item = @{}
                            foreach ($field in $fields) {
                                if ($event.PSObject.Properties[$field]) { $item[$field] = $event.$field }
                            }
                            $result.Add($item)
                        } else {
                            # Sparse occurrences do not carry the title, link or alert.
                            $reset = $true
                            $result.Clear()
                            break
                        }
                    }
                }
                $uri = $page.'@odata.nextLink'
            } while ($uri)
            $delta = @{cursor = $page.'@odata.deltaLink'; reset = $reset; rows = $result.ToArray()}
        } catch {
            $status = [int]($_.Exception.Response.StatusCode ?? $_.Exception.ResponseStatusCode)
            if ($status -notin @(400,403,404,410,501)) { throw }
            $delta = @{reset = $true; rows = @()}
        }
        ConvertTo-Json -InputObject $delta -Depth 10 -Compress | Set-Content -LiteralPath $OutputFile -Encoding utf8NoBOM
        exit 0
    } elseif ($ChangesFile) {
        if (-not ($WriteAccess -or $Availability)) { throw 'Calendar write consent is required.' }
        $stage = 'Calendar write'
        $changes = Get-Content -Raw -LiteralPath $ChangesFile | ConvertFrom-Json -AsHashtable -NoEnumerate -DateKind String
        foreach ($change in $changes) {
            try {
                $reply = if ($Availability) { Invoke-BusyChange $change } else { Invoke-CalendarChange $change }
            } catch {
                $status = [int]($_.Exception.Response.StatusCode ?? $_.Exception.ResponseStatusCode)
                $reply = @{ ok = $false; status = $status; stale = $status -in @(404,409,412) }
            }
            $reply.key = $change.key
            $result.Add($reply)
            if (-not $reply.ok -and -not $reply.stale -and -not ($Availability -and $reply.protected)) { break }
        }
    } else {
        $fields = 'id,subject,start,end,isAllDay,isCancelled,location,sensitivity,showAs,originalStartTimeZone,originalEndTimeZone,webLink,onlineMeeting,isReminderOn,reminderMinutesBeforeStart'
        if ($Availability -and $IncludeMirror) {
            $fields += ',iCalUId,type,isOrganizer,transactionId'
        } elseif ($Availability) {
            $fields = 'id,iCalUId,subject,start,end,isAllDay,originalStartTimeZone,originalEndTimeZone,isCancelled,showAs,sensitivity,type,isOrganizer,isReminderOn,transactionId'
        } elseif ($WriteAccess) { $fields += ',changeKey,type,isOrganizer,attendees,responseStatus,transactionId' }
        elseif ($IncludeTransactions) { $fields += ',transactionId,type,iCalUId' }
        else { $fields += ',type,iCalUId' }
        $startQuery = [Uri]::EscapeDataString($Start)
        $endQuery = [Uri]::EscapeDataString($End)
        $headers['Accept-Encoding'] = 'gzip'
        $uri = "$graph/me/calendarView?startDateTime=$startQuery&endDateTime=$endQuery&`$top=1000&`$select=$fields"
        $visited = [System.Collections.Generic.HashSet[string]]::new()
        while ($uri) {
            $parsed = [Uri] $uri
            if ($parsed.Scheme -ne 'https' -or $parsed.Authority -ne 'graph.microsoft.com' -or $parsed.UserInfo -or
                $parsed.AbsolutePath -notmatch '^/v1\.0/.*/calendarView$' -or
                -not $visited.Add($uri) -or $visited.Count -gt 200) {
                throw 'Microsoft Graph returned an unexpected calendar page URL.'
            }
            $page = Invoke-MgGraphRequest -Method GET -Uri $uri -Headers $headers -OutputType PSObject
            if ($null -eq $page.value) { throw 'Microsoft Graph returned an invalid calendar page.' }
            foreach ($event in $page.value) {
                if ($WriteAccess) {
                    # Event contents stay on the Mac. Only the fact that guests exist is needed.
                    $event | Add-Member -NotePropertyName bridgeHasGuests -NotePropertyValue ($event.attendees.Count -gt 0) -Force
                    $event.PSObject.Properties.Remove('attendees')
                }
                $result.Add($event)
            }
            $uri = $page.'@odata.nextLink'
        }
    }
    ConvertTo-Json -InputObject ($result.ToArray()) -Depth 10 -Compress |
        Set-Content -LiteralPath $OutputFile -Encoding utf8NoBOM
} catch {
    $code = [regex]::Match($_.Exception.ToString() + $_.ErrorDetails.Message, 'AADSTS[0-9]+').Value
    if ($code) { [Console]::Error.WriteLine("OUTLOOK_BRIDGE_FAILURE: ${stage} (${code})") }
    else { [Console]::Error.WriteLine("OUTLOOK_BRIDGE_FAILURE: ${stage}") }
    exit 1
}
