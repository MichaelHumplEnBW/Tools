param(
    [string]$OutputPath = (Join-Path $PSScriptRoot 'ikea-karlsruhe-events.json'),
    [string]$AlertStatePath = (Join-Path $PSScriptRoot 'ikea-karlsruhe-events.alert.json'),
    [string]$CountryCode = 'de',
    [string]$StoreNo = 'sto551',
    [string[]]$To
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$OutputEncoding = [System.Text.UTF8Encoding]::new()
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()

function Get-EventSnapshot {
    $uri = "https://customer.prod.store-events.ingka.com/api/v1.0/events?countryCode=$CountryCode&storeNo=$StoreNo&status=ACTIVE"
    $payload = & curl.exe -sS --compressed -H 'Accept: application/json' $uri | ConvertFrom-Json
    $events = if ($payload -is [System.Array]) { $payload } elseif ($payload.PSObject.Properties.Name -contains 'value') { $payload.value } else { @($payload) }

    @($events | Where-Object { $_ } | ForEach-Object {
        $slot = $_.timeSlots | Select-Object -First 1

        [pscustomobject]@{
            id = $_.id
            name = $_.eventDetails.de.eventName
            start = $slot.startDate
            end = $slot.endDate
            url = 'https://www.ikea.com' + $_.actualUrl
        }
    }) | Sort-Object start, name, id
}

function Read-Snapshot {
    param([string]$Path)

    if (Test-Path -LiteralPath $Path) {
        @((Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json))
    }
    else {
        @()
    }
}

function Write-Snapshot {
    param(
        [string]$Path,
        [object[]]$Snapshot
    )

    $directory = Split-Path -Parent $Path
    if ($directory -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    $Snapshot | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $Path -Encoding UTF8
}

function Read-AlertState {
    param([string]$Path)

    if (Test-Path -LiteralPath $Path) {
        Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    else {
        [pscustomobject]@{
            LastApiFailureMailUtc = $null
        }
    }
}

function Write-AlertState {
    param(
        [string]$Path,
        [datetime]$LastApiFailureMailUtc
    )

    $directory = Split-Path -Parent $Path
    if ($directory -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    [pscustomobject]@{
        LastApiFailureMailUtc = $LastApiFailureMailUtc.ToString('o')
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $Path -Encoding UTF8
}

function Send-TextMail {
    param(
        [string]$Subject,
        [string[]]$Recipients,
        [string[]]$BodyLines
    )

    if (-not $Recipients -or $Recipients.Count -eq 0) {
        throw 'Es wurden keine Mail-Empfänger angegeben.'
    }

    $BodyLines | & mail -s $Subject @Recipients
}

function Format-EventText {
    param([object]$Event)

    @(
        "- $($Event.name)"
        "  $($Event.start) - $($Event.end)"
        "  $($Event.url)"
    )
}

function Send-ChangeMail {
    param(
        [object[]]$Added,
        [object[]]$Removed,
        [object[]]$Modified,
        [string]$SnapshotPath,
        [string[]]$Recipients
    )

    if (-not $Recipients -or $Recipients.Count -eq 0) {
        throw 'Es wurden keine Mail-Empfänger angegeben. Bitte -To angeben.'
    }

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('Die Veranstaltungsübersicht von IKEA Karlsruhe hat sich geändert.')

    if ($Added.Count -gt 0) {
        $lines.Add('Neue Veranstaltungen:')
        foreach ($item in $Added) {
            foreach ($line in (Format-EventText -Event $item)) {
                $lines.Add($line)
            }
            $lines.Add('')
        }
    }

    if ($Modified.Count -gt 0) {
        $lines.Add('Geänderte Veranstaltungen:')
        foreach ($item in $Modified) {
            $lines.Add("- vorher: $($item.Previous.name)")
            $lines.Add("  neu: $($item.Current.name)")
            $lines.Add("  $($item.Current.url)")
            $lines.Add('')
        }
    }

    if ($Removed.Count -gt 0) {
        $lines.Add('Entfernte Veranstaltungen:')
        foreach ($item in $Removed) {
            $lines.Add("- $($item.name)")
            $lines.Add("  $($item.url)")
            $lines.Add('')
        }
    }

    $lines.Add("Aktueller Snapshot: $SnapshotPath")

    $subject = if ($Added.Count -gt 0) {
        if ($Added.Count -eq 1) {
            "$($Added[0].name) - neue Veranstaltung bei IKEA Karlsruhe"
        }
        else {
            "$($Added.Count) neue Veranstaltungen bei IKEA Karlsruhe"
        }
    }
    elseif ($Modified.Count -gt 0 -or $Removed.Count -gt 0) {
        'Änderung bei IKEA Karlsruhe'
    }
    else {
        'Keine Änderung bei IKEA Karlsruhe'
    }

    Send-TextMail -Subject $subject -Recipients $Recipients -BodyLines $lines.ToArray()
}

function Send-ApiFailureMail {
    param(
        [System.Management.Automation.ErrorRecord]$ErrorRecord,
        [string[]]$Recipients,
        [string]$StatePath
    )

    if (-not $Recipients -or $Recipients.Count -eq 0) {
        throw 'Es wurden keine Mail-Empfänger angegeben. Bitte -To angeben.'
    }

    $state = Read-AlertState -Path $StatePath
    $now = [DateTime]::UtcNow
    $lastSent = $null

    if ($state.LastApiFailureMailUtc) {
        $lastSent = [DateTime]::Parse($state.LastApiFailureMailUtc).ToUniversalTime()
    }

    if ($lastSent -and ($now - $lastSent).TotalMinutes -lt 60) {
        return [pscustomobject]@{
            Sent = $false
            Throttled = $true
            LastSentUtc = $lastSent
        }
    }

    $body = @(
        'Die IKEA Karlsruhe Events-API ist aktuell nicht erreichbar.'
        "Zeitpunkt (UTC): $($now.ToString('o'))"
        "Fehler: $($ErrorRecord.Exception.Message)"
        ''
        'Die Benachrichtigung wird max. einmal pro Stunde versendet.'
    )

    Send-TextMail -Subject '[IKEA Karlsruhe] API nicht erreichbar' -Recipients $Recipients -BodyLines $body
    Write-AlertState -Path $StatePath -LastApiFailureMailUtc $now

    [pscustomobject]@{
        Sent = $true
        Throttled = $false
        LastSentUtc = $now
    }
}

try {
    $currentSnapshot = @(Get-EventSnapshot)
}
catch {
    $failureMailResult = Send-ApiFailureMail -ErrorRecord $_ -Recipients $To -StatePath $AlertStatePath
    [pscustomobject]@{
        Status = 'ApiUnavailable'
        FailureMailSent = $failureMailResult.Sent
        FailureMailThrottled = $failureMailResult.Throttled
        Error = $_.Exception.Message
    }
    throw
}

$previousSnapshot = Read-Snapshot -Path $OutputPath

$previousById = @{}
foreach ($item in $previousSnapshot) {
    $previousById[$item.id] = $item
}

$currentById = @{}
foreach ($item in $currentSnapshot) {
    $currentById[$item.id] = $item
}

$added = @($currentSnapshot | Where-Object { -not $previousById.ContainsKey($_.id) })
$removed = @($previousSnapshot | Where-Object { -not $currentById.ContainsKey($_.id) })
$modified = @(
    foreach ($item in $currentSnapshot) {
        if ($previousById.ContainsKey($item.id)) {
            $old = $previousById[$item.id]
            if (($old | ConvertTo-Json -Depth 4 -Compress) -ne ($item | ConvertTo-Json -Depth 4 -Compress)) {
                [pscustomobject]@{
                    Previous = $old
                    Current = $item
                }
            }
        }
    }
)

Write-Snapshot -Path $OutputPath -Snapshot $currentSnapshot

if ($previousSnapshot.Count -eq 0) {
    [pscustomobject]@{
        Status = 'Initialisiert'
        SnapshotPath = $OutputPath
        EventCount = $currentSnapshot.Count
    }
    return
}

if ($added.Count -gt 0 -or $removed.Count -gt 0 -or $modified.Count -gt 0) {
    Send-ChangeMail -Added $added -Removed $removed -Modified $modified -SnapshotPath $OutputPath -Recipients $To

    [pscustomobject]@{
        Status = 'Geaendert'
        SnapshotPath = $OutputPath
        EventCount = $currentSnapshot.Count
        AddedCount = $added.Count
        RemovedCount = $removed.Count
        ModifiedCount = $modified.Count
    }
}
else {
    [pscustomobject]@{
        Status = 'Unveraendert'
        SnapshotPath = $OutputPath
        EventCount = $currentSnapshot.Count
    }
}