<#
.SYNOPSIS
    Mailbox quota report for Microsoft 365 / Exchange Online: who is close to the limit,
    who is over it, and which mailboxes are paying for a licence nobody uses.

.DESCRIPTION
    Two ways to run:

    Exchange mode (-UseExchangeOnline)
        Connects with the ExchangeOnlineManagement module (Connect-ExchangeOnline) and
        reads mailbox statistics. You need to be signed in to a tenant you administer.

    CSV mode (-InputCsv)
        Reads an export you already have, so the report can be produced anywhere and the
        logic can be tested without a tenant.

    For every mailbox it reports the size, the quota, the percentage used, a status
    (OK / Warning / Critical / Over quota) and the days since the mailbox was last used.

    Output: a table in the console, a CSV and an HTML report.

.PARAMETER WarnPercent
    Percentage of the quota that counts as a warning. Default 80.

.PARAMETER CriticalPercent
    Percentage of the quota that counts as critical. Default 95.

.PARAMETER InactiveDays
    A mailbox with no sign-in for this many days is listed as inactive. Default 90.
    Pass 0 to skip the inactivity part.

.PARAMETER Top
    How many of the largest mailboxes to list. Default 10.

.PARAMETER InputCsv
    CSV with columns: DisplayName, PrimarySmtpAddress, TotalItemSizeBytes,
    ProhibitSendQuotaBytes, LastLogonTime. Bytes are numbers; LastLogonTime may be
    empty. Anything else is ignored.

.PARAMETER OutputPath
    Base path for the reports. Default: .\mailbox-quota-<yyyy-MM-dd>

.EXAMPLE
    .\Get-MailboxQuotaReport.ps1 -UseExchangeOnline

.EXAMPLE
    .\Get-MailboxQuotaReport.ps1 -InputCsv .\samples\mailbox-stats.csv -WarnPercent 75

.EXAMPLE
    .\Get-MailboxQuotaReport.ps1 -SelfTest

.NOTES
    Read-only: it never changes a mailbox, a quota or a licence.
    Windows PowerShell 5.1+ or PowerShell 7. Exchange mode needs the
    ExchangeOnlineManagement module and a signed-in admin.
#>

[CmdletBinding(DefaultParameterSetName = 'Exchange')]
param(
    [Parameter(ParameterSetName = 'Exchange')]
    [switch]$UseExchangeOnline,

    [Parameter(ParameterSetName = 'Csv', Mandatory = $true)]
    [string]$InputCsv,

    [double]$WarnPercent = 80,
    [double]$CriticalPercent = 95,
    [int]$InactiveDays = 90,
    [int]$Top = 10,
    [string]$OutputPath,
    [switch]$SelfTest
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture

# ---------------------------------------------------------------------------
# Pure helpers
# ---------------------------------------------------------------------------

function Format-Size {
    param([double]$Bytes)
    if ($Bytes -ge 1TB) { return ('{0} TB' -f [math]::Round($Bytes / 1TB, 2)) }
    if ($Bytes -ge 1GB) { return ('{0} GB' -f [math]::Round($Bytes / 1GB, 1)) }
    if ($Bytes -ge 1MB) { return ('{0} MB' -f [math]::Round($Bytes / 1MB, 0)) }
    if ($Bytes -ge 1KB) { return ('{0} KB' -f [math]::Round($Bytes / 1KB, 0)) }
    return ('{0} B' -f [int]$Bytes)
}

function ConvertTo-Bytes {
    param([object]$Value)
    if ($null -eq $Value) { return 0 }
    $text = ([string]$Value).Trim()
    if ($text -eq '') { return 0 }
    # Exchange reports "18.4 GB (19,758,571,520 bytes)" or a plain number
    if ($text -match '\(([\d,\.]+)\s*bytes\)') { $text = $Matches[1] }
    $text = $text -replace ',', ''
    # "49 GB" style values, with or without a space
    if ($text -match '^([\d\.]+)\s*(?i)(KB|MB|GB|TB)$') {
        $value = 0.0
        if (-not [double]::TryParse($Matches[1], [System.Globalization.NumberStyles]::Float, $Inv, [ref]$value)) { return 0 }
        $unit = $Matches[2].ToUpperInvariant()
        $factor = 1KB
        if ($unit -eq 'MB') { $factor = 1MB }
        elseif ($unit -eq 'GB') { $factor = 1GB }
        elseif ($unit -eq 'TB') { $factor = 1TB }
        return [double]($value * $factor)
    }
    $number = 0.0
    if (-not [double]::TryParse($text, [System.Globalization.NumberStyles]::Float, $Inv, [ref]$number)) { return 0 }
    if ($number -lt 0) { return 0 }
    return [double]$number
}

function Get-QuotaStatus {
    param(
        [double]$UsedBytes,
        [double]$QuotaBytes,
        [double]$WarnPct = 80,
        [double]$CriticalPct = 95
    )
    if ($QuotaBytes -le 0) { return 'Unknown' }
    $pct = [math]::Round(($UsedBytes / $QuotaBytes) * 100, 1)
    if ($pct -ge 100) { return 'Over quota' }
    if ($pct -ge $CriticalPct) { return 'Critical' }
    if ($pct -ge $WarnPct) { return 'Warning' }
    return 'OK'
}

function Get-UsedPercent {
    param([double]$UsedBytes, [double]$QuotaBytes)
    if ($QuotaBytes -le 0) { return 0 }
    return [math]::Round(($UsedBytes / $QuotaBytes) * 100, 1)
}

function ConvertTo-DateOrNull {
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    $text = ([string]$Value).Trim()
    if ($text -eq '' -or $text -eq '-') { return $null }
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParse($text, $Inv, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$parsed)) { return $parsed }
    return $null
}

function Get-DaysSince {
    param([object]$When, [datetime]$Now)
    if ($null -eq $When) { return $null }
    $d = [datetime]$When
    if ($d.Kind -eq [System.DateTimeKind]::Local) { $d = $d.ToUniversalTime() }
    $delta = $Now - $d
    if ($delta.TotalDays -lt 0) { return 0 }
    return [int][math]::Floor($delta.TotalDays)
}

function ConvertTo-HtmlText {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    $t = [string]$Value
    $t = $t -replace '&', '&amp;'
    $t = $t -replace '<', '&lt;'
    $t = $t -replace '>', '&gt;'
    $t = $t -replace '"', '&quot;'
    return $t
}

function Get-MailboxRows {
    param(
        [object[]]$Mailboxes,
        [datetime]$NowUtc,
        [double]$WarnPct,
        [double]$CriticalPct,
        [int]$InactiveAfterDays
    )
    $rows = New-Object System.Collections.ArrayList
    foreach ($m in $Mailboxes) {
        $used = ConvertTo-Bytes -Value $m.TotalItemSizeBytes
        $quota = ConvertTo-Bytes -Value $m.ProhibitSendQuotaBytes
        $status = Get-QuotaStatus -UsedBytes $used -QuotaBytes $quota -WarnPct $WarnPct -CriticalPct $CriticalPct
        $lastLogon = ConvertTo-DateOrNull -Value $m.LastLogonTime
        $days = Get-DaysSince -When $lastLogon -Now $NowUtc
        $inactive = $false
        if ($InactiveAfterDays -gt 0 -and $null -ne $days -and $days -ge $InactiveAfterDays) { $inactive = $true }
        [void]$rows.Add([pscustomobject]@{
                DisplayName  = [string]$m.DisplayName
                Address      = [string]$m.PrimarySmtpAddress
                Size         = (Format-Size $used)
                SizeBytes    = $used
                Quota        = $(if ($quota -gt 0) { Format-Size $quota } else { 'not set' })
                QuotaBytes   = $quota
                UsedPercent  = (Get-UsedPercent -UsedBytes $used -QuotaBytes $quota)
                Status       = $status
                LastLogon    = $(if ($lastLogon) { ([datetime]$lastLogon).ToString('yyyy-MM-dd', $Inv) } else { '' })
                DaysInactive = $(if ($null -eq $days) { '' } else { $days })
                Inactive     = $inactive
            })
    }
    return @($rows)
}

function New-QuotaHtml {
    param(
        [object[]]$Rows,
        [datetime]$GeneratedUtc,
        [double]$WarnPct,
        [double]$CriticalPct,
        [int]$InactiveAfterDays,
        [string]$Tenant = ''
    )
    $over = @($Rows | Where-Object { $_.Status -eq 'Over quota' })
    $critical = @($Rows | Where-Object { $_.Status -eq 'Critical' })
    $warning = @($Rows | Where-Object { $_.Status -eq 'Warning' })
    $inactive = @($Rows | Where-Object { $_.Inactive })
    $totalUsed = 0.0
    foreach ($r in $Rows) { $totalUsed += [double]$r.SizeBytes }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>Mailbox quota report</title><style>')
    [void]$sb.AppendLine('body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1b1b1b}')
    [void]$sb.AppendLine('h1{font-size:20px;margin:0 0 4px}.sub{color:#666;font-size:13px;margin-bottom:16px}')
    [void]$sb.AppendLine('.cards{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:18px}')
    [void]$sb.AppendLine('.card{border:1px solid #ddd;border-radius:8px;padding:10px 16px;min-width:140px}')
    [void]$sb.AppendLine('.card b{display:block;font-size:22px}')
    [void]$sb.AppendLine('table{border-collapse:collapse;width:100%;font-size:13px}')
    [void]$sb.AppendLine('th,td{border-bottom:1px solid #e5e5e5;padding:6px 8px;text-align:left}')
    [void]$sb.AppendLine('th{background:#f4f6f8;font-weight:600}tr:nth-child(even) td{background:#fafafa}')
    [void]$sb.AppendLine('.pill{display:inline-block;padding:2px 10px;border-radius:12px;font-size:12px;font-weight:600}')
    [void]$sb.AppendLine('.ok{background:#e7f6ea;color:#1d6b31}.warn{background:#fdf0d8;color:#8a5a00}.crit{background:#fbe3e3;color:#9b1c1c}.over{background:#9b1c1c;color:#fff}')
    [void]$sb.AppendLine('</style></head><body>')
    [void]$sb.AppendLine('<h1>Mailbox quota report</h1>')
    $tenantText = ''
    if (-not [string]::IsNullOrWhiteSpace($Tenant)) { $tenantText = (ConvertTo-HtmlText $Tenant) + ' &middot; ' }
    [void]$sb.AppendLine(('<div class="sub">{0}generated {1} UTC &middot; warning at {2}% &middot; critical at {3}% &middot; inactive after {4} days</div>' -f $tenantText, $GeneratedUtc.ToString('yyyy-MM-dd HH:mm', $Inv), $WarnPct, $CriticalPct, $InactiveAfterDays))
    [void]$sb.AppendLine('<div class="cards">')
    [void]$sb.AppendLine(('<div class="card">Mailboxes<b>{0}</b></div>' -f $Rows.Count))
    [void]$sb.AppendLine(('<div class="card">Total used<b>{0}</b></div>' -f (Format-Size $totalUsed)))
    [void]$sb.AppendLine(('<div class="card">Over quota<b>{0}</b></div>' -f $over.Count))
    [void]$sb.AppendLine(('<div class="card">Critical<b>{0}</b></div>' -f $critical.Count))
    [void]$sb.AppendLine(('<div class="card">Warning<b>{0}</b></div>' -f $warning.Count))
    [void]$sb.AppendLine(('<div class="card">Inactive<b>{0}</b></div>' -f $inactive.Count))
    [void]$sb.AppendLine('</div>')
    [void]$sb.AppendLine('<table><thead><tr><th>Mailbox</th><th>Address</th><th>Size</th><th>Quota</th><th>Used %</th><th>Status</th><th>Last sign-in</th><th>Days</th></tr></thead><tbody>')
    foreach ($r in ($Rows | Sort-Object -Property @{ Expression = { $_.UsedPercent }; Descending = $true })) {
        $cls = switch ($r.Status) {
            'Over quota' { 'over' }
            'Critical' { 'crit' }
            'Warning' { 'warn' }
            default { 'ok' }
        }
        [void]$sb.AppendLine(('<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}%</td><td><span class="pill {5}">{6}</span></td><td>{7}</td><td>{8}</td></tr>' -f `
                    (ConvertTo-HtmlText $r.DisplayName), (ConvertTo-HtmlText $r.Address), $r.Size, $r.Quota, $r.UsedPercent, $cls, $r.Status, (ConvertTo-HtmlText $r.LastLogon), (ConvertTo-HtmlText $r.DaysInactive)))
    }
    [void]$sb.AppendLine('</tbody></table>')
    [void]$sb.AppendLine('<p class="sub">Read-only report. No quota, licence or mailbox was changed.</p></body></html>')
    return $sb.ToString()
}

# ---------------------------------------------------------------------------
# Data collection
# ---------------------------------------------------------------------------

function Get-MailboxStatsFromExchange {
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        throw 'The ExchangeOnlineManagement module is not installed. Install it with: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
    }
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Write-Host 'Connecting to Exchange Online (a browser sign-in may open)...'
    Connect-ExchangeOnline -ShowBanner:$false | Out-Null
    try {
        $stats = Get-EXOMailbox -ResultSize Unlimited -Properties DisplayName, PrimarySmtpAddress, ProhibitSendQuota, LastLogonTime
        $rows = foreach ($m in $stats) {
            [pscustomobject]@{
                DisplayName           = $m.DisplayName
                PrimarySmtpAddress    = $m.PrimarySmtpAddress
                TotalItemSizeBytes    = 0
                ProhibitSendQuotaBytes = (ConvertTo-Bytes -Value $m.ProhibitSendQuota)
                LastLogonTime         = $m.LastLogonTime
            }
        }
        # Mailbox statistics carry the size; join them by address.
        $sizes = Get-EXOMailboxStatistics -ResultSize Unlimited | Select-Object DisplayName, TotalItemSize
        $sizeMap = @{}
        foreach ($s in $sizes) { if ($s.DisplayName) { $sizeMap[[string]$s.DisplayName] = (ConvertTo-Bytes -Value $s.TotalItemSize) } }
        foreach ($r in $rows) { if ($sizeMap.ContainsKey($r.DisplayName)) { $r.TotalItemSizeBytes = $sizeMap[$r.DisplayName] } }
        return @($rows)
    }
    finally {
        try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch { }
    }
}

# ---------------------------------------------------------------------------
# Self-test
# ---------------------------------------------------------------------------

function Invoke-SelfTest {
    $script:Checks = 0
    $script:Failures = 0
    function Test-That {
        param([string]$Name, $Actual, $Expected)
        $script:Checks++
        if ([string]$Actual -ceq [string]$Expected) { Write-Host ('  PASS  ' + $Name) }
        else { $script:Failures++; Write-Host ('  FAIL  ' + $Name + ' (expected: ' + [string]$Expected + ' / got: ' + [string]$Actual + ')') }
    }
    Write-Host '== Logic self-test =='

    Test-That 'size GB' (Format-Size 19758571520) '18.4 GB'
    Test-That 'size MB' (Format-Size 5242880) '5 MB'
    Test-That 'bytes plain' (ConvertTo-Bytes -Value '19758571520') '19758571520'
    Test-That 'bytes exchange format' (ConvertTo-Bytes -Value '18.4 GB (19,758,571,520 bytes)') '19758571520'
    Test-That 'bytes empty' (ConvertTo-Bytes -Value '') '0'
    Test-That 'bytes garbage' (ConvertTo-Bytes -Value 'n/a') '0'

    Test-That 'status ok' (Get-QuotaStatus -UsedBytes 10 -QuotaBytes 100 -WarnPct 80 -CriticalPct 95) 'OK'
    Test-That 'status warning' (Get-QuotaStatus -UsedBytes 85 -QuotaBytes 100 -WarnPct 80 -CriticalPct 95) 'Warning'
    Test-That 'status critical' (Get-QuotaStatus -UsedBytes 96 -QuotaBytes 100 -WarnPct 80 -CriticalPct 95) 'Critical'
    Test-That 'status over' (Get-QuotaStatus -UsedBytes 120 -QuotaBytes 100 -WarnPct 80 -CriticalPct 95) 'Over quota'
    Test-That 'status unknown quota' (Get-QuotaStatus -UsedBytes 10 -QuotaBytes 0) 'Unknown'
    Test-That 'used percent' (Get-UsedPercent -UsedBytes 50 -QuotaBytes 200) '25'

    $now = [datetime]::SpecifyKind([datetime]'2026-12-18 12:00:00', [System.DateTimeKind]::Utc)
    Test-That 'days since' (Get-DaysSince -When ([datetime]::SpecifyKind([datetime]'2026-09-18 12:00:00', [System.DateTimeKind]::Utc)) -Now $now) '91'
    Test-That 'days since null' ($null -eq (Get-DaysSince -When $null -Now $now)) 'True'
    Test-That 'date empty is null' ($null -eq (ConvertTo-DateOrNull -Value '')) 'True'
    Test-That 'date dash is null' ($null -eq (ConvertTo-DateOrNull -Value '-')) 'True'

    $sample = @(
        [pscustomobject]@{ DisplayName = 'Ahmed Smith'; PrimarySmtpAddress = 'a.smith@contoso.com'; TotalItemSizeBytes = '49GB'; ProhibitSendQuotaBytes = '50GB'; LastLogonTime = '2026-12-17 09:00' },
        [pscustomobject]@{ DisplayName = 'Mona Hassan'; PrimarySmtpAddress = 'm.hassan@contoso.com'; TotalItemSizeBytes = '42GB'; ProhibitSendQuotaBytes = '50GB'; LastLogonTime = '2026-06-01 09:00' },
        [pscustomobject]@{ DisplayName = 'Sara Adel'; PrimarySmtpAddress = 's.adel@contoso.com'; TotalItemSizeBytes = '10GB'; ProhibitSendQuotaBytes = '50GB'; LastLogonTime = '' }
    )
    $rows = Get-MailboxRows -Mailboxes $sample -NowUtc $now -WarnPct 80 -CriticalPct 95 -InactiveAfterDays 90
    Test-That 'rows count' $rows.Count '3'
    Test-That 'over quota row' ($rows | Where-Object { $_.DisplayName -eq 'Ahmed Smith' }).Status 'Critical'
    Test-That 'inactive row flagged' ($rows | Where-Object { $_.DisplayName -eq 'Mona Hassan' }).Inactive 'True'
    Test-That 'no sign-in is not inactive' ($rows | Where-Object { $_.DisplayName -eq 'Sara Adel' }).Inactive 'False'
    Test-That 'percent rounded' ($rows | Where-Object { $_.DisplayName -eq 'Sara Adel' }).UsedPercent '20'

    $html = New-QuotaHtml -Rows $rows -GeneratedUtc $now -WarnPct 80 -CriticalPct 95 -InactiveAfterDays 90 -Tenant 'contoso.com'
    Test-That 'html has title' ($html.Contains('Mailbox quota report')) 'True'
    Test-That 'html has row' ($html.Contains('m.hassan@contoso.com')) 'True'
    Test-That 'html escapes tenant' ((New-QuotaHtml -Rows @() -GeneratedUtc $now -WarnPct 80 -CriticalPct 95 -InactiveAfterDays 90 -Tenant '<x>').Contains('&lt;x&gt;')) 'True'

    Write-Host ''
    if ($script:Failures -eq 0) { Write-Host ('All good: ' + $script:Checks + ' checks passed.'); return 0 }
    Write-Host ('There are ' + $script:Failures + ' failed checks out of ' + $script:Checks + '.')
    return 1
}

# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if ($SelfTest) { exit (Invoke-SelfTest) }

$nowUtc = [datetime]::UtcNow
$tenant = ''

if ($PSCmdlet.ParameterSetName -eq 'Csv') {
    if (-not (Test-Path -LiteralPath $InputCsv)) { throw ('File not found: ' + $InputCsv) }
    $mailboxes = @(Import-Csv -LiteralPath $InputCsv)
    $tenant = '(from CSV)'
}
else {
    $mailboxes = @(Get-MailboxStatsFromExchange)
    try { $tenant = (Get-ConnectionInformation | Select-Object -First 1).UserPrincipalName } catch { $tenant = '' }
}

$rows = Get-MailboxRows -Mailboxes $mailboxes -NowUtc $nowUtc -WarnPct $WarnPercent -CriticalPct $CriticalPercent -InactiveAfterDays $InactiveDays

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path (Get-Location).Path ('mailbox-quota-' + $nowUtc.ToString('yyyy-MM-dd'))
}
$csvPath = $OutputPath + '.csv'
$htmlPath = $OutputPath + '.html'
$outDir = Split-Path -Parent $csvPath
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$rows | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
Set-Content -LiteralPath $htmlPath -Value (New-QuotaHtml -Rows $rows -GeneratedUtc $nowUtc -WarnPct $WarnPercent -CriticalPct $CriticalPercent -InactiveAfterDays $InactiveDays -Tenant $tenant) -Encoding UTF8

$over = @($rows | Where-Object { $_.Status -eq 'Over quota' })
$critical = @($rows | Where-Object { $_.Status -eq 'Critical' })
$warning = @($rows | Where-Object { $_.Status -eq 'Warning' })
$inactive = @($rows | Where-Object { $_.Inactive })

Write-Host ''
Write-Host ('Mailbox quota report - ' + $nowUtc.ToString('yyyy-MM-dd HH:mm') + ' UTC')
Write-Host ('Mailboxes: ' + $rows.Count + ' | over quota: ' + $over.Count + ' | critical: ' + $critical.Count + ' | warning: ' + $warning.Count + ' | inactive: ' + $inactive.Count)
Write-Host ''
Write-Host ('Top ' + $Top + ' by size:')
$rows | Sort-Object -Property SizeBytes -Descending | Select-Object -First $Top |
    Format-Table -AutoSize DisplayName, Address, Size, Quota, UsedPercent, Status | Out-String | Write-Host
Write-Host ('CSV  : ' + $csvPath)
Write-Host ('HTML : ' + $htmlPath)

if ($over.Count -gt 0 -or $critical.Count -gt 0) { exit 2 }
if ($warning.Count -gt 0) { exit 1 }
exit 0
