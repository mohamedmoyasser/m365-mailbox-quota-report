# m365-mailbox-quota-report

Read-only PowerShell report for Microsoft 365 / Exchange Online mailboxes: who is close to the quota, who is already over it, and which mailboxes are still paying for a licence nobody signs in to.

![the HTML report](report.png)

## Why

Mailbox quotas fail quietly. Nobody notices until a mailbox stops sending at 50 GB, and by then the fix is a rushed archive or a quota increase. The other half of the problem is the opposite: mailboxes that nobody has opened in a year, still holding a licence.

This report answers both with one run: size against quota, percentage used, status, and days since the last sign-in.

## What it reports

| Column | Meaning |
| --- | --- |
| Mailbox | Display name |
| Address | Primary SMTP address |
| Size | Mailbox size |
| Quota | Prohibit-send quota, or `not set` |
| Used % | Size as a percentage of the quota |
| Status | `OK`, `Warning` (default 80%), `Critical` (default 95%), `Over quota` (100%+), `Unknown` (no quota) |
| Last sign-in | From `LastLogonTime` |
| Days | Days since that sign-in, and an `Inactive` flag past `-InactiveDays` |

The HTML report adds six counters: mailboxes, total used, over quota, critical, warning, inactive.

Exit codes: `0` nothing to do, `1` warnings, `2` critical or over quota.

## Usage

```powershell
# Exchange Online: sign in as a tenant admin
.\Get-MailboxQuotaReport.ps1 -UseExchangeOnline

# Stricter thresholds, different inactivity window, custom output path
.\Get-MailboxQuotaReport.ps1 -UseExchangeOnline -WarnPercent 75 -CriticalPercent 90 -InactiveDays 60 -OutputPath D:\Reports\mailboxes

# No tenant at hand: run it on an export
.\Get-MailboxQuotaReport.ps1 -InputCsv .\samples\mailbox-stats.csv
```

Output defaults to `mailbox-quota-<yyyy-MM-dd>.csv` and `.html`.

### CSV mode columns

`DisplayName, PrimarySmtpAddress, TotalItemSizeBytes, ProhibitSendQuotaBytes, LastLogonTime`

Sizes may be plain byte counts or the Exchange text form (`18.4 GB (19,758,571,520 bytes)`, `49 GB`, `512 MB`). `LastLogonTime` may be empty.

### Exchange mode

Needs the `ExchangeOnlineManagement` module:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
```

It calls `Get-EXOMailbox` for the quota and `Get-EXOMailboxStatistics` for the size, joins them by display name, and disconnects when done. Read-only throughout.

## What it prints

Real run against the sample export in this repository:

```
Mailbox quota report - 2026-12-18 19:37 UTC
Mailboxes: 8 | over quota: 1 | critical: 2 | warning: 1 | inactive: 2

Top 10 by size:

DisplayName     Address                     Size    Quota UsedPercent Status
-----------     -------                     ----    ----- ----------- ------
Finance Archive finance-archive@contoso.com 50.2 GB 50 GB      100.40 Over quota
Ahmed Smith     a.smith@contoso.com         49.1 GB 50 GB       98.20 Critical
Nour Adel       n.adel@contoso.com          48.7 GB 50 GB       97.40 Critical
Operations Room ops-room@contoso.com        44.9 GB 50 GB       89.80 Warning
Mona Hassan     m.hassan@contoso.com        38.4 GB 50 GB       76.80 OK
IT Support      it-support@contoso.com      21.3 GB 50 GB       42.60 OK
Sara Adel       s.adel@contoso.com          12 GB   50 GB       24.00 OK
Karim Nabil     k.nabil@contoso.com         7.5 GB  50 GB       15.00 OK

CSV  : /tmp/quota.csv
HTML : /tmp/quota.html
```

`quota.csv` (first rows):

```
"DisplayName","Address","Size","SizeBytes","Quota","QuotaBytes","UsedPercent","Status","LastLogon","DaysInactive","Inactive"
"Ahmed Smith","a.smith@contoso.com","49.1 GB","52720723558.4","50 GB","53687091200","98.2","Critical","2026-12-17","1","False"
"Mona Hassan","m.hassan@contoso.com","38.4 GB","41231686041.6","50 GB","53687091200","76.8","OK","2026-06-01","200","True"
"Sara Adel","s.adel@contoso.com","12 GB","12884901888","50 GB","53687091200","24","OK","2026-12-18","0","False"
```

## Self-test

```powershell
.\Get-MailboxQuotaReport.ps1 -SelfTest
```

24 checks over the pure logic: size formatting, byte parsing (plain, Exchange text form, `GB`/`MB` suffixes, empty, garbage), every status boundary, percentage maths, date parsing (`-` and empty mean "never"), inactivity flags, and HTML escaping. No tenant, no module, no network.

## Limits

- `LastLogonTime` is the mailbox sign-in Exchange records, not every client (a phone that syncs on a schedule still counts). Treat "inactive" as a prompt to check, not as proof.
- The size comes from mailbox statistics and lags the real size by a few hours.
- Mailboxes with no quota set show `Unknown` rather than a fake percentage.
- Read-only. It never changes a quota, a licence, an archive or a mailbox.

## License

MIT. See [LICENSE](LICENSE).
