# More-pshell-stuff
PowerShell tools from my sysadmin days. The centerpiece is `sdtools.ps1`, a service-desk AD toolkit; the rest is a small helpers file, an Exchange Online connect script, and an archive of vendored tools kept for reference.

## sdtools.ps1

A service-desk Active Directory toolkit. Load it in a session that has the `ActiveDirectory` module (RSAT):

```powershell
. .\sdtools.ps1
```

It discovers the domain dynamically (`Get-ADDomain`), so there are no environment-specific values baked in. Available functions:

| Function | What it does |
| --- | --- |
| `Get-SDUser` | Rich AD user lookup. Accepts SAM, UPN, display name, `sip:`/`smtp:` proxy addresses or employee number; returns account status, password age, lockout counters, group membership, manager, etc. `-Server` / `-Precise` to target the PDC emulator |
| `Get-SDComputer` | AD computer search (incl. by description); shows OS, last logon, LAPS password and expiry (`ms-Mcs-AdmPwd`) |
| `Get-SDGroup` | Group lookup with proxy addresses, managedBy, membership |
| `Get-SDGroupMember` | Group member listing, `-Recursive`, `-DetailedInfo` |
| `Get-SDLockouts` | Lockout events (4740) from one DC or `-All` DCs, with `-ResolveUPN` and `-HoursAgo` |
| `Get-SDEvent` | Security event search by event ID (default 6273/NPS) filtered by user |
| `Get-SDUserByPhone` | Reverse phone lookup against AD mobile/telephone numbers |
| `Get-SDUserSGDiff` | Compare security-group membership of 2+ users: same, unique, and "n-1 users have it" groups |
| `Get-SDLockoutStatus` | Bad-password counters and timestamps per domain controller |
| `Get-SDComputerLive` | Remote system inventory (OS, uptime, disks, RAM, display adapters, net adapters, shares) |
| `Get-SDInstalledSoftware` | Remote installed-software listing from the Uninstall registry keys |
| `Get-SDDrivers` | Remote driver inventory with dates and versions |

Requirements: Windows PowerShell 5.1 with the RSAT `ActiveDirectory` module. The WMI/WMI-based functions predate PowerShell 7; they still work in Windows PowerShell 5.1, and the rest is easy to port to `Get-CimInstance` if you need it in PS7.

## other.ps1

Small helpers: `Compare-ObjectProperties`, `Get-RandomCommand` / `Get-RandomTopic` (random PowerShell learning), `Test-Host`, `Get-RadiusLog` (parses NPS/IAS logs with proper headers), `Connect-O365`.

## ExchangeConEmu.ps1

Connects to Exchange Online with MFA using the modern `ExchangeOnlineManagement` module (auto-installs it if missing). This replaced the old ClickOnce EXO module + `New-ExoPSSession` method, which Microsoft retired.

## BackupPS/

Archive folder of vendored third-party tools and tweak collections (ADQueries, PSAppDeployToolkit, Win10-Initial-Setup-Script, LazyWinAdmin, registry tweaks, and friends), kept for reference and not maintained here.

---

*Repository cleaned up in November 2026: removed a duplicated third-party script (the o365info litigation hold UI, still available from o365info.com) and a submodule pointing to a repository that no longer exists.*
