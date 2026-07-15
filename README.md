# RangeHardwareInventory.ps1

A PowerShell script that scans an entire IP range, discovers live Windows
machines reachable via WinRM, collects a full hardware/OS/security
inventory from each one **in parallel**, and produces a single
**color-coded Excel (.xlsx) report** — built so risk items jump out
without reading every row.

---

## Table of Contents

- [What it does](#what-it-does)
- [Why the Excel report is color-coded](#why-the-excel-report-is-color-coded)
- [Requirements](#requirements)
- [Parameters](#parameters)
- [Usage examples](#usage-examples)
- [How it works internally](#how-it-works-internally)
- [All report columns](#all-report-columns)
- [Row status values](#row-status-values)
- [Color legend](#color-legend)
- [Troubleshooting](#troubleshooting)
- [Known limitations](#known-limitations)

---

## What it does

Point it at an IP range and it will:

1. **Sweep** the range with ping + a WinRM port check (5985) — done in
   parallel so scanning hundreds of addresses takes seconds, not minutes.
2. **Collect** a full hardware/OS/security inventory from every host that
   responded, using `Invoke-Command` (also parallelized).
3. **Export** everything to a single `.xlsx` file with conditional
   formatting that highlights exactly the things you'd otherwise have to
   hunt for manually.

No agents, no pre-installed software on target machines — just WinRM,
which is enabled by default on modern Windows Server and can be turned on
fleet-wide with a GPO (`Enable-PSRemoting` / "Allow remote server
management through WinRM").

## Why the Excel report is color-coded

Three of the columns are built specifically to answer the questions an
admin asks right after a scan:

### 1. "Which machines are missing updates?"
`DaysSinceLastUpdate` shows how many days it's been since the last hotfix
was installed. **Anything over 10 days is highlighted red** — these are
the machines you can't currently confirm are patched.

![Update status column - red highlights show machines over 10 days since last update](screenshots/update-status.png)

### 2. "Which machines have local admins that shouldn't be there?"
`LocalAdmins` lists every member of the local **Administrators** group on
each machine, in `DOMAIN\User` format. This surfaces:
- Accounts that shouldn't have local admin rights
- Leftover accounts added during provisioning/imaging and never cleaned up
- **Orphaned entries** — an account that was a member but has since been
  deleted from Active Directory. Windows can no longer resolve a name for
  it, so it shows as `Deleted/Unresolvable Account (SID)`. The membership
  entry is still technically active and worth removing during cleanup.

### 3. "Which machines have their firewall off?"
`FirewallStatus` shows the on/off state of all three Windows Firewall
profiles (Domain / Private / Public). `FirewallAllEnabled` is a quick
`True`/`False` summary — **colored red the instant any one profile is
disabled** — so an exposed machine doesn't get lost in a long list.

![Firewall status columns - red highlights show machines with any profile disabled](screenshots/firewall-status.png)

### 4. "Which machines aren't licensed, or need a reboot, or have unusual Office installs?"
`WindowsActivation` flags anything other than `Licensed` in red.
`UptimeDays` uses a green-to-red heat map so long-running machines that
are overdue for a reboot stand out. `OfficeVersion` shows every detected
Office install per machine (Click-to-Run and MSI) side by side, making it
easy to spot mismatched editions/versions across the fleet.

![Uptime, activation, and Office version columns](screenshots/office-license-status.png)

Two more columns get the same treatment:

- **`MinFreeDiskPct`** — the lowest free-space percentage across all of a
  machine's partitions. **Red when 90%+ full** (i.e. 10% or less free).
- **`DiskHealthSummary`** — `Healthy` (green) if every physical disk
  reports a healthy SMART status, or `WARNING: <disk>=<status>` (red)
  naming exactly which disk is degraded/failing.

---

## Requirements

- **WinRM enabled** on target machines (`Enable-PSRemoting`, or via GPO)
- **Local administrator rights** on target machines
- **Windows PowerShell 5.1+** or **PowerShell 7+** on the machine running
  the script
- The **`ImportExcel`** PowerShell module — the script installs this
  automatically the first time it's run (requires internet access from
  the machine running the script, one time only; the module is then
  cached locally and no longer needed on future runs)
- Network access from the scanning machine to the target range: ICMP
  (ping) and TCP port 5985 (WinRM)

---

## Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-StartIP` | Yes | — | First IP address in the range (e.g. `192.168.1.1`) |
| `-EndIP` | Yes | — | Last IP address in the range (e.g. `192.168.1.254`) |
| `-OutputPath` | No | `C:\Temp\NetworkInventory_<date>.xlsx` | Path to save the Excel report |
| `-Credential` | No | Current user | Credential to use for WinRM connections |
| `-ThrottleLimit` | No | `32` | Max number of simultaneous scans/connections |

---

## Usage examples

Basic scan of a /24-sized range:

```powershell
.\RangeHardwareInventory.ps1 -StartIP 192.168.1.1 -EndIP 192.168.1.254
```

Scan with a specific service account and custom output location:

```powershell
.\RangeHardwareInventory.ps1 -StartIP 10.0.5.1 -EndIP 10.0.5.100 `
    -Credential (Get-Credential) `
    -OutputPath "D:\Reports\Inventory.xlsx"
```

Smaller/slower scan for a fragile network (fewer parallel connections):

```powershell
.\RangeHardwareInventory.ps1 -StartIP 172.16.0.1 -EndIP 172.16.0.50 -ThrottleLimit 8
```

---

## How it works internally

```
1. Build IP list from StartIP to EndIP
2. Parallel sweep (runspace pool):
     for each IP -> ping (1 packet) -> if alive, resolve hostname
                                     -> test TCP port 5985 (WinRM)
3. Split results into:
     - Live hosts       (ping OK + WinRM open)   -> proceed to inventory
     - Ping-only hosts   (ping OK, WinRM closed)  -> logged, not queried
     - Unreachable IPs   (no ping response)       -> logged, not queried
4. Invoke-Command (parallel, -ThrottleLimit) against all live hosts:
     runs the full inventory scriptblock locally on each target
5. Any live host that didn't return data (permission/GPO block, etc.)
   is logged as "Access Denied / Error"
6. Every row - regardless of status - is built with the exact same
   set of ~45 columns, so Excel never infers a narrower column set
   from whichever row happens to come first
7. Export-Excel with conditional formatting -> single .xlsx report
```

---

## All report columns

**Identity**
`ScanIP`, `Status`, `ComputerName`, `LoggedOnUser`, `IPAddress`, `MACAddress`

**System / Hardware**
`Manufacturer`, `Model`, `SerialNumber`, `BIOSVersion`, `BIOSDate`,
`Motherboard`, `CPU`, `CPUCores`, `CPUThreads`, `CPUMaxClockMHz`, `GPU`

**Memory**
`InstalledRAMGB`, `RAMTotalSlots`, `RAMUsedSlots`, `RAMEmptySlots`,
`RAMDetails` (per-module: slot, capacity, type, speed, manufacturer)

**Storage**
`PhysicalDisks` (model, bus, media type, size, SMART health, serial per
disk), `DiskHealthSummary`, `LogicalDrives` (per-partition size/used/free),
`MinFreeDiskPct`

**Operating System**
`OS`, `OSVersion`, `OSBuild`, `InstallDate`, `LastBoot`, `UptimeDays`,
`WindowsActivation`

**Software**
`OfficeVersion` (detected via both Click-to-Run and MSI registry paths)

**Security**
`TPMPresent`, `TPMReady`, `SecureBoot`, `FirewallStatus`,
`FirewallAllEnabled`, `BitLocker`, `BitLockerMethod`, `Antivirus`,
`LocalAdmins`

**Patch status**
`LastHotfix`, `LastHotfixDate`, `DaysSinceLastUpdate`

---

## Row status values

| Status | Meaning |
|---|---|
| `Online` | Host responded and full inventory was collected |
| `Access Denied / Error` | WinRM port was open, but `Invoke-Command` failed (permissions, GPO restriction, etc.) |
| `Ping OK / WinRM Closed` | Host is alive but WinRM (port 5985) isn't reachable |
| `Unreachable` | No ping response at all |

---

## Color legend

| Color | Applies to | Meaning |
|---|---|---|
| 🟩 Green | `Status` = Online | Data collected successfully |
| 🟥 Red | `Status` = Access Denied / Unreachable | Needs follow-up |
| 🟨 Yellow | `Status` = Ping OK / WinRM Closed | Alive, but not queryable |
| 🟩 Green / 🟥 Red | `WindowsActivation` (Licensed vs Unlicensed/Non Genuine) | License compliance |
| 🟩 Green / 🟥 Red | `BitLocker`, `TPMReady`, `FirewallAllEnabled` (True/On vs False/Off) | Security posture |
| 🟥 Red | `Antivirus` = None Detected | No AV found |
| 🟩 Green / 🟥 Red | `DiskHealthSummary` (Healthy vs WARNING) | Disk failure risk |
| 🟥 Red | `MinFreeDiskPct` ≤ 10 | Partition 90%+ full |
| 🟥 Red | `DaysSinceLastUpdate` > 10 | Not recently patched |

---

## Troubleshooting

**`Install-Package: No match was found ... module name 'ImportExcel'`**
Usually means `PSGallery` isn't registered on this machine. Fix:
```powershell
Register-PSRepository -Default
Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
Install-Module ImportExcel -Scope CurrentUser -Force
```

**No internet access on the machine running the script**
`Install-Module` needs one-time internet access. Either:
- Temporarily allow internet access, run once so `ImportExcel` installs
  and caches locally, then internet is no longer required, **or**
- On a machine with internet, run
  `Save-Module -Name ImportExcel -Path C:\Temp\ImportExcelOffline`,
  then copy the resulting `ImportExcel` folder to this machine's module
  path (`%USERPROFILE%\Documents\WindowsPowerShell\Modules\`)

**`A parameter cannot be found that matches parameter name 'ThreeColorScaleMin'`**
Fixed in the current version — conditional formatting now uses
version-compatible `Add-ConditionalFormatting` parameters.

**Many `Access Denied / Error` rows**
The WinRM port being open doesn't guarantee the account running the
script has rights to remote in. Check the account has local admin rights
(or is in `Remote Management Users`) on the target machines.

---

## Known limitations

- `RAMTotalSlots` and similar BIOS-reported fields depend on accurate
  SMBIOS data from the OEM; some hardware reports 0 or inaccurate values.
- `LocalAdmins` shows domain security **groups** (e.g. "Domain Admins")
  as a single entry, not the individual members of that group — expanding
  nested group membership would require an additional AD query per group.
- Large ranges (e.g. a full /16) will put significant load on the network
  and any domain controllers involved in name resolution; lower
  `-ThrottleLimit` or split the range into smaller batches for those cases.
