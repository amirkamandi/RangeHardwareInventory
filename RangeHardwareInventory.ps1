<#
.SYNOPSIS
    Network Range Hardware Inventory -> Colored Excel Report
    Version 1.0

.DESCRIPTION
    Scans an IP range, identifies live Windows hosts reachable via WinRM,
    collects detailed hardware/OS/security inventory from each one in
    parallel, and exports a color-coded Excel (.xlsx) report.

.PARAMETER StartIP
    First IP address in the range (e.g. 192.168.1.1)

.PARAMETER EndIP
    Last IP address in the range (e.g. 192.168.1.254)

.PARAMETER OutputPath
    Path for the output .xlsx file. Defaults to C:\Temp\NetworkInventory_<date>.xlsx

.PARAMETER Credential
    Optional credential to use for WinRM connections. If omitted, current
    user's credentials are used.

.PARAMETER ThrottleLimit
    Max number of simultaneous remote connections/pings. Default 32.

.EXAMPLE
    .\RangeHardwareInventory.ps1 -StartIP 192.168.1.1 -EndIP 192.168.1.254

.EXAMPLE
    .\RangeHardwareInventory.ps1 -StartIP 10.0.5.1 -EndIP 10.0.5.100 -Credential (Get-Credential) -OutputPath "D:\Reports\Inventory.xlsx"

.NOTES
    Requirements:
      - WinRM enabled on target machines
      - Administrator rights on targets
      - ImportExcel module (auto-installed if missing, requires internet
        access on the machine running this script)
#>

param(
    [Parameter(Mandatory=$true)]
    [ValidatePattern('^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$')]
    [string]$StartIP,

    [Parameter(Mandatory=$true)]
    [ValidatePattern('^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$')]
    [string]$EndIP,

    [Parameter(Mandatory=$false)]
    [string]$OutputPath = "C:\Temp\NetworkInventory_$(Get-Date -Format 'yyyy-MM-dd_HHmm').xlsx",

    [Parameter(Mandatory=$false)]
    [System.Management.Automation.PSCredential]$Credential,

    [Parameter(Mandatory=$false)]
    [int]$ThrottleLimit = 32
)

$ErrorActionPreference = "Stop"

Write-Host ""
Write-Host "==========================================" -ForegroundColor Cyan
Write-Host " Network Range Hardware Inventory" -ForegroundColor Cyan
Write-Host "==========================================" -ForegroundColor Cyan
Write-Host ""

############################################################
# Ensure ImportExcel module is available
############################################################

if(-not (Get-Module -ListAvailable -Name ImportExcel)){

    Write-Host "ImportExcel module not found. Installing (requires internet access)..." -ForegroundColor Yellow

    try{
        # Force TLS 1.2 - PSGallery rejects older TLS versions (common on Server 2012/2016 with default settings)
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

        # Ensure NuGet provider is present (required by Install-Module)
        if(-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)){
            Write-Host "Installing NuGet package provider..." -ForegroundColor Yellow
            Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope CurrentUser | Out-Null
        }

        # Register PSGallery if it's missing entirely
        if(-not (Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue)){
            Write-Host "PSGallery repository not registered. Registering..." -ForegroundColor Yellow
            Register-PSRepository -Default
        }

        # Trust PSGallery so Install-Module doesn't prompt for confirmation
        $Repo = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue
        if($Repo -and $Repo.InstallationPolicy -ne "Trusted"){
            Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
        }

        Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -Confirm:$false
    }
    catch{
        Write-Host "ERROR: Could not install ImportExcel module." -ForegroundColor Red
        Write-Host "This machine may not have internet access, or PSGallery is unreachable." -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Options:" -ForegroundColor Yellow
        Write-Host "  1) Temporarily allow internet access and re-run this script." -ForegroundColor Yellow
        Write-Host "  2) On a machine WITH internet access, run:" -ForegroundColor Yellow
        Write-Host "       Save-Module -Name ImportExcel -Path C:\Temp\ImportExcelOffline" -ForegroundColor Cyan
        Write-Host "     Then copy the resulting 'ImportExcel' folder to this machine's module path:" -ForegroundColor Yellow
        Write-Host "       $($env:USERPROFILE)\Documents\WindowsPowerShell\Modules\" -ForegroundColor Cyan
        throw $_
    }
}

Import-Module ImportExcel -ErrorAction Stop

############################################################
# Build list of IPs in range
############################################################

function ConvertTo-UInt32IP {
    param([string]$IP)
    $bytes = [IPAddress]::Parse($IP).GetAddressBytes()
    [Array]::Reverse($bytes)
    return [BitConverter]::ToUInt32($bytes,0)
}

function ConvertTo-IPString {
    param([uint32]$Value)
    $bytes = [BitConverter]::GetBytes($Value)
    [Array]::Reverse($bytes)
    return ([IPAddress]$bytes).ToString()
}

$StartVal = ConvertTo-UInt32IP -IP $StartIP
$EndVal   = ConvertTo-UInt32IP -IP $EndIP

if($StartVal -gt $EndVal){
    throw "StartIP must be less than or equal to EndIP."
}

$IPList = @()
for($i = $StartVal; $i -le $EndVal; $i++){
    $IPList += ConvertTo-IPString -Value $i
}

Write-Host "Scanning $($IPList.Count) address(es) from $StartIP to $EndIP..." -ForegroundColor Yellow
Write-Host ""

############################################################
# Phase 1: Parallel ping + WinRM port sweep
############################################################

$ScanScript = {
    param($IP)

    $result = [PSCustomObject]@{
        IPAddress   = $IP
        Reachable   = $false
        HostName    = $null
        WinRMOpen   = $false
    }

    if(Test-Connection -ComputerName $IP -Count 1 -Quiet -ErrorAction SilentlyContinue){

        $result.Reachable = $true

        try{
            $result.HostName = ([System.Net.Dns]::GetHostEntry($IP)).HostName
        }
        catch{
            $result.HostName = $IP
        }

        try{
            $tnc = Test-NetConnection -ComputerName $IP -Port 5985 -InformationLevel Quiet -WarningAction SilentlyContinue
            $result.WinRMOpen = $tnc
        }
        catch{
            $result.WinRMOpen = $false
        }
    }

    return $result
}

$Pool = [runspacefactory]::CreateRunspacePool(1, $ThrottleLimit)
$Pool.Open()
$Jobs = @()

foreach($IP in $IPList){

    $PS = [powershell]::Create()
    $PS.RunspacePool = $Pool
    [void]$PS.AddScript($ScanScript).AddArgument($IP)

    $Jobs += [PSCustomObject]@{
        Pipe   = $PS
        Handle = $PS.BeginInvoke()
    }
}

$ScanResults = @()
$Total = $Jobs.Count
$Done  = 0

foreach($Job in $Jobs){
    $ScanResults += $Job.Pipe.EndInvoke($Job.Handle)
    $Job.Pipe.Dispose()
    $Done++
    Write-Progress -Activity "Scanning network range" -Status "$Done / $Total" -PercentComplete (($Done/$Total)*100)
}

$Pool.Close()
$Pool.Dispose()
Write-Progress -Activity "Scanning network range" -Completed

$LiveHosts       = $ScanResults | Where-Object {$_.Reachable -and $_.WinRMOpen}
$PingOnlyHosts   = $ScanResults | Where-Object {$_.Reachable -and -not $_.WinRMOpen}
$UnreachableIPs  = $ScanResults | Where-Object {-not $_.Reachable}

Write-Host "Live hosts with WinRM open : $($LiveHosts.Count)" -ForegroundColor Green
Write-Host "Reachable but WinRM closed : $($PingOnlyHosts.Count)" -ForegroundColor Yellow
Write-Host "Unreachable                : $($UnreachableIPs.Count)" -ForegroundColor Red
Write-Host ""

############################################################
# Phase 2: Collect hardware inventory from live hosts
############################################################

$InventoryScript = {

    $CS      = Get-CimInstance Win32_ComputerSystem
    $CPU     = Get-CimInstance Win32_Processor
    $BIOS    = Get-CimInstance Win32_BIOS
    $BOARD   = Get-CimInstance Win32_BaseBoard
    $OS      = Get-CimInstance Win32_OperatingSystem
    $RAM     = Get-CimInstance Win32_PhysicalMemory
    $RAMArray = Get-CimInstance Win32_PhysicalMemoryArray
    $VIDEO   = Get-CimInstance Win32_VideoController
    $DISKS   = Get-CimInstance Win32_DiskDrive
    $Volumes = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3"

    $NICS = Get-CimInstance Win32_NetworkAdapterConfiguration | Where-Object {$_.IPEnabled}
    $IPv4 = ($NICS | ForEach-Object{ $_.IPAddress | Where-Object{$_ -match '^\d{1,3}(\.\d{1,3}){3}$'} }) -join ", "
    $MAC  = ($NICS | ForEach-Object{ $_.MACAddress }) -join ", "

    $MemoryTypeMap = @{0="Unknown";20="DDR";21="DDR2";22="DDR2 FB-DIMM";24="DDR3";26="DDR4";34="DDR5"}
    $FormFactorMap = @{0="Unknown";8="DIMM";12="SODIMM";13="Micro-DIMM"}

    $TotalSlots = ($RAMArray | Measure-Object -Property MemoryDevices -Sum).Sum
    if(-not $TotalSlots){ $TotalSlots = 0 }
    $UsedSlots  = ($RAM | Measure-Object).Count
    $EmptySlots = $TotalSlots - $UsedSlots

    $RAMDetailed = foreach($Module in $RAM){
        $MemType = if($MemoryTypeMap.ContainsKey([int]$Module.SMBIOSMemoryType)){$MemoryTypeMap[[int]$Module.SMBIOSMemoryType]}
                   elseif($MemoryTypeMap.ContainsKey([int]$Module.MemoryType)){$MemoryTypeMap[[int]$Module.MemoryType]}
                   else{"Unknown"}
        $FF = if($FormFactorMap.ContainsKey([int]$Module.FormFactor)){$FormFactorMap[[int]$Module.FormFactor]}else{"Unknown"}
        "$($Module.DeviceLocator):$([math]::Round($Module.Capacity/1GB,0))GB/$MemType/$($Module.Speed)MHz/$($Module.Manufacturer)"
    }
    $RAMDetailedText = $RAMDetailed -join " | "

    $DiskInfo = foreach($Disk in $DISKS){
        $DiskType="Unknown"
        $HealthStatus="Unknown"
        try{
            $PD = Get-PhysicalDisk | Where-Object FriendlyName -eq $Disk.Model
            if($PD){
                $DiskType = $PD.MediaType
                $HealthStatus = $PD.HealthStatus
            }
        }catch{}
        "$($Disk.Model) [$DiskType/$($Disk.InterfaceType)] $([math]::Round($Disk.Size/1GB,2))GB Health:$HealthStatus SN:$($Disk.SerialNumber)"
    }
    $DiskText = $DiskInfo -join " | "

    # Overall disk health summary - flags anything not "Healthy" for quick spotting
    try{
        $UnhealthyDisks = Get-PhysicalDisk | Where-Object { $_.HealthStatus -ne "Healthy" }
        if($UnhealthyDisks){
            $DiskHealthSummary = "WARNING: " + (($UnhealthyDisks | ForEach-Object { "$($_.FriendlyName)=$($_.HealthStatus)" }) -join ", ")
        }
        else{
            $DiskHealthSummary = "Healthy"
        }
    }
    catch{
        $DiskHealthSummary = "Unknown"
    }

    $DriveInfo = foreach($Drive in $Volumes){
        $FreeGB = [math]::Round($Drive.FreeSpace/1GB,2)
        $SizeGB = [math]::Round($Drive.Size/1GB,2)
        $PctFree = if($SizeGB -gt 0){[math]::Round(($FreeGB/$SizeGB)*100,0)}else{0}
        "$($Drive.DeviceID) $SizeGB GB (Free:$FreeGB GB / $PctFree%)"
    }
    $DriveText = $DriveInfo -join " | "

    $MinFreePct = 100
    foreach($Drive in $Volumes){
        if($Drive.Size -gt 0){
            $pct = [math]::Round(($Drive.FreeSpace/$Drive.Size)*100,0)
            if($pct -lt $MinFreePct){ $MinFreePct = $pct }
        }
    }

    try{ $TPM = Get-Tpm }catch{ $TPM = $null }

    try{
        $FWProfiles = Get-NetFirewallProfile -ErrorAction Stop
        $FirewallStatus = ($FWProfiles | ForEach-Object {
            "$($_.Name):" + $(if($_.Enabled){"On"}else{"Off"})
        }) -join " | "

        $FirewallAllEnabled = if(($FWProfiles | Where-Object {-not $_.Enabled}).Count -eq 0){"True"}else{"False"}
    }
    catch{
        $FirewallStatus = "Unknown"
        $FirewallAllEnabled = "Unknown"
    }
    try{ $SecureBoot = Confirm-SecureBootUEFI }catch{ $SecureBoot = "Unknown" }

    try{
        $BitLockerVol = Get-BitLockerVolume -MountPoint "C:"
        $BitLockerStatus = $BitLockerVol.ProtectionStatus
        $BitLockerMethod = $BitLockerVol.EncryptionMethod
    }
    catch{
        $BitLockerStatus = "Unknown"
        $BitLockerMethod = "Unknown"
    }

    try{
        $License = Get-CimInstance SoftwareLicensingProduct |
            Where-Object { $_.PartialProductKey -and $_.ApplicationID -eq "55c92734-d682-4d71-983e-d6ec3f16059f" } |
            Select-Object -First 1
        switch($License.LicenseStatus){
            0 {$Activation="Unlicensed"}
            1 {$Activation="Licensed"}
            2 {$Activation="OOB Grace"}
            3 {$Activation="OOT Grace"}
            4 {$Activation="Non Genuine"}
            5 {$Activation="Notification"}
            6 {$Activation="Extended Grace"}
            default {$Activation="Unknown"}
        }
    }
    catch{ $Activation="Unknown" }

    $Uptime = New-TimeSpan -Start $OS.LastBootUpTime -End (Get-Date)

    try{
        $LastHotfix = Get-HotFix | Sort-Object InstalledOn -Descending | Select-Object -First 1
    }catch{ $LastHotfix = $null }

    $DaysSinceLastUpdate = if($LastHotfix -and $LastHotfix.InstalledOn){
        [math]::Round((New-TimeSpan -Start $LastHotfix.InstalledOn -End (Get-Date)).TotalDays,0)
    } else {
        ""
    }

    try{
        $AV = Get-CimInstance -Namespace root/SecurityCenter2 -Class AntivirusProduct
        $AVName = ($AV | Select-Object -ExpandProperty displayName) -join ", "
        if([string]::IsNullOrWhiteSpace($AVName)){ $AVName = "None Detected" }
    }
    catch{ $AVName="Unknown" }

    try{
        $AdminMembers = $null

        # Try the modern cmdlet first
        try{
            if(Get-Command Get-LocalGroupMember -ErrorAction SilentlyContinue){
                $AdminMembers = Get-LocalGroupMember -Group "Administrators" -ErrorAction Stop |
                    Select-Object -ExpandProperty Name
            }
        }
        catch{
            # Get-LocalGroupMember throws and returns NOTHING if even one member's SID
            # can't be resolved (e.g. a deleted/orphaned domain account). This is a known
            # limitation - fall back to ADSI below, which tolerates unresolvable members.
            $AdminMembers = $null
        }

        # Fall back to ADSI if the cmdlet is missing, unavailable, or returned nothing
        if(-not $AdminMembers){
            $AdminGroup = [ADSI]"WinNT://$env:COMPUTERNAME/Administrators,group"
            $AdminMembers = @($AdminGroup.Invoke("Members")) | ForEach-Object {
                try{
                    $MemberPath = ([ADSI]$_).Path
                    # Path looks like WinNT://DOMAIN/User or WinNT://COMPUTER/User -> DOMAIN\User
                    $Name = ($MemberPath -replace "WinNT://","") -replace "/","\"

                    # If the "name" is actually a raw SID, the account behind it no longer
                    # exists (deleted from AD or local SAM) - try one more resolution attempt,
                    # then label it clearly instead of showing a bare, unreadable SID.
                    if($Name -match '^S-\d-\d+(-\d+){3,}$' -or $Name -match 'S-\d-\d+(-\d+){3,}'){
                        try{
                            $RawSid = ($Name -replace '.*(S-\d-\d+(-\d+){3,}).*','$1')
                            $Resolved = ([System.Security.Principal.SecurityIdentifier]$RawSid).Translate([System.Security.Principal.NTAccount]).Value
                            $Resolved
                        }
                        catch{
                            "Deleted/Unresolvable Account ($Name)"
                        }
                    }
                    else{
                        $Name
                    }
                }
                catch{
                    $null
                }
            }
        }

        $LocalAdmins = ($AdminMembers | Where-Object {$_} | Sort-Object -Unique) -join "; "
        if([string]::IsNullOrWhiteSpace($LocalAdmins)){ $LocalAdmins = "Unknown" }
    }
    catch{
        $LocalAdmins = "Unknown"
    }

    try{
        $OfficeVersions = @()
        $C2RPath = "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
        if(Test-Path $C2RPath){
            $C2R = Get-ItemProperty -Path $C2RPath -ErrorAction SilentlyContinue
            if($C2R.ProductReleaseIds){
                $OfficeVersions += "$($C2R.ProductReleaseIds) v$($C2R.VersionToReport) ($($C2R.Platform))"
            }
        }
        $UninstallPaths = @(
            "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
        )
        $MSIOffice = Get-ItemProperty -Path $UninstallPaths -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName -match "Microsoft Office" -or $_.DisplayName -match "Microsoft 365" } |
            Select-Object -ExpandProperty DisplayName -Unique
        if($MSIOffice){ $OfficeVersions += $MSIOffice }
        $OfficeInstalled = if($OfficeVersions.Count -gt 0){ ($OfficeVersions | Select-Object -Unique) -join "; " } else { "Not Installed" }
    }
    catch{ $OfficeInstalled = "Unknown" }

    [PSCustomObject]@{
        ComputerName      = $env:COMPUTERNAME
        LoggedOnUser      = $CS.UserName
        IPAddress         = $IPv4
        MACAddress        = $MAC
        Manufacturer      = $CS.Manufacturer
        Model             = $CS.Model
        SerialNumber      = $BIOS.SerialNumber
        BIOSVersion       = $BIOS.SMBIOSBIOSVersion
        BIOSDate          = $BIOS.ReleaseDate
        Motherboard       = "$($BOARD.Manufacturer) $($BOARD.Product)"
        CPU               = $CPU.Name
        CPUCores          = $CPU.NumberOfCores
        CPUThreads        = $CPU.NumberOfLogicalProcessors
        CPUMaxClockMHz    = $CPU.MaxClockSpeed
        InstalledRAMGB    = [math]::Round($CS.TotalPhysicalMemory/1GB,2)
        RAMTotalSlots     = $TotalSlots
        RAMUsedSlots      = $UsedSlots
        RAMEmptySlots     = $EmptySlots
        RAMDetails        = $RAMDetailedText
        GPU               = ($VIDEO | Select-Object -ExpandProperty Name) -join ", "
        PhysicalDisks     = $DiskText
        DiskHealthSummary = $DiskHealthSummary
        LogicalDrives     = $DriveText
        MinFreeDiskPct    = $MinFreePct
        OS                = $OS.Caption
        OSVersion         = $OS.Version
        OSBuild           = $OS.BuildNumber
        InstallDate       = $OS.InstallDate
        LastBoot          = $OS.LastBootUpTime
        UptimeDays        = [math]::Round($Uptime.TotalDays,1)
        WindowsActivation = $Activation
        OfficeVersion     = $OfficeInstalled
        TPMPresent        = if($TPM){$TPM.TpmPresent}else{"Unknown"}
        TPMReady          = if($TPM){$TPM.TpmReady}else{"Unknown"}
        SecureBoot        = $SecureBoot
        FirewallStatus    = $FirewallStatus
        FirewallAllEnabled = $FirewallAllEnabled
        BitLocker         = $BitLockerStatus
        BitLockerMethod   = $BitLockerMethod
        Antivirus         = $AVName
        LocalAdmins       = $LocalAdmins
        LastHotfix        = if($LastHotfix){$LastHotfix.HotFixID}else{""}
        LastHotfixDate    = if($LastHotfix){$LastHotfix.InstalledOn}else{""}
        DaysSinceLastUpdate = $DaysSinceLastUpdate
    }
}

$ColumnOrder = @(
    "ScanIP","Status","ComputerName","LoggedOnUser","IPAddress","MACAddress",
    "Manufacturer","Model","SerialNumber","BIOSVersion","BIOSDate","Motherboard",
    "CPU","CPUCores","CPUThreads","CPUMaxClockMHz",
    "InstalledRAMGB","RAMTotalSlots","RAMUsedSlots","RAMEmptySlots","RAMDetails",
    "GPU","PhysicalDisks","DiskHealthSummary","LogicalDrives","MinFreeDiskPct",
    "OS","OSVersion","OSBuild","InstallDate","LastBoot","UptimeDays",
    "WindowsActivation","OfficeVersion","TPMPresent","TPMReady","SecureBoot",
    "FirewallStatus","FirewallAllEnabled",
    "BitLocker","BitLockerMethod","Antivirus","LocalAdmins","LastHotfix","LastHotfixDate","DaysSinceLastUpdate"
)

function New-ReportRow {
    param(
        [Parameter(Mandatory=$false)] $Data,
        [Parameter(Mandatory=$true)]  [string]$ScanIP,
        [Parameter(Mandatory=$true)]  [string]$Status,
        [Parameter(Mandatory=$false)] [string]$ComputerName = ""
    )

    # Every row gets the FULL, identically-ordered set of columns.
    # Rows with no hardware data (offline/denied hosts) simply get blanks
    # for the columns we couldn't collect - this keeps Export-Excel from
    # inferring a narrower column set from whichever row happens to be first.
    $Row = [ordered]@{}
    foreach($Col in $ColumnOrder){ $Row[$Col] = "" }

    $Row["ScanIP"]       = $ScanIP
    $Row["Status"]       = $Status
    $Row["ComputerName"] = $ComputerName

    if($Data){
        foreach($Prop in $Data.PSObject.Properties){
            if($ColumnOrder -contains $Prop.Name){
                $Row[$Prop.Name] = $Prop.Value
            }
        }
    }

    return [PSCustomObject]$Row
}

# Map resolved hostname -> original scanned IP, so the ScanIP column
# always reflects the actual IP address that was scanned.
$HostToIP = @{}
foreach($LH in $LiveHosts){ $HostToIP[$LH.HostName] = $LH.IPAddress }

$Report = @()

if($LiveHosts.Count -gt 0){

    $Targets = $LiveHosts | ForEach-Object { $_.HostName }

    Write-Host "Collecting inventory from $($Targets.Count) host(s)..." -ForegroundColor Yellow

    $IcmParams = @{
        ComputerName  = $Targets
        ScriptBlock   = $InventoryScript
        ThrottleLimit = $ThrottleLimit
        ErrorAction   = "SilentlyContinue"
        ErrorVariable = "IcmErrors"
    }
    if($Credential){ $IcmParams["Credential"] = $Credential }

    $InvResults = Invoke-Command @IcmParams

    foreach($Item in $InvResults){
        $ScanIPValue = $HostToIP[$Item.PSComputerName]
        if(-not $ScanIPValue){ $ScanIPValue = $Item.PSComputerName }
        $Report += New-ReportRow -Data $Item -ScanIP $ScanIPValue -Status "Online" -ComputerName $Item.ComputerName
    }

    # Hosts that had WinRM open but Invoke-Command still failed (access denied, etc.)
    $RespondedNames = $InvResults | ForEach-Object { $_.PSComputerName }
    $FailedHosts = $Targets | Where-Object { $_ -notin $RespondedNames }

    foreach($FH in $FailedHosts){
        $ScanIPValue = $HostToIP[$FH]
        if(-not $ScanIPValue){ $ScanIPValue = $FH }
        $Report += New-ReportRow -Data $null -ScanIP $ScanIPValue -Status "Access Denied / Error" -ComputerName $FH
    }
}

foreach($PH in $PingOnlyHosts){
    $Report += New-ReportRow -Data $null -ScanIP $PH.IPAddress -Status "Ping OK / WinRM Closed" -ComputerName $PH.HostName
}

foreach($UI in $UnreachableIPs){
    $Report += New-ReportRow -Data $null -ScanIP $UI.IPAddress -Status "Unreachable" -ComputerName ""
}

$Report = $Report | Sort-Object Status, ScanIP

############################################################
# Export to colored Excel
############################################################

if(!(Test-Path (Split-Path $OutputPath))){
    New-Item -Path (Split-Path $OutputPath) -ItemType Directory -Force | Out-Null
}

if(Test-Path $OutputPath){ Remove-Item $OutputPath -Force }

$CondStatusOnline  = New-ConditionalText -Text "Online" -BackgroundColor LightGreen -ConditionalTextColor DarkGreen
$CondStatusDenied  = New-ConditionalText -Text "Access Denied" -BackgroundColor LightPink -ConditionalTextColor DarkRed
$CondStatusClosed  = New-ConditionalText -Text "WinRM Closed" -BackgroundColor LightYellow -ConditionalTextColor Chocolate
$CondStatusOffline = New-ConditionalText -Text "Unreachable" -BackgroundColor MistyRose -ConditionalTextColor DarkRed

$CondLicensed      = New-ConditionalText -Text "Licensed" -BackgroundColor LightGreen -ConditionalTextColor DarkGreen
$CondUnlicensed    = New-ConditionalText -Text "Unlicensed" -BackgroundColor LightPink -ConditionalTextColor DarkRed
$CondNonGenuine    = New-ConditionalText -Text "Non Genuine" -BackgroundColor LightPink -ConditionalTextColor DarkRed

$CondBitLockerOn   = New-ConditionalText -Text "On" -BackgroundColor LightGreen -ConditionalTextColor DarkGreen
$CondBitLockerOff  = New-ConditionalText -Text "Off" -BackgroundColor LightPink -ConditionalTextColor DarkRed

$CondTPMTrue       = New-ConditionalText -Text "True" -BackgroundColor LightGreen -ConditionalTextColor DarkGreen
$CondTPMFalse      = New-ConditionalText -Text "False" -BackgroundColor LightPink -ConditionalTextColor DarkRed

$CondAVNone        = New-ConditionalText -Text "None Detected" -BackgroundColor LightPink -ConditionalTextColor DarkRed
$CondAVUnknown     = New-ConditionalText -Text "Unknown" -BackgroundColor LightYellow -ConditionalTextColor Chocolate

$CondDiskHealthy   = New-ConditionalText -Text "Healthy" -BackgroundColor LightGreen -ConditionalTextColor DarkGreen
$CondDiskWarning   = New-ConditionalText -Text "WARNING" -BackgroundColor LightPink -ConditionalTextColor DarkRed

$AllConditions = @(
    $CondStatusOnline,$CondStatusDenied,$CondStatusClosed,$CondStatusOffline,
    $CondLicensed,$CondUnlicensed,$CondNonGenuine,
    $CondBitLockerOn,$CondBitLockerOff,
    $CondTPMTrue,$CondTPMFalse,
    $CondAVNone,$CondAVUnknown,
    $CondDiskHealthy,$CondDiskWarning
)

$Excel = $Report | Export-Excel -Path $OutputPath `
    -WorksheetName "Inventory" `
    -AutoSize `
    -AutoFilter `
    -FreezeTopRow `
    -BoldTopRow `
    -ConditionalText $AllConditions `
    -PassThru

$WS = $Excel.Workbook.Worksheets["Inventory"]

# Color scale for uptime (green=fresh, red=long uptime -> needs reboot)
if($Report.Count -gt 0 -and ($Report | Get-Member -Name UptimeDays)){
    $ColIndex = ($Report[0].PSObject.Properties.Name).IndexOf("UptimeDays") + 1
    if($ColIndex -gt 0){
        $Letter = [OfficeOpenXml.ExcelCellAddress]::GetColumnLetter($ColIndex)
        try{
            $Rule = Add-ConditionalFormatting -Worksheet $WS -Address "$($Letter)2:$($Letter)$($Report.Count+1)" -RuleType ThreeColorScale -PassThru
            $Rule.LowValue.Color    = [System.Drawing.Color]::LightGreen
            $Rule.MiddleValue.Color = [System.Drawing.Color]::Khaki
            $Rule.HighValue.Color   = [System.Drawing.Color]::LightCoral
        }
        catch{
            Write-Host "Warning: could not apply UptimeDays color scale ($($_.Exception.Message))" -ForegroundColor Yellow
        }
    }
}

# Highlight partitions that are 90%+ full (i.e. MinFreeDiskPct <= 10) in red
if($Report.Count -gt 0 -and ($Report | Get-Member -Name MinFreeDiskPct)){
    $ColIndex2 = ($Report[0].PSObject.Properties.Name).IndexOf("MinFreeDiskPct") + 1
    if($ColIndex2 -gt 0){
        $Letter2 = [OfficeOpenXml.ExcelCellAddress]::GetColumnLetter($ColIndex2)
        try{
            Add-ConditionalFormatting -Worksheet $WS -Address "$($Letter2)2:$($Letter2)$($Report.Count+1)" `
                -RuleType LessThanOrEqual -ConditionValue 10 `
                -BackgroundColor LightPink -ForegroundColor DarkRed -Bold
        }
        catch{
            Write-Host "Warning: could not apply MinFreeDiskPct threshold rule ($($_.Exception.Message))" -ForegroundColor Yellow
        }
    }
}

# Highlight systems with no Windows Update installed in the last 10 days in red
if($Report.Count -gt 0 -and ($Report | Get-Member -Name DaysSinceLastUpdate)){
    $ColIndex3 = ($Report[0].PSObject.Properties.Name).IndexOf("DaysSinceLastUpdate") + 1
    if($ColIndex3 -gt 0){
        $Letter3 = [OfficeOpenXml.ExcelCellAddress]::GetColumnLetter($ColIndex3)
        try{
            Add-ConditionalFormatting -Worksheet $WS -Address "$($Letter3)2:$($Letter3)$($Report.Count+1)" `
                -RuleType GreaterThan -ConditionValue 10 `
                -BackgroundColor LightPink -ForegroundColor DarkRed -Bold
        }
        catch{
            Write-Host "Warning: could not apply DaysSinceLastUpdate threshold rule ($($_.Exception.Message))" -ForegroundColor Yellow
        }
    }
}

Close-ExcelPackage -ExcelPackage $Excel

############################################################
# Finish
############################################################

Write-Host ""
Write-Host "==========================================" -ForegroundColor Green
Write-Host " Scan Completed" -ForegroundColor Green
Write-Host "==========================================" -ForegroundColor Green
Write-Host "Total scanned   : $($IPList.Count)" -ForegroundColor Cyan
Write-Host "Online (data collected) : $(($Report | Where-Object Status -eq 'Online').Count)" -ForegroundColor Green
Write-Host "Report saved to : $OutputPath" -ForegroundColor Yellow
Write-Host ""
