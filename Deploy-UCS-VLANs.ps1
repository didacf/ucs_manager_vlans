<#
.SYNOPSIS
    Deploy VLANs across multiple Cisco UCS Managers with vIF health checks.

.DESCRIPTION
    - Reads VLAN definitions from a CSV file (VlanName, VlanId)
    - Iterates through a list of UCS Managers
    - For each manager:
        1. Checks all service-profile vIFs are UP (pre-check)
        2. Checks if each VLAN already exists — prompts to skip or stop
        3. Creates missing VLANs and adds them to VLAN group "data"
        4. Pauses for operator confirmation
        5. Re-checks vIFs are UP (post-check)
    - Generates a timestamped Excel (.xlsx) report via Export-Excel

.PARAMETER CsvPath
    Path to the CSV file with columns: VlanName, VlanId

.PARAMETER UcsManagers
    Array of UCS Manager hostnames or IPs

.PARAMETER VlanGroupName
    Name of the VLAN group to add VLANs to (default: "data")

.PARAMETER ReportPath
    Path for the output report (default: $HOME\temp\UCS_VLAN_Report_<timestamp>.xlsx)

.EXAMPLE
    .\Deploy-UCS-VLANs.ps1 -CsvPath .\vlans.csv -UcsManagers "ucsm1.lab.local","ucsm2.lab.local"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$CsvPath,

    [Parameter(Mandatory = $true)]
    [string[]]$UcsManagers,

    [Parameter(Mandatory = $false)]
    [string]$VlanGroupName = "data",

    [Parameter(Mandatory = $false)]
    [string]$ReportPath
    ,
    [Parameter(Mandatory = $false)]
    [System.Management.Automation.PSCredential]
    $Credential
    ,
    [Parameter(Mandatory = $false)]
    [switch]
    $Force
    ,
    [Parameter(Mandatory = $false)]
    [switch]
    $DryRun
)

# ── Strict mode & prereqs ──────────────────────────────────────────────────────
Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Check for Cisco UCS PowerTool module
if (-not (Get-Module -ListAvailable -Name Cisco.UCSManager)) {
    Write-Error "Cisco.UCSManager PowerShell module is not installed. Install it with: Install-Module Cisco.UCSManager"
    exit 1
}
Import-Module Cisco.UCSManager -ErrorAction Stop

# Check for ImportExcel module (provides Export-Excel)
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Error "ImportExcel module is not installed. Install it with: Install-Module ImportExcel -Scope CurrentUser"
    exit 1
}
Import-Module ImportExcel -ErrorAction Stop

# ── Validate CSV ────────────────────────────────────────────────────────────────
if (-not (Test-Path $CsvPath)) {
    Write-Error "CSV file not found: $CsvPath"
    exit 1
}

$VlanList = Import-Csv -Path $CsvPath
if (-not $VlanList -or $VlanList.Count -eq 0) {
    Write-Error "CSV is empty or could not be read: $CsvPath"
    exit 1
}

# Ensure required columns exist on the first row (robust against collection types)
$firstProps = $VlanList[0].PSObject.Properties.Name
if (-not ($firstProps -contains 'VlanName' -and $firstProps -contains 'VlanId')) {
    Write-Error "CSV must contain columns: VlanName, VlanId"
    exit 1
}

Write-Host "`n=====================================================" -ForegroundColor Cyan
Write-Host " UCS VLAN Deployment Script" -ForegroundColor Cyan
Write-Host " VLANs to deploy : $($VlanList.Count)" -ForegroundColor Cyan
Write-Host " UCS Managers     : $($UcsManagers -join ', ')" -ForegroundColor Cyan
Write-Host " VLAN Group       : $VlanGroupName" -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan

# ── Prompt for credentials (reused across all managers) ─────────────────────────
if (-not $Credential) {
    if ($DryRun) {
        Write-Host "`nDry-run: skipping credential prompt." -ForegroundColor DarkGray
    }
    elseif ($Force) {
        Write-Host "`nForce: skipping credential prompt (ensure -Credential provided for real runs)." -ForegroundColor DarkGray
    }
    else {
        Write-Host "`nEnter UCS Manager credentials (used for all managers):" -ForegroundColor Yellow
        $Credential = Get-Credential -Message "UCS Manager Login"
    }
}

# ── Report setup ────────────────────────────────────────────────────────────────
$Timestamp = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"

# Ensure $HOME\temp exists
$TempDir = Join-Path $HOME "temp"
if (-not (Test-Path $TempDir)) {
    New-Item -ItemType Directory -Path $TempDir -Force | Out-Null
    Write-Host "  Created directory: $TempDir" -ForegroundColor DarkGray
}

if (-not $ReportPath) {
    $ReportPath = Join-Path $TempDir "UCS_VLAN_Report_$Timestamp.xlsx"
}

# Report data collector
$ReportData = [System.Collections.Generic.List[PSCustomObject]]::new()

# ── Helper: Get vIF status for all service profiles ─────────────────────────────
function Get-VifStatus {
    <#
    .SYNOPSIS
        Returns vIF (vNIC interface) status for every service profile on the
        currently connected UCS Manager.
    #>
    [CmdletBinding()]
    param(
        [string]$UcsHost
    )

    $vifs = @()

    try {
        # Get all bound service profiles
        $serviceProfiles = Get-UcsServiceProfile -Type instance | Where-Object { $_.AssocState -eq "associated" }

        foreach ($sp in $serviceProfiles) {
            # Get vNICs under this service profile
            $vnics = $sp | Get-UcsVnic

            foreach ($vnic in $vnics) {
                # Get the vIF (DCE interface) for each vNIC
                Get-UcsVnicFcIf -InputObject $vnic -ErrorAction SilentlyContinue | Out-Null
                $vnicIfs = Get-UcsDcxVc -Filter "Dn -cmatch `"$($vnic.Dn)`"" -ErrorAction SilentlyContinue

                # Also check adapter host interfaces
                $adaptorIfs = Get-UcsAdaptorHostEthIf -Filter "EpDn -cmatch `"$($sp.PnDn)`"" -ErrorAction SilentlyContinue

                $operState = "unknown"

                if ($vnicIfs) {
                    $operState = ($vnicIfs | Select-Object -First 1).OperState
                }
                elseif ($adaptorIfs) {
                    $matchingIf = $adaptorIfs | Where-Object { $_.Name -eq $vnic.Name } | Select-Object -First 1
                    if ($matchingIf) {
                        $operState = $matchingIf.OperState
                    }
                }

                $vifs += [PSCustomObject]@{
                    UcsManager     = $UcsHost
                    ServiceProfile = $sp.Name
                    Server         = $sp.PnDn
                    VnicName       = $vnic.Name
                    OperState      = $operState
                    AdminState     = $vnic.AdminState
                }
            }
        }
    }
    catch {
        Write-Warning "  Error querying vIFs: $_"
    }

    return $vifs
}

# ── Helper: Print vIF summary ──────────────────────────────────────────────────
function Show-VifReport {
    [CmdletBinding()]
    param(
        [object[]]$VifData,
        [string]$Phase
    )

    if (-not $VifData -or $VifData.Count -eq 0) {
        Write-Host "  [$Phase] No associated service profiles / vNICs found." -ForegroundColor DarkGray
        return $true
    }

    $total   = $VifData.Count
    $upCount = ($VifData | Where-Object { $_.OperState -eq "up" }).Count
    $downVifs = $VifData | Where-Object { $_.OperState -ne "up" }

    Write-Host "`n  [$Phase] vIF Summary: $upCount / $total UP" -ForegroundColor $(if ($downVifs.Count -eq 0) { "Green" } else { "Red" })

    if ($downVifs.Count -gt 0) {
        Write-Host "  ── vIFs NOT up ──" -ForegroundColor Red
        $downVifs | Format-Table ServiceProfile, VnicName, OperState, Server -AutoSize | Out-String | Write-Host
    }

    return ($downVifs.Count -eq 0)
}

# ── Helper: Check if VLAN exists ────────────────────────────────────────────────
function Test-Vlan {
    [CmdletBinding()]
    param(
        [string]$VlanName,
        [string]$VlanId
    )

        if ($DryRun) {
            Write-Host "  Dry-run: assuming VLAN $VlanName does not exist (skipping Get-UcsVlan)" -ForegroundColor DarkGray
            return $false
        }

    $existing = Get-UcsVlan -Name $VlanName -ErrorAction SilentlyContinue
    if ($existing) { return $true }

    $existingById = Get-UcsVlan | Where-Object { $_.Id -eq $VlanId }
    if ($existingById) {
        Write-Warning "  VLAN ID $VlanId already exists with name '$($existingById.Name)' (requested name: '$VlanName')"
        return $true
    }

    return $false
}

# ══════════════════════════════════════════════════════════════════════════════
#  MAIN LOOP — iterate through each UCS Manager
# ══════════════════════════════════════════════════════════════════════════════

$managerIndex = 0

foreach ($ucsHost in $UcsManagers) {
    $managerIndex++
    Write-Host "`n╔═══════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
    Write-Host "║  UCS Manager $managerIndex of $($UcsManagers.Count): $ucsHost" -ForegroundColor Cyan
    Write-Host "╚═══════════════════════════════════════════════════════════╝" -ForegroundColor Cyan

    # ── Connect ─────────────────────────────────────────────────────────────────
        try {
        if ($DryRun) {
            Write-Host "  Dry-run: would connect to $ucsHost (skipping actual Connect-Ucs)" -ForegroundColor DarkGray
        }
        else {
            Write-Host "  Connecting to $ucsHost ..." -ForegroundColor Yellow
            Connect-Ucs -Name $ucsHost -Credential $Credential -ErrorAction Stop | Out-Null
            Write-Host "  Connected successfully." -ForegroundColor Green
        }
    }
    catch {
        Write-Error "  Failed to connect to $ucsHost : $_"
        $ReportData.Add([PSCustomObject]@{
            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
            UcsManager = $ucsHost
            Phase      = "Connection"
            Status     = "FAILED"
            Detail     = $_.Exception.Message
        }) | Out-Null
        continue
    }

    try {
        # ── PRE-CHECK: vIF status ───────────────────────────────────────────────
        Write-Host "`n  ── Pre-Check: vIF Status ──" -ForegroundColor Yellow
        $preVifs = Get-VifStatus -UcsHost $ucsHost
        $preAllUp = Show-VifReport -VifData $preVifs -Phase "PRE-CHECK"

        # Store pre-check in report
        foreach ($v in $preVifs) {
            $ReportData.Add([PSCustomObject]@{
                Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                UcsManager = $ucsHost
                Phase      = "PRE-CHECK"
                Status     = $v.OperState
                Detail     = "SP=$($v.ServiceProfile) vNIC=$($v.VnicName) Server=$($v.Server)"
            }) | Out-Null
        }

        if (-not $preAllUp) {
            Write-Host "`n  WARNING: Some vIFs are NOT up before VLAN changes!" -ForegroundColor Red
            $preChoice = Read-Host "  Continue anyway? (Y)es / (S)kip this manager / (X) Stop script"
            switch ($preChoice.ToUpper()) {
                "S" {
                    Write-Host "  Skipping $ucsHost." -ForegroundColor Yellow
                    Disconnect-Ucs -ErrorAction SilentlyContinue
                    continue
                }
                "X" {
                    Write-Host "  Stopping script." -ForegroundColor Red
                    Disconnect-Ucs -ErrorAction SilentlyContinue
                    break
                }
                default {
                    Write-Host "  Continuing with VLAN deployment..." -ForegroundColor Yellow
                }
            }
            if ($preChoice.ToUpper() -eq "X") { break }
        }

        # ── VLAN creation loop ──────────────────────────────────────────────────
        Write-Host "`n  ── Creating VLANs ──" -ForegroundColor Yellow

        $createdCount = 0
        $skippedCount = 0
        $stopRequested = $false

        foreach ($vlan in $VlanList) {
            if ($stopRequested) { break }
            $vName = $vlan.VlanName.Trim()
            $vId   = $vlan.VlanId.Trim()

            Write-Host "  Processing VLAN: $vName (ID: $vId) ..." -NoNewline

            # Check if VLAN already exists
                    if (Test-Vlan -VlanName $vName -VlanId $vId) {
                Write-Host " EXISTS" -ForegroundColor DarkYellow
                if ($Force) {
                    $existChoice = 'S'
                }
                else {
                    $existChoice = Read-Host "    VLAN '$vName' (ID $vId) already exists. (S)kip / (X) Stop"
                }
                switch ($existChoice.ToUpper()) {
                    "X" {
                        Write-Host "  Stopping script." -ForegroundColor Red
                        $stopRequested = $true
                    }
                    default {
                        Write-Host "    Skipping existing VLAN." -ForegroundColor DarkYellow
                        $skippedCount++
                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-CREATE"
                            Status     = "SKIPPED (exists)"
                            Detail     = "VLAN=$vName ID=$vId"
                        }) | Out-Null
                        continue
                    }
                }
                if ($stopRequested) { break }
            }
                else {
                # Create the VLAN under LAN Cloud
                try {
                    if ($DryRun) {
                        Write-Host " CREATED (dry-run)" -ForegroundColor DarkGray
                        $createdCount++
                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-CREATE"
                            Status     = "DRYRUN"
                            Detail     = "VLAN=$vName ID=$vId would be created"
                        }) | Out-Null
                    }
                    else {
                        $lanCloud = Get-UcsLanCloud
                            $lanCloud | Add-UcsVlan -Name $vName -Id $vId -ErrorAction Stop | Out-Null
                            Write-Host " CREATED" -ForegroundColor Green
                        $createdCount++

                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-CREATE"
                            Status     = "CREATED"
                            Detail     = "VLAN=$vName ID=$vId"
                        }) | Out-Null
                    }
                }
                catch {
                    Write-Host " FAILED" -ForegroundColor Red
                    Write-Warning "    Error creating VLAN $vName : $_"

                    $ReportData.Add([PSCustomObject]@{
                        Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                        UcsManager = $ucsHost
                        Phase      = "VLAN-CREATE"
                        Status     = "FAILED"
                        Detail     = "VLAN=$vName ID=$vId Error=$($_.Exception.Message)"
                    }) | Out-Null

                    $failChoice = Read-Host "    (S)kip this VLAN / (X) Stop script"
                    if ($failChoice.ToUpper() -eq "X") { $stopRequested = $true; break }
                    continue
                }
            }

            # ── Add VLAN to VLAN Group ──────────────────────────────────────────
            try {
                # Get the VLAN group named "data" (fabric/lan/net-group-<name>)
                $vlanGroup = Get-UcsFabricNetGroup -Name $VlanGroupName -ErrorAction Stop

                # Check if VLAN is already a member of the group
                $existingMember = $vlanGroup | Get-UcsFabricPooledVlan -Name $vName -ErrorAction SilentlyContinue

                if (-not $existingMember) {
                    if ($DryRun) {
                        Write-Host "    Added to VLAN group '$VlanGroupName' (dry-run)." -ForegroundColor DarkGray
                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-GROUP"
                            Status     = "DRYRUN"
                            Detail     = "VLAN=$vName -> Group=$VlanGroupName would be added"
                        }) | Out-Null
                    }
                    else {
                        $vlanGroup | Add-UcsFabricPooledVlan -Name $vName -ErrorAction Stop | Out-Null
                        Write-Host "    Added to VLAN group '$VlanGroupName'." -ForegroundColor Green

                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-GROUP"
                            Status     = "ADDED"
                            Detail     = "VLAN=$vName -> Group=$VlanGroupName"
                        }) | Out-Null
                    }
                }
                else {
                    Write-Host "    Already in VLAN group '$VlanGroupName'." -ForegroundColor DarkYellow

                    $ReportData.Add([PSCustomObject]@{
                        Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                        UcsManager = $ucsHost
                        Phase      = "VLAN-GROUP"
                        Status     = "ALREADY MEMBER"
                        Detail     = "VLAN=$vName -> Group=$VlanGroupName"
                    }) | Out-Null
                }
            }
            catch {
                Write-Warning "    Could not add $vName to group '$VlanGroupName': $_"

                $ReportData.Add([PSCustomObject]@{
                    Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                    UcsManager = $ucsHost
                    Phase      = "VLAN-GROUP"
                    Status     = "FAILED"
                    Detail     = "VLAN=$vName Error=$($_.Exception.Message)"
                }) | Out-Null
            }
        }

        if ($stopRequested) {
            Disconnect-Ucs -ErrorAction SilentlyContinue
            break
        }

        Write-Host "`n  ── VLAN Summary for $ucsHost ──" -ForegroundColor Cyan
        Write-Host "    Created: $createdCount  |  Skipped: $skippedCount" -ForegroundColor Cyan

        # ── PAUSE before post-check ─────────────────────────────────────────────
        Write-Host "`n  ════════════════════════════════════════════════════" -ForegroundColor Magenta
        Write-Host "  PAUSE: $ucsHost VLAN deployment complete." -ForegroundColor Magenta
        Write-Host "  Waiting 30 seconds for changes to propagate..." -ForegroundColor Magenta
        Write-Host "  ════════════════════════════════════════════════════" -ForegroundColor Magenta

        # Countdown timer
        for ($i = 30; $i -gt 0; $i--) {
            Write-Host "`r  Resuming in $i seconds... " -NoNewline -ForegroundColor DarkGray
            Start-Sleep -Seconds 1
        }
        Write-Host "`r  Resuming now.                    " -ForegroundColor Green

        # ── POST-CHECK: vIF status ──────────────────────────────────────────────
        Write-Host "`n  ── Post-Check: vIF Status ──" -ForegroundColor Yellow
        $postVifs = Get-VifStatus -UcsHost $ucsHost
        $postAllUp = Show-VifReport -VifData $postVifs -Phase "POST-CHECK"

        foreach ($v in $postVifs) {
            $ReportData.Add([PSCustomObject]@{
                Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                UcsManager = $ucsHost
                Phase      = "POST-CHECK"
                Status     = $v.OperState
                Detail     = "SP=$($v.ServiceProfile) vNIC=$($v.VnicName) Server=$($v.Server)"
            }) | Out-Null
        }

        if (-not $postAllUp) {
            Write-Host "`n  WARNING: Some vIFs are NOT up after VLAN changes on $ucsHost!" -ForegroundColor Red
            Write-Host "  Review the report for details." -ForegroundColor Red

            # Retry loop — keep checking until up or user decides to move on
            $retryChoice = "R"
            while ($retryChoice.ToUpper() -eq "R") {
                $retryChoice = Read-Host "  (R)echeck vIFs / (C)ontinue to next manager / (X) Stop"
                switch ($retryChoice.ToUpper()) {
                    "R" {
                        Write-Host "  Waiting 15 seconds before recheck..." -ForegroundColor DarkGray
                        Start-Sleep -Seconds 15
                        $recheckVifs = Get-VifStatus -UcsHost $ucsHost
                        $recheckUp = Show-VifReport -VifData $recheckVifs -Phase "RECHECK"

                        foreach ($v in $recheckVifs) {
                            $ReportData.Add([PSCustomObject]@{
                                Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                                UcsManager = $ucsHost
                                Phase      = "RECHECK"
                                Status     = $v.OperState
                                Detail     = "SP=$($v.ServiceProfile) vNIC=$($v.VnicName) Server=$($v.Server)"
                            }) | Out-Null
                        }

                        if ($recheckUp) {
                            Write-Host "  All vIFs are now UP!" -ForegroundColor Green
                            $retryChoice = "C"
                        }
                    }
                    "X" {
                        Write-Host "  Stopping script." -ForegroundColor Red
                    }
                    default {
                        Write-Host "  Continuing to next manager." -ForegroundColor Yellow
                    }
                }
            }
            if ($retryChoice.ToUpper() -eq "X") { break }
        }
        else {
            Write-Host "  All vIFs are UP — safe to proceed." -ForegroundColor Green
        }

        # ── Operator pause between managers ─────────────────────────────────────
        if ($managerIndex -lt $UcsManagers.Count) {
            if ($Force) {
                Write-Host "  Force: auto-continuing to next UCS Manager." -ForegroundColor DarkGray
            }
            else {
                Write-Host "`n  Press ENTER to continue to the next UCS Manager, or type 'X' to stop:" -ForegroundColor Yellow
                $nextChoice = Read-Host "  "
                if ($nextChoice.ToUpper() -eq "X") {
                    Write-Host "  Stopping script." -ForegroundColor Red
                    Disconnect-Ucs -ErrorAction SilentlyContinue
                    break
                }
            }
        }
    }
    finally {
        # ── Disconnect ──────────────────────────────────────────────────────────
        Write-Host "  Disconnecting from $ucsHost ..." -ForegroundColor DarkGray
        Disconnect-Ucs -ErrorAction SilentlyContinue
    }
}

# ══════════════════════════════════════════════════════════════════════════════
#  GENERATE EXCEL REPORT
# ══════════════════════════════════════════════════════════════════════════════

Write-Host "`n=====================================================" -ForegroundColor Cyan
Write-Host " Generating Excel Report: $ReportPath" -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan

# Remove existing file to avoid append issues
if (Test-Path $ReportPath) { Remove-Item $ReportPath -Force }

# ── Sheet 1: Summary ───────────────────────────────────────────────────────────
$summaryData = [PSCustomObject]@{
    "Report Generated" = Get-Date -Format "yyyy/MM/dd HH:mm:ss"
    "UCS Managers"     = $UcsManagers -join ", "
    "VLANs Requested"  = $VlanList.Count
    "VLAN Group"       = $VlanGroupName
}

$summaryData | Export-Excel -Path $ReportPath `
    -WorksheetName "Summary" `
    -AutoSize `
    -BoldTopRow `
    -FreezeTopRow `
    -Title "UCS VLAN Deployment Report" `
    -TitleBold `
    -TitleSize 16

# ── Sheet 2: Full Log (all events with timestamps) ─────────────────────────────
if ($ReportData.Count -gt 0) {
    # Select columns in the order we want
    $logData = $ReportData | Select-Object Timestamp, UcsManager, Phase, Status, Detail

    $logData | Export-Excel -Path $ReportPath `
        -WorksheetName "Deployment Log" `
        -AutoSize `
        -BoldTopRow `
        -FreezeTopRow `
        -AutoFilter `
        -Title "Deployment Log — All Events" `
        -TitleBold `
        -TitleSize 14

    # ── Conditional formatting on the Deployment Log sheet ──────────────────────
    # Color-code the Status column (D) — row 3 onward because title is row 1, header is row 2
    # $lastRow previously used for conditional formatting ranges; not required anymore

    $greenStatuses = @("up", "CREATED", "ADDED")
    $redStatuses   = @("down", "FAILED")

    foreach ($gs in $greenStatuses) {
        $cfGreen = New-ConditionalText -Text $gs -BackgroundColor "#C6EFCE" -ConditionalTextColor "#006100"
        $logData | Export-Excel -Path $ReportPath `
            -WorksheetName "Deployment Log" `
            -ConditionalText $cfGreen `
            -AutoSize -BoldTopRow -FreezeTopRow -AutoFilter `
            -Title "Deployment Log — All Events" -TitleBold -TitleSize 14
    }

    foreach ($rs in $redStatuses) {
        $cfRed = New-ConditionalText -Text $rs -BackgroundColor "#FFC7CE" -ConditionalTextColor "#9C0006"
        $logData | Export-Excel -Path $ReportPath `
            -WorksheetName "Deployment Log" `
            -ConditionalText $cfRed `
            -AutoSize -BoldTopRow -FreezeTopRow -AutoFilter `
            -Title "Deployment Log — All Events" -TitleBold -TitleSize 14
    }

    # ── Sheet 3: vIF Health (filtered to PRE-CHECK / POST-CHECK / RECHECK) ─────
    $vifData = $ReportData | Where-Object { $_.Phase -in @("PRE-CHECK", "POST-CHECK", "RECHECK") } |
        Select-Object Timestamp, UcsManager, Phase, Status, Detail

    if ($vifData.Count -gt 0) {
        $cfVifUp   = New-ConditionalText -Text "up"   -BackgroundColor "#C6EFCE" -ConditionalTextColor "#006100"
        $cfVifDown = New-ConditionalText -Text "down"  -BackgroundColor "#FFC7CE" -ConditionalTextColor "#9C0006"

        $vifData | Export-Excel -Path $ReportPath `
            -WorksheetName "vIF Health" `
            -AutoSize `
            -BoldTopRow `
            -FreezeTopRow `
            -AutoFilter `
            -ConditionalText $cfVifUp, $cfVifDown `
            -Title "vIF Status — Pre/Post/Recheck" `
            -TitleBold `
            -TitleSize 14
    }

    # ── Sheet 4: VLAN Actions (filtered to VLAN-CREATE / VLAN-GROUP) ────────────
    $vlanActions = $ReportData | Where-Object { $_.Phase -in @("VLAN-CREATE", "VLAN-GROUP") } |
        Select-Object Timestamp, UcsManager, Phase, Status, Detail

    if ($vlanActions.Count -gt 0) {
        $cfCreated = New-ConditionalText -Text "CREATED"        -BackgroundColor "#C6EFCE" -ConditionalTextColor "#006100"
        $cfAdded   = New-ConditionalText -Text "ADDED"          -BackgroundColor "#C6EFCE" -ConditionalTextColor "#006100"
        $cfFailed  = New-ConditionalText -Text "FAILED"         -BackgroundColor "#FFC7CE" -ConditionalTextColor "#9C0006"
        $cfSkipped = New-ConditionalText -Text "SKIPPED"        -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500"
        $cfMember  = New-ConditionalText -Text "ALREADY MEMBER" -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500"

        $vlanActions | Export-Excel -Path $ReportPath `
            -WorksheetName "VLAN Actions" `
            -AutoSize `
            -BoldTopRow `
            -FreezeTopRow `
            -AutoFilter `
            -ConditionalText $cfCreated, $cfAdded, $cfFailed, $cfSkipped, $cfMember `
            -Title "VLAN Create & Group Assignment" `
            -TitleBold `
            -TitleSize 14
    }
}
else {
    Write-Warning "  No report data collected — Excel file will contain only the summary sheet."
}

Write-Host "`n  Report saved to: $ReportPath" -ForegroundColor Green
Write-Host "  Open it with: Invoke-Item '$ReportPath'" -ForegroundColor DarkGray
Write-Host "`n  Done." -ForegroundColor Cyan
