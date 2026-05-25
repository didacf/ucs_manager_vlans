#Requires -Version 7.0
<#
.SYNOPSIS
    Safely remove VLANs from VLAN group "data" and from multiple Cisco UCS Managers.

.DESCRIPTION
    - Reads VLAN definitions from a CSV file (VlanName, VlanId)
    - Iterates through a list of UCS Managers
    - For each manager:
        1. Pre-check: verifies all service-profile vIFs are UP
        2. Checks if each VLAN exists — prompts to skip or stop if not found
        3. Removes VLAN from VLAN group "data" first (safe order)
        4. Then removes the VLAN itself from the LAN Cloud
        5. Waits for changes to propagate (30s countdown)
        6. Post-check: re-verifies all vIFs are UP
        7. Recheck loop if vIFs are down — retry / continue / stop
        8. Operator pause before moving to the next UCS Manager
    - Generates a timestamped Excel (.xlsx) report via Export-Excel
      saved to $HOME\temp\

.PARAMETER CsvPath
    Path to the CSV file with columns: VlanName, VlanId

.PARAMETER UcsManagers
    Array of UCS Manager hostnames or IPs

.PARAMETER VlanGroupName
    Name of the VLAN group to remove VLANs from (default: "data")

.PARAMETER ReportPath
    Path for the output report (default: $HOME\temp\UCS_VLAN_Removal_Report_<timestamp>.xlsx)

.EXAMPLE
    .\Remove-UCS-VLANs.ps1 -CsvPath .\vlans.csv -UcsManagers "ucsm1.lab.local","ucsm2.lab.local"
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
    [string]$ReportPath,

    [Parameter(Mandatory = $false)]
    [System.Management.Automation.PSCredential]
    [System.Management.Automation.Credential()]
    $Credential,
    [Parameter(Mandatory = $false)]
    [switch]
    $Force,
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
if (-not ($VlanList | Get-Member -Name "VlanName" -ErrorAction SilentlyContinue) -or
    -not ($VlanList | Get-Member -Name "VlanId"   -ErrorAction SilentlyContinue)) {
    Write-Error "CSV must contain columns: VlanName, VlanId"
    exit 1
}

Write-Host "`n=====================================================" -ForegroundColor Red
Write-Host " UCS VLAN REMOVAL Script" -ForegroundColor Red
Write-Host " VLANs to remove  : $($VlanList.Count)" -ForegroundColor Red
Write-Host " UCS Managers      : $($UcsManagers -join ', ')" -ForegroundColor Red
Write-Host " VLAN Group        : $VlanGroupName" -ForegroundColor Red
Write-Host "=====================================================" -ForegroundColor Red

# ── Safety confirmation ─────────────────────────────────────────────────────────
Write-Host "`n  VLANs that will be removed:" -ForegroundColor Yellow
$VlanList | Format-Table VlanName, VlanId -AutoSize | Out-String | Write-Host

if (-not $Force) {
    $confirm = Read-Host "  Type 'YES' to confirm you want to REMOVE these VLANs from ALL listed UCS Managers"
    if ($confirm -ne "YES") {
        Write-Host "  Aborted. No changes made." -ForegroundColor Yellow
        exit 0
    }
}
else {
    Write-Host "  Force: auto-confirmed removals." -ForegroundColor DarkGray
}

# ── Prompt for credentials (reused across all managers) ─────────────────────────
if (-not $Credential) {
    if ($DryRun) {
        Write-Host "`nDry-run: skipping credential prompt." -ForegroundColor DarkGray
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
    $ReportPath = Join-Path $TempDir "UCS_VLAN_Removal_Report_$Timestamp.xlsx"
}

# Report data collector
$ReportData = [System.Collections.Generic.List[PSCustomObject]]::new()

# ── Helper: Get vIF status for all service profiles ─────────────────────────────
function Get-VifStatus {
    [CmdletBinding()]
    param(
        [string]$UcsHost
    )

    $vifs = [System.Collections.Generic.List[PSCustomObject]]::new()

    try {
        $serviceProfiles = Get-UcsServiceProfile -Type instance | Where-Object { $_.AssocState -eq "associated" }

        foreach ($sp in $serviceProfiles) {
            $vnics = $sp | Get-UcsVnic

            foreach ($vnic in $vnics) {
                $vnicIfs    = Get-UcsDcxVc -Filter "Dn -cmatch `"$($vnic.Dn)`"" -ErrorAction SilentlyContinue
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

                $vifs.Add([PSCustomObject]@{
                    UcsManager     = $UcsHost
                    ServiceProfile = $sp.Name
                    Server         = $sp.PnDn
                    VnicName       = $vnic.Name
                    OperState      = $operState
                    AdminState     = $vnic.AdminState
                })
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

    $total    = $VifData.Count
    $upCount  = ($VifData | Where-Object { $_.OperState -eq "up" }).Count
    $downVifs = $VifData | Where-Object { $_.OperState -ne "up" }

    Write-Host "`n  [$Phase] vIF Summary: $upCount / $total UP" -ForegroundColor ($downVifs.Count -eq 0 ? "Green" : "Red")

    if ($downVifs.Count -gt 0) {
        Write-Host "  ── vIFs NOT up ──" -ForegroundColor Red
        $downVifs | Format-Table ServiceProfile, VnicName, OperState, Server -AutoSize | Out-String | Write-Host
    }

    return ($downVifs.Count -eq 0)
}

# ══════════════════════════════════════════════════════════════════════════════
#  MAIN LOOP — iterate through each UCS Manager
# ══════════════════════════════════════════════════════════════════════════════

$managerIndex = 0

foreach ($ucsHost in $UcsManagers) {
    $managerIndex++
    Write-Host "`n╔═══════════════════════════════════════════════════════════╗" -ForegroundColor Red
    Write-Host "║  UCS Manager $managerIndex of $($UcsManagers.Count): $ucsHost  [REMOVAL]" -ForegroundColor Red
    Write-Host "╚═══════════════════════════════════════════════════════════╝" -ForegroundColor Red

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
        })
        continue
    }

    try {
        # ── PRE-CHECK: vIF status ───────────────────────────────────────────────
        Write-Host "`n  ── Pre-Check: vIF Status ──" -ForegroundColor Yellow
        $preVifs = Get-VifStatus -UcsHost $ucsHost
        $preAllUp = Show-VifReport -VifData $preVifs -Phase "PRE-CHECK"

        foreach ($v in $preVifs) {
            $ReportData.Add([PSCustomObject]@{
                Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                UcsManager = $ucsHost
                Phase      = "PRE-CHECK"
                Status     = $v.OperState
                Detail     = "SP=$($v.ServiceProfile) vNIC=$($v.VnicName) Server=$($v.Server)"
            })
        }

        if (-not $preAllUp) {
            Write-Host "`n  WARNING: Some vIFs are NOT up BEFORE removal!" -ForegroundColor Red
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
                    Write-Host "  Continuing with VLAN removal..." -ForegroundColor Yellow
                }
            }
            if ($preChoice.ToUpper() -eq "X") { break }
        }

        # ── VLAN removal loop ───────────────────────────────────────────────────
        Write-Host "`n  ── Removing VLANs ──" -ForegroundColor Yellow

        $removedCount      = 0
        $skippedCount      = 0
        $groupRemovedCount = 0
        $stopRequested     = $false

        foreach ($vlan in $VlanList) {
            if ($stopRequested) { break }

            $vName = $vlan.VlanName.Trim()
            $vId   = $vlan.VlanId.Trim()

            Write-Host "`n  Processing VLAN: $vName (ID: $vId)" -ForegroundColor White

            # ── Check if VLAN exists at all ─────────────────────────────────────
            $existingVlan = Get-UcsVlan -Name $vName -ErrorAction SilentlyContinue

            if (-not $existingVlan) {
                # Also try by ID in case name differs
                $existingVlan = Get-UcsVlan | Where-Object { $_.Id -eq $vId } | Select-Object -First 1
                if ($existingVlan) {
                    Write-Host "    VLAN ID $vId found but with name '$($existingVlan.Name)' (expected '$vName')" -ForegroundColor DarkYellow
                    $nameChoice = Read-Host "    Remove '$($existingVlan.Name)' (ID $vId) instead? (Y)es / (S)kip / (X) Stop"
                    switch ($nameChoice.ToUpper()) {
                        "Y" {
                            $vName = $existingVlan.Name
                            Write-Host "    Using name: $vName" -ForegroundColor Yellow
                        }
                        "X" {
                            $stopRequested = $true
                            break
                        }
                        default {
                            Write-Host "    Skipping." -ForegroundColor DarkYellow
                            $skippedCount++
                            $ReportData.Add([PSCustomObject]@{
                                Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                                UcsManager = $ucsHost
                                Phase      = "VLAN-CHECK"
                                Status     = "SKIPPED (name mismatch)"
                                Detail     = "Expected=$($vlan.VlanName) Found=$($existingVlan.Name) ID=$vId"
                            })
                            continue
                        }
                    }
                    if ($stopRequested) { break }
                }
                else {
                    Write-Host "    NOT FOUND — VLAN '$vName' (ID $vId) does not exist." -ForegroundColor DarkYellow
                    $notFoundChoice = Read-Host "    (S)kip / (X) Stop"
                    if ($notFoundChoice.ToUpper() -eq "X") {
                        $stopRequested = $true
                        break
                    }
                    $skippedCount++
                    $ReportData.Add([PSCustomObject]@{
                        Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                        UcsManager = $ucsHost
                        Phase      = "VLAN-CHECK"
                        Status     = "NOT FOUND"
                        Detail     = "VLAN=$vName ID=$vId — does not exist on this manager"
                    })
                    continue
                }
            }

            # Re-fetch to make sure we have a fresh handle
            $existingVlan = Get-UcsVlan -Name $vName -ErrorAction SilentlyContinue

            # ── Step 1: Remove from VLAN group first (safe order) ───────────────
            Write-Host "    Step 1: Removing from VLAN group '$VlanGroupName' ..." -NoNewline
            try {
                $vlanGroup = Get-UcsFabricNetGroup -Name $VlanGroupName -ErrorAction Stop
                $groupMember = $vlanGroup | Get-UcsFabricPooledVlan -Name $vName -ErrorAction SilentlyContinue

                if ($groupMember) {
                    if ($DryRun) {
                        Write-Host " REMOVED (dry-run)" -ForegroundColor DarkGray
                        $groupRemovedCount++
                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-GROUP-REMOVE"
                            Status     = "DRYRUN"
                            Detail     = "VLAN=$vName would be removed from Group=$VlanGroupName"
                        })
                    }
                    else {
                        $groupMember | Remove-UcsFabricPooledVlan -Force -ErrorAction Stop
                        Write-Host " REMOVED" -ForegroundColor Green
                        $groupRemovedCount++

                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-GROUP-REMOVE"
                            Status     = "REMOVED"
                            Detail     = "VLAN=$vName removed from Group=$VlanGroupName"
                        })
                    }
                }
                else {
                    Write-Host " NOT A MEMBER" -ForegroundColor DarkYellow

                    $ReportData.Add([PSCustomObject]@{
                        Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                        UcsManager = $ucsHost
                        Phase      = "VLAN-GROUP-REMOVE"
                        Status     = "NOT A MEMBER"
                        Detail     = "VLAN=$vName was not in Group=$VlanGroupName"
                    })
                }
            }
            catch {
                Write-Host " FAILED" -ForegroundColor Red
                Write-Warning "    Error removing from group: $_"

                $ReportData.Add([PSCustomObject]@{
                    Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                    UcsManager = $ucsHost
                    Phase      = "VLAN-GROUP-REMOVE"
                    Status     = "FAILED"
                    Detail     = "VLAN=$vName Group=$VlanGroupName Error=$($_.Exception.Message)"
                })

                $grpFailChoice = Read-Host "    Group removal failed. (S)kip VLAN entirely / (C)ontinue to delete VLAN anyway / (X) Stop"
                switch ($grpFailChoice.ToUpper()) {
                    "S" {
                        $skippedCount++
                        continue
                    }
                    "X" {
                        $stopRequested = $true
                        break
                    }
                    # default: continue to VLAN deletion
                }
                if ($stopRequested) { break }
            }

            # ── Step 2: Remove the VLAN itself ──────────────────────────────────
            Write-Host "    Step 2: Removing VLAN '$vName' (ID $vId) from LAN Cloud ..." -NoNewline
            try {
                # Confirm one more time before deletion
                if ($Force) { $delConfirm = 'Y' }
                elseif ($DryRun) { $delConfirm = 'Y' }
                else { $delConfirm = Read-Host " Confirm delete? (Y)es / (S)kip / (X) Stop" }

                switch ($delConfirm.ToUpper()) {
                    "Y" {
                        if ($DryRun) {
                            Write-Host "    REMOVED (dry-run)" -ForegroundColor DarkGray
                            $removedCount++
                            $ReportData.Add([PSCustomObject]@{
                                Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                                UcsManager = $ucsHost
                                Phase      = "VLAN-DELETE"
                                Status     = "DRYRUN"
                                Detail     = "VLAN=$vName ID=$vId would be deleted from LAN Cloud"
                            })
                        }
                        else {
                            $existingVlan | Remove-UcsVlan -Force -ErrorAction Stop
                            Write-Host "    REMOVED" -ForegroundColor Green
                            $removedCount++

                            $ReportData.Add([PSCustomObject]@{
                                Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                                UcsManager = $ucsHost
                                Phase      = "VLAN-DELETE"
                                Status     = "REMOVED"
                                Detail     = "VLAN=$vName ID=$vId deleted from LAN Cloud"
                            })
                        }
                    }
                    "X" {
                        $stopRequested = $true
                        break
                    }
                    default {
                        Write-Host "    Skipped VLAN deletion." -ForegroundColor DarkYellow
                        $skippedCount++

                        $ReportData.Add([PSCustomObject]@{
                            Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                            UcsManager = $ucsHost
                            Phase      = "VLAN-DELETE"
                            Status     = "SKIPPED (user)"
                            Detail     = "VLAN=$vName ID=$vId — user chose to skip"
                        })
                    }
                }
                if ($stopRequested) { break }
            }
            catch {
                Write-Host " FAILED" -ForegroundColor Red
                Write-Warning "    Error deleting VLAN: $_"

                $ReportData.Add([PSCustomObject]@{
                    Timestamp  = (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                    UcsManager = $ucsHost
                    Phase      = "VLAN-DELETE"
                    Status     = "FAILED"
                    Detail     = "VLAN=$vName ID=$vId Error=$($_.Exception.Message)"
                })

                $failChoice = Read-Host "    (S)kip this VLAN / (X) Stop script"
                if ($failChoice.ToUpper() -eq "X") { $stopRequested = $true; break }
                continue
            }
        }

        if ($stopRequested) {
            Disconnect-Ucs -ErrorAction SilentlyContinue
            break
        }

        # ── Summary for this manager ────────────────────────────────────────────
        Write-Host "`n  ── Removal Summary for $ucsHost ──" -ForegroundColor Cyan
        Write-Host "    VLANs removed from group: $groupRemovedCount" -ForegroundColor Cyan
        Write-Host "    VLANs deleted:            $removedCount" -ForegroundColor Cyan
        Write-Host "    Skipped:                  $skippedCount" -ForegroundColor Cyan

        # ── PAUSE before post-check ─────────────────────────────────────────────
        Write-Host "`n  ════════════════════════════════════════════════════" -ForegroundColor Magenta
        Write-Host "  PAUSE: $ucsHost VLAN removal complete." -ForegroundColor Magenta
        Write-Host "  Waiting 30 seconds for changes to propagate..." -ForegroundColor Magenta
        Write-Host "  ════════════════════════════════════════════════════" -ForegroundColor Magenta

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
            })
        }

        if (-not $postAllUp) {
            Write-Host "`n  WARNING: Some vIFs are NOT up after VLAN removal on $ucsHost!" -ForegroundColor Red
            Write-Host "  Review the report for details." -ForegroundColor Red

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
                            })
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
            Write-Host "  All vIFs are UP after removal — safe to proceed." -ForegroundColor Green
        }

        # ── Operator pause between managers ─────────────────────────────────────
        if ($managerIndex -lt $UcsManagers.Count) {
            Write-Host "`n  ════════════════════════════════════════════════════" -ForegroundColor Yellow
            Write-Host "  Ready for next UCS Manager." -ForegroundColor Yellow
            Write-Host "  Press ENTER to continue, or type 'X' to stop:" -ForegroundColor Yellow
            Write-Host "  ════════════════════════════════════════════════════" -ForegroundColor Yellow
            $nextChoice = Read-Host "  "
            if ($nextChoice.ToUpper() -eq "X") {
                Write-Host "  Stopping script." -ForegroundColor Red
                Disconnect-Ucs -ErrorAction SilentlyContinue
                break
            }
        }
    }
    finally {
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
    "Operation"        = "VLAN REMOVAL"
    "UCS Managers"     = $UcsManagers -join ", "
    "VLANs Targeted"   = $VlanList.Count
    "VLAN Group"       = $VlanGroupName
}

$summaryData | Export-Excel -Path $ReportPath `
    -WorksheetName "Summary" `
    -AutoSize `
    -BoldTopRow `
    -FreezeTopRow `
    -Title "UCS VLAN Removal Report" `
    -TitleBold `
    -TitleSize 16

# ── Sheet 2: Full Removal Log ──────────────────────────────────────────────────
if ($ReportData.Count -gt 0) {
    $logData = $ReportData | Select-Object Timestamp, UcsManager, Phase, Status, Detail

    # Build all conditional formatting rules upfront
    $cfRules = @(
        (New-ConditionalText -Text "REMOVED"       -BackgroundColor "#C6EFCE" -ConditionalTextColor "#006100"),
        (New-ConditionalText -Text "up"             -BackgroundColor "#C6EFCE" -ConditionalTextColor "#006100"),
        (New-ConditionalText -Text "FAILED"         -BackgroundColor "#FFC7CE" -ConditionalTextColor "#9C0006"),
        (New-ConditionalText -Text "down"           -BackgroundColor "#FFC7CE" -ConditionalTextColor "#9C0006"),
        (New-ConditionalText -Text "NOT FOUND"      -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500"),
        (New-ConditionalText -Text "SKIPPED"        -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500"),
        (New-ConditionalText -Text "NOT A MEMBER"   -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500")
    )

    $logData | Export-Excel -Path $ReportPath `
        -WorksheetName "Removal Log" `
        -AutoSize `
        -BoldTopRow `
        -FreezeTopRow `
        -AutoFilter `
        -ConditionalText $cfRules `
        -Title "Removal Log — All Events" `
        -TitleBold `
        -TitleSize 14

    # ── Sheet 3: vIF Health ─────────────────────────────────────────────────────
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

    # ── Sheet 4: VLAN Removal Actions ───────────────────────────────────────────
    $vlanActions = $ReportData | Where-Object { $_.Phase -in @("VLAN-CHECK", "VLAN-GROUP-REMOVE", "VLAN-DELETE") } |
        Select-Object Timestamp, UcsManager, Phase, Status, Detail

    if ($vlanActions.Count -gt 0) {
        $cfActRules = @(
            (New-ConditionalText -Text "REMOVED"        -BackgroundColor "#C6EFCE" -ConditionalTextColor "#006100"),
            (New-ConditionalText -Text "FAILED"          -BackgroundColor "#FFC7CE" -ConditionalTextColor "#9C0006"),
            (New-ConditionalText -Text "SKIPPED"         -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500"),
            (New-ConditionalText -Text "NOT FOUND"       -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500"),
            (New-ConditionalText -Text "NOT A MEMBER"    -BackgroundColor "#FFEB9C" -ConditionalTextColor "#9C6500")
        )

        $vlanActions | Export-Excel -Path $ReportPath `
            -WorksheetName "VLAN Removal Actions" `
            -AutoSize `
            -BoldTopRow `
            -FreezeTopRow `
            -AutoFilter `
            -ConditionalText $cfActRules `
            -Title "VLAN Group Removal & Deletion" `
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
