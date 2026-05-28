#Requires -Version 5.1
<#
.SYNOPSIS
    Scans an Azure subscription for unused/unattached resources and exports
    a formatted Excel report to the current directory.

.DESCRIPTION
    Logs you in to Azure interactively (if not already signed in), lists all
    subscriptions your account can access, lets you pick one by number, then
    scans for:
      - VMs          : stopped or deallocated
      - Public IPs   : not attached to any NIC or Load Balancer
      - Managed Disks: unattached
      - NICs         : not attached to any VM
      - NSGs         : not associated with any subnet or NIC
      - Load Balancers: empty backend pools
      - App Gateways : empty backend pools
      - Snapshots    : older than N days

    Output: Azure-Unused-Resources_<timestamp>.xlsx in the current directory.

.PARAMETER ResourceGroup
    Scope scan to a single resource group (optional).

.PARAMETER SnapshotAgeDays
    Flag snapshots older than this many days. Default: 30.

.EXAMPLE
    .\Find-AzureUnusedResources.ps1

.EXAMPLE
    .\Find-AzureUnusedResources.ps1 -ResourceGroup "rg-dev"

.EXAMPLE
    .\Find-AzureUnusedResources.ps1 -ResourceGroup "rg-dev" -SnapshotAgeDays 7

.NOTES
    Requirements : Az PowerShell module  (Install-Module Az -Scope CurrentUser)
                   ImportExcel module    (Install-Module ImportExcel -Scope CurrentUser)
#>

[CmdletBinding()]
param(
    [string] $ResourceGroup   = "",
    [int]    $SnapshotAgeDays = 30
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# ─── Colour helpers ───────────────────────────────────────────────────────────
function Write-Header  { param($t) Write-Host "`n  $t" -ForegroundColor Cyan }
function Write-Found   { param($t) Write-Host "  ⚠  $t" -ForegroundColor Yellow }
function Write-Clean   { param($t) Write-Host "  ✓  $t" -ForegroundColor Green }
function Write-Info    { param($t) Write-Host "     $t" -ForegroundColor DarkGray }
function Write-Banner  { param($t) Write-Host $t -ForegroundColor Magenta }
function Write-HR      { Write-Host ("  " + ("─" * 68)) -ForegroundColor DarkGray }

# ─── Preflight ────────────────────────────────────────────────────────────────
function Test-Prerequisites {
    $missing = @()
    if (-not (Get-Module -ListAvailable -Name Az.Accounts)) { $missing += "Az (Install-Module Az -Scope CurrentUser)" }
    if (-not (Get-Module -ListAvailable -Name ImportExcel))  { $missing += "ImportExcel (Install-Module ImportExcel -Scope CurrentUser)" }

    if ($missing.Count -gt 0) {
        Write-Host "`n  ✗ Missing PowerShell modules:" -ForegroundColor Red
        $missing | ForEach-Object { Write-Host "      $_" -ForegroundColor Red }
        Write-Host ""
        exit 1
    }

    Import-Module Az.Accounts, Az.Compute, Az.Network, Az.Storage -ErrorAction Stop
    Import-Module ImportExcel -ErrorAction Stop
}

# ─── Login + subscription picker ─────────────────────────────────────────────
function Connect-AndSelectSubscription {

    # ── Step 1: log in if no valid session exists ─────────────────────────────
    $ctx = Get-AzContext -ErrorAction SilentlyContinue
    if (-not $ctx -or -not $ctx.Account) {
        Write-Host "`n  No active Azure session found." -ForegroundColor Yellow
        Write-Host "  Launching az login..." -ForegroundColor Cyan
        Connect-AzAccount -ErrorAction Stop | Out-Null
        $ctx = Get-AzContext
    } else {
        Write-Host "`n  Already signed in as: " -NoNewline
        Write-Host $ctx.Account.Id -ForegroundColor Cyan
    }

    # ── Step 2: fetch all subscriptions the account can see ───────────────────
    Write-Host "  Fetching subscriptions..." -ForegroundColor DarkGray
    $subs = Get-AzSubscription -ErrorAction Stop | Sort-Object Name

    if ($subs.Count -eq 0) {
        Write-Host "`n  ✗ No subscriptions found for this account." -ForegroundColor Red
        exit 1
    }

    # ── Step 3: display numbered list ─────────────────────────────────────────
    Write-Host ""
    Write-Host "  ┌─────────────────────────────────────────────────────────────────────" -ForegroundColor DarkGray
    Write-Host "  │  Available Subscriptions" -ForegroundColor Cyan
    Write-Host "  ├─────────────────────────────────────────────────────────────────────" -ForegroundColor DarkGray

    for ($i = 0; $i -lt $subs.Count; $i++) {
        $marker = if ($subs[$i].Id -eq $ctx.Subscription.Id) { "*" } else { " " }
        Write-Host ("  │  [{0,2}] {1} {2}" -f ($i + 1), $marker, $subs[$i].Name) -ForegroundColor White
        Write-Host ("  │        {0}" -f $subs[$i].Id) -ForegroundColor DarkGray
    }

    Write-Host "  └─────────────────────────────────────────────────────────────────────" -ForegroundColor DarkGray
    Write-Host "        * = currently active subscription" -ForegroundColor DarkGray
    Write-Host ""

    # ── Step 4: prompt for selection ──────────────────────────────────────────
    $selected = $null
    while (-not $selected) {
        $input = Read-Host "  Enter number to scan (or press Enter to use current active)"

        if ($input -eq "") {
            # Keep current context
            $selected = $subs | Where-Object { $_.Id -eq $ctx.Subscription.Id }
            if (-not $selected) { $selected = $subs[0] }
        } elseif ($input -match '^\d+$') {
            $idx = [int]$input - 1
            if ($idx -ge 0 -and $idx -lt $subs.Count) {
                $selected = $subs[$idx]
            } else {
                Write-Host "  ✗ Invalid number. Enter 1–$($subs.Count)." -ForegroundColor Red
            }
        } else {
            Write-Host "  ✗ Please enter a number." -ForegroundColor Red
        }
    }

    # ── Step 5: set context ───────────────────────────────────────────────────
    Set-AzContext -SubscriptionId $selected.Id | Out-Null
    $script:SubId   = $selected.Id
    $script:SubName = $selected.Name

    Write-Host ""
    Write-Host "  ✓ Scanning subscription: " -NoNewline -ForegroundColor Green
    Write-Host "$($script:SubName)" -ForegroundColor Cyan
    Write-Host "    $($script:SubId)" -ForegroundColor DarkGray
}

# ─── Result collector ─────────────────────────────────────────────────────────
$script:Results = [System.Collections.Generic.List[PSCustomObject]]::new()
$script:TotalWaste = 0

function Add-Result {
    param(
        [string] $Category,
        [string] $ResourceType,
        [string] $Name,
        [string] $ResourceGroup,
        [string] $Location,
        [string] $Detail,
        [string] $EstMonthlyCostUSD,
        [string] $ResourceId = ""
    )
    $script:Results.Add([PSCustomObject]@{
        Category             = $Category
        ResourceType         = $ResourceType
        Name                 = $Name
        ResourceGroup        = $ResourceGroup
        Location             = $Location
        Detail               = $Detail
        "Est. Monthly Cost"  = $EstMonthlyCostUSD
        ResourceId           = $ResourceId
        ScannedAt            = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    })
}

# ─── Scope filter ─────────────────────────────────────────────────────────────
function Get-ScopedResources {
    param([scriptblock]$Fetcher)
    $items = & $Fetcher
    if ($ResourceGroup -ne "") {
        $items = $items | Where-Object { $_.ResourceGroupName -eq $ResourceGroup }
    }
    return $items
}

# ═════════════════════════════════════════════════════════════════════════════
#  CHECKS
# ═════════════════════════════════════════════════════════════════════════════

# ── 1. Stopped / Deallocated VMs ─────────────────────────────────────────────
function Find-StoppedVMs {
    Write-Header "Virtual Machines — Stopped / Deallocated"
    Write-HR
    $count = 0

    $vms = Get-ScopedResources { Get-AzVM -Status }

    foreach ($vm in $vms) {
        $powerState = ($vm.Statuses | Where-Object { $_.Code -like "PowerState/*" }).DisplayStatus

        if ($powerState -match "deallocated|stopped") {
            Write-Found "$($vm.Name)"
            Write-Info  "RG: $($vm.ResourceGroupName) | Location: $($vm.Location)"
            Write-Info  "Power state: $powerState — managed disks still billed"
            Add-Result -Category "Compute" -ResourceType "Virtual Machine" `
                -Name $vm.Name -ResourceGroup $vm.ResourceGroupName `
                -Location $vm.Location -Detail "Power state: $powerState" `
                -EstMonthlyCostUSD "Disk cost varies" -ResourceId $vm.Id
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No stopped VMs found" }
    return $count
}

# ── 2. Unattached Public IPs ──────────────────────────────────────────────────
function Find-UnattachedPublicIPs {
    Write-Header "Public IP Addresses — Not Attached"
    Write-HR
    $count = 0

    $pips = Get-ScopedResources { Get-AzPublicIpAddress }

    foreach ($pip in $pips) {
        if (-not $pip.IpConfiguration) {
            $sku  = $pip.Sku.Name
            $cost = if ($sku -eq "Standard") { "~`$3.65/mo" } else { "~`$1.46/mo" }
            Write-Found "$($pip.Name)"
            Write-Info  "RG: $($pip.ResourceGroupName) | Location: $($pip.Location)"
            Write-Info  "SKU: $sku | $cost — not attached to any NIC or Load Balancer"
            Add-Result -Category "Networking" -ResourceType "Public IP Address" `
                -Name $pip.Name -ResourceGroup $pip.ResourceGroupName `
                -Location $pip.Location -Detail "SKU: $sku | Unattached" `
                -EstMonthlyCostUSD $cost -ResourceId $pip.Id
            $script:TotalWaste += 4
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No unattached Public IPs found" }
    return $count
}

# ── 3. Unattached Managed Disks ───────────────────────────────────────────────
function Find-UnattachedDisks {
    Write-Header "Managed Disks — Unattached"
    Write-HR
    $count = 0

    $disks = Get-ScopedResources { Get-AzDisk }

    foreach ($disk in $disks) {
        if ($disk.DiskState -eq "Unattached") {
            $size = $disk.DiskSizeGB
            $sku  = $disk.Sku.Name
            $rate = if ($sku -like "*Premium*") { 0.135 } else { 0.04 }
            $est  = [math]::Round($size * $rate, 2)
            $cost = "~`$$est/mo ($size GB $sku)"
            Write-Found "$($disk.Name)"
            Write-Info  "RG: $($disk.ResourceGroupName) | Location: $($disk.Location)"
            Write-Info  "Size: $size GB | SKU: $sku | Est. $cost"
            Add-Result -Category "Storage" -ResourceType "Managed Disk" `
                -Name $disk.Name -ResourceGroup $disk.ResourceGroupName `
                -Location $disk.Location -Detail "$size GB | $sku | Unattached" `
                -EstMonthlyCostUSD $cost -ResourceId $disk.Id
            $script:TotalWaste += [int]$est
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No unattached disks found" }
    return $count
}

# ── 4. Unattached NICs ────────────────────────────────────────────────────────
function Find-UnattachedNICs {
    Write-Header "Network Interfaces — Not Attached to a VM"
    Write-HR
    $count = 0

    $nics = Get-ScopedResources { Get-AzNetworkInterface }

    foreach ($nic in $nics) {
        if (-not $nic.VirtualMachine) {
            Write-Found "$($nic.Name)"
            Write-Info  "RG: $($nic.ResourceGroupName) | Location: $($nic.Location)"
            Write-Info  "No VM attached — may be holding a Public IP"
            Add-Result -Category "Networking" -ResourceType "Network Interface" `
                -Name $nic.Name -ResourceGroup $nic.ResourceGroupName `
                -Location $nic.Location -Detail "No VM attached" `
                -EstMonthlyCostUSD "~`$0 (NIC free)" -ResourceId $nic.Id
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No unattached NICs found" }
    return $count
}

# ── 5. Unused NSGs ────────────────────────────────────────────────────────────
function Find-UnusedNSGs {
    Write-Header "Network Security Groups — Not Associated"
    Write-HR
    $count = 0

    $nsgs = Get-ScopedResources { Get-AzNetworkSecurityGroup }

    foreach ($nsg in $nsgs) {
        $subnetCount = if ($nsg.Subnets) { $nsg.Subnets.Count } else { 0 }
        $nicCount    = if ($nsg.NetworkInterfaces) { $nsg.NetworkInterfaces.Count } else { 0 }

        if ($subnetCount -eq 0 -and $nicCount -eq 0) {
            Write-Found "$($nsg.Name)"
            Write-Info  "RG: $($nsg.ResourceGroupName) | Location: $($nsg.Location)"
            Write-Info  "Not associated with any subnet or NIC"
            Add-Result -Category "Networking" -ResourceType "Network Security Group" `
                -Name $nsg.Name -ResourceGroup $nsg.ResourceGroupName `
                -Location $nsg.Location -Detail "No subnets or NICs associated" `
                -EstMonthlyCostUSD "~`$0 (NSG free)" -ResourceId $nsg.Id
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No unused NSGs found" }
    return $count
}

# ── 6. Empty Load Balancers ───────────────────────────────────────────────────
function Find-EmptyLoadBalancers {
    Write-Header "Load Balancers — No Backend Pool Members"
    Write-HR
    $count = 0

    $lbs = Get-ScopedResources { Get-AzLoadBalancer }

    foreach ($lb in $lbs) {
        $backendCount = 0
        foreach ($pool in $lb.BackendAddressPools) {
            $backendCount += ($pool.BackendIpConfigurations.Count + $pool.LoadBalancerBackendAddresses.Count)
        }

        if ($backendCount -eq 0) {
            $sku  = $lb.Sku.Name
            $cost = if ($sku -eq "Standard") { "~`$18/mo" } else { "~`$0 (Basic)" }
            Write-Found "$($lb.Name)"
            Write-Info  "RG: $($lb.ResourceGroupName) | Location: $($lb.Location)"
            Write-Info  "SKU: $sku | No backend members | $cost"
            Add-Result -Category "Networking" -ResourceType "Load Balancer" `
                -Name $lb.Name -ResourceGroup $lb.ResourceGroupName `
                -Location $lb.Location -Detail "SKU: $sku | Empty backend pool" `
                -EstMonthlyCostUSD $cost -ResourceId $lb.Id
            if ($sku -eq "Standard") { $script:TotalWaste += 18 }
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No empty load balancers found" }
    return $count
}

# ── 7. Empty Application Gateways ─────────────────────────────────────────────
function Find-EmptyAppGateways {
    Write-Header "Application Gateways — No Backend Pool Members"
    Write-HR
    $count = 0

    $gws = Get-ScopedResources { Get-AzApplicationGateway }

    foreach ($gw in $gws) {
        $backendCount = 0
        foreach ($pool in $gw.BackendAddressPools) {
            $backendCount += ($pool.BackendAddresses.Count + $pool.BackendIPConfigurations.Count)
        }

        if ($backendCount -eq 0) {
            $sku = $gw.Sku.Name
            Write-Found "$($gw.Name)"
            Write-Info  "RG: $($gw.ResourceGroupName) | Location: $($gw.Location)"
            Write-Info  "SKU: $sku | No backend targets | ~`$125+/mo minimum"
            Add-Result -Category "Networking" -ResourceType "Application Gateway" `
                -Name $gw.Name -ResourceGroup $gw.ResourceGroupName `
                -Location $gw.Location -Detail "SKU: $sku | Empty backend pool" `
                -EstMonthlyCostUSD "~`$125+/mo" -ResourceId $gw.Id
            $script:TotalWaste += 125
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No empty application gateways found" }
    return $count
}

# ── 8. Old Snapshots ──────────────────────────────────────────────────────────
function Find-OldSnapshots {
    Write-Header "Snapshots — Older Than $SnapshotAgeDays Days"
    Write-HR
    $count   = 0
    $cutoff  = (Get-Date).AddDays(-$SnapshotAgeDays)

    $snaps = Get-ScopedResources { Get-AzSnapshot }

    foreach ($snap in $snaps) {
        $created = $snap.TimeCreated
        if ($created -and $created -lt $cutoff) {
            $ageDays = [int]((Get-Date) - $created).TotalDays
            $size    = $snap.DiskSizeGB
            $est     = [math]::Round($size * 0.05, 2)
            $cost    = "~`$$est/mo ($size GB)"
            Write-Found "$($snap.Name)"
            Write-Info  "RG: $($snap.ResourceGroupName) | Location: $($snap.Location)"
            Write-Info  "Age: $ageDays days | Size: $size GB | Created: $($created.ToString('yyyy-MM-dd')) | Est. $cost"
            Add-Result -Category "Storage" -ResourceType "Snapshot" `
                -Name $snap.Name -ResourceGroup $snap.ResourceGroupName `
                -Location $snap.Location `
                -Detail "Age: $ageDays days | $size GB | Created: $($created.ToString('yyyy-MM-dd'))" `
                -EstMonthlyCostUSD $cost -ResourceId $snap.Id
            $script:TotalWaste += [int]$est
            $count++
        }
    }

    if ($count -eq 0) { Write-Clean "No old snapshots found" }
    return $count
}

# ═════════════════════════════════════════════════════════════════════════════
#  EXCEL EXPORT
# ═════════════════════════════════════════════════════════════════════════════
function Export-ToExcel {
    param([hashtable]$Counts)

    $timestamp  = Get-Date -Format "yyyyMMdd_HHmmss"
    $outputFile = Join-Path (Get-Location) "Azure-Unused-Resources_$timestamp.xlsx"

    # ── Colour palette ──────────────────────────────────────────────────────
    $colHeader   = "1F4E79"   # Dark blue
    $colSubHead  = "2E75B6"   # Medium blue
    $colCompute  = "FFF2CC"   # Pale yellow
    $colNetwork  = "DEEAF1"   # Pale blue
    $colStorage  = "E2EFDA"   # Pale green
    $colWarn     = "FCE4D6"   # Pale orange
    $colAlt      = "F5F5F5"   # Light grey
    $colWhite    = "FFFFFF"
    $colRed      = "C00000"
    $colGreen    = "375623"

    # Category → background colour map
    $catColour = @{
        "Compute"    = $colCompute
        "Networking" = $colNetwork
        "Storage"    = $colStorage
    }

    # ── Sheet 1: All Resources ───────────────────────────────────────────────
    $excelPkg = $script:Results |
        Export-Excel -Path $outputFile -WorksheetName "All Resources" -PassThru `
            -AutoFilter -FreezeTopRow -BoldTopRow

    $ws = $excelPkg.Workbook.Worksheets["All Resources"]

    # Header row styling
    $headerRange = $ws.Dimension.Address -replace '\d+', '1'
    Set-ExcelRange -Worksheet $ws -Range "A1:I1" `
        -BackgroundColor ([System.Drawing.ColorTranslator]::FromHtml("#$colHeader")) `
        -FontColor ([System.Drawing.Color]::White) `
        -Bold -HorizontalAlignment Center

    # Column widths
    $ws.Column(1).Width = 14   # Category
    $ws.Column(2).Width = 26   # ResourceType
    $ws.Column(3).Width = 32   # Name
    $ws.Column(4).Width = 28   # ResourceGroup
    $ws.Column(5).Width = 14   # Location
    $ws.Column(6).Width = 40   # Detail
    $ws.Column(7).Width = 22   # Est. Monthly Cost
    $ws.Column(8).Width = 68   # ResourceId
    $ws.Column(9).Width = 20   # ScannedAt

    # Colour rows by category
    $row = 2
    foreach ($item in $script:Results) {
        $bg = $catColour[$item.Category]
        if ($bg) {
            Set-ExcelRange -Worksheet $ws -Range "A${row}:I${row}" `
                -BackgroundColor ([System.Drawing.ColorTranslator]::FromHtml("#$bg"))
        }
        $row++
    }

    # ── Sheet 2: Summary ─────────────────────────────────────────────────────
    $summaryWs = $excelPkg.Workbook.Worksheets.Add("Summary")

    # Resolve conditional before the array — inline if is not valid inside @()
    $rgScope = if ($ResourceGroup -ne "") { $ResourceGroup } else { "All" }

    $summaryData = @(
        @("Scan Details",                 "")
        @("Subscription",                 "$($script:SubName) ($($script:SubId))")
        @("Scanned At",                   (Get-Date -Format "yyyy-MM-dd HH:mm:ss"))
        @("Resource Group Scope",         $rgScope)
        @("Snapshot Threshold",           "$SnapshotAgeDays days")
        @("",                             "")
        @("Resource Type",                "Count Found")
        @("Stopped VMs",                  $Counts["StoppedVMs"])
        @("Unattached Public IPs",        $Counts["UnattachedPIPs"])
        @("Unattached Managed Disks",     $Counts["UnattachedDisks"])
        @("Unattached NICs",              $Counts["UnattachedNICs"])
        @("Unused NSGs",                  $Counts["UnusedNSGs"])
        @("Empty Load Balancers",         $Counts["EmptyLBs"])
        @("Empty App Gateways",           $Counts["EmptyAppGWs"])
        @("Old Snapshots",                $Counts["OldSnapshots"])
        @("",                             "")
        @("Total Unused Resources",       ($Counts.Values | Measure-Object -Sum).Sum)
        @("Est. Min. Monthly Waste (USD)","~`$$($script:TotalWaste)+")
    )

    $summaryRow = 1
    foreach ($pair in $summaryData) {
        $summaryWs.Cells[$summaryRow, 1].Value = $pair[0]
        $summaryWs.Cells[$summaryRow, 2].Value = $pair[1]
        $summaryRow++
    }

    # Style: section headers
    foreach ($r in @(1, 7)) {
        Set-ExcelRange -Worksheet $summaryWs -Range "A${r}:B${r}" `
            -BackgroundColor ([System.Drawing.ColorTranslator]::FromHtml("#$colSubHead")) `
            -FontColor ([System.Drawing.Color]::White) -Bold
    }

    # Style: totals rows
    foreach ($r in @(17, 18)) {
        Set-ExcelRange -Worksheet $summaryWs -Range "A${r}:B${r}" `
            -BackgroundColor ([System.Drawing.ColorTranslator]::FromHtml("#$colHeader")) `
            -FontColor ([System.Drawing.Color]::White) -Bold
    }

    # Highlight count cells with findings
    for ($r = 8; $r -le 15; $r++) {
        $val = $summaryWs.Cells[$r, 2].Value
        if ($val -and [int]$val -gt 0) {
            Set-ExcelRange -Worksheet $summaryWs -Range "B${r}" `
                -BackgroundColor ([System.Drawing.ColorTranslator]::FromHtml("#$colWarn")) -Bold
        }
    }

    $summaryWs.Column(1).Width = 34
    $summaryWs.Column(2).Width = 60

    # ── Sheet 3-5: Per-category sheets ───────────────────────────────────────
    foreach ($cat in @("Compute", "Networking", "Storage")) {
        $catData = $script:Results | Where-Object { $_.Category -eq $cat }
        if ($catData.Count -gt 0) {
            $catWs = $excelPkg.Workbook.Worksheets.Add($cat)
            $catData | ForEach-Object {
                [PSCustomObject]@{
                    ResourceType       = $_.ResourceType
                    Name               = $_.Name
                    ResourceGroup      = $_.ResourceGroup
                    Location           = $_.Location
                    Detail             = $_.Detail
                    "Est. Monthly Cost"= $_."Est. Monthly Cost"
                }
            } | Export-Excel -ExcelPackage $excelPkg -WorksheetName $cat `
                -AutoFilter -FreezeTopRow -BoldTopRow | Out-Null

            $cWs = $excelPkg.Workbook.Worksheets[$cat]
            Set-ExcelRange -Worksheet $cWs -Range "A1:F1" `
                -BackgroundColor ([System.Drawing.ColorTranslator]::FromHtml("#$colSubHead")) `
                -FontColor ([System.Drawing.Color]::White) -Bold -HorizontalAlignment Center

            $bg = $catColour[$cat]
            $lastRow = $cWs.Dimension.End.Row
            if ($lastRow -gt 1) {
                Set-ExcelRange -Worksheet $cWs -Range "A2:F$lastRow" `
                    -BackgroundColor ([System.Drawing.ColorTranslator]::FromHtml("#$bg"))
            }

            $cWs.Column(1).Width = 26
            $cWs.Column(2).Width = 32
            $cWs.Column(3).Width = 28
            $cWs.Column(4).Width = 14
            $cWs.Column(5).Width = 40
            $cWs.Column(6).Width = 22
        }
    }

    # Move Summary to first position
    $excelPkg.Workbook.Worksheets.MoveToStart("Summary")

    Close-ExcelPackage $excelPkg
    return $outputFile
}

# ═════════════════════════════════════════════════════════════════════════════
#  MAIN
# ═════════════════════════════════════════════════════════════════════════════
function Main {
    Write-Banner "`n  ████████  Azure Unused Resources Scanner"
    Write-Banner "  ─────────────────────────────────────────────────────────────────"

    Test-Prerequisites
    Connect-AndSelectSubscription

    Write-Host "`n  Subscription : " -NoNewline
    Write-Host "$($script:SubName)" -ForegroundColor Cyan -NoNewline
    Write-Host "  ($($script:SubId))" -ForegroundColor DarkGray
    if ($ResourceGroup -ne "") {
        Write-Host "  Resource Group: $ResourceGroup" -ForegroundColor Cyan
    }
    Write-Host ""

    $counts = @{
        StoppedVMs      = Find-StoppedVMs
        UnattachedPIPs  = Find-UnattachedPublicIPs
        UnattachedDisks = Find-UnattachedDisks
        UnattachedNICs  = Find-UnattachedNICs
        UnusedNSGs      = Find-UnusedNSGs
        EmptyLBs        = Find-EmptyLoadBalancers
        EmptyAppGWs     = Find-EmptyAppGateways
        OldSnapshots    = Find-OldSnapshots
    }

    $total = ($counts.Values | Measure-Object -Sum).Sum

    # ── Console summary ───────────────────────────────────────────────────────
    Write-Host ""
    Write-Host "  ════════════════════════════════════════════════════════════════" -ForegroundColor Blue
    Write-Host "                          SCAN SUMMARY" -ForegroundColor Blue
    Write-Host "  ════════════════════════════════════════════════════════════════" -ForegroundColor Blue
    Write-Host ""
    $counts.GetEnumerator() | Sort-Object Key | ForEach-Object {
        $label = switch ($_.Key) {
            "StoppedVMs"      { "Stopped VMs" }
            "UnattachedPIPs"  { "Unattached Public IPs" }
            "UnattachedDisks" { "Unattached Managed Disks" }
            "UnattachedNICs"  { "Unattached NICs" }
            "UnusedNSGs"      { "Unused NSGs" }
            "EmptyLBs"        { "Empty Load Balancers" }
            "EmptyAppGWs"     { "Empty App Gateways" }
            "OldSnapshots"    { "Old Snapshots ($SnapshotAgeDays d+)" }
        }
        $color = if ($_.Value -gt 0) { "Yellow" } else { "Green" }
        Write-Host ("  {0,-38} {1,3}" -f $label, $_.Value) -ForegroundColor $color
    }

    Write-Host ""
    Write-Host ("  {0,-38} {1,3}" -f "Total unused resources", $total) -ForegroundColor $(if ($total -gt 0) { "Red" } else { "Green" })
    Write-Host "  Est. min. monthly waste (USD)       ~`$$($script:TotalWaste)+/mo" -ForegroundColor $(if ($script:TotalWaste -gt 0) { "Red" } else { "Green" })
    Write-Host ""

    # ── Export ────────────────────────────────────────────────────────────────
    if ($script:Results.Count -gt 0) {
        Write-Host "  Exporting Excel report..." -ForegroundColor Cyan
        $file = Export-ToExcel -Counts $counts
        Write-Host ""
        Write-Host "  ✓ Report saved to:" -ForegroundColor Green
        Write-Host "    $file" -ForegroundColor White
        Write-Host ""

        # Open in VS Code explorer (non-blocking)
        if (Get-Command code -ErrorAction SilentlyContinue) {
            code $file 2>$null
        }
    } else {
        Write-Host "  ✓ No unused resources found — subscription looks clean!" -ForegroundColor Green
        Write-Host ""
    }
}

Main
