#requires -Version 7.0
<#!
.SYNOPSIS
    Generates an Excel report of Azure VMs where local account authentication is enabled.

.DESCRIPTION
    - Prompts for Azure subscription selection (Out-GridView when available, console menu fallback).
    - Enumerates VMs across selected subscriptions.
    - Detects local-account-enabled posture:
        * Windows: admin username present in OS profile (optionally confirms enabled local users via RunCommand).
        * Linux: password authentication is not disabled.
    - Collects OS, disk, RG, power state, and uptime details.
    - Processes VMs in parallel for efficiency.
    - Exports only qualifying VMs to an .xlsx report.

.PARAMETER OutputPath
    Path to the output .xlsx report.

.PARAMETER ThrottleLimit
    Parallel worker count for VM processing.

.PARAMETER SkipInGuestQuery
    Skips Invoke-AzVMRunCommand checks and uses control-plane data only.

.EXAMPLE
    ./Manage-AzVmLocalAccountsReport.ps1

.EXAMPLE
    ./Manage-AzVmLocalAccountsReport.ps1 -OutputPath C:\Temp\VmLocalAccounts.xlsx -ThrottleLimit 12
#>

[CmdletBinding()]
param(
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [Parameter()]
    [ValidateRange(1, 64)]
    [int]$ThrottleLimit = 8,

    [Parameter()]
    [switch]$SkipInGuestQuery
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Ensure-RequiredModules {
    [CmdletBinding()]
    param()

    $required = @(
        @{ Name = 'Az.Accounts'; MinimumVersion = '2.13.1' }
        @{ Name = 'Az.Compute';  MinimumVersion = '6.0.0' }
        @{ Name = 'ImportExcel'; MinimumVersion = '7.8.6' }
    )

    foreach ($module in $required) {
        $available = Get-Module -ListAvailable -Name $module.Name |
            Sort-Object Version -Descending |
            Select-Object -First 1

        if (-not $available -or $available.Version -lt [version]$module.MinimumVersion) {
            Write-Host "Installing module $($module.Name) (>= $($module.MinimumVersion)) for current user..." -ForegroundColor Yellow
            Install-Module -Name $module.Name -Scope CurrentUser -Repository PSGallery -Force -AllowClobber -MinimumVersion $module.MinimumVersion
        }

        Import-Module $module.Name -MinimumVersion $module.MinimumVersion -ErrorAction Stop
    }
}

function Connect-AzureIfNeeded {
    [CmdletBinding()]
    param()

    Disable-AzContextAutosave -Scope Process | Out-Null

    $context = Get-AzContext -ErrorAction SilentlyContinue
    if (-not $context) {
        Connect-AzAccount -ErrorAction Stop | Out-Null
        $context = Get-AzContext -ErrorAction Stop
    }

    return $context
}

function Select-Subscriptions {
    [CmdletBinding()]
    param()

    $subscriptions = Get-AzSubscription | Sort-Object Name
    if (-not $subscriptions) {
        throw 'No Azure subscriptions were found for the signed-in identity.'
    }

    $hasOutGridView = [bool](Get-Command -Name Out-GridView -ErrorAction SilentlyContinue)
    if ($hasOutGridView) {
        $selection = $subscriptions |
            Select-Object Name, Id, State, TenantId |
            Out-GridView -PassThru -Title 'Select one or more Azure subscriptions'

        if ($selection) {
            return $subscriptions | Where-Object { $_.Id -in $selection.Id }
        }
    }

    Write-Host 'Out-GridView unavailable or no selection made. Falling back to console menu.' -ForegroundColor Yellow
    for ($i = 0; $i -lt $subscriptions.Count; $i++) {
        Write-Host ("[{0}] {1} ({2})" -f ($i + 1), $subscriptions[$i].Name, $subscriptions[$i].Id)
    }

    $raw = Read-Host 'Enter one or more indexes (comma-separated), or "*" for all'
    if ($raw -eq '*') {
        return $subscriptions
    }

    $indexes = $raw -split ',' |
        ForEach-Object { $_.Trim() } |
        Where-Object { $_ -match '^\d+$' } |
        ForEach-Object { [int]$_ - 1 } |
        Where-Object { $_ -ge 0 -and $_ -lt $subscriptions.Count } |
        Select-Object -Unique

    if (-not $indexes) {
        throw 'No valid subscriptions were selected.'
    }

    return $indexes | ForEach-Object { $subscriptions[$_] }
}

function Get-DefaultOutputPath {
    [CmdletBinding()]
    param()

    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $defaultDir = Join-Path -Path $HOME -ChildPath 'Downloads'
    if (-not (Test-Path -LiteralPath $defaultDir)) {
        $defaultDir = (Get-Location).Path
    }

    return Join-Path -Path $defaultDir -ChildPath "AzureVmLocalAccounts_$timestamp.xlsx"
}

function Get-VmInventoryItems {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object[]]$Subscriptions
    )

    $inventory = foreach ($subscription in $Subscriptions) {
        Write-Host "Enumerating VMs in subscription: $($subscription.Name) [$($subscription.Id)]" -ForegroundColor Cyan
        Set-AzContext -SubscriptionId $subscription.Id -ErrorAction Stop | Out-Null

        $vms = Get-AzVM -Status -ErrorAction Continue
        foreach ($vm in $vms) {
            $powerState = ($vm.Statuses | Where-Object Code -like 'PowerState/*' | Select-Object -First 1).DisplayStatus

            [pscustomobject]@{
                SubscriptionName = $subscription.Name
                SubscriptionId   = $subscription.Id
                ResourceGroup    = $vm.ResourceGroupName
                VmName           = $vm.Name
                PowerState       = $powerState
            }
        }
    }

    return $inventory
}

function Convert-ToDiskSummary {
    param(
        [Parameter(Mandatory)]
        [object]$Vm
    )

    $osDisk = $Vm.StorageProfile.OsDisk
    $osDiskSummary = 'OS: {0} | {1}GB | {2} | Caching={3}' -f @(
        $osDisk.Name
        ($osDisk.DiskSizeGB ?? 'n/a')
        ($osDisk.ManagedDisk.StorageAccountType ?? 'n/a')
        ($osDisk.Caching ?? 'n/a')
    )

    $dataDiskSummary = @($Vm.StorageProfile.DataDisks | ForEach-Object {
        'DATA[LUN={0}]: {1} | {2}GB | {3} | Caching={4}' -f @(
            $_.Lun
            $_.Name
            ($_.DiskSizeGB ?? 'n/a')
            ($_.ManagedDisk.StorageAccountType ?? 'n/a')
            ($_.Caching ?? 'n/a')
        )
    })

    if ($dataDiskSummary.Count -eq 0) {
        return "$osDiskSummary; DATA: none"
    }

    return "$osDiskSummary; $($dataDiskSummary -join '; ')"
}

Ensure-RequiredModules
$null = Connect-AzureIfNeeded

$selectedSubscriptions = Select-Subscriptions
if (-not $selectedSubscriptions) {
    throw 'At least one subscription must be selected.'
}

if (-not $PSBoundParameters.ContainsKey('OutputPath')) {
    $defaultOutput = Get-DefaultOutputPath
    $enteredPath = Read-Host "Enter output .xlsx path (press Enter for default: $defaultOutput)"
    $OutputPath = if ([string]::IsNullOrWhiteSpace($enteredPath)) { $defaultOutput } else { $enteredPath }
}

$outputDir = Split-Path -Path $OutputPath -Parent
if (-not [string]::IsNullOrWhiteSpace($outputDir) -and -not (Test-Path -LiteralPath $outputDir)) {
    New-Item -Path $outputDir -ItemType Directory -Force | Out-Null
}

$vmInventory = Get-VmInventoryItems -Subscriptions $selectedSubscriptions
if (-not $vmInventory) {
    Write-Warning 'No VMs found in selected subscriptions.'
    return
}

$selectedIds = @($selectedSubscriptions.Id)
$processInGuest = -not $SkipInGuestQuery.IsPresent

$results = $vmInventory | ForEach-Object -Parallel {
    param($selectedIds, $processInGuest)

    Import-Module Az.Accounts -ErrorAction Stop
    Import-Module Az.Compute -ErrorAction Stop

    $item = $_
    $result = [ordered]@{
        SubscriptionName    = $item.SubscriptionName
        SubscriptionId      = $item.SubscriptionId
        ResourceGroupName   = $item.ResourceGroup
        VMName              = $item.VmName
        PowerState          = $item.PowerState
        OSType              = $null
        OSVersion           = $null
        LocalAccountsEnabled= $false
        LocalAccountNames   = $null
        Uptime              = $null
        DiskInfo            = $null
        Notes               = $null
    }

    try {
        if ($item.SubscriptionId -notin $selectedIds) {
            throw "Subscription $($item.SubscriptionId) is not in selection context."
        }

        Set-AzContext -SubscriptionId $item.SubscriptionId -ErrorAction Stop | Out-Null
        $vm = Get-AzVM -ResourceGroupName $item.ResourceGroup -Name $item.VmName -Status -ErrorAction Stop

        $result.OSType = [string]$vm.StorageProfile.OsDisk.OsType
        $result.OSVersion = @(
            $vm.StorageProfile.ImageReference.Offer,
            $vm.StorageProfile.ImageReference.Sku,
            $vm.StorageProfile.ImageReference.Version
        ) -join ' '

        $osProfile = $vm.OSProfile
        $linuxConfig = $osProfile.LinuxConfiguration

        $localNames = New-Object System.Collections.Generic.List[string]
        $bootTime = $null

        if ($result.OSType -eq 'Windows') {
            if ($osProfile.AdminUsername) {
                $result.LocalAccountsEnabled = $true
                $localNames.Add($osProfile.AdminUsername)
            }

            if ($processInGuest -and $item.PowerState -match 'running') {
                try {
                    $queryScript = @'
$users = Get-LocalUser -ErrorAction SilentlyContinue | Where-Object { $_.Enabled -eq $true } | Select-Object -ExpandProperty Name
$boot = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
[pscustomobject]@{ EnabledUsers = ($users -join ','); LastBoot = $boot } | ConvertTo-Json -Compress
'@
                    $cmd = Invoke-AzVMRunCommand -ResourceGroupName $item.ResourceGroup -VMName $item.VmName -CommandId 'RunPowerShellScript' -ScriptString $queryScript -ErrorAction Stop
                    $json = ($cmd.Value[0].Message | Select-Object -First 1)
                    if ($json) {
                        $payload = $json | ConvertFrom-Json -ErrorAction Stop
                        if ($payload.EnabledUsers) {
                            $result.LocalAccountsEnabled = $true
                            $localNames.Clear()
                            ($payload.EnabledUsers -split ',') | ForEach-Object {
                                if (-not [string]::IsNullOrWhiteSpace($_)) { $localNames.Add($_.Trim()) }
                            }
                        }
                        if ($payload.LastBoot) {
                            $bootTime = [datetime]$payload.LastBoot
                        }
                    }
                }
                catch {
                    $result.Notes = "RunCommand (Windows) failed: $($_.Exception.Message)"
                }
            }
        }
        elseif ($result.OSType -eq 'Linux') {
            $disablePasswordAuth = $false
            if ($null -ne $linuxConfig -and $null -ne $linuxConfig.DisablePasswordAuthentication) {
                $disablePasswordAuth = [bool]$linuxConfig.DisablePasswordAuthentication
            }

            $result.LocalAccountsEnabled = -not $disablePasswordAuth

            if ($osProfile.AdminUsername) {
                $localNames.Add($osProfile.AdminUsername)
            }

            if ($processInGuest -and $item.PowerState -match 'running') {
                try {
                    $queryScript = @'
USERS=$(awk -F: '($3==0)||($3>=1000&&$3<65534){print $1}' /etc/passwd | tr '\n' ',' | sed 's/,$//')
BOOT=$(uptime -s 2>/dev/null)
echo "{\"EnabledUsers\":\"$USERS\",\"LastBoot\":\"$BOOT\"}"
'@
                    $cmd = Invoke-AzVMRunCommand -ResourceGroupName $item.ResourceGroup -VMName $item.VmName -CommandId 'RunShellScript' -ScriptString $queryScript -ErrorAction Stop
                    $json = ($cmd.Value[0].Message | Select-Object -First 1)
                    if ($json) {
                        $payload = $json | ConvertFrom-Json -ErrorAction Stop
                        if ($payload.EnabledUsers) {
                            $names = $payload.EnabledUsers -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
                            if ($names) {
                                $localNames.Clear()
                                $names | ForEach-Object { $localNames.Add($_) }
                            }
                        }
                        if ($payload.LastBoot) {
                            $bootTime = [datetime]$payload.LastBoot
                        }
                    }
                }
                catch {
                    $result.Notes = "RunCommand (Linux) failed: $($_.Exception.Message)"
                }
            }
        }

        if (-not $bootTime -and $item.PowerState -match 'running') {
            $statusTime = ($vm.Statuses | Where-Object { $_.Code -eq 'ProvisioningState/succeeded' } | Select-Object -First 1).Time
            if ($statusTime) {
                $bootTime = [datetime]$statusTime
                if (-not $result.Notes) {
                    $result.Notes = 'Uptime estimated from provisioning timestamp (fallback).'
                }
            }
        }

        if ($bootTime) {
            $uptimeSpan = (Get-Date).ToUniversalTime() - $bootTime.ToUniversalTime()
            $result.Uptime = '{0:dd}d {0:hh}h {0:mm}m' -f $uptimeSpan
        }

        $result.LocalAccountNames = ($localNames | Select-Object -Unique) -join ','

        $osDisk = $vm.StorageProfile.OsDisk
        $osDiskSummary = 'OS: {0} | {1}GB | {2} | Caching={3}' -f @(
            $osDisk.Name
            ($osDisk.DiskSizeGB ?? 'n/a')
            ($osDisk.ManagedDisk.StorageAccountType ?? 'n/a')
            ($osDisk.Caching ?? 'n/a')
        )

        $dataDiskSummary = @($vm.StorageProfile.DataDisks | ForEach-Object {
            'DATA[LUN={0}]: {1} | {2}GB | {3} | Caching={4}' -f @(
                $_.Lun
                $_.Name
                ($_.DiskSizeGB ?? 'n/a')
                ($_.ManagedDisk.StorageAccountType ?? 'n/a')
                ($_.Caching ?? 'n/a')
            )
        })

        if ($dataDiskSummary.Count -eq 0) {
            $result.DiskInfo = "$osDiskSummary; DATA: none"
        }
        else {
            $result.DiskInfo = "$osDiskSummary; $($dataDiskSummary -join '; ')"
        }
    }
    catch {
        $result.Notes = "VM processing failed: $($_.Exception.Message)"
    }

    [pscustomobject]$result
} -ThrottleLimit $ThrottleLimit -ArgumentList ($selectedIds, $processInGuest)

$filtered = $results | Where-Object { $_.LocalAccountsEnabled -eq $true }

if (-not $filtered) {
    Write-Warning 'No VMs matched the local-account-enabled filter. No report created.'
    return
}

$worksheetName = 'VM Local Accounts'
$filtered |
    Sort-Object SubscriptionName, ResourceGroupName, VMName |
    Export-Excel -Path $OutputPath -WorksheetName $worksheetName -AutoSize -BoldTopRow -FreezeTopRow -TableName 'VmLocalAccounts' -ClearSheet

Write-Host "Report generated: $OutputPath" -ForegroundColor Green
Write-Host "Total qualifying VMs: $($filtered.Count)" -ForegroundColor Green
