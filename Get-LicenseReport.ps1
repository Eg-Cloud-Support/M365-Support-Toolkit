<#
.SYNOPSIS
    Get-LicenseReport.ps1 - Shows all licenses in the tenant (total / used / free) and exports who has what.
.DESCRIPTION
    Read-only script. It does NOT change anything in your tenant.
    Output: a summary on screen + a CSV file on your Desktop.
    Required role: Global Reader (or License Administrator)
    Requires: Microsoft.Graph PowerShell module
.VERSION
    1.1 - M365 Support Toolkit (Eg-Cloud-Support)
.EXAMPLE
    .\Get-LicenseReport.ps1
#>

# ---- Check the module ----
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
    Write-Host "Microsoft Graph module is not installed." -ForegroundColor Red
    Write-Host "Run this first: Install-Module Microsoft.Graph -Scope CurrentUser" -ForegroundColor Yellow
    Read-Host "`nPress Enter to close this window"
    return
}

# ---- Connect ----
Write-Host "`nConnecting to Microsoft 365... (sign in with an admin account)" -ForegroundColor Cyan
Connect-MgGraph -Scopes "User.Read.All","Organization.Read.All" -NoWelcome

# ---- Friendly names for common licenses ----
$FriendlyNames = @{
    "SPE_E3"                 = "Microsoft 365 E3"
    "SPE_E5"                 = "Microsoft 365 E5"
    "SPB"                    = "Microsoft 365 Business Premium"
    "O365_BUSINESS_PREMIUM"  = "Microsoft 365 Business Standard"
    "O365_BUSINESS_ESSENTIALS"= "Microsoft 365 Business Basic"
    "ENTERPRISEPACK"         = "Office 365 E3"
    "ENTERPRISEPREMIUM"      = "Office 365 E5"
    "STANDARDPACK"           = "Office 365 E1"
    "EXCHANGESTANDARD"       = "Exchange Online (Plan 1)"
    "EXCHANGEENTERPRISE"     = "Exchange Online (Plan 2)"
    "Microsoft_365_Copilot"  = "Microsoft 365 Copilot"
    "POWER_BI_PRO"           = "Power BI Pro"
    "FLOW_FREE"              = "Power Automate Free"
    "TEAMS_EXPLORATORY"      = "Teams Exploratory"
    "AAD_PREMIUM"            = "Entra ID P1"
    "AAD_PREMIUM_P2"         = "Entra ID P2"
}
function Get-Name($sku) { if ($FriendlyNames[$sku]) { $FriendlyNames[$sku] } else { $sku } }

# ---- Summary ----
Write-Host "`n================ LICENSE SUMMARY ================" -ForegroundColor Green
$skus = Get-MgSubscribedSku -All
$summary = foreach ($s in $skus) {
    $total = $s.PrepaidUnits.Enabled
    [PSCustomObject]@{
        License   = Get-Name $s.SkuPartNumber
        Total     = $total
        Assigned  = $s.ConsumedUnits
        Available = $total - $s.ConsumedUnits
    }
}
$summary | Sort-Object License | Format-Table -AutoSize

$summary | Where-Object { $_.Available -lt 0 } | ForEach-Object {
    Write-Host "WARNING: '$($_.License)' is over-assigned by $([math]::Abs($_.Available))." -ForegroundColor Red
}
$summary | Where-Object { $_.Total -gt 0 -and $_.Available -ge 5 } | ForEach-Object {
    Write-Host "TIP: '$($_.License)' has $($_.Available) unused license(s) - possible cost saving." -ForegroundColor Yellow
}

# ---- Per-user report ----
Write-Host "`nBuilding the per-user report... please wait." -ForegroundColor Cyan
$skuMap = @{}; $skus | ForEach-Object { $skuMap[$_.SkuId] = Get-Name $_.SkuPartNumber }

$users = Get-MgUser -All -Property DisplayName,UserPrincipalName,AccountEnabled,AssignedLicenses,Department
$report = foreach ($u in $users) {
    $names = $u.AssignedLicenses | ForEach-Object { $skuMap[$_.SkuId] }
    [PSCustomObject]@{
        "Display Name"   = $u.DisplayName
        "UPN"            = $u.UserPrincipalName
        "Department"     = $u.Department
        "Account Enabled"= $u.AccountEnabled
        "Licenses"       = ($names -join "; ")
        "Note"           = if (-not $u.AccountEnabled -and $names) { "Blocked user still has a license" } else { "" }
    }
}

$wasted = ($report | Where-Object { $_.Note }).Count
if ($wasted) { Write-Host "TIP: $wasted blocked user(s) still have licenses. Check the 'Note' column." -ForegroundColor Yellow }

$path = Join-Path ([Environment]::GetFolderPath("Desktop")) ("LicenseReport_{0:yyyy-MM-dd_HHmm}.csv" -f (Get-Date))
$report | Sort-Object "Display Name" | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
Write-Host "`nReport saved to: $path" -ForegroundColor Green

$open = Read-Host "`nOpen the report now? (Y/N)"
if ($open -match '^(y|yes)$') { Invoke-Item $path }

Disconnect-MgGraph | Out-Null
Read-Host "`nPress Enter to close this window"
