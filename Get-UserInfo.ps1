<#
.SYNOPSIS
    Get-UserInfo.ps1 - Shows a user's details, licenses, groups, MFA methods, and last sign-in.
.DESCRIPTION
    Read-only script. It does NOT change anything in your tenant.
    Required role: Global Reader (or User Administrator)
    Requires: Microsoft.Graph PowerShell module
.VERSION
    1.1 - M365 Support Toolkit (Eg-Cloud-Support)
.EXAMPLE
    .\Get-UserInfo.ps1
    .\Get-UserInfo.ps1 -UserPrincipalName user@contoso.com
#>

param(
    [string]$UserPrincipalName
)

# ---- Check the module ----
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
    Write-Host "Microsoft Graph module is not installed." -ForegroundColor Red
    Write-Host "Run this first: Install-Module Microsoft.Graph -Scope CurrentUser" -ForegroundColor Yellow
    Read-Host "`nPress Enter to close this window"
    return
}

# ---- Connect ----
Write-Host "`nConnecting to Microsoft 365... (sign in with an admin account)" -ForegroundColor Cyan
Connect-MgGraph -Scopes "User.Read.All","Directory.Read.All","AuditLog.Read.All","UserAuthenticationMethod.Read.All" -NoWelcome

do {
if (-not $UserPrincipalName) {
    $UserPrincipalName = Read-Host "`nEnter the user's email (UPN)"
}

# ---- Get the user ----
try {
    $user = Get-MgUser -UserId $UserPrincipalName -Property Id,DisplayName,UserPrincipalName,Mail,JobTitle,Department,OfficeLocation,MobilePhone,AccountEnabled,CreatedDateTime,UsageLocation,UserType,OnPremisesSyncEnabled,SignInActivity -ErrorAction Stop
}
catch {
    # SignInActivity needs Entra ID P1. Try again without it.
    try {
        $user = Get-MgUser -UserId $UserPrincipalName -Property Id,DisplayName,UserPrincipalName,Mail,JobTitle,Department,OfficeLocation,MobilePhone,AccountEnabled,CreatedDateTime,UsageLocation,UserType,OnPremisesSyncEnabled -ErrorAction Stop
    }
    catch {
        Write-Host "User '$UserPrincipalName' was not found." -ForegroundColor Red
        $UserPrincipalName = $null
        $again = 'y'
        continue
    }
}

# ---- Basic details ----
Write-Host "`n================ USER DETAILS ================" -ForegroundColor Green
[PSCustomObject]@{
    "Display Name"   = $user.DisplayName
    "UPN"            = $user.UserPrincipalName
    "Email"          = $user.Mail
    "Job Title"      = $user.JobTitle
    "Department"     = $user.Department
    "Office"         = $user.OfficeLocation
    "Mobile"         = $user.MobilePhone
    "Account Enabled"= $user.AccountEnabled
    "User Type"      = $user.UserType
    "Synced from AD" = [bool]$user.OnPremisesSyncEnabled
    "Usage Location" = $user.UsageLocation
    "Created"        = $user.CreatedDateTime
    "Last Sign-in"   = if ($user.SignInActivity) { $user.SignInActivity.LastSignInDateTime } else { "Not available (needs Entra ID P1)" }
} | Format-List

if (-not $user.AccountEnabled) {
    Write-Host "WARNING: This account is BLOCKED from signing in." -ForegroundColor Red
}
if (-not $user.UsageLocation) {
    Write-Host "WARNING: Usage Location is empty. Licenses cannot be assigned until it is set." -ForegroundColor Yellow
}

# ---- Licenses ----
Write-Host "================ LICENSES ================" -ForegroundColor Green
$skus = Get-MgSubscribedSku
$licenses = Get-MgUserLicenseDetail -UserId $user.Id
if ($licenses) {
    foreach ($l in $licenses) { Write-Host " - $($l.SkuPartNumber)" }
} else {
    Write-Host " No licenses assigned." -ForegroundColor Yellow
}

# ---- Groups ----
Write-Host "`n================ GROUPS ================" -ForegroundColor Green
$groups = Get-MgUserMemberOf -UserId $user.Id -All | Where-Object { $_.AdditionalProperties.'@odata.type' -eq '#microsoft.graph.group' }
Write-Host " Member of $($groups.Count) group(s)"
$groups | ForEach-Object { Write-Host " - $($_.AdditionalProperties.displayName)" }

# ---- MFA methods ----
Write-Host "`n================ SIGN-IN METHODS (MFA) ================" -ForegroundColor Green
try {
    $methods = Get-MgUserAuthenticationMethod -UserId $user.Id -ErrorAction Stop
    $names = $methods | ForEach-Object { ($_.AdditionalProperties.'@odata.type' -replace '#microsoft.graph.','') -replace 'AuthenticationMethod','' }
    $names | ForEach-Object { Write-Host " - $_" }
    if (($names | Where-Object { $_ -ne 'password' }).Count -eq 0) {
        Write-Host " WARNING: No MFA method registered (password only)." -ForegroundColor Red
    }
}
catch {
    Write-Host " Could not read sign-in methods (missing permission)." -ForegroundColor Yellow
}

Write-Host "`nDone." -ForegroundColor Cyan
$UserPrincipalName = $null
$again = Read-Host "`nCheck another user? (Y/N)"
} while ($again -match '^(y|yes)$')

Disconnect-MgGraph | Out-Null
Read-Host "`nPress Enter to close this window"
