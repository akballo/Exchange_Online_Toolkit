## 📧 Exchange Online Management Toolkit

### 📌 Problem It Solves
Managing mailboxes, retention policies, and bulk user provisioning in Exchange Online manually is risky and slow. This toolkit automates the most common Exchange admin tasks.

### 🛠️ Technologies Used
- Exchange Online PowerShell (EXO V3)
- Retention Policies
- Mailbox Permissions
- Mail Flow Rules

### 📂 Repository Structure
```
Exchange-Online-Toolkit/
├── README.md
├── scripts/
│   ├── 01-BulkMailboxProvisioning.ps1
│   ├── 02-RetentionPolicyAutomation.ps1
│   ├── 03-MailboxPermissionsAudit.ps1
│   └── 04-MailboxSizeReport.ps1
└── csv-templates/
    └── mailboxes-template.csv
```

### ⚙️ Prerequisites
```powershell
# Install Exchange Online module
Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force

# Connect to Exchange Online
Connect-ExchangeOnline -UserPrincipalName admin@yourdomain.com
```

### 📄 Script 1 — Bulk Mailbox Provisioning
```powershell
# 01-BulkMailboxProvisioning.ps1
# Description: Provisions shared or user mailboxes in bulk from CSV
# CSV Headers: DisplayName, Alias, PrimarySmtpAddress, Type (User/Shared)

param(
    [Parameter(Mandatory=$true)]
    [string]$CsvPath
)

Connect-ExchangeOnline -UserPrincipalName admin@yourdomain.com

$Mailboxes = Import-Csv -Path $CsvPath
$Results   = @()

foreach ($Mailbox in $Mailboxes) {
    try {
        if ($Mailbox.Type -eq "Shared") {
            New-Mailbox -Shared `
                -Name $Mailbox.DisplayName `
                -Alias $Mailbox.Alias `
                -PrimarySmtpAddress $Mailbox.PrimarySmtpAddress

            Write-Host "✅ Shared Mailbox Created: $($Mailbox.DisplayName)" -ForegroundColor Green
        }
        else {
            # For user mailboxes, the user must already exist in Entra ID
            Enable-Mailbox -Identity $Mailbox.PrimarySmtpAddress
            Write-Host "✅ User Mailbox Enabled: $($Mailbox.DisplayName)" -ForegroundColor Green
        }

        $Results += [PSCustomObject]@{
            DisplayName = $Mailbox.DisplayName
            Email       = $Mailbox.PrimarySmtpAddress
            Type        = $Mailbox.Type
            Status      = "Success"
        }
    }
    catch {
        Write-Host "❌ Failed: $($Mailbox.DisplayName) — $($_.Exception.Message)" -ForegroundColor Red
        $Results += [PSCustomObject]@{
            DisplayName = $Mailbox.DisplayName
            Email       = $Mailbox.PrimarySmtpAddress
            Type        = $Mailbox.Type
            Status      = "Failed: $($_.Exception.Message)"
        }
    }
}

$Results | Export-Csv -Path ".\Mailbox-Provisioning-Report.csv" -NoTypeInformation
Write-Host "`n📊 Report saved." -ForegroundColor Cyan
```

### 📄 Script 2 — Retention Policy Automation
```powershell
# 02-RetentionPolicyAutomation.ps1
# Description: Creates and assigns retention policies to mailboxes by department

Connect-ExchangeOnline -UserPrincipalName admin@yourdomain.com

# Create retention tags (if they don't exist)
$TagName = "CORP-7Year-Retention"
$Existing = Get-RetentionPolicyTag -Identity $TagName -ErrorAction SilentlyContinue

if (-not $Existing) {
    New-RetentionPolicyTag -Name $TagName `
        -Type All `
        -RetentionAction DeleteAndAllowRecovery `
        -RetentionEnabled $true `
        -AgeLimitForRetention 2555  # 7 years in days

    Write-Host "✅ Retention Tag created: $TagName" -ForegroundColor Green
}

# Create Retention Policy
$PolicyName = "CORP-Finance-RetentionPolicy"
$ExistingPolicy = Get-RetentionPolicy -Identity $PolicyName -ErrorAction SilentlyContinue

if (-not $ExistingPolicy) {
    New-RetentionPolicy -Name $PolicyName `
        -RetentionPolicyTagLinks $TagName

    Write-Host "✅ Retention Policy created: $PolicyName" -ForegroundColor Green
}

# Assign policy to Finance department mailboxes
$FinanceMailboxes = Get-Mailbox -ResultSize Unlimited -Filter {Department -eq "Finance"}

foreach ($Mailbox in $FinanceMailboxes) {
    Set-Mailbox -Identity $Mailbox.Identity -RetentionPolicy $PolicyName
    Write-Host "📋 Assigned policy to: $($Mailbox.DisplayName)" -ForegroundColor Cyan
}

Write-Host "`n✅ Retention policies applied to $($FinanceMailboxes.Count) Finance mailboxes." -ForegroundColor Green
```

### 📄 Script 3 — Mailbox Permissions Audit
```powershell
# 03-MailboxPermissionsAudit.ps1
# Description: Audits all mailbox full access and send-as permissions in the tenant

Connect-ExchangeOnline -UserPrincipalName admin@yourdomain.com

$AllMailboxes = Get-Mailbox -ResultSize Unlimited
$PermReport   = @()

foreach ($Mailbox in $AllMailboxes) {
    # Full Access Permissions
    $FullAccess = Get-MailboxPermission -Identity $Mailbox.Identity |
        Where-Object { $_.User -notlike "NT AUTHORITY*" -and $_.IsInherited -eq $false }

    # Send As Permissions
    $SendAs = Get-RecipientPermission -Identity $Mailbox.Identity |
        Where-Object { $_.Trustee -notlike "NT AUTHORITY*" }

    foreach ($Perm in $FullAccess) {
        $PermReport += [PSCustomObject]@{
            Mailbox        = $Mailbox.PrimarySmtpAddress
            PermissionType = "Full Access"
            GrantedTo      = $Perm.User
            AccessRights   = $Perm.AccessRights -join ", "
        }
    }

    foreach ($Perm in $SendAs) {
        $PermReport += [PSCustomObject]@{
            Mailbox        = $Mailbox.PrimarySmtpAddress
            PermissionType = "Send As"
            GrantedTo      = $Perm.Trustee
            AccessRights   = "SendAs"
        }
    }
}

$PermReport | Export-Csv -Path ".\Mailbox-Permissions-Audit.csv" -NoTypeInformation
Write-Host "✅ Permissions audit complete. $($PermReport.Count) permission entries found." -ForegroundColor Green
```

### 📄 Script 4 — Mailbox Size Report
```powershell
# 04-MailboxSizeReport.ps1
# Description: Generates a mailbox size report sorted by largest first
# Useful for identifying storage issues and planning migrations

Connect-ExchangeOnline -UserPrincipalName admin@yourdomain.com

$AllMailboxes = Get-Mailbox -ResultSize Unlimited
$SizeReport   = @()

foreach ($Mailbox in $AllMailboxes) {
    $Stats = Get-MailboxStatistics -Identity $Mailbox.Identity

    # Parse size string to MB
    $SizeString = $Stats.TotalItemSize.ToString()

    $SizeReport += [PSCustomObject]@{
        DisplayName    = $Mailbox.DisplayName
        Email          = $Mailbox.PrimarySmtpAddress
        MailboxType    = $Mailbox.RecipientTypeDetails
        TotalSize      = $SizeString
        ItemCount      = $Stats.ItemCount
        LastLogonTime  = $Stats.LastLogonTime
        Department     = $Mailbox.Department
    }
}

# Sort by item count descending
$SizeReport = $SizeReport | Sort-Object -Property ItemCount -Descending

$SizeReport | Export-Csv -Path ".\Mailbox-Size-Report.csv" -NoTypeInformation
Write-Host "✅ Mailbox size report exported for $($SizeReport.Count) mailboxes." -ForegroundColor Green
```

---
