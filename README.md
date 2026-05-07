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

## PROJECT 4
## 🛡️ DLP & Compliance Auditing Tool {#project-4}

### 📌 Problem It Solves
Security teams need visibility into potential data loss prevention violations and sensitive data exposure across M365. This tool automates DLP policy auditing and generates actionable reports.

### 🛠️ Technologies Used
- Microsoft Purview (Compliance Portal)
- DLP Policy Management
- Security & Compliance PowerShell
- Audit Logs

### 📂 Repository Structure
```
DLP-Compliance-Auditing/
├── README.md
├── scripts/
│   ├── 01-AuditDLPPolicies.ps1
│   ├── 02-GetDLPViolationReport.ps1
│   ├── 03-SensitiveDataScan.ps1
│   └── 04-ComplianceScoreReport.ps1
└── reports/
    └── (generated reports appear here)
```

### ⚙️ Prerequisites
```powershell
# Install Security & Compliance module
Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force

# Connect to Security & Compliance Center
Connect-IPPSSession -UserPrincipalName admin@yourdomain.com
```

### 📄 Script 1 — Audit All DLP Policies
```powershell
# 01-AuditDLPPolicies.ps1
# Description: Lists all DLP policies, their status, and associated rules

Connect-IPPSSession -UserPrincipalName admin@yourdomain.com

$DLPPolicies = Get-DlpCompliancePolicy
$PolicyReport = @()

foreach ($Policy in $DLPPolicies) {
    $Rules = Get-DlpComplianceRule -Policy $Policy.Name

    foreach ($Rule in $Rules) {
        $PolicyReport += [PSCustomObject]@{
            PolicyName       = $Policy.Name
            PolicyMode       = $Policy.Mode
            PolicyEnabled    = $Policy.Enabled
            RuleName         = $Rule.Name
            SensitiveTypes   = ($Rule.ContentContainsSensitiveInformation.Name -join "; ")
            NotifyUser       = ($Rule.NotifyUser -join "; ")
            BlockAccess      = $Rule.BlockAccess
            GenerateAlert    = $Rule.GenerateAlert
        }
    }
}

$PolicyReport | Export-Csv -Path ".\reports\DLP-Policy-Audit.csv" -NoTypeInformation
Write-Host "✅ DLP Policy Audit complete: $($DLPPolicies.Count) policies found." -ForegroundColor Green
```

### 📄 Script 2 — DLP Violation Report
```powershell
# 02-GetDLPViolationReport.ps1
# Description: Pulls DLP violation events from the audit log (last 30 days)

Connect-IPPSSession -UserPrincipalName admin@yourdomain.com

$StartDate = (Get-Date).AddDays(-30)
$EndDate   = Get-Date

Write-Host "🔍 Searching audit log for DLP violations (last 30 days)..." -ForegroundColor Cyan

$DLPEvents = Search-UnifiedAuditLog `
    -StartDate $StartDate `
    -EndDate $EndDate `
    -RecordType ComplianceDLPSharePoint, ComplianceDLPExchange `
    -ResultSize 5000

$ViolationReport = @()

foreach ($Event in $DLPEvents) {
    $AuditData = $Event.AuditData | ConvertFrom-Json

    $ViolationReport += [PSCustomObject]@{
        Timestamp       = $Event.CreationDate
        User            = $Event.UserIds
        Operation       = $Event.Operations
        Workload        = $AuditData.Workload
        PolicyName      = $AuditData.PolicyDetails.PolicyName
        RuleName        = $AuditData.PolicyDetails.Rules.RuleName
        SensitiveType   = $AuditData.SensitiveInfoDetectionIsIncluded
        ObjectName      = $AuditData.ObjectId
    }
}

$ViolationReport | Export-Csv -Path ".\reports\DLP-Violations.csv" -NoTypeInformation
Write-Host "✅ Found $($ViolationReport.Count) DLP violation events." -ForegroundColor Yellow
```

### 📄 Script 3 — Sensitive Data Location Scan
```powershell
# 03-SensitiveDataScan.ps1
# Description: Identifies locations where sensitive data types have been detected

Connect-IPPSSession -UserPrincipalName admin@yourdomain.com

# Run a content search for sensitive data types
$SearchName = "SensitiveDataScan-$(Get-Date -Format 'yyyyMMdd')"

# Common sensitive info types
$SensitiveTypes = @(
    "Credit Card Number",
    "U.S. Social Security Number (SSN)",
    "International Banking Account Number (IBAN)",
    "U.S. Individual Taxpayer Identification Number (ITIN)"
)

Write-Host "🔍 Creating content search for sensitive data types..." -ForegroundColor Cyan

New-ComplianceSearch -Name $SearchName `
    -ContentMatchQuery "SensitiveType:`"Credit Card Number`" OR SensitiveType:`"U.S. Social Security Number (SSN)`"" `
    -ExchangeLocation All `
    -SharePointLocation All `
    -OneDriveLocation All

Start-ComplianceSearch -Identity $SearchName

Write-Host "⏳ Search started. Check results in the Compliance Portal." -ForegroundColor Yellow
Write-Host "   Portal: https://compliance.microsoft.com/contentsearch" -ForegroundColor Cyan
Write-Host "   Search Name: $SearchName" -ForegroundColor Cyan

# Wait and get results
Start-Sleep -Seconds 30
$SearchResults = Get-ComplianceSearch -Identity $SearchName

Write-Host "`n📊 Search Status: $($SearchResults.Status)" -ForegroundColor Green
Write-Host "   Items Found: $($SearchResults.Items)" -ForegroundColor Green
Write-Host "   Size: $($SearchResults.Size)" -ForegroundColor Green
```

### 📄 Script 4 — Compliance Score Report
```powershell
# 04-ComplianceScoreReport.ps1
# Description: Exports a summary of current DLP policy coverage and gaps

Connect-IPPSSession -UserPrincipalName admin@yourdomain.com
Connect-ExchangeOnline -UserPrincipalName admin@yourdomain.com

$Report = @()

# Check DLP policies coverage
$AllPolicies = Get-DlpCompliancePolicy

$ExchangeCovered    = $AllPolicies | Where-Object { $_.ExchangeLocation.Count -gt 0 }
$SharePointCovered  = $AllPolicies | Where-Object { $_.SharePointLocation.Count -gt 0 }
$OneDriveCovered    = $AllPolicies | Where-Object { $_.OneDriveLocation.Count -gt 0 }
$TeamsCovered       = $AllPolicies | Where-Object { $_.TeamsLocation.Count -gt 0 }

$Report += [PSCustomObject]@{ Area = "Exchange Online"; PoliciesApplied = $ExchangeCovered.Count;   Status = if ($ExchangeCovered.Count -gt 0) {"✅ Covered"} else {"❌ Not Covered"} }
$Report += [PSCustomObject]@{ Area = "SharePoint";      PoliciesApplied = $SharePointCovered.Count; Status = if ($SharePointCovered.Count -gt 0) {"✅ Covered"} else {"❌ Not Covered"} }
$Report += [PSCustomObject]@{ Area = "OneDrive";        PoliciesApplied = $OneDriveCovered.Count;   Status = if ($OneDriveCovered.Count -gt 0) {"✅ Covered"} else {"❌ Not Covered"} }
$Report += [PSCustomObject]@{ Area = "Microsoft Teams"; PoliciesApplied = $TeamsCovered.Count;      Status = if ($TeamsCovered.Count -gt 0) {"✅ Covered"} else {"❌ Not Covered"} }

$Report | Format-Table -AutoSize
$Report | Export-Csv -Path ".\reports\DLP-Coverage-Summary.csv" -NoTypeInformation
Write-Host "✅ Compliance coverage report exported." -ForegroundColor Green
```

---
