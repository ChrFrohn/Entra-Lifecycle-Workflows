# 🔄 Exchange Hybrid Lifecycle Scripts

PowerShell scripts for automating Exchange Hybrid tasks in Entra ID Governance lifecycle workflows. All scripts use Azure Automation managed identity for authentication and require a Hybrid Worker for on-premises access.

## � Setup
Exchange Hybrid scripts use the same permissions as Active Directory scripts. Run `Active Directory/Setup-ActiveDirectoryPermissionsForAzureAutomationAccount.ps1` to configure your Azure Automation managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding
- **New-Mailbox.ps1** - Create new on-premises mailboxes

### 🔄 Daily Operations

### 👋 Offboarding

## ✅ Requirements
- Exchange Management Shell PowerShell module (installed on Hybrid Worker)
- Azure Automation account with system-assigned managed identity
  - Exchange Hybrid Environment configured
  - Hybrid Worker with access to on-premises Exchange
- Microsoft Graph API permissions:
  - User.Read.All (Application)

