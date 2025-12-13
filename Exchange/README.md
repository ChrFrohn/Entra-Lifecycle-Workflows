# 📧 Exchange Online Lifecycle Scripts

PowerShell scripts for automating Exchange Online tasks in Entra ID Governance lifecycle workflows. All scripts use Azure Automation managed identity for authentication.

## 🚀 Setup
Run `Setup-ExchangePermissionsForAzureAutomationAccount.ps1` to configure your Azure Automation managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding
- **Show-MailboxInAddressLists.ps1** - Make mailbox visible in GAL

### 🔄 Daily Operations
- **Set-MailboxSettings.ps1** - Configure mailbox settings
- **Manage Distribution lists/Update-UserDistributionLists.ps1** - Manage distribution list memberships
- **Manage Shared mailboxes/Update-UserSharedMailboxes.ps1** - Manage shared mailbox access

### 👋 Offboarding
- **Hide-MailboxFromAddressLists.ps1** - Hide mailbox from GAL
- **Remove-UserFromDistributionGroups.ps1** - Remove from all distribution groups  
- **Remove-UserFromSharedMailboxes.ps1** - Remove shared mailbox permissions
- **Remove-InboxRules.ps1** - Clean up personal inbox rules
- **Set-MailForwarding.ps1** - Configure mail forwarding settings
- **Set-OutOfOffice.ps1** - Set departure OOO message with manager info

## ✅ Requirements
- ExchangeOnlineManagement PowerShell module
- Azure Automation account with system-assigned managed identity
  - Exchange Administrator role
- API permissions:
  - Exchange.ManageAsApp (Application)
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - EntitlementManagement.Read.All (Application)