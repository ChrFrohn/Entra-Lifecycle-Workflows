# 📧 Exchange Online Lifecycle Scripts

PowerShell scripts for automating Exchange Online tasks in Entra ID Governance lifecycle workflows. All code uses managed identity for authentication.

## ✅ Requirements

- ExchangeOnlineManagement PowerShell module
- Azure Automation account or Azure Function App with system-assigned managed identity
  - Exchange Administrator role
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - Calendars.Read (Application, only for Set-MeetingOrganizerToManager)
  - EntitlementManagement.Read.All (Application, only for Manage Distribution/Shared Mailbox scripts)
- Azure DevOps repository read access (only for Manage Distribution/Shared Mailbox scripts)

## 🚀 Setup

Run `Setup-ExchangePermissionsForAzureAutomationAccount.ps1` to configure your managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding
- **Show-MailboxInAddressLists** - Make mailbox visible in GAL

### 🔄 Daily Operations
- **Set-MailboxSettings** - Configure regional, calendar, mailbox and compliance settings
- **Set-MailboxAliases** - Add secondary SMTP aliases for additional domains
- **Manage Distribution Lists** - Sync distribution list memberships from Access Package assignments
- **Manage Shared Mailboxes** - Sync shared mailbox access permissions from Access Package assignments

### 👋 Offboarding
- **Hide-MailboxFromAddressLists** - Hide mailbox from GAL
- **Set-OutOfOffice** - Set bilingual Out of Office reply with manager info
- **Set-MailForwarding** - Forward mail to user's manager
- **Set-MeetingOrganizerToManager** - Transfer future meetings organized by the user to their manager
- **Remove-InboxRules** - Clean up personal inbox rules
- **Remove-UserFromDistributionGroups** - Remove from all distribution groups
- **Remove-UserFromSharedMailboxes** - Remove shared mailbox permissions

