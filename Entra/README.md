# 🆔 Entra ID Lifecycle Scripts

PowerShell scripts for automating Entra ID tasks in Entra ID Governance lifecycle workflows. All code uses managed identity for authentication.

## ✅ Requirements

- Azure Automation account or Azure Function App with system-assigned managed identity
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - SynchronizationData-User.Upload (Application)
  - LifecycleWorkflows.ReadWrite.All (Application)
- Inbound provisioning API configured for Active Directory synchronization (for OU/GAL functions)

## 🚀 Setup

Run `Setup-EntraIDPermissionsForAzureAutomationAccount.ps1` to configure your managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding
- 

### 🔄 Daily Operations
- **Set-UserOU** - Move a user to a target OU via SCIM bulk upload
- **Hide-UserFromGAL** - Hide a user from the Global Address List
- **Show-UserInGAL** - Show a user in the Global Address List

### 👋 Offboarding
- **Trigger-AdminAccountOffboarding** - Trigger an on-demand workflow for the user's admin accounts (EmployeeID starting with `AA`)
