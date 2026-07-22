# 🆔 Entra ID Lifecycle Scripts

PowerShell scripts for automating Entra ID tasks in Entra ID Governance lifecycle workflows. All scripts use Azure Automation managed identity for authentication.

## 🚀 Setup
Run `Setup-EntraIDPermissionsForAzureAutomationAccount.ps1` to configure your Azure Automation managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding

### 🔄 Daily Operations
- **Set-UserOU.ps1** - Set user organizational unit via API-driven provisioning

### 👋 Offboarding

## ✅ Requirements
- Azure Automation account with system-assigned managed identity
  - API-driven provisioning configured for Active Directory synchronization
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - ProfilePhoto.ReadWrite.All (Application)
  - EntitlementManagement.Read.All (Application)
  - SynchronizationData-User.Upload (Application)
