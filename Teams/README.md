# 👥 Microsoft Teams Lifecycle Scripts

PowerShell scripts for automating Microsoft Teams tasks in Entra ID Governance lifecycle workflows. All scripts use Azure Automation managed identity for authentication.

## 🚀 Setup
Run `Setup-TeamsPermissionsForAzureAutomationAccount.ps1` to configure your Azure Automation managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding

### 🔄 Daily Operations
- **ComplianceCheck.ps1** - Check user's Teams compliance status

### 👋 Offboarding

## ✅ Requirements
- MicrosoftTeams PowerShell module
- Azure Automation account with system-assigned managed identity
  - Teams Administrator role
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - SynchronizationData-User.Upload (Application)
