# 👥 Microsoft Teams Lifecycle Scripts

PowerShell scripts for automating Microsoft Teams tasks in Entra ID Governance lifecycle workflows. All code uses managed identity for authentication.

## ✅ Requirements

- MicrosoftTeams PowerShell module
- Azure Automation account or Azure Function App with system-assigned managed identity
  - Teams Administrator role
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - SynchronizationData-User.Upload (Application)
- Inbound provisioning API configured for Active Directory synchronization

## 🚀 Setup

Run `Setup-TeamsPermissionsForAzureAutomationAccount.ps1` to configure your managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding

### 🔄 Daily Operations
- **ComplianceCheck** - Validate and remediate user's Teams phone number configuration

### 👋 Offboarding

