# 🗂️ Active Directory Lifecycle Scripts

PowerShell scripts for automating Active Directory tasks in Entra ID Governance lifecycle workflows. All scripts use Azure Automation managed identity for authentication and a Hybrid Worker to connect to on-premises AD.

## 🚀 Setup
Run `Setup-ActiveDirectoryPermissionsForAzureAutomationAccount.ps1` to configure your Azure Automation managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding


### 🔄 Daily Operations
- **Update AD GroupMemberships/Update-ADGroupMemberships.ps1** - Manage AD group memberships

### 👋 Offboarding
- **Clear-ADUserextensionAttributes.ps1** - Clear user extension attributes in AD
- **Clear-ADUserOrgInfo.ps1** - Clear organizational information in AD
- **Remove-ADGroupMemberships.ps1** - Remove from all AD groups (Excluding "Domain Users")

## ✅ Requirements
- ActiveDirectory PowerShell module (installed on Hybrid Worker)
- AD service account with permissions to manage users and groups in on-premises Active Directory
- Azure Automation account with system-assigned managed identity
  - Hybrid Worker with access to on-premises Active Directory
  - Managed Identity with Key Vault Secrets User (RBAC) role
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - EntitlementManagement.Read.All (Application)
