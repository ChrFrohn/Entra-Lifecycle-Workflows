# 🗂️ Active Directory Lifecycle Scripts

PowerShell scripts for automating on-premises Active Directory tasks in Entra ID Governance lifecycle workflows. All code uses Azure Automation managed identity for authentication and a Hybrid Worker to connect to on-premises AD.

## ✅ Requirements

- ActiveDirectory PowerShell module (installed on Hybrid Worker)
- AD service account with permissions to manage users and groups in on-premises Active Directory
- Azure Automation account with system-assigned managed identity
  - Hybrid Worker with access to on-premises Active Directory
  - Managed Identity with Key Vault Secrets User (RBAC) role
- Microsoft Graph API permissions:
  - User.Read.All (Application)
  - EntitlementManagement.Read.All (Application, only for Update AD GroupMemberships script)
- Azure DevOps repository read access (only for Update AD GroupMemberships script)

## 🚀 Setup

Run `Setup-ActiveDirectoryPermissionsForAzureAutomationAccount.ps1` to configure your managed identity with required permissions.

## 📜 Scripts

### 👋 Onboarding

### 🔄 Daily Operations
- **Update AD GroupMemberships** - Sync on-premises AD group memberships from Access Package assignments

### 👋 Offboarding
- **Clear-ADUserextensionAttribute** - Clear extension attributes (extensionAttribute1-15) on the AD user object
- **Clear-ADUserOrgInfo** - Clear manager, department, and city information on the AD user object
- **Remove-ADGroupMemberships** - Remove from all AD groups except Domain Users
