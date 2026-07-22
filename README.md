

# Entra ID Governance Lifecycle Workflows Custom Extension PowerShell Scripts

---

This repository contains my collection of PowerShell scripts that are created in order to "fill the gaps" in Entra ID Governance Lifecycle Workflows. The scripts are designed to be used as Custom Extension tasks within Lifecycle Workflows in Entra ID Governance.

The design philosophy behind these scripts is to only use managed identities for authentication, avoiding the need for service principals or service accounts. 
Another key design principle is to avoid the use of PowerShell modules, instead relying on direct REST API calls to interact with Microsoft Graph and Azure - I didnt want to depend on the Microsogft Graph PowerShell or Az PowerShell modules being installed in the Automation Account, because they require updates from time to time, which could lead to potential issues when running the scripts if a module has a bug or breaking change.

You find "Prerequisites" in each of the scripts to better understand what is needed in order to run the scripts successfully in a Custom Extension task in Entra ID Governance Lifecycle Workflows.

I have created Setup scripts that will add the necessary permissions to the managed identity of the Automation Account, so that the scripts can run successfully, this should make the setup and use of the scripts easier.
The setup scripts are located in each folder along with the other scripts.

If you are unfamiliar on how to run PowerShell scripts as Custom Extension tasks in Entra ID Governance Lifecycle Workflows, I recommend reading my blog posts on the topic: https://www.christianfrohn.dk/2024/06/06/how-to-run-powershell-scripts-in-entra-id-governance-lifecycle-workflows/

https://www.christianfrohn.dk/2026/07/01/how-to-use-azure-functions-to-run-powershell-scripts-in-entra-id-governance/

---

### ✅ Prerequisites 
- Azure Automation Account or Azure Function
  - Managed identity enabled on the Automation Account or Azure Function
  - Hybrid worker configured in the Automation Account
- ExchangeOnlineManagement installed in the Automation Account
- Azure DevOps repository (only for some scripts, see details below)
- API-driven user provisioning for on-premises Active Directory enabled and configured - https://www.christianfrohn.dk/2024/04/10/getting-started-with-api-driven-inbound-user-provisioning-to-on-premises-ad/

Some of the PowerShell scripts requires a Azure DevOps repository, that is because they rely on .JSON files that contains configuration data. Like Distrubution list, Shared mailboxes, or Active Directory Groups.
As long as you provide the Automation accounts managed identity with read access to the repository, the scripts will be able to access the files.

---

### 🚀 How to use the scripts
Please run the setup scripts in each folder as needed to assign the necessary permissions to the managed identity of the Automation Account. Then enter the required parameters in scrips like ExchangeOrganization name etc.

---

### 📋 Lifecycle Workflow Scripts

### 🗂️ Active Directory
- [Update AD Group Memberships](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/tree/main/Active%20Directory/Automation-Account/Update%20AD%20GroupMemberships) - Manages on-premises Active Directory group memberships based on user's current Access Package assignments in Entra ID Governance
- [Clear AD User Extension Attributes](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Active%20Directory/Automation-Account/AD_Clear-ADUserextensionAttribute.ps1) - Clears Extension attributes (extensionAttribute1-15) from a specified user
- [Clear AD User Organization Info](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Active%20Directory/Automation-Account/AD_Clear-ADUserOrgInfo.ps1) - Clears organizational information including Manager, Department, and City (l attribute)
- [Remove AD Group Memberships](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Active%20Directory/Automation-Account/AD_Remove-ADGroupMemberships.ps1) - Removes a specified user from all Active Directory groups except the "Domain Users" group

### 🆔 Entra
- [Set User OU](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Entra/Automation-Account/EntraID_Set-UserOU.ps1) - Moves a specified user to a specified OU in Active Directory
- [Hide User from Global Address List](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Entra/Automation-Account/EntraID_Hide-UserFromGAL.ps1) - Hides a user from the Global Address List using API-driven provisioning and SCIM bulk upload
- [Show User in Global Address List](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Entra/Automation-Account/EntraID_Show-UserInGAL.ps1) - Shows a user in the Global Address List using API-driven provisioning and SCIM bulk upload
- [Trigger Admin Account Offboarding](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Entra/Automation-Account/EntraID_Trigger-AdminAccountOffboarding.ps1) - Triggers an on-demand Lifecycle Workflow for the user's admin accounts (EmployeeID starting with "AA")

### 📧 Exchange Online
- [Hide Mailbox from Address Lists](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Hide-MailboxFromAddressLists.ps1) - Hides a specified user's mailbox from GAL
- [Remove Inbox Rules](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Remove-InboxRules.ps1) - Removes all inbox rules from a specified user's mailbox
- [Remove User from Distribution Groups](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Remove-UserFromDistributionGroups.ps1) - Removes a specified user from all distribution groups
- [Remove User from Shared Mailboxes](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Remove-UserFromSharedMailboxes.ps1) - Removes a specified user from all shared mailboxes with access
- [Set Mail Forwarding](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Set-MailForwarding.ps1) - Configures email forwarding for a specified user mailbox to their direct manager's email address.
- [Set Out of Office](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Set-OutOfOffice.ps1) - Configures automatic Out of Office reply messages for a specified user mailbox that start immediately and remain active until manually disabled
- [Show Mailbox in Address Lists](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Show-MailboxInAddressLists.ps1) - Unhides a specified user's mailbox from GAL
- [Set Mailbox Settings](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Set-MailboxSettings.ps1) - Configures regional settings, calendar preferences, mailbox size limits, auditing, litigation hold, retention policies, and client access settings
- [Set Mailbox Aliases](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange/Automation-Account/Exchange_Set-MailboxAliases.ps1) - Adds secondary SMTP aliases to a user mailbox for additional verified domains
- [Manage Distribution Lists](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/tree/main/Exchange/Automation-Account/Manage%20Distribution%20lists) - Manages distribution list memberships based on Entra ID Access Package assignments
- [Manage Shared Mailboxes](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/tree/main/Exchange/Automation-Account/Manage%20Shared%20mailboxes) - Manages shared mailbox permissions based on Entra ID Access Package assignments

### 🔄 Exchange - Hybrid
- [Create New Mailbox](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Exchange-Hybrid/Automation-Account/ExchangeHybrid_New-Mailbox.ps1) - Creates an Exchange Online mailbox for a specified user by enabling the remote mailbox in the on-premises Exchange (Hybrid)

### 👥 Teams
- [Teams Compliance Check](https://github.com/ChrFrohn/Entra-Lifecycle-Workflows/blob/main/Teams/Automation-Account/Teams_ComplianceCheck.ps1) - Checks a specified Teams user for phone number compliance and synchronizes phone numbers between Teams, Microsoft Graph, and Active Directory via SCIM API

---

### 🔧 Support and Contributions
If you encounter any issues or have suggestions for improvements, please feel free to open an issue or submit a pull request. Your contributions are welcome!

---

### 📄 License
This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

---

Made with ❤️ by Christian Frohn
