<#
.SYNOPSIS
    Sets up a managed identity with Microsoft Graph API permissions for Active Directory operations.

.DESCRIPTION
    This setup script configures the Microsoft Graph API permissions needed for your Azure Automation Account
    to work with the Active Directory automation scripts in this repository. Since the AD scripts need to look up
    users in Entra ID before performing on-premises operations, this script grants User.Read.All (for user lookups)
    and EntitlementManagement.Read.All (for access package assignments).
    
    The Active Directory scripts run on an Azure Automation Account with a Hybrid Worker only, but this script
    can configure any managed identity if needed. The Exchange Hybrid scripts use the same permissions.
    
    Run this once to set up permissions before using any of the Active Directory automation scripts.
    
.PARAMETER ManagedIdentityName
    The name of the Azure Automation Account whose managed identity should be configured.
    Example: "MyAutomationAccount"

.EXAMPLE
    .\Setup-ActiveDirectoryPermissions.ps1 -ManagedIdentityName "MyAutomationAccount"
    Sets up Microsoft Graph permissions for Active Directory integration

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - Global Administrator or Privileged Role Administrator permissions
    - Microsoft Graph PowerShell module installed
    - Azure Automation Account with System-Assigned Managed Identity enabled
    - Hybrid Worker deployed for on-premises connectivity
    
    Required Microsoft Graph API Permissions (granted by this script):
    - User.Read.All (Application): Read user profile information from Entra ID for user lookups
    - EntitlementManagement.Read.All (Application): Read access packages and entitlement management

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
#>

param (
    [Parameter(Mandatory = $true)]
    [string]$ManagedIdentityName
)

try {    
    # Connect to Microsoft Graph
    Connect-MgGraph -Scopes AppRoleAssignment.ReadWrite.All,Application.Read.All -NoWelcome -ErrorAction Stop
    Write-Output "Connected to Microsoft Graph successfully"

    # Get the managed identity
    $ManagedIdentity = Get-MgServicePrincipal -Filter "displayName eq '$ManagedIdentityName'" -ErrorAction Stop
    if (!$ManagedIdentity) {
        Write-Output "ERROR: Could not find managed identity: $ManagedIdentityName"
        Exit 1
    }
    $ManagedIdentityId = $ManagedIdentity.Id
    Write-Output "Found managed identity: $ManagedIdentityId"

    # Get Microsoft Graph service principal
    $GraphResourceID = (Get-MgServicePrincipal -Filter "AppId eq '00000003-0000-0000-c000-000000000000'" -ErrorAction Stop).Id

    # Grant User.Read.All API permission
    Write-Output "Granting User.Read.All API permission..."
    $UserReadAllRoleID = "df021288-bdef-4463-88db-98f22de89214"  # User.Read.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $UserReadAllRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: User.Read.All permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "User.Read.All permission already exists"
        } else {
            throw $_
        }
    }

    # Grant EntitlementManagement.Read.All API permission
    Write-Output "Granting EntitlementManagement.Read.All API permission..."
    $EntitlementAppRoleID = "c74fd47d-ed3c-45c3-9a9e-b8676de685d2"  # EntitlementManagement.Read.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $EntitlementAppRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: EntitlementManagement.Read.All permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "EntitlementManagement.Read.All permission already exists"
        } else {
            throw $_
        }
    }

    Write-Output "SUCCESS: Permissions setup completed for: $ManagedIdentityName"
}
catch {
    Write-Output "ERROR: Setup failed: $_"
    Exit 1
}