<#
.SYNOPSIS
    Sets up a managed identity with Microsoft Graph API permissions for Entra ID management.

.DESCRIPTION
    This setup script configures the Microsoft Graph API permissions needed for your managed identity
    to work with the Entra ID automation scripts in this repository. It works for both an Azure Automation
    Account and an Azure Function App managed identity. It grants User.Read.All (for user lookups),
    ProfilePhoto.ReadWrite.All (for managing profile photos), EntitlementManagement.Read.All (for access package
    information), and SynchronizationData-User.Upload (for SCIM API operations).
    
    Run this once to set up permissions before using any of the Entra ID automation scripts.

.PARAMETER ManagedIdentityName
    The name of the Azure Automation Account or Function App whose managed identity should be configured.
    Example: "MyAutomationAccount"

.EXAMPLE
    .\Setup-EntraIDPermissions.ps1 -ManagedIdentityName "MyAutomationAccount"
    Sets up the permissions for the specified Automation Account

.EXAMPLE
    .\Setup-EntraIDPermissions.ps1 -ManagedIdentityName "MyFunctionApp"
    Sets up the permissions for the specified Function App

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - Global Administrator or Privileged Role Administrator permissions
    - Microsoft Graph PowerShell module installed
    - Azure Automation Account or Function App with System-Assigned Managed Identity enabled
    
    Required Microsoft Graph API Permissions (granted by this script):
    - User.Read.All (Application): Read user profile information from Entra ID
    - ProfilePhoto.ReadWrite.All (Application): Manage user profile photos
    - EntitlementManagement.Read.All (Application): Read access packages and entitlement management
    - SynchronizationData-User.Upload (Application): Upload user data via SCIM API (API-Driven provisioning)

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

    # Grant ProfilePhoto.ReadWrite.All API permission
    Write-Output "Granting ProfilePhoto.ReadWrite.All API permission..."
    $ProfilePhotoRoleID = "4437522e-9a86-4a41-a7da-e380edd4a97d"  # ProfilePhoto.ReadWrite.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $ProfilePhotoRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: ProfilePhoto.ReadWrite.All permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "ProfilePhoto.ReadWrite.All permission already exists"
        } else {
            throw $_
        }
    }

    # Grant EntitlementManagement.Read.All API permission
    Write-Output "Granting EntitlementManagement.Read.All API permission..."
    $EntitlementManagementRoleID = "c74fd47d-ed3c-45c3-9a9e-b8676de685d2"  # EntitlementManagement.Read.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $EntitlementManagementRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: EntitlementManagement.Read.All permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "EntitlementManagement.Read.All permission already exists"
        } else {
            throw $_
        }
    }

    # Grant SynchronizationData-User.Upload API permission
    Write-Output "Granting SynchronizationData-User.Upload API permission..."
    $SyncDataUserUploadRoleID = "db31e92a-b9ea-4d87-bf6a-75a37a9ca35a"  # SynchronizationData-User.Upload
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $SyncDataUserUploadRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: SynchronizationData-User.Upload permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "SynchronizationData-User.Upload permission already exists"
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