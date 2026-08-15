<#
.SYNOPSIS
    Sets up a managed identity with API permissions and roles for Exchange Online management.

.DESCRIPTION
    This setup script configures the API permissions and Entra ID role needed for your managed identity
    to work with the Exchange Online automation scripts in this repository. It works for both an Azure
    Automation Account and an Azure Function App managed identity. It grants Exchange.ManageAsApp
    (for full Exchange management access), User.Read.All (for user lookups), EntitlementManagement.Read.All
    (for access package assignments), and assigns the Exchange Administrator role.
    
    Run this once to set up permissions before using any of the Exchange Online automation scripts.

.PARAMETER ManagedIdentityName
    The name of the Azure Automation Account or Function App whose managed identity should be configured.
    Example: "MyAutomationAccount"

.EXAMPLE
    .\Setup-ExchangePermissions.ps1 -ManagedIdentityName "MyAutomationAccount"
    Sets up Exchange Online permissions for the specified Automation Account

.EXAMPLE
    .\Setup-ExchangePermissions.ps1 -ManagedIdentityName "MyFunctionApp"
    Sets up Exchange Online permissions for the specified Function App

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - Global Administrator or Privileged Role Administrator permissions
    - Microsoft Graph PowerShell module installed
    - Azure Automation Account or Function App with System-Assigned Managed Identity enabled
    - Exchange Online PowerShell module available where the scripts run
    
    Required API Permissions (granted by this script):
    - Exchange.ManageAsApp (Application): Full management access to Exchange Online
    - User.Read.All (Application): Read user profile information from Entra ID
    - EntitlementManagement.Read.All (Application): Read access packages and entitlement management
    
    Required Entra ID Roles (assigned by this script):
    - Exchange Administrator: Administrative access to Exchange Online management features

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
    Connect-MgGraph -Scopes AppRoleAssignment.ReadWrite.All,Application.Read.All,RoleManagement.ReadWrite.Directory -NoWelcome -ErrorAction Stop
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

    # Grant Exchange.ManageAsApp API permission
    Write-Output "Granting Exchange.ManageAsApp API permission..."
    $ExchangeResource = Get-MgServicePrincipal -Filter "AppId eq '00000002-0000-0ff1-ce00-000000000000'" -ErrorAction SilentlyContinue
    
    if ($ExchangeResource) {
        $AppRoleID = "dc50a0fb-09a3-484d-be87-e023b12c6440"
        $ResourceID = $ExchangeResource.Id
        
        try {
            New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $AppRoleID -ResourceId $ResourceID -ErrorAction Stop
            Write-Output "SUCCESS: Exchange.ManageAsApp permission granted"
        }
        catch {
            if ($_.Exception.Message -like "*already exists*") {
                Write-Output "Exchange.ManageAsApp permission already exists"
            } else {
                throw $_
            }
        }
    } else {
        Write-Output "ERROR: Office 365 Exchange Online resource not found - the tenant may need Exchange Online initialization"
    }

    # Grant User.Read.All API permission
    Write-Output "Granting User.Read.All API permission..."
    $GraphAppRoleID = "df021288-bdef-4463-88db-98f22de89214"  # User.Read.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $GraphAppRoleID -ResourceId $GraphResourceID -ErrorAction Stop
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

    # Assign Exchange Administrator role
    Write-Output "Assigning Exchange Administrator role..."
    $RoleID = (Get-MgRoleManagementDirectoryRoleDefinition -Filter "DisplayName eq 'Exchange Administrator'" -ErrorAction Stop).Id
    
    try {
        New-MgRoleManagementDirectoryRoleAssignment -PrincipalId $ManagedIdentityId -RoleDefinitionId $RoleID -DirectoryScopeId "/" -ErrorAction Stop
        Write-Output "SUCCESS: Exchange Administrator role assigned"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*" -or $_.Exception.Message -like "*conflicting object*") {
            Write-Output "Exchange Administrator role already assigned"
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