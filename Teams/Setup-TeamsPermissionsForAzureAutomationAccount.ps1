<#
.SYNOPSIS
    Sets up a managed identity with Microsoft Graph API permissions and roles for Teams management.

.DESCRIPTION
    This setup script configures the Microsoft Graph API permissions and Entra ID role needed for your
    managed identity to work with the Teams automation scripts in this repository. It works for both an
    Azure Automation Account and an Azure Function App managed identity. It grants User.Read.All
    (for user lookups), SynchronizationData-User.Upload (for SCIM API operations), Team.ReadBasic.All and
    TeamMember.ReadWrite.All (for team ownership transfer), and assigns the Teams Administrator role.
    
    Run this once to set up permissions before using any of the Teams automation scripts.

.PARAMETER ManagedIdentityName
    The name of the Azure Automation Account or Function App whose managed identity should be configured.
    Example: "MyAutomationAccount"

.EXAMPLE
    .\Setup-TeamsPermissions.ps1 -ManagedIdentityName "MyAutomationAccount"
    Sets up the permissions required for Microsoft Teams management for the specified Automation Account

.EXAMPLE
    .\Setup-TeamsPermissions.ps1 -ManagedIdentityName "MyFunctionApp"
    Sets up the permissions required for Microsoft Teams management for the specified Function App

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - Global Administrator or Privileged Role Administrator permissions
    - Microsoft Graph PowerShell module installed
    - Azure Automation Account or Function App with System-Assigned Managed Identity enabled
    - Microsoft Teams PowerShell module available where the scripts run
    
    Required Microsoft Graph API Permissions (granted by this script):
    - User.Read.All (Application): Read user profile information from Entra ID
    - SynchronizationData-User.Upload (Application): Upload user data via SCIM API (API-Driven provisioning)
    - Team.ReadBasic.All (Application): List the teams a user is a member of
    - TeamMember.ReadWrite.All (Application): Read, add, promote and remove team members and owners
    
    Required Entra ID Roles (assigned by this script):
    - Teams Administrator: Administrative access to Microsoft Teams management features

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

    # Grant User.Read.All API permission
    Write-Output "Granting User.Read.All API permission..."
    $UserAppRoleID = "df021288-bdef-4463-88db-98f22de89214"  # User.Read.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $UserAppRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: User.Read.All permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "User.Read.All permission already exists"
        } else {
            throw $_
        }
    }

    # Grant SynchronizationData-User.Upload API permission
    Write-Output "Granting SynchronizationData-User.Upload API permission..."
    $SyncAppRoleID = "db31e92a-b9ea-4d87-bf6a-75a37a9ca35a"  # SynchronizationData-User.Upload
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $SyncAppRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: SynchronizationData-User.Upload permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "SynchronizationData-User.Upload permission already exists"
        } else {
            throw $_
        }
    }

    # Grant Team.ReadBasic.All API permission
    Write-Output "Granting Team.ReadBasic.All API permission..."
    $TeamAppRoleID = "2280dda6-0bfd-44ee-a2f4-cb867cfc4c1e"  # Team.ReadBasic.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $TeamAppRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: Team.ReadBasic.All permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "Team.ReadBasic.All permission already exists"
        } else {
            throw $_
        }
    }

    # Grant TeamMember.ReadWrite.All API permission
    Write-Output "Granting TeamMember.ReadWrite.All API permission..."
    $TeamMemberAppRoleID = "0121dc95-1b9f-4aed-8bac-58c5ac466691"  # TeamMember.ReadWrite.All
    
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityId -PrincipalId $ManagedIdentityId -AppRoleId $TeamMemberAppRoleID -ResourceId $GraphResourceID -ErrorAction Stop
        Write-Output "SUCCESS: TeamMember.ReadWrite.All permission granted"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*") {
            Write-Output "TeamMember.ReadWrite.All permission already exists"
        } else {
            throw $_
        }
    }

    # Assign Teams Administrator role
    Write-Output "Assigning Teams Administrator role..."
    $RoleID = (Get-MgRoleManagementDirectoryRoleDefinition -Filter "DisplayName eq 'Teams Administrator'" -ErrorAction Stop).Id
    
    try {
        New-MgRoleManagementDirectoryRoleAssignment -PrincipalId $ManagedIdentityId -RoleDefinitionId $RoleID -DirectoryScopeId "/" -ErrorAction Stop
        Write-Output "SUCCESS: Teams Administrator role assigned"
    }
    catch {
        if ($_.Exception.Message -like "*already exists*" -or $_.Exception.Message -like "*conflicting object*") {
            Write-Output "Teams Administrator role already assigned"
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