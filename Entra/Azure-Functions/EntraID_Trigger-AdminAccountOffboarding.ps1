<#
.SYNOPSIS
    Checks if an offboarding user has admin accounts and triggers the admin account offboarding workflow.

.DESCRIPTION
    This script checks if an offboarding user has any admin accounts (accounts where the offboarding
    user is set as manager) and triggers an on-demand Lifecycle Workflow to offboard each of them.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the offboarding user's directReports from Entra ID
    - Identifies admin accounts by their EmployeeID starting with "AA" (Admin Account)
    - Triggers an on-demand Lifecycle Workflow that deletes each admin account (both cloud and on-prem)
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - On-demand Lifecycle Workflow configured for admin account deletion
    - Admin accounts must have EmployeeID starting with "AA"
    - Admin accounts must have the requesting user set as their manager
    - App setting: AdminOffboardingWorkflowId

    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information and directReports
    - LifecycleWorkflows.ReadWrite.All (Application): Trigger on-demand workflows

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
#>

using namespace System.Net

param($Request, $TriggerMetadata)

# Resolve input from the Lifecycle Workflow / Logic App request (body first, then query string)
$UserPrincipalNameOrObjectId = $Request.Body.UserPrincipalNameOrObjectId
if (-not $UserPrincipalNameOrObjectId) {
    $UserPrincipalNameOrObjectId = $Request.Query.UserPrincipalNameOrObjectId
}

if (-not $UserPrincipalNameOrObjectId) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::BadRequest
        Body       = "ERROR: Missing required input 'UserPrincipalNameOrObjectId' in request body or query string."
        Headers    = @{ 'Content-Type' = 'text/plain' }
    })
    return
}

# Configuration - Lifecycle Workflow ID for admin account offboarding (App Setting)
$AdminOffboardingWorkflowId = $env:AdminOffboardingWorkflowId # The workflow ID of the on-demand admin offboarding workflow

# Get access token for Microsoft Graph using managed identity
try {
    $GraphTokenUri = $env:IDENTITY_ENDPOINT + "?resource=https://graph.microsoft.com/&api-version=2019-08-01"
    $ManagedIdentityHeaders = @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER }
    
    $GraphTokenResponse = Invoke-RestMethod -Uri $GraphTokenUri -Method Get -Headers $ManagedIdentityHeaders -ErrorAction Stop
    $GraphAccessToken = $GraphTokenResponse.access_token
    $GraphApiHeaders = @{ 'Authorization' = "Bearer $GraphAccessToken" }
    
    Write-Output "SUCCESS: Authenticated to Microsoft Graph using managed identity"
}
catch {
    Write-Output "ERROR: Failed to authenticate to Microsoft Graph: $($_.Exception.Message)"
    throw
}

# Determine if input is ObjectId (GUID) or UPN and construct URL
if ($UserPrincipalNameOrObjectId -match '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') {
    # Input is ObjectId
    $UserId = $UserPrincipalNameOrObjectId
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserId}?`$select=id,userPrincipalName,displayName"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=id,userPrincipalName,displayName"
}

# Get user information
try {
    $UserInfo = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $UserId = $UserInfo.id
    $UserDisplayName = $UserInfo.displayName
    $UserUPN = $UserInfo.userPrincipalName
    
    Write-Output "INFO: Processing offboarding for user: $UserDisplayName ($UserUPN)"
}
catch {
    Write-Output "ERROR: Failed to retrieve user information: $($_.Exception.Message)"
    throw
}

# Get all directReports (accounts where this user is the manager)
try {
    $DirectReportsApiUrl = "https://graph.microsoft.com/v1.0/users/${UserId}/directReports?`$select=id,userPrincipalName,displayName,employeeId,onPremisesSyncEnabled"
    
    $AllDirectReports = @()
    do {
        $Response = Invoke-RestMethod -Uri $DirectReportsApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
        $AllDirectReports += $Response.value
        $DirectReportsApiUrl = $Response.'@odata.nextLink'
    } while ($null -ne $DirectReportsApiUrl)
    
    Write-Output "INFO: Found $($AllDirectReports.Count) direct reports for user"
}
catch {
    Write-Output "ERROR: Failed to retrieve direct reports: $($_.Exception.Message)"
    throw
}

# Filter for admin accounts (EmployeeID starting with "AA")
$AdminAccounts = $AllDirectReports | Where-Object { $_.employeeId -like "AA*" }

if ($AdminAccounts.Count -eq 0) {
    Write-Output "INFO: No admin accounts found for user $UserDisplayName. No action required."
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::OK
        Body       = "INFO: No admin accounts found for user $UserDisplayName. No action required."
        Headers    = @{ 'Content-Type' = 'text/plain' }
    })
    return
}

Write-Output "INFO: Found $($AdminAccounts.Count) admin account(s) to offboard"

# Trigger the admin offboarding workflow for each admin account
foreach ($AdminAccount in $AdminAccounts) {
    $AdminId = $AdminAccount.id
    $AdminUPN = $AdminAccount.userPrincipalName
    $AdminDisplayName = $AdminAccount.displayName
    $IsOnPrem = $AdminAccount.onPremisesSyncEnabled
    
    $AccountType = if ($IsOnPrem) { "On-Prem" } else { "Cloud" }
    Write-Output "INFO: Processing $AccountType admin account: $AdminDisplayName ($AdminUPN)"
    
    try {
        # Trigger the on-demand workflow for this admin account
        $ActivateWorkflowUri = "https://graph.microsoft.com/v1.0/identityGovernance/lifecycleWorkflows/workflows/$AdminOffboardingWorkflowId/microsoft.graph.identityGovernance.activate"
        
        $ActivateBody = @{
            subjects = @(
                @{
                    id = $AdminId
                }
            )
        } | ConvertTo-Json -Depth 3
        
        $ActivateHeaders = @{
            'Authorization' = "Bearer $GraphAccessToken"
            'Content-Type'  = 'application/json'
        }
        
        Invoke-RestMethod -Uri $ActivateWorkflowUri -Headers $ActivateHeaders -Method Post -Body $ActivateBody -ErrorAction Stop
        
        Write-Output "SUCCESS: Triggered offboarding workflow for admin account: $AdminDisplayName ($AdminUPN)"
    }
    catch {
        Write-Output "ERROR: Failed to trigger workflow for admin account $AdminUPN : $($_.Exception.Message)"
    }
}

Write-Output "INFO: Admin account offboarding workflow triggered for user '$UserDisplayName' ($UserUPN)"

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = "INFO: Admin account offboarding workflow triggered for user '$UserDisplayName' ($UserUPN)"
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
