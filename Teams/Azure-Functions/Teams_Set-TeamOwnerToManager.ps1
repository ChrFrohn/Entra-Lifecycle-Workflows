<#
.SYNOPSIS
    Transfers ownership of Teams where a leaving user is the last owner to their manager.

.DESCRIPTION
    This script finds every team where the leaving user is the only owner, makes the user's manager an
    owner, and then removes the leaving user from the team. Teams that have other owners are not changed.
    This is the Azure Functions version of the Teams_Set-TeamOwnerToManager runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the leaving user and the teams they are a member of from Microsoft Graph
    - Identifies the teams where the leaving user is the last owner
    - Retrieves the user's manager from Entra ID
    - Adds the manager as owner, or promotes the manager if they are already a member of the team
    - Removes the leaving user from the team once the manager is confirmed as owner
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - Users must have a manager configured in Entra ID
    - Must run before workflow tasks that remove the user from teams or groups, or delete the user
    - Recommended to run before workflow tasks that remove licenses

    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information and manager from Entra ID
    - Team.ReadBasic.All (Application): List the teams the leaving user is a member of
    - TeamMember.ReadWrite.All (Application): Read, add, promote and remove team members and owners

    Limitations:
    - Private and shared channel ownership is not transferred to the manager. Teams promotes another channel
      member instead, but a shared channel with no other members from your organization is left without an owner

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
    https://learn.microsoft.com/en-us/graph/api/team-post-members
    https://learn.microsoft.com/en-us/graph/api/team-update-members
    https://learn.microsoft.com/en-us/microsoftteams/private-channels
    https://learn.microsoft.com/en-us/microsoftteams/shared-channels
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
    $UserIdentifier = $UserPrincipalNameOrObjectId
} else {
    # Input is UPN - URL encode it
    $UserIdentifier = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
}

$UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserIdentifier}?`$select=id,userPrincipalName"

try {
    $UserResponse = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $UserId = $UserResponse.id
    $UserPrincipalName = $UserResponse.userPrincipalName
    
    Write-Output "SUCCESS: Retrieved user information for $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    throw
}

# Get all teams the user is a member of
$AllTeams = @()
$TeamsApiUrl = "https://graph.microsoft.com/v1.0/users/${UserId}/joinedTeams"

try {
    do {
        $TeamsResponse = Invoke-RestMethod -Uri $TeamsApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
        $AllTeams += $TeamsResponse.value
        $TeamsApiUrl = $TeamsResponse.'@odata.nextLink'
    } while ($null -ne $TeamsApiUrl)
    
    Write-Output "INFO: $UserPrincipalName is a member of $($AllTeams.Count) teams"
}
catch {
    Write-Output "ERROR: Failed to retrieve teams for ${UserPrincipalName}: $($_.Exception.Message)"
    throw
}

# Keep only teams where the leaving user is the last owner
$TeamsToTransfer = @()
$TransferredCount = 0
$FailedCount = 0

foreach ($Team in $AllTeams) {
    try {
        $TeamMembers = @()
        $MembersApiUrl = "https://graph.microsoft.com/v1.0/teams/$($Team.id)/members?`$top=999"
        
        do {
            $MembersResponse = Invoke-RestMethod -Uri $MembersApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
            $TeamMembers += $MembersResponse.value
            $MembersApiUrl = $MembersResponse.'@odata.nextLink'
        } while ($null -ne $MembersApiUrl)
        
        $TeamOwners = @($TeamMembers | Where-Object { $_.roles -contains 'owner' })
        
        if ($TeamOwners.userId -notcontains $UserId) { continue }
        
        if ($TeamOwners.Count -gt 1) {
            Write-Output "INFO: Team '$($Team.displayName)' has other owners. No transfer needed."
            continue
        }
        
        $TeamsToTransfer += [PSCustomObject]@{
            Id               = $Team.id
            DisplayName      = $Team.displayName
            UserMembershipId = $TeamOwners[0].id
            Members          = $TeamMembers
        }
    }
    catch {
        $FailedCount++
        Write-Output "ERROR: Failed to retrieve members of team '$($Team.displayName)': $($_.Exception.Message)"
    }
}

if ($TeamsToTransfer.Count -eq 0) {
    if ($FailedCount -gt 0) {
        Write-Output "ERROR: $FailedCount teams could not be checked for user: $UserPrincipalName"
        Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
            StatusCode = [HttpStatusCode]::InternalServerError
            Body       = "ERROR: $FailedCount teams could not be checked for user '$UserPrincipalName'."
            Headers    = @{ 'Content-Type' = 'text/plain' }
        })
        return
    }
    
    Write-Output "INFO: $UserPrincipalName is not the last owner of any teams. Nothing to transfer."
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::OK
        Body       = "INFO: '$UserPrincipalName' is not the last owner of any teams. Nothing to transfer."
        Headers    = @{ 'Content-Type' = 'text/plain' }
    })
    return
}

Write-Output "INFO: $UserPrincipalName is the last owner of $($TeamsToTransfer.Count) teams"

# Get the user's manager
try {
    $ManagerApiUrl = "https://graph.microsoft.com/v1.0/users/${UserId}/manager?`$select=id,userPrincipalName"
    $ManagerResponse = Invoke-RestMethod -Uri $ManagerApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $ManagerId = $ManagerResponse.id
    $ManagerUserPrincipalName = $ManagerResponse.userPrincipalName
    
    Write-Output "SUCCESS: Retrieved manager information - New owner: $ManagerUserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user's manager. User may not have a manager assigned in Entra ID: $($_.Exception.Message)"
    throw
}

# Transfer ownership to the manager and remove the leaving user
foreach ($Team in $TeamsToTransfer) {
    $TeamMembersApiUrl = "https://graph.microsoft.com/v1.0/teams/$($Team.Id)/members"
    
    try {
        $ManagerMembership = $Team.Members | Where-Object { $_.userId -eq $ManagerId } | Select-Object -First 1
        
        $OwnerBody = @{
            '@odata.type' = '#microsoft.graph.aadUserConversationMember'
            roles         = @('owner')
        }
        
        if ($ManagerMembership) {
            Invoke-RestMethod -Uri "$TeamMembersApiUrl/$($ManagerMembership.id)" -Headers $GraphApiHeaders -Method Patch -Body ($OwnerBody | ConvertTo-Json) -ContentType 'application/json' -ErrorAction Stop | Out-Null
        } else {
            $OwnerBody['user@odata.bind'] = "https://graph.microsoft.com/v1.0/users('$ManagerId')"
            Invoke-RestMethod -Uri $TeamMembersApiUrl -Headers $GraphApiHeaders -Method Post -Body ($OwnerBody | ConvertTo-Json) -ContentType 'application/json' -ErrorAction Stop | Out-Null
        }
        
        # Membership changes can take time to show up, so confirm the new owner before removing the last one
        $ManagerIsOwner = $false
        $MaxChecks = 6
        $CheckCount = 0
        $ManagerMembershipApiUrl = "${TeamMembersApiUrl}?`$filter=(microsoft.graph.aadUserConversationMember/userId eq '$ManagerId')"
        
        do {
            $CheckCount++
            Start-Sleep -Seconds 5
            $ConfirmResponse = Invoke-RestMethod -Uri $ManagerMembershipApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
            $ManagerIsOwner = @($ConfirmResponse.value | Where-Object { $_.roles -contains 'owner' }).Count -gt 0
        } while (-not $ManagerIsOwner -and $CheckCount -lt $MaxChecks)
        
        if (-not $ManagerIsOwner) {
            throw "Manager could not be confirmed as owner. $UserPrincipalName was not removed from the team"
        }
        
        Write-Output "SUCCESS: $ManagerUserPrincipalName is now owner of team '$($Team.DisplayName)'"
        
        # Teams can reject or only partly complete the removal shortly after an ownership change
        $UserRemoved = $false
        $MaxRetries = 4
        $RetryCount = 0
        
        do {
            try {
                $RetryCount++
                Invoke-RestMethod -Uri "$TeamMembersApiUrl/$($Team.UserMembershipId)" -Headers $GraphApiHeaders -Method Delete -ErrorAction Stop | Out-Null
                $UserRemoved = $true
            }
            catch {
                if ($RetryCount -gt 1 -and [int]$_.Exception.Response.StatusCode -eq 404) {
                    $UserRemoved = $true
                } elseif ($RetryCount -ge $MaxRetries) {
                    throw
                } else {
                    Write-Output "WARNING: Attempt $RetryCount to remove $UserPrincipalName from team '$($Team.DisplayName)' failed. Retrying in 20 seconds: $($_.Exception.Message)"
                    Start-Sleep -Seconds 20
                }
            }
        } while (-not $UserRemoved)
        
        $TransferredCount++
        Write-Output "SUCCESS: Removed $UserPrincipalName from team '$($Team.DisplayName)'"
    }
    catch {
        $FailedCount++
        Write-Output "ERROR: Failed to transfer ownership of team '$($Team.DisplayName)': $($_.Exception.Message)"
    }
}

if ($FailedCount -gt 0) {
    Write-Output "ERROR: Team ownership transfer completed with errors for user: $UserPrincipalName - Transferred: $TransferredCount, Failed: $FailedCount"
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::InternalServerError
        Body       = "ERROR: Team ownership transfer from '$UserPrincipalName' to manager '$ManagerUserPrincipalName' completed with errors. Transferred: $TransferredCount, Failed: $FailedCount."
        Headers    = @{ 'Content-Type' = 'text/plain' }
    })
    return
}

Write-Output "SUCCESS: Team ownership transfer completed for user: $UserPrincipalName - Transferred: $TransferredCount"

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = "SUCCESS: Transferred ownership of $TransferredCount teams from '$UserPrincipalName' to manager '$ManagerUserPrincipalName'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
