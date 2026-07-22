<#
.SYNOPSIS
    Removes a user from all distribution groups in Exchange Online.

.DESCRIPTION
    This script removes a specified user from all Exchange Online distribution groups (excludes
    mail-enabled security groups), commonly used during user offboarding to clean up group
    memberships. This is the Azure Functions version of the
    Exchange_Remove-UserFromDistributionGroups runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the current user information from Entra ID
    - Removes the user from all distribution groups in Exchange Online
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - ExchangeOnlineManagement PowerShell module (via requirements.psd1)
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - Exchange Administrator role assigned to the managed identity
    - App setting: ExchangeOrganization

    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID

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

# Exchange Online configuration (App Setting)
$ExchangeOrganization = $env:ExchangeOrganization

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
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}?`$select=userPrincipalName"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=userPrincipalName"
}

try {
    $UserResponse = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $UserPrincipalName = $UserResponse.userPrincipalName
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    throw
}

# Connect to Exchange Online
$MaxRetries = 3
$RetryCount = 0
$Success = $false

do {
    try {
        $RetryCount++
        if ($RetryCount -gt 1) {
            Write-Output "Retry attempt $RetryCount of $MaxRetries for user: $UserPrincipalName"
            Start-Sleep -Seconds 30
        }

        Connect-ExchangeOnline -ManagedIdentity -Organization $ExchangeOrganization -ShowBanner:$false -ErrorAction Stop

        # Remove user from Exchange Online distribution groups only
        try {
            # Get only Exchange Online distribution groups (excludes mail-enabled security groups)
            $AllDistributionGroups = Get-DistributionGroup -ResultSize Unlimited -Filter "RecipientTypeDetails -eq 'MailUniversalDistributionGroup'" -ErrorAction Stop
            $UserGroups = @()
            
            foreach ($Group in $AllDistributionGroups) {
                try {
                    # Check if user is a member of this group
                    $Member = Get-DistributionGroupMember -Identity $Group.Identity -ErrorAction SilentlyContinue | 
                              Where-Object { $_.PrimarySmtpAddress -eq $UserPrincipalName -or $_.UserPrincipalName -eq $UserPrincipalName }
                    
                    if ($Member) {
                        $UserGroups += $Group
                    }
                }
                catch {
                    Write-Output "WARNING: Could not check membership for group $($Group.DisplayName): $($_.Exception.Message)"
                }
            }
            
            if ($UserGroups) {
                $GroupCount = ($UserGroups | Measure-Object).Count
                Write-Output "INFO: Processing $GroupCount Exchange Online distribution group membership(s) for removal..."
                
                $SuccessCount = 0
                $FailureCount = 0
                
                foreach ($Group in $UserGroups) {
                    try {
                        Remove-DistributionGroupMember -Identity $Group.Identity -Member $UserPrincipalName -Confirm:$false -ErrorAction Stop
                        Write-Output "Successfully removed $UserPrincipalName from distribution group: $($Group.DisplayName)"
                        $SuccessCount++
                    }
                    catch {
                        Write-Output "ERROR: Failed to remove $UserPrincipalName from distribution group: $($Group.DisplayName) - $($_.Exception.Message)"
                        $FailureCount++
                    }
                }
                
                Write-Output "SUMMARY: Distribution groups processed - Success: $SuccessCount, Failed: $FailureCount"
                
            } else {
                Write-Output "INFO: User $UserPrincipalName is not a member of any Exchange Online distribution groups - no action required"
            }
        }
        catch {
            Write-Output "ERROR: Failed to process distribution groups for $UserPrincipalName - $($_.Exception.Message)"
            throw
        }

        $Success = $true
    }
    catch {
        Write-Output "ERROR: Attempt $RetryCount failed for user: $UserPrincipalName - $($_.Exception.Message)"
        
        # Ensure Exchange connection is closed on error
        try { 
            if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
                Disconnect-ExchangeOnline -Confirm:$false
            }
        } catch { }
        
        if ($RetryCount -ge $MaxRetries) {
            Write-Output "ERROR: Failed to remove user from distribution groups after $MaxRetries attempts for user: $UserPrincipalName"
            throw
        }
    }
} while (-not $Success -and $RetryCount -lt $MaxRetries)

# Disconnect from Exchange Online
if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
    Disconnect-ExchangeOnline -Confirm:$false
}

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = "SUCCESS: Processed distribution group removal for '$UserPrincipalName'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
