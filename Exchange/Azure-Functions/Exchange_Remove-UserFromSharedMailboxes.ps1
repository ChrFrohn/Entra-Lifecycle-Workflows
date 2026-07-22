<#
.SYNOPSIS
    Removes a user's permissions from all shared mailboxes in Exchange Online.

.DESCRIPTION
    This script removes a specified user's FullAccess, SendAs and SendOnBehalf permissions from all
    shared mailboxes, commonly used during user offboarding. This is the Azure Functions version of
    the Exchange_Remove-UserFromSharedMailboxes runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the current user information from Entra ID
    - Removes FullAccess, SendAs, and SendOnBehalf permissions from all shared mailboxes
    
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
    Write-Output "Processing user: $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    throw
}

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

        # Connect to Exchange Online using Managed Identity
        Connect-ExchangeOnline -ManagedIdentity -Organization $ExchangeOrganization -ShowBanner:$false -ErrorAction Stop

        # Get shared mailboxes only
        $AllMailboxes = Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails SharedMailbox -PropertySets Minimum
        
        # Check each shared mailbox for the user's permissions
        foreach ($Mailbox in $AllMailboxes) {
            try {
                # Check for FullAccess and other mailbox permissions
                $MailboxPermissions = Get-EXOMailboxPermission -Identity $Mailbox.UserPrincipalName -User $UserPrincipalName -ErrorAction SilentlyContinue | Where-Object { $_.IsInherited -eq $false -and $_.Deny -eq $false }
                
                if ($MailboxPermissions) {                    
                    foreach ($Permission in $MailboxPermissions) {
                        try {
                            Remove-MailboxPermission -Identity $Mailbox.UserPrincipalName -User $UserPrincipalName -AccessRights $Permission.AccessRights -Confirm:$false -ErrorAction Stop
                            Write-Output "SUCCESS: Removed $($Permission.AccessRights -join ', ') permission from $($Mailbox.UserPrincipalName) for user $UserPrincipalName" 
                        } catch {
                            Write-Output "ERROR: Failed to remove mailbox permission from $($Mailbox.UserPrincipalName): $($_.Exception.Message)"
                        }
                    }
                }
                
                # Check for SendAs permissions
                $SendAsPermissions = Get-EXORecipientPermission -Identity $Mailbox.UserPrincipalName -Trustee $UserPrincipalName -ErrorAction SilentlyContinue
                if ($SendAsPermissions) {                    
                    foreach ($SendAsPermission in $SendAsPermissions) {
                        try {
                            Remove-RecipientPermission -Identity $Mailbox.UserPrincipalName -AccessRights SendAs -Trustee $UserPrincipalName -Confirm:$false -ErrorAction Stop
                            Write-Output "SUCCESS: Removed SendAs permission from $($Mailbox.UserPrincipalName) for user $UserPrincipalName"
                        } catch {
                            Write-Output "ERROR: Failed to remove SendAs permission from $($Mailbox.UserPrincipalName): $($_.Exception.Message)"
                        }
                    }
                }
                
                # Check for SendOnBehalf permissions
                $MailboxDetails = Get-EXOMailbox -Identity $Mailbox.UserPrincipalName -PropertySets GrantSendOnBehalfTo
                if ($MailboxDetails.GrantSendOnBehalfTo -contains $UserPrincipalName) {
                    try {
                        # Remove the user from GrantSendOnBehalfTo list
                        $UpdatedGrantSendOnBehalfTo = $MailboxDetails.GrantSendOnBehalfTo | Where-Object { $_ -ne $UserPrincipalName }
                        Set-Mailbox -Identity $Mailbox.UserPrincipalName -GrantSendOnBehalfTo $UpdatedGrantSendOnBehalfTo -ErrorAction Stop
                        Write-Output "SUCCESS: Removed SendOnBehalf permission from $($Mailbox.UserPrincipalName) for user $UserPrincipalName"
                    } catch {
                        Write-Output "ERROR: Failed to remove SendOnBehalf permission from $($Mailbox.UserPrincipalName): $($_.Exception.Message)"
                    }
                }
                
            } catch {
                # Silently continue if mailbox can't be checked (e.g., access denied, mailbox deleted, etc.)
                # Write-Output "WARNING: Could not check permissions on $($Mailbox.UserPrincipalName): $($_.Exception.Message)"
            }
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
            Write-Output "ERROR: Failed to complete shared mailbox permissions removal after $MaxRetries attempts for user: $UserPrincipalName"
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
    Body       = "SUCCESS: Shared mailbox permissions removed for '$UserPrincipalName'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
