<#
.SYNOPSIS
    Configures email forwarding for a user mailbox to their manager in Exchange Online.

.DESCRIPTION
    This script automatically configures email forwarding for a specified user mailbox to their
    direct manager's email address. This is the Azure Functions version of the
    Exchange_Set-MailForwarding runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the current user information and their manager from Entra ID
    - Configures mail forwarding to the manager's email address (internal or external)
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - ExchangeOnlineManagement PowerShell module (via requirements.psd1)
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - Exchange Administrator role assigned to the managed identity
    - Microsoft Graph API permissions: User.Read.All assigned to the managed identity
    - Users must have a manager configured in Entra ID
    - App setting: ExchangeOrganization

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

# DeliverToMailboxAndForward is always set to true to preserve original mailbox functionality
$DeliverToMailboxAndForward = $true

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
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}?`$select=userPrincipalName,mail"
    $ManagerApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}/manager?`$select=mail,userPrincipalName"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=userPrincipalName,mail"
    $ManagerApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}/manager?`$select=mail,userPrincipalName"
}

try {
    $UserResponse = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $UserPrincipalName = $UserResponse.userPrincipalName
    
    Write-Output "SUCCESS: Retrieved user information for $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    throw
}

# Get the user's manager
try {
    $ManagerResponse = Invoke-RestMethod -Uri $ManagerApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $ManagerEmail = $ManagerResponse.mail
    $ManagerUPN = $ManagerResponse.userPrincipalName
    
    if (-not $ManagerEmail) {
        throw "Manager email address not found"
    }
    
    Write-Output "SUCCESS: Retrieved manager information - Email: $ManagerEmail, UPN: $ManagerUPN"
}
catch {
    Write-Output "ERROR: Failed to retrieve user's manager. User may not have a manager assigned in Entra ID: $($_.Exception.Message)"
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

        # Connect to Exchange Online
        Connect-ExchangeOnline -ManagedIdentity -Organization $ExchangeOrganization -ShowBanner:$false -ErrorAction Stop

        # Configure mail forwarding to manager
        try {
            # Check if manager's email address is external (contains @ and not in current domain)
            if ($ManagerEmail -match '@' -and -not ($ManagerEmail -like "*$($ExchangeOrganization)*")) {
                # External forwarding - use ForwardingSmtpAddress
                Set-Mailbox -Identity $UserPrincipalName -ForwardingSmtpAddress $ManagerEmail -DeliverToMailboxAndForward $DeliverToMailboxAndForward -ErrorAction Stop
            } else {
                # Internal forwarding - use ForwardingAddress (requires manager UPN for internal recipients)
                $ForwardingTarget = if ($ManagerUPN) { $ManagerUPN } else { $ManagerEmail }
                Set-Mailbox -Identity $UserPrincipalName -ForwardingAddress $ForwardingTarget -DeliverToMailboxAndForward $DeliverToMailboxAndForward -ErrorAction Stop
            }
            
            $ForwardingType = "with copy to original mailbox"
            Write-Output "SUCCESS: Mail forwarding configured for $UserPrincipalName to manager $ManagerEmail $ForwardingType"
        }
        catch {
            Write-Output "ERROR: Failed to configure mail forwarding for $UserPrincipalName to manager $ManagerEmail - $($_.Exception.Message)"
            throw
        }

        $Success = $true
        Write-Output "SUCCESS: Mail forwarding configuration completed for user: $UserPrincipalName"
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
            Write-Output "ERROR: Failed to configure mail forwarding after $MaxRetries attempts for user: $UserPrincipalName"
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
    Body       = "SUCCESS: Mail forwarding configured for '$UserPrincipalName' to manager '$ManagerEmail'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
