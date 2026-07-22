<#
.SYNOPSIS
    Configures an Out of Office automatic reply for a user mailbox in Exchange Online.

.DESCRIPTION
    This script enables an Out of Office automatic reply (internal and external) on a specified user
    mailbox. This is the Azure Functions version of the Exchange_Set-OutOfOffice runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the current user information (including company name) and their manager from Entra ID
    - Applies a bilingual Danish/English message that points senders to the user's manager
    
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
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}?`$select=userPrincipalName,mail,companyName,displayName"
    $ManagerApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}/manager?`$select=mail,userPrincipalName,displayName"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=userPrincipalName,mail,companyName,displayName"
    $ManagerApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}/manager?`$select=mail,userPrincipalName,displayName"
}

try {
    $UserResponse = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $UserPrincipalName = $UserResponse.userPrincipalName
    $UserCompany = $UserResponse.companyName
    
    Write-Output "SUCCESS: Retrieved user information for $UserPrincipalName - Company: '$UserCompany'"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    throw
}

# Get the user's manager for OOO message
try {
    $ManagerResponse = Invoke-RestMethod -Uri $ManagerApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $ManagerEmail = $ManagerResponse.mail
    $ManagerDisplayName = $ManagerResponse.displayName
    
    if (-not $ManagerEmail -or -not $ManagerDisplayName) {
        throw "Manager email address or display name not found"
    }
    
    Write-Output "SUCCESS: Retrieved manager information - Name: $ManagerDisplayName, Email: $ManagerEmail"
}
catch {
    Write-Output "ERROR: Failed to retrieve user's manager. User may not have a manager assigned in Entra ID: $($_.Exception.Message)"
    throw
}

# Set the current date and create OOO message with manager information
$CurrentDate = Get-Date -Format "dd/MM/yyyy"

# Create Out of Office message with populated variables
$OOOMessage = @"
<html>
<body>
<div style="font-size:13px; font-family:Verdana">
<p>Jeg er pr. $CurrentDate fratrådt $UserCompany. Din e-mail vil derfor automatisk blive videresendt til $ManagerDisplayName ($ManagerEmail) der vil tage hånd om din henvendelse.
</br></p>
</br>
<p>Please be advised that I have left $UserCompany as of $CurrentDate. Your e-mail will therefore automatically be forwarded to $ManagerDisplayName ($ManagerEmail) who will attend to it.</p>
</div>
</body>
</html>
"@


# Connect to Exchange Online and configure Out of Office
Write-Output "INFO: Processing Out of Office configuration for: $UserPrincipalName"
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

        Write-Output "INFO: Connecting to Exchange Online using managed identity..."
        Connect-ExchangeOnline -ManagedIdentity -Organization $ExchangeOrganization -ShowBanner:$false -ErrorAction Stop
        Write-Output "SUCCESS: Connected to Exchange Online using managed identity"

        # Configure Out of Office automatic replies
        Write-Output "INFO: Configuring Out of Office automatic replies for: $UserPrincipalName"
        $OofParameters = @{
            Identity = $UserPrincipalName
            AutoReplyState = "Enabled"
            InternalMessage = $OOOMessage
            ExternalMessage = $OOOMessage
            ExternalAudience = "All"
        }
        
        Set-MailboxAutoReplyConfiguration @OofParameters -ErrorAction Stop
        Write-Output "SUCCESS: Out of Office automatic replies enabled for $UserPrincipalName (starts immediately, continues until manually disabled)"

        $Success = $true
        Write-Output "SUCCESS: Out of Office configuration completed for user: $UserPrincipalName"
        
    } catch {
        Write-Output "ERROR: Attempt $RetryCount failed for user: $UserPrincipalName - $($_.Exception.Message)"
        
        # Ensure Exchange connection is closed on error
        try { 
            if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
                Disconnect-ExchangeOnline -Confirm:$false
            }
        } catch { }
        
        if ($RetryCount -ge $MaxRetries) {
            Write-Output "ERROR: Failed to configure Out of Office after $MaxRetries attempts for user: $UserPrincipalName"
            throw
        }
    }
} while (-not $Success -and $RetryCount -lt $MaxRetries)

# Cleanup connections
try {
    # Disconnect from Exchange Online
    if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
        Disconnect-ExchangeOnline -Confirm:$false
    }
} catch {
    # Ignore cleanup errors
}

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = "SUCCESS: Out of Office reply enabled for '$UserPrincipalName'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
