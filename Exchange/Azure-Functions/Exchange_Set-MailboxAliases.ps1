<#
.SYNOPSIS
    Adds secondary SMTP aliases to a user mailbox in Exchange Online.

.DESCRIPTION
    This script adds secondary SMTP aliases to a specified user mailbox for one or more additional
    alias domains. This is the Azure Functions version of the Exchange_Set-MailboxAliases runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the current user information from Entra ID
    - Derives the alias local-part from the user's mailNickname (falling back to the UPN local-part)
    - Adds only missing aliases for the domains in the AdditionalAliasDomains App Setting (comma or semicolon separated)
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - ExchangeOnlineManagement PowerShell module (via requirements.psd1)
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - Exchange Administrator role assigned to the managed identity
    - App settings: ExchangeOrganization, AdditionalAliasDomains (comma/semicolon separated)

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
$ExchangeOrganization = $env:ExchangeOrganization # Sample: "christianfrohn.onmicrosoft.com"

# Alias domains to add as secondary smtp aliases (App Setting, comma or semicolon separated)
$AdditionalAliasDomains = @()
if ($env:AdditionalAliasDomains) {
    $AdditionalAliasDomains = $env:AdditionalAliasDomains -split '[,;]'
} # Sample app setting value: "howtogettherefromhere.dk,howtogettherefromhere.com"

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
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}?`$select=userPrincipalName,mail,mailNickname"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=userPrincipalName,mail,mailNickname"
}

try {
    $UserResponse = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $UserPrincipalName = $UserResponse.userPrincipalName
    $UserMail = $UserResponse.mail
    $MailNickname = $UserResponse.mailNickname

    Write-Output "SUCCESS: Retrieved user information for $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    throw
}

# Validate configuration
$ConfiguredDomains = @()
Foreach ($Domain in $AdditionalAliasDomains) {
    if (-not [string]::IsNullOrWhiteSpace($Domain)) {
        $ConfiguredDomains += $Domain.Trim().ToLower()
    }
}

if ($ConfiguredDomains.Count -eq 0) {
    Write-Output "ERROR: No alias domains configured. Update the AdditionalAliasDomains app setting."
    throw "No alias domains configured."
}

if ([string]::IsNullOrWhiteSpace($ExchangeOrganization)) {
    Write-Output "ERROR: ExchangeOrganization is not configured."
    throw "ExchangeOrganization is not configured."
}

# Derive alias local-part from MailNickname first, then UPN fallback
if (-not [string]::IsNullOrWhiteSpace($MailNickname)) {
    $AliasLocalPart = $MailNickname.Trim().ToLower()
} else {
    $AliasLocalPart = ($UserPrincipalName -split '@')[0].Trim().ToLower()
}

if ([string]::IsNullOrWhiteSpace($AliasLocalPart)) {
    Write-Output "ERROR: Could not derive alias local-part from user data."
    throw "Could not derive alias local-part from user data."
}

$TargetAliases = @()
Foreach ($Domain in $ConfiguredDomains) {
    $TargetAliases += ("{0}@{1}" -f $AliasLocalPart, $Domain)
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

        Connect-ExchangeOnline -ManagedIdentity -Organization $ExchangeOrganization -ShowBanner:$false -ErrorAction Stop

        $Mailbox = Get-Mailbox -Identity $UserPrincipalName -ErrorAction Stop
        $CurrentAddresses = @()
        Foreach ($Address in $Mailbox.EmailAddresses) {
            $CurrentAddresses += $Address.ToString().ToLower()
        }

        $AliasesToAdd = @()
        Foreach ($Alias in $TargetAliases) {
            $NormalizedPrimary = ("smtp:{0}" -f $Alias).ToLower()
            if ($CurrentAddresses -contains $NormalizedPrimary) {
                Write-Output "INFO: Alias already exists for $UserPrincipalName $Alias"
            } else {
                # Avoid adding alias that is already the primary SMTP in different casing
                if ($UserMail -and $Alias.ToLower() -eq $UserMail.ToLower()) {
                    Write-Output "INFO: Skipping alias identical to primary mail address: $Alias"
                } else {
                    $AliasesToAdd += $Alias
                }
            }
        }

        if ($AliasesToAdd.Count -gt 0) {
            $AddedAliases = @()
            Foreach ($Alias in $AliasesToAdd) {
                try {
                    Set-Mailbox -Identity $UserPrincipalName -EmailAddresses @{ add = $Alias } -ErrorAction Stop
                    $AddedAliases += $Alias
                    Write-Output "SUCCESS: Added alias $Alias for $UserPrincipalName"
                }
                catch {
                    Write-Output "WARNING: Skipped alias $Alias - $($_.Exception.Message)"
                }
            }

            if ($AddedAliases.Count -gt 0) {
                Write-Output ("SUCCESS: Added {0} alias(es) for {1}: {2}" -f $AddedAliases.Count, $UserPrincipalName, ($AddedAliases -join ', '))
            }
        } else {
            Write-Output "INFO: No new aliases to add for $UserPrincipalName"
        }

        $Success = $true
        Write-Output "SUCCESS: Alias configuration completed for user: $UserPrincipalName"
    }
    catch {
        Write-Output "ERROR: Attempt $RetryCount failed for user: $UserPrincipalName - $($_.Exception.Message)"

        # Cleanup connection on error
        try {
            if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
                Disconnect-ExchangeOnline -Confirm:$false
            }
        } catch { }

        if ($RetryCount -ge $MaxRetries) {
            Write-Output "ERROR: Failed to configure aliases after $MaxRetries attempts for user: $UserPrincipalName"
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
    Body       = "SUCCESS: Alias configuration completed for '$UserPrincipalName'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
