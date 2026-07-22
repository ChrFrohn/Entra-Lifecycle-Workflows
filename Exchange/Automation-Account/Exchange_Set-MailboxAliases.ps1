<#
.SYNOPSIS
    Adds configured secondary SMTP aliases to a user mailbox in Exchange Online as a Lifecycle Workflows custom extension task.

.DESCRIPTION
    This script adds secondary SMTP aliases to a user mailbox in Exchange Online. It is designed
    for Entra ID Governance Lifecycle Workflows custom extension tasks.
    The script:
    - Retrieves the current user information from Entra ID (UPN or Object ID input)
    - Derives a consistent alias local-part from the user's mailNickname (falling back to the UPN local-part)
    - Adds only missing aliases for the configured alias domains in Exchange Online
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\Exchange_Set-MailboxAliases.ps1 -UserPrincipalNameOrObjectId "user@christianfrohn.dk"
    Adds configured alias domains for user@christianfrohn.dk if they do not already exist.

.EXAMPLE
    .\Exchange_Set-MailboxAliases.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Performs the same alias operation using Object ID.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - Azure Automation account with System-Assigned Managed Identity
    - ExchangeOnlineManagement PowerShell module installed in Automation Account
    - Office 365 Exchange Online application permission: Exchange.ManageAsApp (admin consent granted)
    - Exchange Administrator role assigned to the managed identity
    - Verified domains configured in Microsoft 365 for alias domains

    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
#>

param (
    [Parameter(Mandatory = $true)]
    [string]$UserPrincipalNameOrObjectId
)

# Exchange Online configuration
$ExchangeOrganization = "" # Sample: "christianfrohn.onmicrosoft.com"

# Alias domains to add as secondary smtp aliases
$AdditionalAliasDomains = @(
    "",
    ""
) # Sample: "howtogettherefromhere.dk", "howtogettherefromhere.com"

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
    Exit 1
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
    Exit 1
}

# Validate configuration
$ConfiguredDomains = @()
Foreach ($Domain in $AdditionalAliasDomains) {
    if (-not [string]::IsNullOrWhiteSpace($Domain)) {
        $ConfiguredDomains += $Domain.Trim().ToLower()
    }
}

if ($ConfiguredDomains.Count -eq 0) {
    Write-Output "ERROR: No alias domains configured. Update the AdditionalAliasDomains array in the script."
    Exit 1
}

if ([string]::IsNullOrWhiteSpace($ExchangeOrganization)) {
    Write-Output "ERROR: ExchangeOrganization is not configured."
    Exit 1
}

# Derive alias local-part from MailNickname first, then UPN fallback
if (-not [string]::IsNullOrWhiteSpace($MailNickname)) {
    $AliasLocalPart = $MailNickname.Trim().ToLower()
} else {
    $AliasLocalPart = ($UserPrincipalName -split '@')[0].Trim().ToLower()
}

if ([string]::IsNullOrWhiteSpace($AliasLocalPart)) {
    Write-Output "ERROR: Could not derive alias local-part from user data."
    Exit 1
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
            Exit 1
        }
    }
} while (-not $Success -and $RetryCount -lt $MaxRetries)

# Disconnect from Exchange Online
if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
    Disconnect-ExchangeOnline -Confirm:$false
}