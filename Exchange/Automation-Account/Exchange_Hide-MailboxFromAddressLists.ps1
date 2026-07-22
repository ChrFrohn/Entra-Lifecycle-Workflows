<#
.SYNOPSIS
    Hides a user mailbox from all address lists in Exchange Online.

.DESCRIPTION
    This script hides a specified user mailbox from all address lists including the Global Address
    List (GAL). This prevents the user from appearing in address book searches while maintaining
    their ability to receive email. Used during user offboarding.
    The script:
    - Retrieves the current user information from Entra ID
    - Hides the mailbox from all address lists in Exchange Online
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user whose mailbox 
    should be hidden from address lists.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\Exchange_Hide-MailboxFromAddressLists.ps1 -UserPrincipalNameOrObjectId "users@christianfrohn.dk"
    Hides users@christianfrohn.dk from all address lists

.EXAMPLE
    .\Exchange_Hide-MailboxFromAddressLists.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Hides mailbox from address lists using the Entra ID Object ID

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - ExchangeOnlineManagement PowerShell module
    - Azure Automation account with System-Assigned Managed Identity
    - Exchange Administrator role assigned to the managed identity
    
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
$ExchangeOrganization = ""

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
    Exit 1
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

        # Hide mailbox from address lists
        try {
            # Check current state
            $CurrentMailbox = Get-Mailbox -Identity $UserPrincipalName -ErrorAction Stop
            
            if ($CurrentMailbox.HiddenFromAddressListsEnabled -eq $true) {
                Write-Output "SUCCESS: Mailbox $UserPrincipalName is already hidden from address lists - no action required"
            } else {
                # Hide the mailbox from address lists
                Set-Mailbox -Identity $UserPrincipalName -HiddenFromAddressListsEnabled $true -ErrorAction Stop
                Write-Output "SUCCESS: Mailbox $UserPrincipalName has been hidden from all address lists"
            }
        }
        catch {
            Write-Output "ERROR: Failed to hide mailbox $UserPrincipalName from address lists - $($_.Exception.Message)"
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
            Write-Output "ERROR: Failed to hide mailbox from address lists after $MaxRetries attempts for user: $UserPrincipalName"
            Exit 1
        }
    }
} while (-not $Success -and $RetryCount -lt $MaxRetries)

# Disconnect from Exchange Online
if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
    Disconnect-ExchangeOnline -Confirm:$false
}