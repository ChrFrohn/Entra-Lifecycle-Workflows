<#
.SYNOPSIS
    Removes all inbox rules for a specified user mailbox in Exchange Online.

.DESCRIPTION
    This script removes all inbox rules from a specified user mailbox in Exchange Online. This is
    commonly used during user offboarding to clean up any personal email rules that might interfere
    with mail forwarding or other administrative processes.
    The script:
    - Retrieves the current user information from Entra ID
    - Removes all inbox rules from the user's mailbox in Exchange Online
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user whose inbox rules 
    should be removed.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\Exchange_Remove-InboxRules.ps1 -UserPrincipalNameOrObjectId "user@christianfrohn.dk"
    Removes all inbox rules for user@christianfrohn.dk

.EXAMPLE
    .\Exchange_Remove-InboxRules.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Removes all inbox rules using the Entra ID Object ID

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

        # Remove all inbox rules
        try {
            $InboxRules = Get-InboxRule -Mailbox $UserPrincipalName -ErrorAction Stop
            
            if ($InboxRules) {
                $RuleCount = ($InboxRules | Measure-Object).Count
                
                # Remove all inbox rules
                $InboxRules | Remove-InboxRule -Confirm:$false -Force -ErrorAction Stop
                
                Write-Output "SUCCESS: Removed $RuleCount inbox rule(s) for $UserPrincipalName"
            } else {
                Write-Output "SUCCESS: No inbox rules found for $UserPrincipalName - no action required"
            }
        }
        catch {
            Write-Output "ERROR: Failed to remove inbox rules for $UserPrincipalName - $($_.Exception.Message)"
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
            Write-Output "ERROR: Failed to remove inbox rules after $MaxRetries attempts for user: $UserPrincipalName"
            Exit 1
        }
    }
} while (-not $Success -and $RetryCount -lt $MaxRetries)

# Disconnect from Exchange Online
if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
    Disconnect-ExchangeOnline -Confirm:$false
}
