<#
.SYNOPSIS
    Creates Exchange Online mailbox for a specified user in Exchange Hybrid environment.

.DESCRIPTION
    This script creates an Exchange Online mailbox for a specified user by enabling the remote mailbox
    in the on-premises Exchange environment, provisioning cloud mailboxes while maintaining
    on-premises directory synchronization.
    The script:
    - Retrieves the current user information from Entra ID
    - Enables the remote mailbox for the user via on-premises Exchange Hybrid PowerShell management
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user to create the mailbox for.
    Example: "user@domain.com" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\Exchange_New-Mailbox.ps1 -UserPrincipalNameOrObjectId "cfp@domain.com"
    Creates Exchange Online mailbox for cfp@domain.com using UPN

.EXAMPLE
    .\Exchange_New-Mailbox.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Creates Exchange Online mailbox for the user specified by Entra ID Object ID

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - Exchange Management Shell PowerShell module
    - Azure Automation account with System-Assigned Managed Identity
    - Exchange Hybrid Environment configured
    - Hybrid Worker with access to on-premises Exchange
    
    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$UserPrincipalNameOrObjectId
)

# Configuration variables
$PrimarySmtpDomain = "" # Sample: "domain.com"
$RemoteRoutingDomain = "" # Sample: "domain.mail.onmicrosoft.com"

Write-Output "Starting Exchange mailbox creation process for user: $UserPrincipalNameOrObjectId"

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
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}?`$select=displayName,userPrincipalName"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=displayName,userPrincipalName"
}

try {
    $UserResponse = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $DisplayName = $UserResponse.displayName
    $UserPrincipalName = $UserResponse.userPrincipalName
    $UserName = $UserPrincipalName.Split("@")[0].ToLower()
    
    Write-Output "SUCCESS: Retrieved user information for $DisplayName ($UserPrincipalName)"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    Exit 1
}

# Load Exchange PowerShell snap-ins for hybrid management
Write-Output "Loading Exchange management snap-ins for hybrid environment"
try {
    Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop
    Add-PSSnapin Microsoft.Exchange.Management.PowerShell.RecipientManagement -ErrorAction Stop
    Write-Output "SUCCESS: Exchange snap-ins loaded successfully"
}
catch {
    Write-Output "ERROR: Failed to load Exchange snap-ins: $($_.Exception.Message)"
    Exit 1
}

# Check if user already has a remote mailbox
Write-Output "Checking if user already has a remote mailbox"
try {
    $ExistingMailbox = Get-RemoteMailbox -Identity $UserPrincipalName -ErrorAction Stop
    Write-Output "SUCCESS: User $UserPrincipalName already has a remote mailbox: $($ExistingMailbox.Alias)"
    $MailboxCreated = $false
}
catch {
    Write-Output "INFO: User doesn't have a remote mailbox, proceeding with creation"
    
    # User doesn't have a mailbox, proceed with creation
    try {
        Write-Output "Creating remote mailbox for user: $DisplayName"
        Enable-RemoteMailbox $DisplayName -alias $UserName -PrimarySmtpAddress "$UserName@$PrimarySmtpDomain" -RemoteRoutingAddress "$UserName@$RemoteRoutingDomain"
        Write-Output "SUCCESS: Remote mailbox created successfully for user: $UserPrincipalName"
        $MailboxCreated = $true
    }
    catch {
        Write-Output "ERROR: Failed to create remote mailbox for user $UserPrincipalName : $($_.Exception.Message)"
        Exit 1
    }
}

if ($MailboxCreated) {
    Write-Output "SUCCESS: Exchange mailbox creation process completed successfully for user: $UserPrincipalName"
} else {
    Write-Output "SUCCESS: Exchange mailbox already exists for user: $UserPrincipalName"
}
