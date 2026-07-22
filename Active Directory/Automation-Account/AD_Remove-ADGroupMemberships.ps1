<#
.SYNOPSIS
    Removes a user from all Active Directory groups except Domain Users during off-boarding.

.DESCRIPTION
    This script removes a specified user from all Active Directory groups except the "Domain Users" group.
    Typically used during off-boarding processes to ensure users lose all group-based access while
    maintaining basic domain membership.
    The script:
    - Retrieves the current user information from Entra ID
    - Removes the user from all AD groups except "Domain Users"
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user to remove from AD groups.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\AD_Remove-ADGroupMemberships.ps1 -UserPrincipalNameOrObjectId "user@christianfrohn.dk"
    Removes the user from all AD groups except Domain Users

.EXAMPLE
    .\AD_Remove-ADGroupMemberships.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Removes the user from all AD groups except Domain Users using Object ID

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - ActiveDirectory PowerShell module
    - Azure Automation account with System-Assigned Managed Identity
    - Hybrid Worker with access to on-premises Active Directory
    - Key Vault access for on-premises AD service account credentials
    - Managed Identity with Key Vault Secrets User (RBAC) role
    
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

# Azure Key Vault configuration
$KeyVaultName = ""
$ADUsernameSecretName = ""
$ADPasswordSecretName = ""
$ADDomain = ""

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
    
    Write-Output "SUCCESS: Retrieved user information for $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    Exit 1
}

# Extract SamAccountName from UPN
$SamAccountName = $UserPrincipalName.Split("@")[0].ToUpper()

# Get Key Vault access token using managed identity
try {
    $KVTokenUri = $env:IDENTITY_ENDPOINT + "?resource=https://vault.azure.net/&api-version=2019-08-01"
    $KVTokenResponse = Invoke-RestMethod -Uri $KVTokenUri -Method Get -Headers $ManagedIdentityHeaders -ErrorAction Stop
    $KVAccessToken = $KVTokenResponse.access_token
    $KVHeaders = @{ 'Authorization' = "Bearer $KVAccessToken" }
    
    Write-Output "SUCCESS: Key Vault access token acquired"
}
catch {
    Write-Output "ERROR: Failed to acquire Key Vault access token: $($_.Exception.Message)"
    Exit 1
}

# Get secrets from Key Vault using REST API
try {
    $ADUsernameUri = "https://${KeyVaultName}.vault.azure.net/secrets/${ADUsernameSecretName}?api-version=7.0"
    $ADPasswordUri = "https://${KeyVaultName}.vault.azure.net/secrets/${ADPasswordSecretName}?api-version=7.0"
    
    $ADUsernameResponse = Invoke-RestMethod -Uri $ADUsernameUri -Headers $KVHeaders -Method Get -ErrorAction Stop
    $ADPasswordResponse = Invoke-RestMethod -Uri $ADPasswordUri -Headers $KVHeaders -Method Get -ErrorAction Stop
    
    $ADUsername = $ADUsernameResponse.value
    $ADPassword = $ADPasswordResponse.value
    
    Write-Output "SUCCESS: Retrieved AD credentials from Key Vault"
}
catch {
    Write-Output "ERROR: Failed to retrieve credentials from Key Vault: $($_.Exception.Message)"
    Exit 1
}

# Create AD credentials with proper domain format
$UserAdmin = "$ADDomain\$ADUsername"
$SecurePassword = ConvertTo-SecureString -String $ADPassword -AsPlainText -Force
$Credential = New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $UserAdmin, $SecurePassword

# Main execution
try {
    # Get the user object
    $User = Get-ADUser -Identity $SamAccountName -Credential $Credential -ErrorAction Stop
    Write-Output "SUCCESS: Retrieved user object for '$($User.SamAccountName)'"

    # Get all groups the user is a member of
    $UserGroups = Get-ADPrincipalGroupMembership -Identity $User.SamAccountName -Credential $Credential -ErrorAction Stop
    Write-Output "SUCCESS: Retrieved group memberships for user '$($User.SamAccountName)'"
    
    if ($UserGroups -and $UserGroups.Count -gt 0) {
        Write-Output "INFO: Processing group memberships for user '$($User.SamAccountName)'"
        
        # Iterate over each group
        foreach ($Group in $UserGroups) {
            try {
                # Get the group details
                $GroupDetails = Get-ADGroup -Identity $Group -Credential $Credential -ErrorAction Stop
                $GroupName = $GroupDetails.SamAccountName

                # If the group is not "Domain Users", remove the user from the group
                if ($GroupName -ne "Domain Users") {
                    Remove-ADGroupMember -Identity $GroupName -Members $User -Confirm:$false -Credential $Credential -ErrorAction Stop
                    Write-Output "SUCCESS: Removed '$($User.SamAccountName)' from group '$GroupName'"
                }
                else {
                    Write-Output "INFO: Skipped removal from 'Domain Users' group (required membership)"
                }
            }
            catch {
                Write-Output "ERROR: Failed to process group '$($Group.SamAccountName)' for user '$($User.SamAccountName)': $($_.Exception.Message)"
            }
        }
        
        Write-Output "INFO: Group removal process completed for user '$($User.SamAccountName)'"
    }
    else {
        Write-Output "INFO: User '$($User.SamAccountName)' is not a member of any groups"
    }
}
catch {
    Write-Output "ERROR: Failed to process user '$SamAccountName': $($_.Exception.Message)"
    Exit 1
}
