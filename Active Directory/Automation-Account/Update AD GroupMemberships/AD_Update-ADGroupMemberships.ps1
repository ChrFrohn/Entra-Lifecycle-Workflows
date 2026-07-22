<#
.SYNOPSIS
    Updates on-premises Active Directory group memberships based on Entra ID Access Package assignments.

.DESCRIPTION
    This script automatically manages on-premises Active Directory group memberships based on a
    user's current Access Package assignments in Entra ID Governance.
    The script:
    - Retrieves the current user information and Access Package assignments from Entra ID
    - Maps Access Packages to AD groups via a JSON file stored in an Azure DevOps repository
    - Adds/removes the user to/from the appropriate AD groups
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\AD_Update-ADGroupMemberships.ps1 -UserPrincipalNameOrObjectId "user@christianfrohn.dk"
    Synchronizes AD group memberships based on current Access Package assignments

.EXAMPLE
    .\AD_Update-ADGroupMemberships.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Uses Object ID to synchronize AD group memberships with Access Package assignments

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - ActiveDirectory PowerShell module
    - Azure Automation account with System-Assigned Managed Identity
    - Hybrid Worker with access to on-premises Active Directory
    - Key Vault access for on-premises AD service account credentials
    - Azure DevOps repository read access for AD group mapping JSON file in Azure DevOps
    
    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID
    - EntitlementManagement.Read.All (Application): Read access package assignments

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

# Configuration - Access package catalogs (add your catalog IDs to this array)
$AccessPackageCatalogs = @(
    # Add your Access Package Catalog IDs here
    # "12345678-1234-1234-1234-123456789012",
    # "87654321-4321-4321-4321-210987654321"
)

# Default AD groups for all users (customize as needed)
$DefaultADGroups = @()

# Azure DevOps repository configuration for AD group mapping
$DevOpsOrganization = ""
$DevOpsProject = ""
$DevOpsRepository = ""
$DevOpsFilePath = ""

function Set-ADGroupMember {
    param (
        [Parameter(Mandatory = $true)]
        [string]$Identity,
        [Parameter(Mandatory = $true)]
        [string]$Member,
        [Parameter(Mandatory = $true)]
        [ValidateSet("Add", "Remove")]
        [string]$Action,
        [Parameter(Mandatory = $true)]
        [array]$CurrentUserGroups,
        [Parameter(Mandatory = $true)]
        [string]$UserUPN
    )

    try {
        if ($Action -eq "Add") {
            if ($CurrentUserGroups -contains $Identity) {
                return
            }
            Add-ADGroupMember -Identity $Identity -Members $Member -Credential $Credential -ErrorAction Stop
            Write-Output "SUCCESS: Added $UserUPN to AD group $Identity"
        } else {
            if ($CurrentUserGroups -notcontains $Identity) {
                return
            }
            Remove-ADGroupMember -Identity $Identity -Members $Member -Credential $Credential -Confirm:$false -ErrorAction Stop
            Write-Output "SUCCESS: Removed $UserUPN from AD group $Identity"
        }
    } catch {
        Write-Output "ERROR: Failed to $Action user $UserUPN to/from AD group $Identity - $($_.Exception.Message)"
    }
}

function Get-AllADGroups {
    param ([array]$Json)
    $AllGroups = @()
    foreach ($AccessPackage in $Json.AccessPackages) {
        $AllGroups += $AccessPackage.ADGroups | Where-Object { $_ -ne $null -and $_ -ne "" }
    }
    $AllGroups | Sort-Object -Unique
}

function Get-RequiredADGroups {
    param (
        [array]$UsersAccessPackages,
        [array]$Json
    )
    $RequiredGroups = @()
    foreach ($AccessPackage in $Json.AccessPackages) {
        if ($UsersAccessPackages -contains $AccessPackage.AccessPackageID) {
            $RequiredGroups += $AccessPackage.ADGroups | Where-Object { $_ -ne $null -and $_ -ne "" }
        }
    }
    $RequiredGroups | Sort-Object -Unique
}

function Remove-UserFromCurrentGroups {
    param (
        [string]$UserName,
        [array]$CurrentGroups,
        [array]$ManagedGroups,
        [array]$RequiredGroups,
        [string]$UserUPN
    )
    $GroupsToRemove = $CurrentGroups | Where-Object { $ManagedGroups -contains $_ -and $RequiredGroups -notcontains $_ }
    foreach ($Group in $GroupsToRemove) {
        Set-ADGroupMember -Identity $Group -Member $UserName -Action "Remove" -CurrentUserGroups $CurrentGroups -UserUPN $UserUPN
    }
}

function Add-UserToGroups {
    param (
        [string]$UserName,
        [array]$Groups,
        [array]$CurrentUserGroups,
        [string]$UserUPN
    )
    $Groups += $DefaultADGroups
    foreach ($Group in $Groups | Sort-Object -Unique) {
        Set-ADGroupMember -Identity $Group -Member $UserName -Action "Add" -CurrentUserGroups $CurrentUserGroups -UserUPN $UserUPN
    }
}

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

# Get Azure DevOps access token using managed identity
try {
    $DevOpsTokenUri = $env:IDENTITY_ENDPOINT + "?resource=499b84ac-1321-427f-aa17-267ca6975798&api-version=2019-08-01"
    $DevOpsTokenResponse = Invoke-RestMethod -Uri $DevOpsTokenUri -Method Get -Headers $ManagedIdentityHeaders -ErrorAction Stop
    $DevOpsAccessToken = $DevOpsTokenResponse.access_token
    $DevOpsApiHeaders = @{ 
        'Authorization' = "Bearer $DevOpsAccessToken"
        'Accept' = 'application/json; charset=utf-8'
        'Content-Type' = 'application/json; charset=utf-8'
    }
    
    Write-Output "SUCCESS: Azure DevOps access token acquired"
}
catch {
    Write-Output "ERROR: Failed to acquire Azure DevOps access token: $_"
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
    Write-Output "ERROR: Failed to retrieve user: $_"
    Exit 1
}

# Get secrets from Key Vault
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

# Extract SamAccountName from UPN
$SamAccountName = $UserPrincipalName.Split("@")[0].ToUpper()

# Create AD credentials with proper domain format
$UserAdmin = "$ADDomain\$ADUsername"
$SecurePassword = ConvertTo-SecureString -String $ADPassword -AsPlainText -Force
$Credential = New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $UserAdmin, $SecurePassword

# Get user's current Access Package assignments with catalog filtering
try {
    Write-Output "INFO: Retrieving user's Access Package assignments"
    
    $AllAssignments = @()
    $AssignmentsUri = "https://graph.microsoft.com/beta/identityGovernance/entitlementManagement/accessPackageAssignments?`$expand=target"

    do {
        $Response = Invoke-RestMethod -Method Get -Uri $AssignmentsUri -Headers $GraphApiHeaders -ErrorAction Stop
        $AllAssignments += $Response.value
        $AssignmentsUri = $Response.'@odata.nextLink'
    } while ($null -ne $AssignmentsUri)

    # Filter assignments for the specific user and catalogs
    $FilteredAssignments = $AllAssignments | Where-Object { 
        $_.target.userPrincipalName -eq $UserPrincipalName -and 
        $_.assignmentState -eq 'Delivered' -and 
        $_.catalogId -in $AccessPackageCatalogs 
    }

    # Get all user's Access Package assignments from configured catalogs
    $UsersAccessPackages = $FilteredAssignments | Select-Object -ExpandProperty accessPackageId

    Write-Output "SUCCESS: Found $($UsersAccessPackages.Count) access package assignments from configured catalogs"
}
catch {
    Write-Output "ERROR: Failed to retrieve Access Package assignments: $($_.Exception.Message)"
    Exit 1
}

# Get AD group configuration from Azure DevOps repository
try {    
    # Build the Azure DevOps REST API URL
    $FullDevOpsApiUrl = "https://dev.azure.com/$DevOpsOrganization/$DevOpsProject/_apis/git/repositories/$DevOpsRepository/items?path=$DevOpsFilePath&includeContent=true&api-version=7.1"
    
    # Get file content from Azure DevOps using managed identity
    $DevOpsResponse = Invoke-RestMethod -Uri $FullDevOpsApiUrl -Headers $DevOpsApiHeaders -Method Get -ErrorAction Stop
    
    # Handle Azure DevOps API response structure
    if ($DevOpsResponse -and $DevOpsResponse.AccessPackages) {
        # Content is returned directly as JSON object
        $JSON = $DevOpsResponse
        Write-Output "SUCCESS: Retrieved AD group configuration from Azure DevOps repository"
    } elseif ($DevOpsResponse.value -and $DevOpsResponse.value.Count -gt 0) {
        # Content is wrapped in value array
        $FileItem = $DevOpsResponse.value[0]
        if ($FileItem.content) {
            $JSON = $FileItem.content | ConvertFrom-Json
            Write-Output "SUCCESS: Retrieved AD group configuration from Azure DevOps repository"
        } else {
            throw "No content found in Azure DevOps response"
        }
    } elseif ($DevOpsResponse.content) {
        # Try direct content property
        $JSON = $DevOpsResponse.content | ConvertFrom-Json
        Write-Output "SUCCESS: Retrieved AD group configuration from Azure DevOps repository"
    } else {
        # Show what we got for debugging
        $ResponseJson = $DevOpsResponse | ConvertTo-Json -Depth 3
        Write-Output "ERROR: Unexpected Azure DevOps API response structure. Response: $ResponseJson"
        throw "Unexpected response structure from Azure DevOps API"
    }
}
catch {
    Write-Output "ERROR: Failed to retrieve AD group configuration from Azure DevOps: $_"
    Exit 1
}

# Get AD user information and validate existence
try {
    Write-Output "INFO: Retrieving user from Active Directory"
    $ADUser = Get-ADUser -Filter "UserPrincipalName -eq '$UserPrincipalName'" -Credential $Credential -ErrorAction Stop
    $SamAccountName = $ADUser.SamAccountName
    Write-Output "SUCCESS: Found AD user: $SamAccountName"
}
catch {
    Write-Output "ERROR: Failed to find user in Active Directory: $_"
    Exit 1
}

# Process user and group memberships
try {
    # Get current AD group memberships
    $UserCurrentADGroups = Get-ADPrincipalGroupMembership -Identity $SamAccountName -Credential $Credential -ErrorAction Stop | 
        Where-Object { $_.SamAccountName -notlike '$*' } | 
        Select-Object SamAccountName
    
    $CurrentGroups = $UserCurrentADGroups.SamAccountName
    Write-Output "SUCCESS: User is currently member of $($CurrentGroups.Count) AD groups"
}
catch {
    Write-Output "ERROR: Failed to retrieve user's group memberships: $($_.Exception.Message)"
    Exit 1
}

# Determine required AD group memberships
try {
    $AllManagedGroups = Get-AllADGroups -Json $JSON
    $RequiredADGroups = Get-RequiredADGroups -UsersAccessPackages $UsersAccessPackages -Json $JSON
    
    Write-Output "INFO: User requires access to $($RequiredADGroups.Count) AD groups based on Access Package assignments: $($RequiredADGroups -join ', ')"
}
catch {
    Write-Output "ERROR: Failed to analyze Access Package assignments: $($_.Exception.Message)"
    Exit 1
}

# Apply AD group membership changes
try {
    # Remove user from groups they should no longer be a member of
    Remove-UserFromCurrentGroups -UserName $SamAccountName -CurrentGroups $CurrentGroups -ManagedGroups $AllManagedGroups -RequiredGroups $RequiredADGroups -UserUPN $UserPrincipalName
    
    # Add user to groups they should be a member of
    Add-UserToGroups -UserName $SamAccountName -Groups $RequiredADGroups -CurrentUserGroups $CurrentGroups -UserUPN $UserPrincipalName
    
    Write-Output "SUCCESS: AD group membership management completed for user: $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to update AD group memberships: $($_.Exception.Message)"
    Exit 1
}
