<#
.SYNOPSIS
    Manages distribution list memberships based on Entra ID Access Package assignments.

.DESCRIPTION
    This script automatically manages distribution list memberships based on a user's current Access
    Package assignments in Entra ID Governance. This is the Azure Functions version of the
    Exchange_Update-UserDistributionLists runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the current user information and Access Package assignments from Entra ID
    - Maps Access Packages to distribution lists via a JSON file stored in an Azure DevOps repository
    - Adds/removes the user to/from the appropriate distribution lists in Exchange Online
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - ExchangeOnlineManagement PowerShell module (via requirements.psd1)
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - Exchange Administrator role assigned to the managed identity
    - Azure DevOps repository read access for distribution list JSON file in Azure DevOps
    - App settings: ExchangeOrganization, DevOpsOrganization, DevOpsProject, DevOpsRepository,
      DevOpsFilePath, AccessPackageCatalogs (optional, comma/semicolon separated)

    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID
    - EntitlementManagement.Read.All (Application): Read access package assignments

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

# Configuration - Access package catalogs (App Setting, comma or semicolon separated; leave empty for all)
$AccessPackageCatalogs = @()
if ($env:AccessPackageCatalogs)
{
	$AccessPackageCatalogs = $env:AccessPackageCatalogs -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }
}

# Azure DevOps repository configuration for distribution list mapping (App Settings)
$DevOpsOrganization = $env:DevOpsOrganization
$DevOpsProject = $env:DevOpsProject
$DevOpsRepository = $env:DevOpsRepository
$DevOpsFilePath = $env:DevOpsFilePathDistributionLists

# Retry function for handling transient Graph API errors
function Invoke-GraphRequestWithRetry {
    param(
        [string]$Uri,
        [hashtable]$Headers,
        [string]$Method = "GET",
        [int]$MaxRetries = 3,
        [int]$InitialDelaySeconds = 30
    )
    
    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        try {
            $response = Invoke-RestMethod -Uri $Uri -Headers $Headers -Method $Method -ErrorAction Stop
            if ($attempt -gt 1) {
                Write-Output "SUCCESS: Request succeeded on attempt $attempt"
            }
            return $response
        }
        catch {
            $statusCode = $null
            if ($_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }
            
            # Retry on transient errors: 502 Bad Gateway, 503 Service Unavailable, 504 Gateway Timeout
            $retryableErrors = @(502, 503, 504)
            
            if ($statusCode -in $retryableErrors -and $attempt -lt $MaxRetries) {
                $delaySeconds = $InitialDelaySeconds * [Math]::Pow(2, $attempt - 1)
                Write-Output "WARNING: HTTP $statusCode error (attempt $attempt/$MaxRetries). Retrying in $delaySeconds seconds..."
                Start-Sleep -Seconds $delaySeconds
            }
            else {
                throw
            }
        }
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
    throw
}

# Get Azure DevOps access token using managed identity (if Azure DevOps integration is configured)
if ($DevOpsOrganization -and $DevOpsProject) {
    $DevOpsTokenUri = $env:IDENTITY_ENDPOINT + "?resource=499b84ac-1321-427f-aa17-267ca6975798&api-version=2019-08-01"
    $DevOpsTokenResponse = Invoke-RestMethod -Uri $DevOpsTokenUri -Method Get -Headers $ManagedIdentityHeaders
    $DevOpsAccessToken = $DevOpsTokenResponse.access_token
    $DevOpsApiHeaders = @{ 'Authorization' = "Bearer $DevOpsAccessToken" }
}

# Determine if input is ObjectId (GUID) or UPN and construct URL
if ($UserPrincipalNameOrObjectId -match '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') {
    # Input is ObjectId
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}?`$select=userPrincipalName,id"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=userPrincipalName,id"
}

try {
    $UserResponse = Invoke-GraphRequestWithRetry -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method "Get" -MaxRetries 3 -InitialDelaySeconds 30
    $UserPrincipalName = $UserResponse.userPrincipalName
    $UserId = $UserResponse.id
    Write-Output "SUCCESS: Retrieved user information for $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user after retries: $($_.Exception.Message)"
    throw
}

function Set-DistributionListMembership {
    param (
        [Parameter (Mandatory = $true)]
        [string]$Identity,
        [Parameter (Mandatory = $true)]
        [string]$Member,
        [Parameter (Mandatory = $true)]
        [string]$Action
    )
    try {
        if ($Action -eq "Add") {
            Add-DistributionGroupMember -Identity $Identity -Member $Member -BypassSecurityGroupManagerCheck -ErrorAction stop 
            Write-Output "$Member successfully added to distribution list: $Identity"
        } else {
            Remove-DistributionGroupMember -Identity $Identity -Member $Member -Confirm:$false -BypassSecurityGroupManagerCheck -ErrorAction stop
            Write-Output "$Member successfully removed from distribution list: $Identity"
        }
    } catch {
        if ($_.Exception.Message -notlike "*is already a member*" -and $_.Exception.Message -notlike "*is not a member*") {
            Write-Output "Failed to $Action user: $Member to/from distribution list: $Identity - $_"
        }
    }
}

function Get-AllDistributionListsFromMapping {
    param ([array]$Json)
    $AllLists = @()
    foreach ($AccessPackage in $Json.AccessPackages) {
        $AllLists += $AccessPackage.DistributionLists | Where-Object { $null -ne $_ -and $_ -ne "" }
    }
    $AllLists | Sort-Object -Unique
}

function Get-RequiredDistributionLists {
    param (
        [array]$UsersAccessPackages,
        [array]$Json
    )
    $DistributionLists = @()
    foreach ($AccessPackage in $Json.AccessPackages) {
        if ($UsersAccessPackages -contains $AccessPackage.AccessPackageID) {
            $DistributionLists += $AccessPackage.DistributionLists | Where-Object { $null -ne $_ -and $_ -ne "" }
        }
    }
    $DistributionLists | Sort-Object -Unique
}

function Remove-UserFromUnrequiredLists {
    param (
        [string]$UserName,
        [array]$CurrentLists,
        [array]$JsonLists,
        [array]$RequiredLists
    )
    $ListsToRemove = $CurrentLists | Where-Object { $JsonLists -contains $_ -and $RequiredLists -notcontains $_ }
    
    if ($ListsToRemove) {
        foreach ($List in $ListsToRemove) {
            Set-DistributionListMembership -Identity $List -Member $UserName -Action "Remove"
        }
    }
}

function Add-UserToRequiredLists {
    param (
        [string]$UserName,
        [array]$Lists
    )
    
    if ($Lists) {
        foreach ($List in $Lists) {
            Set-DistributionListMembership -Identity $List -Member $UserName -Action "Add"
        }
    }
}

# Load Access Package to Distribution List mappings from Azure DevOps
try {
    
    # Build the Azure DevOps REST API URL
    $FullDevOpsApiUrl = "https://dev.azure.com/$DevOpsOrganization/$DevOpsProject/_apis/git/repositories/$DevOpsRepository/items?path=$DevOpsFilePath&includeContent=true&api-version=7.1"
    
    # Get file content from Azure DevOps using managed identity with retry logic
    $DevOpsResponse = Invoke-GraphRequestWithRetry -Uri $FullDevOpsApiUrl -Headers $DevOpsApiHeaders -Method "Get" -MaxRetries 3 -InitialDelaySeconds 30
    
    # The response structure differs based on the API endpoint
    # When includeContent=true, the content is returned directly
    if ($DevOpsResponse -and $DevOpsResponse.AccessPackages) {
        # Content is returned directly as JSON object
        $MappingData = $DevOpsResponse
        Write-Output "SUCCESS: mapping data from Azure DevOps repository"
    } elseif ($DevOpsResponse.value -and $DevOpsResponse.value.Count -gt 0) {
        # Content is wrapped in value array
        $FileItem = $DevOpsResponse.value[0]
        if ($FileItem.content) {
            $MappingData = $FileItem.content | ConvertFrom-Json
            Write-Output "SUCCESS: mapping data from Azure DevOps repository"
        } else {
            throw "No content found in Azure DevOps response"
        }
    } else {
        throw "Unexpected response structure from Azure DevOps API"
    }
}
catch {
    Write-Output "ERROR: Failed to load Access Package mappings from Azure DevOps - $_"
    throw
}

# Get user's current Access Package assignments with catalog filtering
try {
    Write-Output "INFO: Retrieving user's Access Package assignments"
    
    # Initialize an empty array to store all assignments
    $AllAssignments = @()
    $AssignmentsUri = "https://graph.microsoft.com/beta/identityGovernance/entitlementManagement/accessPackageAssignments"

    do {
        $Response = Invoke-GraphRequestWithRetry -Uri $AssignmentsUri -Headers $GraphApiHeaders -Method "Get" -MaxRetries 3 -InitialDelaySeconds 30
        $AllAssignments += $Response.value
        $AssignmentsUri = $Response.'@odata.nextLink'
    } while ($null -ne $AssignmentsUri)

    # Filter assignments for the specific user and catalogs
    $FilteredAssignments = $AllAssignments | Where-Object { 
        $_.targetId -eq $UserId -and 
        $_.assignmentState -eq 'Delivered' -and 
        ($AccessPackageCatalogs.Count -eq 0 -or $_.catalogId -in $AccessPackageCatalogs)
    }
    
    $UsersAccessPackages = $FilteredAssignments | Select-Object -ExpandProperty accessPackageId

    Write-Output "SUCCESS: Found $($UsersAccessPackages.Count) access package assignment(s) for user"
}
catch {
    Write-Output "ERROR: Failed to retrieve Access Package assignments after retries: $($_.Exception.Message)"
    throw
}

# Get the users required distribution lists from Access Package assignments
$RequiredDistributionLists = Get-RequiredDistributionLists -UsersAccessPackages $UsersAccessPackages -Json $MappingData
Write-Output "INFO: User requires access to $($RequiredDistributionLists.Count) distribution list(s): $($RequiredDistributionLists -join ', ')"

# Get all managed distribution lists from mapping data
$AllManagedLists = Get-AllDistributionListsFromMapping -Json $MappingData

# Connect to Exchange Online and manage distribution lists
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

        # Get user's current distribution list memberships (only for managed lists)
        try {
            $CurrentMemberships = @()
            
            # Get All Distribution Lists (non-security enabled only)
            $DistributionLists = Get-Distributiongroup -ResultSize Unlimited | Where-Object {!$_.GroupType.contains("SecurityEnabled")}
            
            # Filter the Distribution Lists where given User is member
            $UserCurrentDistributionsList = $DistributionLists | Where-Object { 
                (Get-DistributionGroupMember $_.Name -ResultSize Unlimited | ForEach-Object {$_.PrimarySmtpAddress}) -contains "$UserPrincipalName"
            } | Select-Object PrimarySmtpAddress
            
            $CurrentMemberships = $UserCurrentDistributionsList.PrimarySmtpAddress
            
            Write-Output "SUCCESS: User is currently member of $($CurrentMemberships.Count) distribution list(s)"
        }
        catch {
            Write-Output "ERROR: Failed to retrieve current distribution list memberships: $_"
            throw
        }

        # Add user to required lists they're not already in
        $ListsToAdd = $RequiredDistributionLists | Where-Object { $CurrentMemberships -notcontains $_ }
        Add-UserToRequiredLists -UserName $UserPrincipalName -Lists $ListsToAdd

        # Remove user from managed lists they should no longer be in
        Remove-UserFromUnrequiredLists -UserName $UserPrincipalName -CurrentLists $CurrentMemberships -JsonLists $AllManagedLists -RequiredLists $RequiredDistributionLists

        $Success = $true
        Write-Output "SUCCESS: Distribution list management completed for user: $UserPrincipalName"
    }
    catch {
        Write-Output "ERROR: Attempt $RetryCount failed for user: $UserPrincipalName - $_"
        
        # Ensure Exchange connection is closed on error
        try { 
            if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
                Disconnect-ExchangeOnline -Confirm:$false
            }
        } catch { }
        
        if ($RetryCount -ge $MaxRetries) {
            Write-Output "ERROR: Failed to manage distribution lists after $MaxRetries attempts for user: $UserPrincipalName"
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
    Body       = "SUCCESS: Distribution list management completed for '$UserPrincipalName'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
