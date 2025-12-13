<#
.SYNOPSIS
    Moves a user to a specified organizational unit using API-driven provisioning and SCIM bulk upload.

.DESCRIPTION
    This script uses Microsoft Graph SCIM API-driven provisioning to move an Entra ID user to a
    specified organizational unit in on-premises Active Directory. The script:
    - Retrieves the current user information from Entra ID
    - Uses SCIM bulk upload to update the user's OU attribute
    - Uses managed identity authentication for all operations
    
    Designed for Azure Automation accounts using managed identity authentication for SCIM API-driven provisioning operations.
    This is a template script that requires configuration of service principal and synchronization job details.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user to move to the target OU.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\EntraID_Set-UserOU.ps1 -UserPrincipalNameOrObjectId "user@christianfrohn.dk"
    Moves the specified user to the configured target organizational unit

.EXAMPLE
    .\EntraID_Set-UserOU.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Moves the user to target OU using Object ID

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - Azure Automation account with System-Assigned Managed Identity
    - API-driven provisioning configured for Active Directory synchronization
    - SCIM bulk upload capability configured
    
    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID
    - SynchronizationData-User.Upload (Application): Required for SCIM bulk upload operations

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
#>

param (
    [Parameter(Mandatory = $true)] 
    [string]$UserPrincipalNameOrObjectId
)

# API-driven provisioning configuration
$InboundProvisioningAPIEndpoint = "" # Inbound provisioning API endpoint URL

# Target OU
$TargetOU = ""  # Example: "OU=Target Users,OU=Company,DC=domain,DC=com"

# Get access token for Microsoft Graph using managed identity
try {
    $GraphTokenUri = $env:IDENTITY_ENDPOINT + "?resource=https://graph.microsoft.com/&api-version=2019-08-01"
    $ManagedIdentityHeaders = @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER }

    $GraphTokenResponse = Invoke-RestMethod -Uri $GraphTokenUri -Method Get -Headers $ManagedIdentityHeaders -ErrorAction Stop
    $GraphAccessToken = $GraphTokenResponse.access_token
    
    # Create headers for Graph API calls
    $GraphApiHeaders = @{
        'Authorization' = "Bearer $GraphAccessToken"
        'Content-Type' = 'application/json'
    }
    
    Write-Output "SUCCESS: Authenticated to Microsoft Graph using managed identity"
}
catch {
    Write-Output "ERROR: Failed to authenticate to Microsoft Graph: $($_.Exception.Message)"
    Exit 1
}

# Determine if input is ObjectId (GUID) or UPN and construct URL
if ($UserPrincipalNameOrObjectId -match '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') {
    # Input is ObjectId
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserPrincipalNameOrObjectId}?`$select=userPrincipalName,employeeId"
} else {
    # Input is UPN - URL encode it
    $EncodedUPN = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
    $UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${EncodedUPN}?`$select=userPrincipalName,employeeId"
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

# Extract employee ID from UPN for SCIM operations
$EmployeeId = $UserPrincipalName.Split("@")[0].ToUpper()

# Get access token for SCIM API using managed identity
try {
    $SCIMTokenUri = $env:IDENTITY_ENDPOINT + "?resource=https://graph.microsoft.com/&api-version=2019-08-01"
    $SCIMHeaders = @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER }
    
    $SCIMTokenResponse = Invoke-RestMethod -Uri $SCIMTokenUri -Method Get -Headers $SCIMHeaders -ErrorAction Stop
    $SCIMAccessToken = $SCIMTokenResponse.access_token
    
    Write-Output "SUCCESS: SCIM API access token acquired using managed identity"
}
catch {
    Write-Output "ERROR: Failed to get SCIM API access token: $($_.Exception.Message)"
    Exit 1
}

# Create SCIM JSON payload for OU update only
$json = @"
{
    "schemas": ["urn:ietf:params:scim:api:messages:2.0:BulkRequest"],
    "Operations": [
    {
        "method": "POST",
        "bulkId": "701984",
        "path": "/Users",
        "data": {
            "schemas": ["urn:ietf:params:scim:schemas:core:2.0:User",
            "urn:ietf:params:scim:schemas:extension:enterprise:2.0:User"],
            "externalId": "$EmployeeId",
            "userName": "$EmployeeId",
            "urn:ietf:params:scim:schemas:extension:CustomExtensionName:2.0:User": {
                "OU": "$TargetOU"
            }
        }
    }
],
    "failOnErrors": null
}

"@

$ScimJsonPayload = $json | ConvertTo-Json

# SCIM bulk upload operation
try {
    $ScimUploadParameters = @{
        Uri         = $InboundProvisioningAPIEndpoint
        Method      = 'POST'
        Headers     = @{
            'Authorization' = "Bearer $SCIMAccessToken"
            'Content-Type'  = 'application/scim+json'
        }
        Body        = ([System.Text.Encoding]::UTF8.GetBytes($ScimJsonPayload))
        ErrorAction = 'Stop'
    }

    Invoke-RestMethod @ScimUploadParameters | Out-Null
    Write-Output "SUCCESS: SCIM bulk upload completed for user: $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to upload JSON payload to SCIM API: $($_.Exception.Message)"
    
    if ($_.Exception.Response) {
        $statusCode = [int]$_.Exception.Response.StatusCode
        Write-Output "ERROR: HTTP Status Code: $statusCode"
        
        try {
            $reader = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
            $errorContent = $reader.ReadToEnd()
            $reader.Close()
            Write-Output "ERROR: Response Content: $errorContent"
        } catch {
            Write-Output "ERROR: Unable to read error response content"
        }
    }
    
    Exit 1
}

Write-Output "SUCCESS: User '$UserPrincipalName' queued to move to target OU: $TargetOU"