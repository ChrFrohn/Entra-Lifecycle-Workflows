<#
.SYNOPSIS
    Moves a user to a specified organizational unit using API-driven provisioning and SCIM bulk upload.

.DESCRIPTION
    This script uses Microsoft Graph SCIM API-driven provisioning to move an Entra ID user to a
    specified organizational unit in on-premises Active Directory. The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Retrieves the current user information from Entra ID
    - Uses SCIM bulk upload to update the user's OU attribute
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - API-driven provisioning configured for Active Directory synchronization
    - SCIM bulk upload capability configured
    - App settings: InboundProvisioningAPIEndpoint, TargetOU

    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID
    - SynchronizationData-User.Upload (Application): Required for SCIM bulk upload operations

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

# API-driven provisioning configuration (App Settings)
$InboundProvisioningAPIEndpoint = $env:InboundProvisioningAPIEndpoint # Inbound provisioning API endpoint URL
$TargetOU = $env:TargetOU # Example: "OU=Target Users,OU=Company,DC=domain,DC=com"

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
    throw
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
    throw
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
    throw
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
    
    throw
}

Write-Output "SUCCESS: User '$UserPrincipalName' queued to move to target OU: $TargetOU"

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = "SUCCESS: User '$UserPrincipalName' queued to move to target OU: $TargetOU"
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
