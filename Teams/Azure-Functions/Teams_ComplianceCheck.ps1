<#
.SYNOPSIS
    Teams compliance checks and remediation for user phone number configuration.

.DESCRIPTION
    This script validates and corrects Microsoft Teams phone number compliance issues for users. This is
    the Azure Functions version of the Teams_ComplianceCheck runbook.
    The script:
    - Reads the user (UPN or Object ID) from the HTTP request
    - Checks if the user has a phone number configured in Teams
    - Retrieves phone numbers from Microsoft Graph if missing in Teams
    - Validates EnterpriseVoiceEnabled and corrects if needed
    - Synchronizes phone numbers between Teams, Microsoft Graph, and Active Directory via the SCIM API
    - Provides detailed compliance reporting and automatic remediation
    
    Designed for Azure Functions using managed identity authentication.

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0

    Prerequisites:
    - MicrosoftTeams PowerShell module (via requirements.psd1)
    - Azure Function App (PowerShell) with System-Assigned Managed Identity
    - Teams Administrator role assigned to the managed identity
    - Managed identity permissions for SCIM API operations
    - App settings: InboundProvisioningAPIEndpoint, ReferencePhoneNumber

    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information from Entra ID
    - SynchronizationData-User.Upload (Application): Required for SCIM bulk upload operations

    Compliance Checks:
    - Teams phone number configuration
    - EnterpriseVoiceEnabled setting validation
    - Microsoft Graph business phone synchronization
    - Active Directory phone attribute via SCIM API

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

# API-driven provisioning configuration (App Setting)
$InboundProvisioningAPIEndpoint = $env:InboundProvisioningAPIEndpoint # API endpoint URL for bulk upload

# Phone number format configuration (App Setting)
# Example: "+4512345678" will format all numbers as "+45 12 34 56 78" (Danish format)
# Example: "+12125551234" will format all numbers as "+1 212 555 1234" (US format)
$ReferencePhoneNumber = $env:ReferencePhoneNumber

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
    throw
}

# Connect to Microsoft Teams using managed identity
try {
    Connect-MicrosoftTeams -Identity | Out-Null
    Write-Output "SUCCESS: Connected to Microsoft Teams"
}
catch {
    Write-Output "ERROR: Failed to connect to Microsoft Teams: $($_.Exception.Message)"
    throw
}

# Get user information from Microsoft Teams using the validated UPN
$User = Get-CsOnlineUser -Identity $UserPrincipalName | Select-Object UserPrincipalName, LineURI, EnterpriseVoiceEnabled
$TrimUserPrincipalName = $User.UserPrincipalName -replace "@.*$"

Function Format-PhoneNumber {
    param(
        [Parameter(Mandatory=$true)]
        [string]$PhoneNumber,
        
        [Parameter(Mandatory=$true)]
        [string]$ReferenceNumber
    )
    
    # Parse reference number to determine format pattern
    # Clean the reference number first
    $CleanReference = $ReferenceNumber -replace '[\s\-\(\)]', ''
    
    # Extract country code and number part
    # Match specific known patterns to avoid ambiguity:
    # - 1-digit country codes (US, Canada): +1 followed by 10+ digits
    # - 2-digit country codes (most European): +XX followed by 4+ digits  
    # - 3-digit country codes: +XXX followed by 4+ digits
    $CountryCode = $null
    $RefDigits = $null
    
    if ($CleanReference -match '^\+(\d)(\d{10,})$') {
        # 1-digit country code (e.g., US +1)
        $CountryCode = $matches[1]
        $RefDigits = $matches[2]
    }
    elseif ($CleanReference -match '^\+(\d{2})(\d{4,})$') {
        # 2-digit country code (e.g., Denmark +45)
        $CountryCode = $matches[1]
        $RefDigits = $matches[2]
    }
    elseif ($CleanReference -match '^\+(\d{3})(\d{4,})$') {
        # 3-digit country code
        $CountryCode = $matches[1]
        $RefDigits = $matches[2]
    }
    
    if ($CountryCode -and $RefDigits) {
        $RefLength = $RefDigits.Length
        
        # Parse input phone number
        $CleanNumber = $PhoneNumber -replace '[\s\-\(\)]', ''
        
        if ($CleanNumber -match "^\+$CountryCode(\d{$RefLength})$") {
            $NumberPart = $matches[1]
            
            # Danish format: +45 12 34 56 78 (2-2-2-2)
            if ($CountryCode -eq "45" -and $RefLength -eq 8) {
                return "+$CountryCode $($NumberPart.Substring(0,2)) $($NumberPart.Substring(2,2)) $($NumberPart.Substring(4,2)) $($NumberPart.Substring(6,2))"
            }
            # US format: +1 212 555 1234 (3-3-4)
            elseif ($CountryCode -eq "1" -and $RefLength -eq 10) {
                return "+$CountryCode $($NumberPart.Substring(0,3)) $($NumberPart.Substring(3,3)) $($NumberPart.Substring(6,4))"
            }
            # Generic format: add spaces every 2-3 digits
            else {
                $Formatted = "+$CountryCode"
                for ($I = 0; $I -lt $NumberPart.Length; $I += 2) {
                    $Formatted += " " + $NumberPart.Substring($I, [Math]::Min(2, $NumberPart.Length - $I))
                }
                return $Formatted
            }
        }
    }
    
    # Return original if pattern doesn't match
    return $PhoneNumber
}

Function Set-PhoneNumberInAD {
    param(
        [Parameter(Mandatory=$true)]
        [string]$PhoneNumber,
        
        [Parameter(Mandatory=$true)]
        [string]$UserName
    )

    # Format the phone number based on reference format
    $FormattedNumber = Format-PhoneNumber -PhoneNumber $PhoneNumber -ReferenceNumber $ReferencePhoneNumber

    $JsonContent = 
@"
{
    "schemas": [
        "urn:ietf:params:scim:api:messages:2.0:BulkRequest"
    ],
    "Operations": [
        {
            "method": "POST",
            "bulkId": "897401c2-2de4-4b87-a97f-c02de3bcfc61",
            "path": "/Users",
            "data": {
                "schemas": [
                    "urn:ietf:params:scim:schemas:core:2.0:User",
                    "urn:ietf:params:scim:schemas:extension:enterprise:2.0:User"
                ],
                "externalId": "$($UserName)",
                "userName": "$($UserName)",
                "active": true,
                "phoneNumbers": [
                    {
                        "value": "$($FormattedNumber)",
                        "type": "work"
                    }
                ]
            }
        }
    ]
}
"@

    $JsonPayload = $JsonContent | ConvertTo-Json

    try {
        $SCIMTokenUri = $env:IDENTITY_ENDPOINT + "?resource=https://graph.microsoft.com/&api-version=2019-08-01"
        $SCIMHeaders = @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER }
        
        $SCIMTokenResponse = Invoke-RestMethod -Uri $SCIMTokenUri -Method Get -Headers $SCIMHeaders -ErrorAction Stop
        $SCIMAccessToken = $SCIMTokenResponse.access_token
        
        Write-Output "SUCCESS: SCIM API access token acquired using managed identity"
    } catch {
        Write-Output "ERROR: Failed to get SCIM API access token: $($_.Exception.Message)"
        throw
    }

    try {
        # SCIM API bulk upload
        $BulkUploadParams = @{
            Uri         = $InboundProvisioningAPIEndpoint
            Method      = 'POST'
            Headers     = @{
                'Authorization' = "Bearer $SCIMAccessToken"
                'Content-Type'  = 'application/scim+json'
            }
            Body        = ([System.Text.Encoding]::UTF8.GetBytes($JsonPayload))
            ErrorAction = 'Stop'
        }

        Invoke-RestMethod @BulkUploadParams | Out-Null
        Write-Output "SUCCESS: Phone number synchronized to Active Directory via SCIM API"
    } catch {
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
}

# Main compliance check logic
Write-Output "INFO: Starting compliance check for: $UserPrincipalName"
$ComplianceIssues = @()

# Check if user has phone number
if ([string]::IsNullOrWhiteSpace($User.LineURI)) {
    Write-Output "INFO: User does not have a phone number in Teams - checking Microsoft Graph..."
    
    # Check if phone number exists in Microsoft Graph
    $UrlUserPhone = "https://graph.microsoft.com/v1.0/users/${UserPrincipalName}?`$select=businessPhones"
    try {
        $UserPhoneResponse = Invoke-RestMethod -Uri $UrlUserPhone -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
        $GraphBusinessPhones = $UserPhoneResponse.businessPhones
        
        if ($GraphBusinessPhones -and $GraphBusinessPhones.Count -gt 0) {
            # Use the first business phone number from Graph
            $GraphPhoneNumber = $GraphBusinessPhones[0]
            Write-Output "INFO: Found phone number in Microsoft Graph: $GraphPhoneNumber"
            
            Write-Output "INFO: Assigning phone number from Graph to Teams user..."
            try {
                Set-CsPhoneNumberAssignment -Identity $UserPrincipalName -PhoneNumber $GraphPhoneNumber -PhoneNumberType DirectRouting -ErrorAction Stop
                Write-Output "SUCCESS: Phone number assigned from Microsoft Graph to Teams"
                
                # Refresh user information after assignment
                $User = Get-CsOnlineUser -Identity $UserPrincipalName | Select-Object UserPrincipalName, LineURI, EnterpriseVoiceEnabled
                
                # Continue with compliance check using the newly assigned number
                $UserPhoneNumber = $User.LineURI.Substring(4)  # Remove "tel:" prefix
                
            } catch {
                Write-Output "ERROR: Failed to assign phone number from Graph to Teams: $($_.Exception.Message)"
                $ComplianceIssues += "Failed to assign phone number from Graph to Teams"
            }
        } else {
            Write-Output "INFO: No phone number found in Microsoft Graph - compliance check completed"
            Write-Output "INFO: User $UserPrincipalName has no phone number configured in Teams or Graph"
        }
    } catch {
        Write-Output "ERROR: Failed to check phone number in Microsoft Graph: $($_.Exception.Message)"
        $ComplianceIssues += "Failed to check phone number in Microsoft Graph"
        # Continue with other checks even if Graph lookup fails
    }
} else {
    # User has phone number in Teams - extract it
    $UserPhoneNumber = $User.LineURI.Substring(4)  # Remove "tel:" prefix
    Write-Output "INFO: Teams phone number found: $UserPhoneNumber"
}

# Format phone number for display if we have one
if ($UserPhoneNumber) {
    $FormattedPhoneNumber = Format-PhoneNumber -PhoneNumber $UserPhoneNumber -ReferenceNumber $ReferencePhoneNumber
}

# Check 1: EnterpriseVoiceEnabled (only if user has a phone number)
if ($UserPhoneNumber) {
    Write-Output "INFO: Teams phone number configured: $UserPhoneNumber"
    
    if (-not $User.EnterpriseVoiceEnabled) {
        Write-Output "WARNING: EnterpriseVoiceEnabled is false - correcting..."
        try {
            Set-CsPhoneNumberAssignment -Identity $UserPrincipalName -EnterpriseVoiceEnabled $true -ErrorAction Stop
            Write-Output "SUCCESS: EnterpriseVoiceEnabled set to true"
        } catch {
            Write-Output "ERROR: Failed to enable EnterpriseVoice: $($_.Exception.Message)"
            $ComplianceIssues += "Failed to enable EnterpriseVoice"
        }
    } else {
        Write-Output "INFO: EnterpriseVoiceEnabled is correctly set to true"
    }

    # Check 2: Phone number synchronization with Microsoft Graph and Active Directory
    Write-Output "INFO: Checking phone number synchronization with Microsoft Graph..."
    
    $UrlUserPhone = "https://graph.microsoft.com/v1.0/users/${UserPrincipalName}?`$select=businessPhones"
    try {
        $UserPhoneResponse = Invoke-RestMethod -Uri $UrlUserPhone -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
        $GraphBusinessPhones = $UserPhoneResponse.businessPhones
        
        # Check if the Teams phone number is already in Graph
        $PhoneInGraph = $false
        
        if ($GraphBusinessPhones -and $GraphBusinessPhones.Count -gt 0) {
            # Normalize phone numbers by removing spaces and other characters for comparison
            $NormalizedTeamsPhone = $UserPhoneNumber -replace '[\s\-\(\)]', ''
            
            foreach ($businessPhone in $GraphBusinessPhones) {
                $NormalizedBusinessPhone = $businessPhone -replace '[\s\-\(\)]', ''
                if ($NormalizedBusinessPhone -eq $NormalizedTeamsPhone) {
                    $PhoneInGraph = $true
                    break
                }
            }
        }

        if ($PhoneInGraph) {
            Write-Output "INFO: Phone number correctly synchronized in Microsoft Graph: $FormattedPhoneNumber"
        } else {
            Write-Output "INFO: Phone number not found in Microsoft Graph - synchronizing..."
            try {
                Set-PhoneNumberInAD -PhoneNumber $UserPhoneNumber -UserName $TrimUserPrincipalName -ErrorAction Stop
                Write-Output "SUCCESS: Phone number synchronized to Active Directory: $FormattedPhoneNumber"
            } catch {
                Write-Output "ERROR: Failed to synchronize phone number to Active Directory: $($_.Exception.Message)"
                $ComplianceIssues += "Failed to synchronize phone number to Active Directory"
            }
        }
    } catch {
        Write-Output "ERROR: Failed to check phone number in Microsoft Graph: $($_.Exception.Message)"
        $ComplianceIssues += "Failed to check phone number in Microsoft Graph"
    }
}

# Compliance check summary
if ($ComplianceIssues.Count -eq 0) {
    if ($UserPhoneNumber) {
        Write-Output "SUCCESS: $UserPrincipalName is fully Teams compliant with phone number: $FormattedPhoneNumber"
    } else {
        Write-Output "SUCCESS: $UserPrincipalName compliance check completed - no phone number configured"
    }
} else {
    Write-Output "ERROR: Compliance issues found for ${UserPrincipalName}:"
    $ComplianceIssues | ForEach-Object { Write-Output "  - $_" }
    Write-Output ""
    Write-Output "RECOMMENDATION: Review the above issues and run compliance check again"
    throw "Compliance issues found for $UserPrincipalName"
}

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = "SUCCESS: Teams compliance check completed for '$UserPrincipalName'."
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
