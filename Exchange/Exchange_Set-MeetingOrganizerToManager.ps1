<#
.SYNOPSIS
    Transfers all future meetings organized by a leaving user to their manager in Exchange Online.

.DESCRIPTION
    This script finds every meeting and meeting series in the leaving user's default calendar where
    the user is the organizer, and changes the organizer to the user's manager. Used during user
    offboarding so meetings are not orphaned when the mailbox is removed.
    The script:
    - Retrieves the current user information and their manager from Entra ID
    - Retrieves the user's calendar events from Microsoft Graph and keeps future meetings the user organizes
    - Changes the organizer to the manager, effective from the next meeting instance
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the leaving user whose meetings
    should be transferred to their manager.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\Exchange_Set-MeetingOrganizerToManager.ps1 -UserPrincipalNameOrObjectId "user@christianfrohn.dk"
    Transfers all future meetings organized by user@christianfrohn.dk to their manager

.EXAMPLE
    .\Exchange_Set-MeetingOrganizerToManager.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Transfers all future meetings organized by the user with the specified Object ID to their manager

.NOTES
    Author: Christian Frohn
    https://www.linkedin.com/in/frohn/
    Version: 1.0
    
    Prerequisites:
    - ExchangeOnlineManagement PowerShell module
    - Azure Automation account with System-Assigned Managed Identity
    - Exchange Administrator role assigned to the managed identity
    - Users must have a manager configured in Entra ID
    
    Required Microsoft Graph API Permissions (assigned to the managed identity):
    - User.Read.All (Application): Read user profile information and manager from Entra ID
    - Calendars.Read (Application): Read the leaving user's calendar events
    
    Limitations of Invoke-ChangeMeetingOrganizer (Exchange Online):
    - Only meetings on the user's default calendar can be transferred
    - Meetings in group or shared mailboxes cannot be transferred
    - A series can only be transferred once from the original organizer's calendar
    - Teams online meeting details are not transferred; the new organizer must update them
    - The cmdlet must be enabled in the tenant, otherwise it returns "Transfer meeting action is disabled"

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
    https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/invoke-changemeetingorganizer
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
    $UserIdentifier = $UserPrincipalNameOrObjectId
} else {
    # Input is UPN - URL encode it
    $UserIdentifier = [System.Web.HttpUtility]::UrlEncode($UserPrincipalNameOrObjectId)
}

$UserInfoApiUrl = "https://graph.microsoft.com/v1.0/users/${UserIdentifier}?`$select=userPrincipalName,mail"
$ManagerApiUrl = "https://graph.microsoft.com/v1.0/users/${UserIdentifier}/manager?`$select=mail,userPrincipalName"
$EventsApiUrl = "https://graph.microsoft.com/v1.0/users/${UserIdentifier}/events?`$select=id,subject,type,isCancelled,isOrganizer,end,recurrence&`$top=100"

try {
    $UserResponse = Invoke-RestMethod -Uri $UserInfoApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $UserPrincipalName = $UserResponse.userPrincipalName
    
    Write-Output "SUCCESS: Retrieved user information for $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve user: $($_.Exception.Message)"
    Exit 1
}

# Get the user's manager
try {
    $ManagerResponse = Invoke-RestMethod -Uri $ManagerApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
    $ManagerEmail = $ManagerResponse.mail
    if (-not $ManagerEmail) {
        $ManagerEmail = $ManagerResponse.userPrincipalName
    }
    
    if (-not $ManagerEmail) {
        throw "Manager email address not found"
    }
    
    Write-Output "SUCCESS: Retrieved manager information - New organizer: $ManagerEmail"
}
catch {
    Write-Output "ERROR: Failed to retrieve user's manager. User may not have a manager assigned in Entra ID: $($_.Exception.Message)"
    Exit 1
}

# Get all calendar events for the user (the events endpoint returns single instances and series masters)
$AllEvents = @()
$ApiUrl = $EventsApiUrl

try {
    do {
        $EventsResponse = Invoke-RestMethod -Uri $ApiUrl -Headers $GraphApiHeaders -Method Get -ErrorAction Stop
        $AllEvents += $EventsResponse.value
        $ApiUrl = $EventsResponse.'@odata.nextLink'
    } while ($null -ne $ApiUrl)
    
    Write-Output "INFO: Retrieved $($AllEvents.Count) calendar events for $UserPrincipalName"
}
catch {
    Write-Output "ERROR: Failed to retrieve calendar events for ${UserPrincipalName}: $($_.Exception.Message)"
    Exit 1
}

# Keep only future meetings where the leaving user is the organizer
$UtcNow = (Get-Date).ToUniversalTime()
$MeetingsToTransfer = @()

foreach ($CalendarEvent in $AllEvents) {
    if (-not $CalendarEvent.isOrganizer) { continue }
    if ($CalendarEvent.isCancelled) { continue }

    if ($CalendarEvent.type -eq 'seriesMaster') {
        # A series master's end property is the end of the first occurrence, so use the recurrence range instead
        $RangeType = $CalendarEvent.recurrence.range.type
        $RangeEndDate = $CalendarEvent.recurrence.range.endDate
        if ($RangeType -ne 'noEnd' -and $RangeEndDate -and $RangeEndDate -ne '0001-01-01') {
            if ([datetime]::Parse($RangeEndDate) -lt $UtcNow) { continue }
        }
    }
    elseif ($CalendarEvent.type -eq 'singleInstance') {
        if ([datetime]::Parse($CalendarEvent.end.dateTime) -lt $UtcNow) { continue }
    }
    else {
        # Occurrences and exceptions are transferred with their series master
        continue
    }

    $MeetingsToTransfer += $CalendarEvent
}

if ($MeetingsToTransfer.Count -eq 0) {
    Write-Output "INFO: No future meetings organized by $UserPrincipalName were found. Nothing to transfer."
    Exit
}

Write-Output "INFO: Found $($MeetingsToTransfer.Count) meetings to transfer from $UserPrincipalName to $ManagerEmail"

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

        # Connect to Exchange Online using Managed Identity
        Connect-ExchangeOnline -ManagedIdentity -Organization $ExchangeOrganization -ShowBanner:$false -ErrorAction Stop

        $TransferredCount = 0
        $FailedCount = 0

        foreach ($Meeting in $MeetingsToTransfer) {
            $MeetingSubject = if ($Meeting.subject) { $Meeting.subject } else { "(no subject)" }
            
            try {
                # No TransferSeriesStartDate means the transfer is effective from the next meeting instance
                Invoke-ChangeMeetingOrganizer -Identity $UserPrincipalName -EventId $Meeting.id -NewOrganizer $ManagerEmail -Confirm:$false -ErrorAction Stop
                $TransferredCount++
                Write-Output "SUCCESS: Transferred meeting '$MeetingSubject' from $UserPrincipalName to $ManagerEmail"
            }
            catch {
                $FailedCount++
                Write-Output "ERROR: Failed to transfer meeting '$MeetingSubject': $($_.Exception.Message)"
            }
        }

        $Success = $true
        Write-Output "SUCCESS: Meeting organizer transfer completed for user: $UserPrincipalName - Transferred: $TransferredCount, Failed: $FailedCount"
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
            Write-Output "ERROR: Failed to transfer meeting organizer after $MaxRetries attempts for user: $UserPrincipalName"
            Exit 1
        }
    }
} while (-not $Success -and $RetryCount -lt $MaxRetries)

# Disconnect from Exchange Online
if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
    Disconnect-ExchangeOnline -Confirm:$false
}
