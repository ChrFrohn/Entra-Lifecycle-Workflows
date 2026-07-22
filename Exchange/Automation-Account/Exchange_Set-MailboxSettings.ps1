<#
.SYNOPSIS
    Configures mailbox settings for a specified user in Exchange Online.

.DESCRIPTION
    This script configures regional settings, calendar preferences, mailbox size limits, auditing,
    litigation hold, retention policies, and client access settings for a specified user mailbox in
    Exchange Online. Used for standardized mailbox configuration during user onboarding.
    The script:
    - Retrieves the current user information from Entra ID
    - Applies standardized mailbox, regional, calendar, compliance, and client access settings
    - Uses a check-before-change pattern to avoid unnecessary updates
    - Includes retry logic for transient Exchange Online connection issues
    
    Designed for Azure Automation accounts using managed identity authentication.

.PARAMETER UserPrincipalNameOrObjectId
    The User Principal Name (UPN) or Entra ID Object ID of the user whose mailbox 
    should be configured with standardized settings.
    Example: "user@christianfrohn.dk" or "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    .\Exchange_Set-MailboxSettings.ps1 -UserPrincipalNameOrObjectId "user@christianfrohn.dk"
    Configures all mailbox settings for user@christianfrohn.dk with standardized company policies

.EXAMPLE
    .\Exchange_Set-MailboxSettings.ps1 -UserPrincipalNameOrObjectId "12345678-1234-1234-1234-123456789012"
    Configures mailbox settings using the Entra ID Object ID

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
    
    Configuration Applied (customize these values for your organization):
    - Regional: Language, time zone, date/time formats
    - Calendar: Week numbers, first day of week, weather unit, working hours time zone
    - Mailbox: Send/receive size limits, auditing, litigation hold duration
    - Client Access: OWA, mobile, POP, IMAP, SMTP authentication settings
    - Calendar Permissions: Default user permissions, calendar editor permissions
    - Policies: Retention policy, OWA mailbox policy

.LINK
    https://github.com/ChrFrohn/Entra-Lifecycle-Workflows
    https://www.christianfrohn.dk
#>

param (
    [Parameter(Mandatory = $true)] 
    [string]$UserPrincipalNameOrObjectId
)

# Configuration - Exchange organization domain
$ExchangeOrganization = ""  # Your Exchange Online organization domain (e.g., "christianfrohn.dk")

# Configuration - Policy names (customize for your environment)
$RetentionPolicyName = ""  # Your retention policy name (e.g., "Default MRM Policy")
$OwaMailboxPolicyName = ""  # Your OWA policy name (e.g., "OwaMailboxPolicy-Default")

# Configuration - Regional Settings (customize for your region)
$Language = ""  # Language code (e.g., "en-US", "da-DK", "de-DE")
$TimeZone = ""  # Time zone name (e.g., "Romance Standard Time", "Eastern Standard Time")
$DateFormat = ""  # Date format (e.g., "dd-MMM-yy", "MM/dd/yyyy")
$TimeFormat = ""  # Time format (e.g., "HH:mm", "h:mm tt")

# Configuration - Calendar Settings
$ShowWeekNumbers = $true  # Show week numbers in calendar
$FirstWeekOfYear = ""  # First week of year setting (e.g., "FirstFourDayWeek")
$WeatherUnit = ""  # Weather unit (e.g., "Celsius", "Fahrenheit")
$WeekStartDay = ""  # First day of week (e.g., "Monday", "Sunday")
$WorkingHoursTimeZone = ""  # Working hours time zone (e.g., "Romance Standard Time")

# Configuration - Mailbox Settings
$MaxSendSize = 150MB  # Maximum send size in MB
$MaxReceiveSize = 150MB  # Maximum receive size in MB
$AuditLogAgeLimit = 365  # Audit log retention in days
$LitigationHoldDuration = 3700  # Litigation hold duration in days

# Configuration - Client Access Settings
$OWAforDevicesEnabled = $false  # Enable Outlook Web App for devices
$OWAEnabled = $true  # Enable Outlook Web App
$PopEnabled = $false  # Enable POP3
$IMAPEnabled = $false  # Enable IMAP
$SmtpClientAuthenticationDisabled = $true  # Disable SMTP authentication

# Configuration - Calendar Permissions
$DefaultCalendarAccessRights = ""  # Default user calendar permissions (e.g., "LimitedDetails", "AvailabilityOnly")
$CalendarEditorsGroup = ""  # Security group for calendar editors (e.g., "Exchange Role - Calendar editors")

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

        # Regional and Calendar Settings
        try {
            # Get current regional settings to check if changes are needed
            $CurrentRegional = Get-MailboxRegionalConfiguration -Identity $UserPrincipalName -ErrorAction Stop
            if ($CurrentRegional.Language -ne $Language -or 
                $CurrentRegional.DateFormat -ne $DateFormat -or 
                $CurrentRegional.TimeZone -ne $TimeZone -or 
                $CurrentRegional.TimeFormat -ne $TimeFormat) {
                Set-MailboxRegionalConfiguration -Identity $UserPrincipalName `
                    -Language $Language `
                    -LocalizeDefaultFolderName `
                    -DateFormat $DateFormat `
                    -TimeZone $TimeZone `
                    -TimeFormat $TimeFormat `
                    -WarningAction SilentlyContinue
                Write-Output "SUCCESS: Regional configuration updated for $UserPrincipalName"    
            } else {
                Write-Output "INFO: Regional configuration already correct for $UserPrincipalName"
            }
        }
        catch {
            Write-Output "ERROR: Regional configuration failed for $UserPrincipalName - $($_.Exception.Message)"
        }

        try {
            # Get current calendar settings to check if changes are needed
            $CurrentCalendar = Get-MailboxCalendarConfiguration -Identity $UserPrincipalName -ErrorAction Stop
            if ($CurrentCalendar.ShowWeekNumbers -ne $ShowWeekNumbers -or 
                $CurrentCalendar.FirstWeekOfYear -ne $FirstWeekOfYear -or 
                $CurrentCalendar.WeatherUnit -ne $WeatherUnit -or 
                $CurrentCalendar.WeekStartDay -ne $WeekStartDay -or 
                $CurrentCalendar.WorkingHoursTimeZone -ne $WorkingHoursTimeZone) {
                # Use individual commands with only supported parameters to avoid deprecation warnings
                Set-MailboxCalendarConfiguration -Identity $UserPrincipalName -ShowWeekNumbers $ShowWeekNumbers -WarningAction SilentlyContinue -ErrorAction Stop
                Set-MailboxCalendarConfiguration -Identity $UserPrincipalName -FirstWeekOfYear $FirstWeekOfYear -WarningAction SilentlyContinue -ErrorAction Stop
                Set-MailboxCalendarConfiguration -Identity $UserPrincipalName -WeatherUnit $WeatherUnit -WarningAction SilentlyContinue -ErrorAction Stop
                Set-MailboxCalendarConfiguration -Identity $UserPrincipalName -WeekStartDay $WeekStartDay -WarningAction SilentlyContinue -ErrorAction Stop
                Set-MailboxCalendarConfiguration -Identity $UserPrincipalName -WorkingHoursTimeZone $WorkingHoursTimeZone -WarningAction SilentlyContinue -ErrorAction Stop
                Write-Output "SUCCESS: Calendar configuration updated for $UserPrincipalName"
            } else {
                Write-Output "INFO: Calendar configuration already correct for $UserPrincipalName"
            }
        }
        catch {
            Write-Output "ERROR: Calendar configuration failed for $UserPrincipalName - $($_.Exception.Message)"
        }

        # Mailbox Configuration
        try {
            # Get current mailbox settings to check if changes are needed
            $CurrentMailbox = Get-Mailbox -Identity $UserPrincipalName -ErrorAction Stop
            $NeedsUpdate = $false
            
            # Compare MaxSendSize and MaxReceiveSize as bytes for accurate comparison
            $CurrentMaxSendBytes = $CurrentMailbox.MaxSendSize.Value.ToBytes()
            $CurrentMaxReceiveBytes = $CurrentMailbox.MaxReceiveSize.Value.ToBytes()
            $TargetMaxSendBytes = $MaxSendSize
            $TargetMaxReceiveBytes = $MaxReceiveSize
            
            if ($CurrentMaxSendBytes -ne $TargetMaxSendBytes -or 
                $CurrentMaxReceiveBytes -ne $TargetMaxReceiveBytes -or
                $CurrentMailbox.AuditEnabled -ne $true -or
                $CurrentMailbox.LitigationHoldEnabled -ne $true -or
                $CurrentMailbox.RetentionPolicy -ne $RetentionPolicyName) {
                $NeedsUpdate = $true
            }
            
            if ($NeedsUpdate) {
                Set-Mailbox -Identity $UserPrincipalName `
                    -MaxSendSize $MaxSendSize `
                    -MaxReceiveSize $MaxReceiveSize `
                    -AuditEnabled $true `
                    -AuditLogAgeLimit $AuditLogAgeLimit `
                    -AuditOwner Create,SoftDelete,HardDelete,Update,Move,MoveToDeletedItems,MailboxLogin `
                    -AuditDelegate Create,FolderBind,SendAs,SendOnBehalf,SoftDelete,HardDelete,Update,Move,MoveToDeletedItems `
                    -AuditAdmin Create,FolderBind,MailItemsAccessed,SendAs,SendOnBehalf,SoftDelete,HardDelete,Update,Move,Copy,MoveToDeletedItems `
                    -LitigationHoldEnabled:$true `
                    -LitigationHoldDuration $LitigationHoldDuration `
                    -RetentionPolicy $RetentionPolicyName `
                    -WarningAction SilentlyContinue
                Write-Output "SUCCESS: Mailbox settings and compliance configuration updated for $UserPrincipalName"
            } else {
                Write-Output "INFO: Mailbox settings already correct for $UserPrincipalName"
            }
        }
        catch {
            Write-Output "ERROR: Mailbox configuration failed for $UserPrincipalName - $($_.Exception.Message)"
        }

        # CAS Mailbox Configuration
        try {
            # Get current CAS mailbox settings to check if changes are needed
            $CurrentCAS = Get-CASMailbox -Identity $UserPrincipalName -ErrorAction Stop
            $NeedsUpdate = $false
            
            if ($CurrentCAS.OWAforDevicesEnabled -ne $OWAforDevicesEnabled -or
                $CurrentCAS.OWAEnabled -ne $OWAEnabled -or
                $CurrentCAS.PopEnabled -ne $PopEnabled -or
                $CurrentCAS.IMAPEnabled -ne $IMAPEnabled -or
                $CurrentCAS.OwaMailboxPolicy -ne $OwaMailboxPolicyName -or
                $CurrentCAS.SmtpClientAuthenticationDisabled -ne $SmtpClientAuthenticationDisabled) {
                $NeedsUpdate = $true
            }
            
            if ($NeedsUpdate) {
                Set-CASMailbox -Identity $UserPrincipalName `
                    -OWAforDevicesEnabled:$OWAforDevicesEnabled `
                    -OWAEnabled:$OWAEnabled `
                    -PopEnabled:$PopEnabled `
                    -IMAPEnabled:$IMAPEnabled `
                    -OwaMailboxPolicy $OwaMailboxPolicyName `
                    -SmtpClientAuthenticationDisabled $SmtpClientAuthenticationDisabled `
                    -WarningAction SilentlyContinue
                Write-Output "SUCCESS: Client access settings updated for $UserPrincipalName"
            } else {
                Write-Output "INFO: Client access settings already correct for $UserPrincipalName"
            }
        }
        catch {
            Write-Output "ERROR: Client access settings failed for $UserPrincipalName - $($_.Exception.Message)"
        }

        # Calendar Permissions
        try {
            # Check current default calendar permissions
            $CurrentDefaultPermission = Get-MailboxFolderPermission -Identity "${UserPrincipalName}:\Calendar" -User Default -ErrorAction SilentlyContinue
            if ($CurrentDefaultPermission.AccessRights -ne $DefaultCalendarAccessRights) {
                Set-MailboxFolderPermission -Identity "${UserPrincipalName}:\Calendar" `
                    -User Default `
                    -AccessRights $DefaultCalendarAccessRights `
                    -WarningAction SilentlyContinue
                Write-Output "SUCCESS: Default calendar permissions updated for $UserPrincipalName"
            } else {
                Write-Output "INFO: Default calendar permissions already correct for $UserPrincipalName"
            }
        }
        catch {
            Write-Output "ERROR: Default calendar permissions failed for $UserPrincipalName - $($_.Exception.Message)"
        }

        try {
            # Check if calendar editors permission already exists
            $ExistingPermission = Get-MailboxFolderPermission -Identity "${UserPrincipalName}:\Calendar" -User $CalendarEditorsGroup -ErrorAction SilentlyContinue
            if (-not $ExistingPermission) {
                Add-MailboxFolderPermission -Identity "${UserPrincipalName}:\Calendar" `
                    -User $CalendarEditorsGroup `
                    -AccessRights Owner `
                    -WarningAction SilentlyContinue
                Write-Output "SUCCESS: Calendar editor permissions added for $UserPrincipalName"
            } else {
                Write-Output "INFO: Calendar editor permissions already exist for $UserPrincipalName"
            }
        }
        catch {
            Write-Output "ERROR: Calendar editor permissions failed for $UserPrincipalName - $($_.Exception.Message)"
        }

        $Success = $true
        Write-Output "SUCCESS: Mailbox configuration completed for user: $UserPrincipalName"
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
            Write-Output "ERROR: Failed to configure mailbox after $MaxRetries attempts for user: $UserPrincipalName"
            Exit 1
        }
    }
} while (-not $Success -and $RetryCount -lt $MaxRetries)

# Disconnect from Exchange Online
if (Get-PSSession -Name "ExchangeOnlineInternalSession*" -ErrorAction SilentlyContinue) {
    Disconnect-ExchangeOnline -Confirm:$false
}
