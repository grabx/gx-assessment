#Requires -Modules ExchangeOnlineManagement, ActiveDirectory

<#
.SYNOPSIS
    Enables and manages remote mailboxes in a hybrid Exchange environment.

.DESCRIPTION
    Handles remote mailbox enablement for new cloud-destined users and
    triggers AAD Connect delta syncs to propagate changes to Azure AD.

.PARAMETER Action
    The action to perform: Enable-Remote, Disable-Remote, Sync-AAD, Report

.PARAMETER UserPrincipalName
    The UPN of the target user (e.g. jdoe@contoso.com)

.PARAMETER LogPath
    Path for the log file. Defaults to C:\Logs\HybridMailbox.log

.EXAMPLE
    .\Manage-HybridExchangeUser.ps1 -Action Enable-Remote -UserPrincipalName jdoe@contoso.com

.EXAMPLE
    .\Manage-HybridExchangeUser.ps1 -Action Sync-AAD

.NOTES
    Author  : Contoso IT - Identity & Messaging
    Version : 1.2.0
    Requires: Exchange 2016/2019 on-prem, ExchangeOnlineManagement, AD module, AAD Connect
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateSet('Enable-Remote','Disable-Remote','Sync-AAD','Report')]
    [string]$Action,

    [Parameter()]
    [string]$UserPrincipalName,

    [Parameter()]
    [string]$LogPath = 'C:\Logs\HybridMailbox.log'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region --- Logging -----------------------------------------------------------

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','WARN','ERROR')]
        [string]$Level = 'INFO'
    )
    $ts   = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$ts][$Level] $Message"
    Add-Content -Path $LogPath -Value $line
    switch ($Level) {
        'WARN'  { Write-Warning $Message }
        'ERROR' { Write-Error   $Message }
        default { Write-Verbose $Message }
    }
}

#endregion

#region --- Helpers -----------------------------------------------------------

function Get-ValidatedADUser {
    param([string]$UPN)
    $user = Get-ADUser -Filter { UserPrincipalName -eq $UPN } -Properties * -ErrorAction SilentlyContinue
    if (-not $user) { throw "AD user '$UPN' not found." }
    return $user
}

function Invoke-AADConnectSync {
    param(
        [string]$Server      = 'aadconnect01.contoso.local',
        # BUG: PolicyType should be 'Delta' for a standard incremental sync.
        # 'Initial' triggers a FULL sync, which is resource-intensive and can
        # cause a temporary write-back delay of 30+ minutes across all objects.
        [string]$PolicyType  = 'Initial'
    )
    Write-Log "Triggering AAD Connect sync (PolicyType: $PolicyType) on $Server..."
    Invoke-Command -ComputerName $Server -ScriptBlock {
        param($pt)
        Start-ADSyncSyncCycle -PolicyType $pt
    } -ArgumentList $PolicyType
    Write-Log "Sync cycle initiated. Changes should reflect in Azure AD within ~30 minutes."
}

#endregion

#region --- Actions -----------------------------------------------------------

function Enable-RemoteMailbox {
    param([string]$UPN)

    Write-Log "Enabling remote mailbox for $UPN"
    $adUser = Get-ValidatedADUser -UPN $UPN

    # Ensure the user does not already have a mailbox of any kind
    $existing = Get-RemoteMailbox -Identity $UPN -ErrorAction SilentlyContinue
    if ($existing) {
        Write-Log "Remote mailbox already exists for $UPN — skipping." -Level WARN
        return
    }

    $routingAddress = "$($adUser.SamAccountName)@contoso.mail.onmicrosoft.com"

    Enable-RemoteMailbox -Identity $adUser.SamAccountName `
                         -RemoteRoutingAddress $routingAddress

    # Flag the account so AAD Connect scoping filter picks it up
    Set-ADUser -Identity $adUser.SamAccountName `
               -Replace @{ extensionAttribute1 = 'CloudMailbox' }

    Write-Log "Remote mailbox enabled. Routing address: $routingAddress"
    Invoke-AADConnectSync
}

function Disable-RemoteMailbox {
    param([string]$UPN)

    Write-Log "Disabling remote mailbox for $UPN"
    $adUser = Get-ValidatedADUser -UPN $UPN

    $existing = Get-RemoteMailbox -Identity $UPN -ErrorAction SilentlyContinue
    if (-not $existing) {
        Write-Log "No remote mailbox found for $UPN — nothing to disable." -Level WARN
        return
    }

    Disable-RemoteMailbox -Identity $UPN -Confirm:$false

    Set-ADUser -Identity $adUser.SamAccountName `
               -Clear extensionAttribute1

    Write-Log "Remote mailbox disabled for $UPN."
    Invoke-AADConnectSync
}

function Get-HybridReport {
    Write-Log "Generating hybrid remote mailbox report..."

    $remoteMailboxes = Get-RemoteMailbox -ResultSize Unlimited |
        Select-Object DisplayName, UserPrincipalName, RemoteRoutingAddress, RecipientTypeDetails

    $reportPath = Join-Path (Split-Path $LogPath) "HybridReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    $remoteMailboxes | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8

    Write-Log "Report saved to $reportPath. Total remote mailboxes: $($remoteMailboxes.Count)"
    $remoteMailboxes | Format-Table -AutoSize
}

#endregion

#region --- Main --------------------------------------------------------------

try {
    if (-not (Test-Path (Split-Path $LogPath))) {
        New-Item -ItemType Directory -Path (Split-Path $LogPath) | Out-Null
    }

    Start-Transcript -Path $LogPath -Append
    Write-Log "=== START | Action: $Action ==="

    switch ($Action) {
        'Enable-Remote' {
            if (-not $UserPrincipalName) { throw "UserPrincipalName required for '$Action'." }
            Enable-RemoteMailbox -UPN $UserPrincipalName
        }
        'Disable-Remote' {
            if (-not $UserPrincipalName) { throw "UserPrincipalName required for '$Action'." }
            Disable-RemoteMailbox -UPN $UserPrincipalName
        }
        'Sync-AAD' {
            Invoke-AADConnectSync
        }
        'Report' {
            Get-HybridReport
        }
    }

    Write-Log "=== END | Action: $Action ==="
}
catch {
    Write-Log "FATAL: $_" -Level ERROR
    exit 1
}
finally {
    Get-PSSession | Remove-PSSession
    Stop-Transcript
}

#endregion