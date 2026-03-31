Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Write-Step {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Message
    )

    Write-Host ""
    Write-Host "==> $Message" -ForegroundColor Cyan
}

function Require-Module {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Name
    )

    if (-not (Get-Module -ListAvailable -Name $Name)) {
        throw "Required PowerShell module '$Name' is not installed."
    }

    Import-Module $Name -ErrorAction Stop | Out-Null
}

function Connect-DemoGraph {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$Scopes
    )

    Require-Module -Name Microsoft.Graph.Authentication
    Require-Module -Name Microsoft.Graph.Applications

    $context = $null
    try {
        $context = Get-MgContext -ErrorAction Stop
    }
    catch {
        $context = $null
    }

    if (-not $context) {
        Connect-MgGraph -Scopes $Scopes -NoWelcome | Out-Null
    }
}

function Connect-DemoExchangeOnline {
    [CmdletBinding()]
    param(
        [string]$Organization,
        [switch]$UseDeviceAuthentication,
        [switch]$ForceReconnect
    )

    Require-Module -Name ExchangeOnlineManagement

    if ($ForceReconnect) {
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
    }

    $activeConnections = @()
    if (Get-Command -Name Get-ConnectionInformation -ErrorAction SilentlyContinue) {
        $activeConnections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.TokenStatus -eq 'Active' })
    }

    if ($activeConnections.Count -gt 0) {
        return
    }

    $connectParameters = @{ ShowBanner = $false }
    if ($Organization) {
        $connectParameters.Organization = $Organization
    }
    if ($UseDeviceAuthentication) {
        $connectParameters.Device = $true
    }

    Connect-ExchangeOnline @connectParameters | Out-Null
}

function ConvertTo-DemoCertificate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [string]$Password
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Certificate file not found: $Path"
    }

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -in @('.pfx', '.p12')) {
        if ($Password) {
            $securePassword = ConvertTo-SecureString -String $Password -AsPlainText -Force
            return [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
                $Path,
                $securePassword,
                [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
        }

        return [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
            $Path,
            $null,
            [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
    }

    return [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($Path)
}

function Get-DemoExchangeResourceServicePrincipal {
    [CmdletBinding()]
    param()

    $exchangeOnlineAppId = '00000002-0000-0ff1-ce00-000000000000'
    return Get-MgServicePrincipal -Filter "appId eq '$exchangeOnlineAppId'" -Property Id,AppId,DisplayName,AppRoles | Select-Object -First 1
}

function Get-DemoAppRole {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object]$ServicePrincipal,
        [Parameter(Mandatory)]
        [string]$RoleValue
    )

    return @($ServicePrincipal.AppRoles | Where-Object { $_.Value -eq $RoleValue -and $_.AllowedMemberTypes -contains 'Application' }) | Select-Object -First 1
}

function Get-DemoExchangeServicePrincipal {
    [CmdletBinding()]
    param(
        [string]$AppId,
        [string]$ObjectId,
        [string]$DisplayName
    )

    $matches = @()

    foreach ($identity in @($ObjectId, $AppId, $DisplayName)) {
        if ([string]::IsNullOrWhiteSpace($identity)) {
            continue
        }

        try {
            $resolved = Get-ServicePrincipal -Identity $identity -ErrorAction Stop
            if ($resolved) {
                $matches += $resolved
            }
        }
        catch {
        }
    }

    if ($matches.Count -eq 0) {
        try {
            $matches = @(Get-ServicePrincipal -ErrorAction Stop | Where-Object {
                    ($AppId -and $_.AppId -eq $AppId) -or
                    ($ObjectId -and $_.ObjectId -eq $ObjectId) -or
                    ($DisplayName -and $_.DisplayName -eq $DisplayName)
                })
        }
        catch {
            $matches = @()
        }
    }

    return $matches | Select-Object -First 1
}

function Get-DemoManagementScope {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Name
    )

    try {
        return Get-ManagementScope -Identity $Name -ErrorAction Stop
    }
    catch {
        return $null
    }
}

function Get-DemoRoleAssignment {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Name
    )

    try {
        return Get-ManagementRoleAssignment -Identity $Name -ErrorAction Stop
    }
    catch {
        return $null
    }
}

function Write-DemoSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Title,
        [Parameter(Mandatory)]
        [object]$InputObject
    )

    Write-Host ""
    Write-Host $Title -ForegroundColor Green
    ($InputObject | Format-List | Out-String).TrimEnd() | Write-Host
}
