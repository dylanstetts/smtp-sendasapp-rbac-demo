[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$AppId,

    [Parameter(Mandatory)]
    [string]$ServicePrincipalObjectId,

    [Parameter(Mandatory)]
    [string]$ScopeName,

    [Parameter(Mandatory)]
    [string]$AssignmentName,

    [Parameter(Mandatory)]
    [string]$InScopeMailbox,

    [Parameter(Mandatory)]
    [string]$OutOfScopeMailbox,

    [string]$DisplayName = 'SendAsAppDemo',

    [string]$RoleName = 'Application SMTP.SendAsApp',

    [string]$Organization,

    [switch]$UseDeviceAuthentication,

    [switch]$ForceReconnect
)

. "$PSScriptRoot/Common/ExchangeAppRbac.Helpers.ps1"

$failures = [System.Collections.Generic.List[string]]::new()

Write-Step -Message 'Validating the Microsoft Entra application state'
Connect-DemoGraph -Scopes @(
    'Application.Read.All',
    'Directory.Read.All'
)

$application = Get-MgApplication -Filter "appId eq '$AppId'" -Property Id,AppId,DisplayName,KeyCredentials | Select-Object -First 1
if (-not $application) {
    $failures.Add("App registration with AppId '$AppId' was not found.")
}

$servicePrincipal = Get-MgServicePrincipal -Filter "appId eq '$AppId'" -Property Id,AppId,DisplayName | Select-Object -First 1
if (-not $servicePrincipal) {
    $failures.Add("Microsoft Entra service principal with AppId '$AppId' was not found.")
}
elseif ($servicePrincipal.Id -ne $ServicePrincipalObjectId) {
    $failures.Add("Provided ServicePrincipalObjectId '$ServicePrincipalObjectId' does not match the resolved Microsoft Entra service principal '$($servicePrincipal.Id)'.")
}

$exchangeOnlineServicePrincipal = Get-DemoExchangeResourceServicePrincipal
$smtpSendAsRole = if ($exchangeOnlineServicePrincipal) { Get-DemoAppRole -ServicePrincipal $exchangeOnlineServicePrincipal -RoleValue 'SMTP.SendAsApp' } else { $null }
$assignedRoleValues = @()

if ($servicePrincipal -and $exchangeOnlineServicePrincipal) {
    $appRoleAssignments = @(Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $servicePrincipal.Id -All)
    $exchangeAssignments = $appRoleAssignments | Where-Object { $_.ResourceId -eq $exchangeOnlineServicePrincipal.Id }
    foreach ($assignment in $exchangeAssignments) {
        $roleValue = ($exchangeOnlineServicePrincipal.AppRoles | Where-Object { $_.Id -eq $assignment.AppRoleId } | Select-Object -ExpandProperty Value -First 1)
        if ($roleValue) {
            $assignedRoleValues += $roleValue
        }
    }

    if ($smtpSendAsRole -and ($exchangeAssignments | Where-Object { $_.AppRoleId -eq $smtpSendAsRole.Id })) {
        Write-Warning 'SMTP.SendAsApp is assigned as an Entra app permission. This should be REMOVED.'
        Write-Warning 'Per Microsoft guidance, including the SMTP.SendAsApp claim triggers an unnecessary'
        Write-Warning 'mailbox permission check. The correct RBAC-only flow does not use Entra app permissions.'
    }
}

$unexpectedExchangePermissions = @($assignedRoleValues | Sort-Object -Unique)
if ($unexpectedExchangePermissions.Count -gt 0) {
    Write-Warning ("The app has Exchange Online application permissions assigned in Microsoft Entra ID: " + ($unexpectedExchangePermissions -join ', '))
    Write-Warning 'For RBAC-only SMTP onboarding, no Entra app permissions should be present.'
}

Write-Step -Message 'Validating Exchange Online RBAC configuration'
Connect-DemoExchangeOnline -Organization $Organization -UseDeviceAuthentication:$UseDeviceAuthentication -ForceReconnect:$ForceReconnect

$exchangeServicePrincipal = Get-DemoExchangeServicePrincipal -AppId $AppId -ObjectId $ServicePrincipalObjectId -DisplayName $DisplayName
if (-not $exchangeServicePrincipal) {
    $failures.Add('The Exchange Online service principal pointer was not found.')
}

$managementScope = Get-DemoManagementScope -Name $ScopeName
if (-not $managementScope) {
    $failures.Add("Management scope '$ScopeName' was not found.")
}

$roleAssignment = Get-DemoRoleAssignment -Name $AssignmentName
if (-not $roleAssignment) {
    $failures.Add("Role assignment '$AssignmentName' was not found.")
}
elseif ($roleAssignment.Role -ne $RoleName) {
    $failures.Add("Role assignment '$AssignmentName' uses role '$($roleAssignment.Role)' instead of '$RoleName'.")
}

if ($exchangeServicePrincipal) {
    Write-Step -Message 'Running Test-ServicePrincipalAuthorization checks'
    $inScopeResults = @(Test-ServicePrincipalAuthorization -Identity $exchangeServicePrincipal.ObjectId -Resource $InScopeMailbox)
    $outOfScopeResults = @(Test-ServicePrincipalAuthorization -Identity $exchangeServicePrincipal.ObjectId -Resource $OutOfScopeMailbox)

    $inScopeMatch = $inScopeResults | Where-Object {
        $_.RoleName -eq $RoleName -or $_.GrantedPermissions -contains 'SMTP.SendAsApp'
    } | Select-Object -First 1

    $outOfScopeMatch = $outOfScopeResults | Where-Object {
        $_.RoleName -eq $RoleName -or $_.GrantedPermissions -contains 'SMTP.SendAsApp'
    } | Select-Object -First 1

    if (-not $inScopeMatch) {
        $failures.Add("Test-ServicePrincipalAuthorization did not return a '$RoleName' result for in-scope mailbox '$InScopeMailbox'.")
    }
    elseif (-not $inScopeMatch.InScope) {
        $failures.Add("Mailbox '$InScopeMailbox' is expected to be in scope, but Test-ServicePrincipalAuthorization returned InScope=False.")
    }

    if (-not $outOfScopeMatch) {
        $failures.Add("Test-ServicePrincipalAuthorization did not return a '$RoleName' result for out-of-scope mailbox '$OutOfScopeMailbox'.")
    }
    elseif ($outOfScopeMatch.InScope) {
        $failures.Add("Mailbox '$OutOfScopeMailbox' is expected to be out of scope, but Test-ServicePrincipalAuthorization returned InScope=True.")
    }

    Write-DemoSummary -Title 'Authorization result for the in-scope mailbox' -InputObject ($inScopeMatch ?? [pscustomobject]@{ Mailbox = $InScopeMailbox; Result = 'Missing' })
    Write-DemoSummary -Title 'Authorization result for the out-of-scope mailbox' -InputObject ($outOfScopeMatch ?? [pscustomobject]@{ Mailbox = $OutOfScopeMailbox; Result = 'Missing' })
}

if ($application) {
    Write-DemoSummary -Title 'App registration summary' -InputObject ([pscustomobject]@{
            DisplayName = $application.DisplayName
            AppId = $application.AppId
            ApplicationObjectId = $application.Id
            KeyCredentialCount = @($application.KeyCredentials).Count
        })
}

if ($servicePrincipal) {
    Write-DemoSummary -Title 'Microsoft Entra service principal summary' -InputObject ([pscustomobject]@{
            DisplayName = $servicePrincipal.DisplayName
            AppId = $servicePrincipal.AppId
            ServicePrincipalObjectId = $servicePrincipal.Id
            ExchangeAppRoleAssignments = if ($assignedRoleValues.Count -gt 0) { $assignedRoleValues -join ', ' } else { '<none>' }
        })
}

if ($exchangeServicePrincipal) {
    Write-DemoSummary -Title 'Exchange service principal summary' -InputObject ([pscustomobject]@{
            DisplayName = $exchangeServicePrincipal.DisplayName
            AppId = $exchangeServicePrincipal.AppId
            ObjectId = $exchangeServicePrincipal.ObjectId
        })
}

if ($managementScope) {
    Write-DemoSummary -Title 'Management scope summary' -InputObject ([pscustomobject]@{
            Name = $managementScope.Name
            RecipientFilter = $managementScope.RecipientFilter
        })
}

if ($roleAssignment) {
    Write-DemoSummary -Title 'Role assignment summary' -InputObject ([pscustomobject]@{
            Name = $roleAssignment.Name
            Role = $roleAssignment.Role
            Scope = $roleAssignment.CustomResourceScope
        })
}

if ($failures.Count -gt 0) {
    Write-Host ''
    Write-Host 'Validation failed:' -ForegroundColor Red
    $failures | ForEach-Object { Write-Host "  - $_" -ForegroundColor Red }
    exit 1
}

Write-Host ''
Write-Host 'Validation succeeded.' -ForegroundColor Green