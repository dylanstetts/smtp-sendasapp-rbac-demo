[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$AppId,

    [Parameter(Mandatory)]
    [string]$ServicePrincipalObjectId,

    [string]$DisplayName = 'SendAsAppDemo',

    [Parameter(Mandatory)]
    [string]$ScopeName,

    [Parameter(Mandatory)]
    [string]$RecipientRestrictionFilter,

    [string]$AssignmentName = 'SendAsAppDemo-SMTP-Scope',

    [string]$RoleName = 'Application SMTP.SendAsApp',

    [string]$Organization,

    [switch]$UseDeviceAuthentication,

    [switch]$ForceReconnect
)

. "$PSScriptRoot/Common/ExchangeAppRbac.Helpers.ps1"

Write-Step -Message 'Connecting to Exchange Online'
Connect-DemoExchangeOnline -Organization $Organization -UseDeviceAuthentication:$UseDeviceAuthentication -ForceReconnect:$ForceReconnect

Write-Step -Message 'Resolving the Exchange service principal pointer'
$exchangeServicePrincipal = Get-DemoExchangeServicePrincipal -AppId $AppId -ObjectId $ServicePrincipalObjectId -DisplayName $DisplayName
if (-not $exchangeServicePrincipal -and $PSCmdlet.ShouldProcess($DisplayName, 'Create Exchange Online service principal pointer')) {
    $exchangeServicePrincipal = New-ServicePrincipal -AppId $AppId -ObjectId $ServicePrincipalObjectId -DisplayName $DisplayName
}

if (-not $exchangeServicePrincipal) {
    throw 'The Exchange service principal pointer could not be resolved.'
}

Write-Step -Message 'Resolving the Application SMTP.SendAsApp management role'
$role = Get-ManagementRole -Identity $RoleName -ErrorAction Stop

Write-Step -Message 'Resolving or creating the management scope'
$managementScope = Get-DemoManagementScope -Name $ScopeName
if (-not $managementScope -and $PSCmdlet.ShouldProcess($ScopeName, 'Create Exchange Online management scope')) {
    $managementScope = New-ManagementScope -Name $ScopeName -RecipientRestrictionFilter $RecipientRestrictionFilter
}

if (-not $managementScope) {
    throw 'The Exchange management scope could not be resolved.'
}

if ($managementScope.RecipientFilter -ne $RecipientRestrictionFilter) {
    throw "The existing management scope '$ScopeName' uses a different RecipientFilter. Expected '$RecipientRestrictionFilter' but found '$($managementScope.RecipientFilter)'."
}

Write-Step -Message 'Resolving or creating the role assignment'
$roleAssignment = Get-DemoRoleAssignment -Name $AssignmentName
if ($roleAssignment) {
    if ($roleAssignment.Role -ne $RoleName) {
        throw "The existing role assignment '$AssignmentName' uses role '$($roleAssignment.Role)' instead of '$RoleName'."
    }

    if ($roleAssignment.CustomResourceScope -ne $ScopeName) {
        throw "The existing role assignment '$AssignmentName' targets scope '$($roleAssignment.CustomResourceScope)' instead of '$ScopeName'."
    }
}
elseif ($PSCmdlet.ShouldProcess($AssignmentName, 'Create Application SMTP.SendAsApp role assignment')) {
    $roleAssignment = New-ManagementRoleAssignment -Name $AssignmentName -Role $RoleName -App $exchangeServicePrincipal.ObjectId -CustomResourceScope $ScopeName -Force
}

if (-not $roleAssignment) {
    throw 'The role assignment could not be resolved.'
}

Write-DemoSummary -Title 'Exchange service principal summary' -InputObject ([pscustomobject]@{
        DisplayName = $exchangeServicePrincipal.DisplayName
        AppId = $exchangeServicePrincipal.AppId
        ObjectId = $exchangeServicePrincipal.ObjectId
    })

Write-DemoSummary -Title 'Management scope summary' -InputObject ([pscustomobject]@{
        Name = $managementScope.Name
        RecipientFilter = $managementScope.RecipientFilter
        ScopeRestrictionType = $managementScope.ScopeRestrictionType
    })

Write-DemoSummary -Title 'Role assignment summary' -InputObject ([pscustomobject]@{
        Name = $roleAssignment.Name
        Role = $role.Name
        Scope = $ScopeName
        AppObjectId = $exchangeServicePrincipal.ObjectId
    })
