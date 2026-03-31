[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$DisplayName = 'SendAsAppDemo',
    [string]$CertificatePath,
    [string]$CertificatePassword,
    [string]$AppId,
    [switch]$UseExistingOnly
)

. "$PSScriptRoot/Common/ExchangeAppRbac.Helpers.ps1"

Write-Step -Message 'Connecting to Microsoft Graph'
Connect-DemoGraph -Scopes @(
    'Application.ReadWrite.All',
    'Directory.ReadWrite.All'
)

$application = $null
if ($AppId) {
    $application = Get-MgApplication -Filter "appId eq '$AppId'" -Property Id,AppId,DisplayName,KeyCredentials | Select-Object -First 1
}
elseif ($DisplayName) {
    $application = Get-MgApplication -Filter "displayName eq '$DisplayName'" -Property Id,AppId,DisplayName,KeyCredentials | Select-Object -First 1
}

$certificate = $null
if ($CertificatePath) {
    $certificate = ConvertTo-DemoCertificate -Path $CertificatePath -Password $CertificatePassword
}

if (-not $application) {
    if ($UseExistingOnly) {
        throw 'The target app registration was not found and -UseExistingOnly was specified.'
    }

    if (-not $certificate) {
        throw 'CertificatePath is required when creating a new app registration.'
    }

    $keyCredential = @{
        Type = 'AsymmetricX509Cert'
        Usage = 'Verify'
        DisplayName = "$DisplayName certificate"
        Key = [Convert]::ToBase64String($certificate.RawData)
        CustomKeyIdentifier = [Convert]::ToBase64String($certificate.GetCertHash())
        StartDateTime = $certificate.NotBefore
        EndDateTime = $certificate.NotAfter
    }

    if ($PSCmdlet.ShouldProcess($DisplayName, 'Create Microsoft Entra application registration')) {
        $createdApplication = New-MgApplication -DisplayName $DisplayName -SignInAudience AzureADMyOrg -KeyCredentials @($keyCredential)
        $application = Get-MgApplication -ApplicationId $createdApplication.Id -Property Id,AppId,DisplayName,KeyCredentials
    }
}

if (-not $application) {
    throw 'Application registration could not be resolved.'
}

Write-Step -Message 'Resolving or creating the Microsoft Entra service principal'
$servicePrincipal = Get-MgServicePrincipal -Filter "appId eq '$($application.AppId)'" -Property Id,AppId,DisplayName | Select-Object -First 1
if (-not $servicePrincipal -and $PSCmdlet.ShouldProcess($application.AppId, 'Create Microsoft Entra service principal')) {
    $servicePrincipal = New-MgServicePrincipal -AppId $application.AppId -Property Id,AppId,DisplayName
}

if (-not $servicePrincipal) {
    throw 'Service principal could not be resolved.'
}

Write-Step -Message 'Checking for SMTP.SendAsApp Entra app permission (should NOT be present)'
$exchangeOnlineServicePrincipal = Get-DemoExchangeResourceServicePrincipal
$smtpSendAsRole = if ($exchangeOnlineServicePrincipal) { Get-DemoAppRole -ServicePrincipal $exchangeOnlineServicePrincipal -RoleValue 'SMTP.SendAsApp' } else { $null }
$existingSmtpAssignment = $null

if ($servicePrincipal -and $exchangeOnlineServicePrincipal -and $smtpSendAsRole) {
    $existingRoleAssignments = @(Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $servicePrincipal.Id -All)
    $existingSmtpAssignment = $existingRoleAssignments | Where-Object {
        $_.ResourceId -eq $exchangeOnlineServicePrincipal.Id -and $_.AppRoleId -eq $smtpSendAsRole.Id
    } | Select-Object -First 1
}

if ($existingSmtpAssignment) {
    Write-Warning 'The SMTP.SendAsApp Entra app permission is assigned to this service principal.'
    Write-Warning 'Per Microsoft guidance, this permission should NOT be present for RBAC-only SMTP onboarding.'
    Write-Warning 'Having the SMTP.SendAsApp claim triggers an unnecessary mailbox permission check and may'
    Write-Warning 'require Add-MailboxPermission -AccessRights FullAccess to work around the resulting failure.'
    Write-Warning 'Remove the SMTP.SendAsApp app role assignment from the Entra service principal to use pure RBAC.'
}

$keyCredentialCount = @($application.KeyCredentials).Count

Write-DemoSummary -Title 'App registration summary' -InputObject ([pscustomobject]@{
        DisplayName = $application.DisplayName
        AppId = $application.AppId
        ApplicationObjectId = $application.Id
        KeyCredentialCount = $keyCredentialCount
        ProvidedCertificateThumbprint = if ($certificate) { $certificate.Thumbprint } else { '<not supplied>' }
    })

Write-DemoSummary -Title 'Service principal summary' -InputObject ([pscustomobject]@{
        DisplayName = $servicePrincipal.DisplayName
        AppId = $servicePrincipal.AppId
        ServicePrincipalObjectId = $servicePrincipal.Id
    })

Write-DemoSummary -Title 'Entra SMTP.SendAsApp permission check' -InputObject ([pscustomobject]@{
        SmtpSendAsAppAssigned = [bool]$existingSmtpAssignment
        Recommendation = if ($existingSmtpAssignment) { 'REMOVE - triggers mailbox permission check' } else { 'OK - not present, RBAC-only flow will work' }
    })

Write-Host ''
Write-Host 'Values to use for Exchange setup:' -ForegroundColor Yellow
Write-Host "  AppId: $($application.AppId)"
Write-Host "  ServicePrincipalObjectId: $($servicePrincipal.Id)"
