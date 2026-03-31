# SMTP SendAsApp RBAC Demo

This repo contains a .NET console application that sends mail through Exchange Online SMTP client submission with app-only OAuth, plus PowerShell scripts that provision and validate Exchange Application RBAC.

The correct onboarding flow uses **Exchange Application RBAC only** — the Entra app registration should have **no** Exchange Online application permissions assigned. Adding the `SMTP.SendAsApp` Entra app permission triggers an unnecessary mailbox-permission check that is not part of the RBAC path. See [SMTP app RBAC onboarding](https://learn.microsoft.com/en-us/exchange/client-developer/legacy-protocols/smtp-app-rbac-onboarding) for the authoritative guidance.

## What it includes

- A .NET 10 console sender using MSAL and MailKit.
- An Entra setup script that creates or verifies the app registration, service principal, and certificate credential. It does **not** assign any Exchange Online application permissions — see the RBAC-only note above.
- An Exchange Online setup script that creates or verifies the Exchange service principal pointer, management scope, and `Application SMTP.SendAsApp` role assignment.
- A validation script that checks the Entra app, Exchange RBAC authorization, and scope enforcement for one in-scope mailbox and one out-of-scope mailbox.

## Prerequisites

- .NET SDK 10 or later.
- PowerShell 7.
- ExchangeOnlineManagement PowerShell module.
- Microsoft Graph PowerShell modules for application management:
  - `Microsoft.Graph.Authentication`
  - `Microsoft.Graph.Applications`
- Exchange Online admin rights sufficient to run `New-ServicePrincipal`, `New-ManagementScope`, `New-ManagementRoleAssignment`, and `Test-ServicePrincipalAuthorization`.
- Microsoft Entra rights sufficient to create app registrations.
- A certificate with a private key for the sender app. The setup script uses the public key from the same certificate file when creating a new app registration.

## Environment variables for the console app

The sender app reads settings from command-line arguments first and environment variables second.

| Setting | Environment variable |
| --- | --- |
| Tenant ID | `SENDASAPP_TENANT_ID` |
| Client ID | `SENDASAPP_CLIENT_ID` |
| PFX path | `SENDASAPP_CERTIFICATE_PATH` |
| PFX password | `SENDASAPP_CERTIFICATE_PASSWORD` |
| Certificate thumbprint | `SENDASAPP_CERTIFICATE_THUMBPRINT` |
| Sender mailbox | `SENDASAPP_SENDER_MAILBOX` |
| Recipients | `SENDASAPP_RECIPIENTS` |
| Subject | `SENDASAPP_SUBJECT` |
| Body text | `SENDASAPP_BODY` |
| SMTP host | `SENDASAPP_SMTP_HOST` |
| SMTP port | `SENDASAPP_SMTP_PORT` |
| Timeout seconds | `SENDASAPP_TIMEOUT_SECONDS` |
| Display name | `SENDASAPP_FROM_DISPLAY_NAME` |
| Protocol log path | `SENDASAPP_PROTOCOL_LOG_PATH` |
| Verbose flag | `SENDASAPP_VERBOSE` |

Use either `SENDASAPP_CERTIFICATE_PATH` or `SENDASAPP_CERTIFICATE_THUMBPRINT`. A thumbprint lookup searches the `CurrentUser/My` and `LocalMachine/My` certificate stores.

## Build

```bash
dotnet build ./src/SendAsAppDemo/SendAsAppDemo.csproj
```

## Generate a certificate

On macOS, the simplest path is the included OpenSSL-based PowerShell script. It creates:

- a `.cer` file to upload to the app registration
- a `.pfx` file with the private key for the sender app

```powershell
./scripts/New-DemoAppCertificate.ps1 -Name "send-as-demo"
```

By default it writes to `./certs` and generates a random PFX password if you do not supply one.

Example with an explicit password:

```powershell
./scripts/New-DemoAppCertificate.ps1 \
  -Name "send-as-demo" \
  -Password "<your-pfx-password>"
```

Use the generated `.cer` when uploading a certificate in the Microsoft Entra app registration. Use the generated `.pfx` and password with `Setup-DemoEntraApp.ps1` and the sender app.

## Sender usage

Preflight token acquisition only:

```bash
dotnet run --project ./src/SendAsAppDemo -- preflight \
  --tenant-id <tenant-id> \
  --client-id <client-id> \
  --certificate-path ./certs/send-as-demo.pfx \
  --certificate-password <pfx-password> \
  --sender-mailbox sender@contoso.com
```

Send a message:

```bash
dotnet run --project ./src/SendAsAppDemo -- send \
  --tenant-id <tenant-id> \
  --client-id <client-id> \
  --certificate-path ./certs/send-as-demo.pfx \
  --certificate-password <pfx-password> \
  --sender-mailbox sender@contoso.com \
  --recipients recipient@contoso.com \
  --subject "SMTP.SendAsApp demo" \
  --body "Message sent with app-only SMTP OAuth and Exchange Application RBAC."
```

## Entra setup

Create a new app registration with a certificate credential. The script does **not** assign any Exchange Online application permissions — RBAC handles authorization without them:

```powershell
./scripts/Setup-DemoEntraApp.ps1 \
  -DisplayName "SendAsAppDemo" \
  -CertificatePath ./certs/send-as-demo.pfx \
  -CertificatePassword "<pfx-password>"
```

The script prints the values you need for Exchange setup:

- App ID
- Entra service principal object ID

> **Important:** If the app already has the `SMTP.SendAsApp` Entra permission assigned from a previous setup, the script will warn you to remove it. Leaving the Entra permission in place causes Exchange to enforce the legacy mailbox-permission check path instead of the RBAC path.

## Exchange RBAC setup

Create an Exchange management scope and assign `Application SMTP.SendAsApp` to the app inside that scope:

```powershell
./scripts/Setup-ExchangeRbacForSmtpSendAsApp.ps1 \
  -AppId <app-id> \
  -ServicePrincipalObjectId <entra-sp-object-id> \
  -DisplayName "SendAsAppDemo" \
  -ScopeName "SMTP Send Demo Scope" \
  -RecipientRestrictionFilter "CustomAttribute1 -eq 'SMTPDEMO'" \
  -AssignmentName "SendAsAppDemo-SMTP-Scope"
```

## Validation

Validate the entire setup with one mailbox that should be allowed and one that should be denied:

```powershell
./scripts/Validate-ExchangeRbacForSmtpSendAsApp.ps1 \
  -AppId <app-id> \
  -ServicePrincipalObjectId <entra-sp-object-id> \
  -ScopeName "SMTP Send Demo Scope" \
  -AssignmentName "SendAsAppDemo-SMTP-Scope" \
  -InScopeMailbox sender@contoso.com \
  -OutOfScopeMailbox blocked@contoso.com
```

## Recommended demo sequence

1. Create or obtain the certificate used by the app.
2. Run `Setup-DemoEntraApp.ps1` — creates the Entra app with **no** Exchange application permissions.
3. Run `Setup-ExchangeRbacForSmtpSendAsApp.ps1` with a mailbox scope filter.
4. Run `Validate-ExchangeRbacForSmtpSendAsApp.ps1`.
5. Run the sender app against an in-scope mailbox.
6. Run the sender app against an out-of-scope mailbox to confirm denial.

## Caveats

- The Entra app registration must have **no** Exchange Online application permissions. Adding the `SMTP.SendAsApp` Entra permission triggers an unrelated mailbox-permission check that causes `STOREDRV; mailbox logon failure` unless `FullAccess` is also granted — that is the legacy path, not the RBAC path. See [SMTP app RBAC onboarding](https://learn.microsoft.com/en-us/exchange/client-developer/legacy-protocols/smtp-app-rbac-onboarding).
- Because no Entra application permission is assigned, the OAuth token will not contain an `SMTP.SendAsApp` role claim. This is expected. The preflight command notes this explicitly.
- `Test-ServicePrincipalAuthorization` bypasses Exchange authorization cache, but live app behavior can lag after configuration changes. Expect propagation delays of roughly 30 minutes to 2 hours.
- If your app also has broader Exchange Online application permissions assigned outside this flow, effective access can become wider than the custom scope.
