namespace SendAsAppDemo.Configuration;

internal sealed class AppOptions
{
    public string Command { get; init; } = string.Empty;

    public string TenantId { get; init; } = string.Empty;

    public string ClientId { get; init; } = string.Empty;

    public string Scope { get; init; } = "https://outlook.office365.com/.default";

    public string? CertificatePath { get; init; }

    public string? CertificatePassword { get; init; }

    public string? CertificateThumbprint { get; init; }

    public string SenderMailbox { get; init; } = string.Empty;

    public string[] Recipients { get; init; } = Array.Empty<string>();

    public string Subject { get; init; } = string.Empty;

    public string BodyText { get; init; } = string.Empty;

    public string SmtpHost { get; init; } = "smtp.office365.com";

    public int SmtpPort { get; init; } = 587;

    public int TimeoutSeconds { get; init; } = 100;

    public bool Verbose { get; init; }

    public string? ProtocolLogPath { get; init; }

    public string? FromDisplayName { get; init; }

    public static AppOptions Load(string command, IReadOnlyDictionary<string, string> arguments)
    {
        string? GetValue(string optionName, string envName)
        {
            if (arguments.TryGetValue(optionName, out var optionValue) && !string.IsNullOrWhiteSpace(optionValue))
            {
                return optionValue.Trim();
            }

            var environmentValue = Environment.GetEnvironmentVariable(envName);
            return string.IsNullOrWhiteSpace(environmentValue) ? null : environmentValue.Trim();
        }

        bool GetBoolean(string optionName, string envName)
        {
            var value = GetValue(optionName, envName);
            return value is not null && value.Equals("true", StringComparison.OrdinalIgnoreCase);
        }

        var tenantId = GetRequiredValue(GetValue("tenant-id", "SENDASAPP_TENANT_ID"), "tenant-id", "SENDASAPP_TENANT_ID");
        var clientId = GetRequiredValue(GetValue("client-id", "SENDASAPP_CLIENT_ID"), "client-id", "SENDASAPP_CLIENT_ID");
        var senderMailbox = GetRequiredValue(GetValue("sender-mailbox", "SENDASAPP_SENDER_MAILBOX"), "sender-mailbox", "SENDASAPP_SENDER_MAILBOX");

        var recipients = SplitRecipients(GetValue("recipients", "SENDASAPP_RECIPIENTS"));
        if (command.Equals("send", StringComparison.OrdinalIgnoreCase) && recipients.Length == 0)
        {
            throw new ArgumentException("At least one recipient is required for the send command. Use --recipients or SENDASAPP_RECIPIENTS.");
        }

        var certificatePath = GetValue("certificate-path", "SENDASAPP_CERTIFICATE_PATH");
        var certificateThumbprint = GetValue("certificate-thumbprint", "SENDASAPP_CERTIFICATE_THUMBPRINT");
        if (string.IsNullOrWhiteSpace(certificatePath) && string.IsNullOrWhiteSpace(certificateThumbprint))
        {
            throw new ArgumentException("Specify either --certificate-path or --certificate-thumbprint.");
        }

        var smtpPortValue = GetValue("smtp-port", "SENDASAPP_SMTP_PORT");
        var timeoutValue = GetValue("timeout-seconds", "SENDASAPP_TIMEOUT_SECONDS");

        var subject = GetValue("subject", "SENDASAPP_SUBJECT");
        if (string.IsNullOrWhiteSpace(subject))
        {
            subject = $"SMTP.SendAsApp demo from {senderMailbox}";
        }

        var body = GetValue("body", "SENDASAPP_BODY");
        if (string.IsNullOrWhiteSpace(body))
        {
            body = $"This message was generated at {DateTimeOffset.UtcNow:O} by the SMTP.SendAsApp RBAC demo.";
        }

        return new AppOptions
        {
            Command = command,
            TenantId = tenantId,
            ClientId = clientId,
            Scope = GetValue("scope", "SENDASAPP_SCOPE") ?? "https://outlook.office365.com/.default",
            CertificatePath = certificatePath,
            CertificatePassword = GetValue("certificate-password", "SENDASAPP_CERTIFICATE_PASSWORD"),
            CertificateThumbprint = certificateThumbprint,
            SenderMailbox = senderMailbox,
            Recipients = recipients,
            Subject = subject,
            BodyText = body,
            SmtpHost = GetValue("smtp-host", "SENDASAPP_SMTP_HOST") ?? "smtp.office365.com",
            SmtpPort = ParseInteger(smtpPortValue, 587, "smtp-port"),
            TimeoutSeconds = ParseInteger(timeoutValue, 100, "timeout-seconds"),
            Verbose = GetBoolean("verbose", "SENDASAPP_VERBOSE"),
            ProtocolLogPath = GetValue("protocol-log-path", "SENDASAPP_PROTOCOL_LOG_PATH"),
            FromDisplayName = GetValue("from-display-name", "SENDASAPP_FROM_DISPLAY_NAME")
        };
    }

    private static string GetRequiredValue(string? value, string optionName, string envName)
    {
        if (!string.IsNullOrWhiteSpace(value))
        {
            return value;
        }

        throw new ArgumentException($"Missing required setting. Use --{optionName} or {envName}.");
    }

    private static int ParseInteger(string? rawValue, int defaultValue, string optionName)
    {
        if (string.IsNullOrWhiteSpace(rawValue))
        {
            return defaultValue;
        }

        if (int.TryParse(rawValue, out var parsedValue) && parsedValue > 0)
        {
            return parsedValue;
        }

        throw new ArgumentException($"Invalid numeric value '{rawValue}' for {optionName}.");
    }

    private static string[] SplitRecipients(string? rawValue)
    {
        if (string.IsNullOrWhiteSpace(rawValue))
        {
            return Array.Empty<string>();
        }

        return rawValue
            .Split([';', ',', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }
}
