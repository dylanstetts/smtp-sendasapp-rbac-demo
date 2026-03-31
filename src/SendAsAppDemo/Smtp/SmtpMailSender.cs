using MailKit;
using MailKit.Net.Smtp;
using MailKit.Security;
using MimeKit;
using MimeKit.Text;
using SendAsAppDemo.Configuration;

namespace SendAsAppDemo.Smtp;

internal sealed class SmtpMailSender
{
    private readonly AppOptions _options;

    public SmtpMailSender(AppOptions options)
    {
        _options = options;
    }

    public async Task<SmtpSendResult> SendAsync(string accessToken, CancellationToken cancellationToken)
    {
        using var protocolLogStream = new MemoryStream();
        var enableProtocolLog = _options.Verbose || !string.IsNullOrWhiteSpace(_options.ProtocolLogPath);

        using var protocolLogger = enableProtocolLog ? new ProtocolLogger(protocolLogStream) : null;
        using var client = protocolLogger is null ? new SmtpClient() : new SmtpClient(protocolLogger);
        client.Timeout = checked(_options.TimeoutSeconds * 1000);

        var message = BuildMessage();
        string? serverResponse = null;

        try
        {
            await client.ConnectAsync(_options.SmtpHost, _options.SmtpPort, SecureSocketOptions.StartTls, cancellationToken).ConfigureAwait(false);
            await client.AuthenticateAsync(new SaslMechanismOAuth2(_options.SenderMailbox, accessToken), cancellationToken).ConfigureAwait(false);
            serverResponse = await client.SendAsync(message, cancellationToken).ConfigureAwait(false);
            await client.DisconnectAsync(true, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception exception)
        {
            var transcript = GetTranscript(protocolLogStream);
            var messageText = $"SMTP send failed for sender '{_options.SenderMailbox}' via '{_options.SmtpHost}:{_options.SmtpPort}'. {exception.Message}";
            var exchangeGuidance = BuildExchangeGuidance(exception.Message, transcript);
            if (!string.IsNullOrWhiteSpace(exchangeGuidance))
            {
                messageText += Environment.NewLine + exchangeGuidance;
            }

            if (!string.IsNullOrWhiteSpace(transcript))
            {
                messageText += Environment.NewLine + "Protocol transcript:" + Environment.NewLine + transcript;
            }

            throw new InvalidOperationException(messageText, exception);
        }

        var savedLogPath = await PersistProtocolLogAsync(protocolLogStream, cancellationToken).ConfigureAwait(false);
        return new SmtpSendResult(message.MessageId ?? string.Empty, serverResponse, savedLogPath);
    }

    private MimeMessage BuildMessage()
    {
        var message = new MimeMessage();
        message.From.Add(new MailboxAddress(_options.FromDisplayName ?? _options.SenderMailbox, _options.SenderMailbox));

        foreach (var recipient in _options.Recipients)
        {
            message.To.Add(MailboxAddress.Parse(recipient));
        }

        message.Subject = _options.Subject;
        message.Body = new TextPart(TextFormat.Plain)
        {
            Text = _options.BodyText
        };

        return message;
    }

    private async Task<string?> PersistProtocolLogAsync(MemoryStream protocolLogStream, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(_options.ProtocolLogPath))
        {
            return null;
        }

        var path = Path.GetFullPath(_options.ProtocolLogPath);
        var directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrWhiteSpace(directory))
        {
            Directory.CreateDirectory(directory);
        }

        var transcript = GetTranscript(protocolLogStream);
        await File.WriteAllTextAsync(path, transcript, cancellationToken).ConfigureAwait(false);
        return path;
    }

    private static string GetTranscript(MemoryStream protocolLogStream)
    {
        protocolLogStream.Position = 0;
        using var reader = new StreamReader(protocolLogStream, leaveOpen: true);
        return reader.ReadToEnd();
    }

    private static string? BuildExchangeGuidance(string exceptionMessage, string transcript)
    {
        var combinedText = exceptionMessage + Environment.NewLine + transcript;
        var hasMailboxLogonFailure = combinedText.Contains("STOREDRV; mailbox logon failure", StringComparison.OrdinalIgnoreCase);
        var hasSessionRightsFailure = combinedText.Contains("AuthenticationContext has no rights on this session", StringComparison.OrdinalIgnoreCase);
        var smtpAuthSucceeded = combinedText.Contains("235 2.7.0 Authentication successful", StringComparison.OrdinalIgnoreCase);

        if (!smtpAuthSucceeded || (!hasMailboxLogonFailure && !hasSessionRightsFailure))
        {
            return null;
        }

        return string.Join(Environment.NewLine, new[]
        {
            "Exchange accepted SMTP AUTH but failed when opening the sender mailbox for submission.",
            "If the SMTP.SendAsApp Entra app permission is assigned, REMOVE it.",
            "Per Microsoft guidance, including that claim triggers an unnecessary mailbox permission check.",
            "The correct RBAC-only flow uses only Exchange Application RBAC without any Entra app permissions.",
            "See: https://learn.microsoft.com/en-us/exchange/client-developer/legacy-protocols/smtp-app-rbac-onboarding"
        });
    }
}

internal sealed record SmtpSendResult(string MessageId, string? ServerResponse, string? ProtocolLogPath);
