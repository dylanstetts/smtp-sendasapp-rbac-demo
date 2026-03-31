using System.Text;
using System.Text.Json;
using SendAsAppDemo.Auth;
using SendAsAppDemo.Configuration;
using SendAsAppDemo.Smtp;

return await ProgramEntry.RunAsync(args);

internal static class ProgramEntry
{
    public static async Task<int> RunAsync(string[] args)
    {
        if (args.Length == 0 || HasHelpFlag(args))
        {
            PrintUsage();
            return args.Length == 0 ? 1 : 0;
        }

        var command = args[0].Trim().ToLowerInvariant();
        if (command is not ("preflight" or "send"))
        {
            Console.Error.WriteLine($"Unsupported command '{args[0]}'.");
            PrintUsage();
            return 1;
        }

        try
        {
            var optionMap = ParseOptions(args.Skip(1));
            var options = AppOptions.Load(command, optionMap);

            if (options.Verbose)
            {
                PrintEffectiveSettings(options);
            }

            var tokenProvider = new TokenProvider(options);
            var tokenResult = await tokenProvider.AcquireAsync(CancellationToken.None);

            if (command == "preflight")
            {
                PrintTokenSummary(tokenResult);
                return 0;
            }

            var mailSender = new SmtpMailSender(options);
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(options.TimeoutSeconds));
            var sendResult = await mailSender.SendAsync(tokenResult.AccessToken, cts.Token);

            Console.WriteLine("SMTP send completed successfully.");
            Console.WriteLine($"Message-Id: {sendResult.MessageId}");
            Console.WriteLine($"SMTP response: {sendResult.ServerResponse}");

            if (!string.IsNullOrWhiteSpace(sendResult.ProtocolLogPath))
            {
                Console.WriteLine($"Protocol log: {sendResult.ProtocolLogPath}");
            }

            return 0;
        }
        catch (Exception exception)
        {
            Console.Error.WriteLine(exception.Message);
            return 1;
        }
    }

    private static Dictionary<string, string> ParseOptions(IEnumerable<string> args)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        string? pendingKey = null;

        foreach (var rawArg in args)
        {
            if (rawArg.StartsWith("--", StringComparison.Ordinal))
            {
                if (pendingKey is not null)
                {
                    result[pendingKey] = "true";
                    pendingKey = null;
                }

                var delimiterIndex = rawArg.IndexOf('=');
                if (delimiterIndex > 2)
                {
                    var key = rawArg[2..delimiterIndex];
                    var value = rawArg[(delimiterIndex + 1)..];
                    result[key] = value;
                }
                else
                {
                    pendingKey = rawArg[2..];
                }

                continue;
            }

            if (pendingKey is null)
            {
                throw new ArgumentException($"Unexpected argument '{rawArg}'. Use --name value pairs.");
            }

            result[pendingKey] = rawArg;
            pendingKey = null;
        }

        if (pendingKey is not null)
        {
            result[pendingKey] = "true";
        }

        return result;
    }

    private static bool HasHelpFlag(IEnumerable<string> args)
    {
        return args.Any(static arg =>
            string.Equals(arg, "--help", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(arg, "-h", StringComparison.OrdinalIgnoreCase));
    }

    private static void PrintTokenSummary(TokenAcquisitionResult tokenResult)
    {
        Console.WriteLine("Token acquisition succeeded.");
        Console.WriteLine($"Certificate source: {tokenResult.CertificateSource}");
        Console.WriteLine($"Certificate thumbprint: {tokenResult.CertificateThumbprint}");
        Console.WriteLine($"Expires on: {tokenResult.ExpiresOn:O}");

        var payload = DecodePayload(tokenResult.AccessToken);
        if (payload is null)
        {
            Console.WriteLine("JWT payload could not be decoded.");
            return;
        }

        if (payload.RootElement.TryGetProperty("aud", out var audience))
        {
            Console.WriteLine($"Audience: {audience.GetString()}");
        }

        if (payload.RootElement.TryGetProperty("roles", out var roles) && roles.ValueKind == JsonValueKind.Array)
        {
            var values = roles.EnumerateArray().Select(static item => item.GetString()).Where(static item => !string.IsNullOrWhiteSpace(item));
            var roleList = values.ToList();
            if (roleList.Count > 0)
            {
                Console.WriteLine($"Roles: {string.Join(", ", roleList!)}");
                if (roleList.Any(r => string.Equals(r, "SMTP.SendAsApp", StringComparison.OrdinalIgnoreCase)))
                {
                    Console.WriteLine("WARNING: Token contains SMTP.SendAsApp role claim. This means the Entra app has the");
                    Console.WriteLine("  SMTP.SendAsApp application permission assigned, which triggers Exchange to enforce the");
                    Console.WriteLine("  legacy mailbox-permission path instead of the RBAC path. Remove the Entra permission.");
                    Console.WriteLine("  See: https://learn.microsoft.com/en-us/exchange/client-developer/legacy-protocols/smtp-app-rbac-onboarding");
                }
            }
            else
            {
                Console.WriteLine("Roles: <none in token> (expected for RBAC-only flow — authorization is handled by Exchange Application RBAC)");
            }
        }
        else
        {
            Console.WriteLine("Roles: <none in token> (expected for RBAC-only flow — authorization is handled by Exchange Application RBAC)");
        }
    }

    private static JsonDocument? DecodePayload(string accessToken)
    {
        var segments = accessToken.Split('.');
        if (segments.Length < 2)
        {
            return null;
        }

        var payloadSegment = segments[1]
            .Replace('-', '+')
            .Replace('_', '/');

        payloadSegment = payloadSegment.PadRight(payloadSegment.Length + ((4 - payloadSegment.Length % 4) % 4), '=');
        var payloadBytes = Convert.FromBase64String(payloadSegment);
        return JsonDocument.Parse(payloadBytes);
    }

    private static void PrintEffectiveSettings(AppOptions options)
    {
        Console.WriteLine("Effective settings:");
        Console.WriteLine($"  Command: {options.Command}");
        Console.WriteLine($"  TenantId: {options.TenantId}");
        Console.WriteLine($"  ClientId: {options.ClientId}");
        Console.WriteLine($"  SenderMailbox: {options.SenderMailbox}");
        Console.WriteLine($"  SMTP host: {options.SmtpHost}:{options.SmtpPort}");
        Console.WriteLine($"  Recipient count: {options.Recipients.Length}");
        Console.WriteLine($"  Verbose: {options.Verbose}");
        Console.WriteLine($"  ProtocolLogPath: {options.ProtocolLogPath ?? "<none>"}");
    }

    private static void PrintUsage()
    {
        var builder = new StringBuilder();
        builder.AppendLine("Usage:");
        builder.AppendLine("  dotnet run --project ./src/SendAsAppDemo -- preflight [options]");
        builder.AppendLine("  dotnet run --project ./src/SendAsAppDemo -- send [options]");
        builder.AppendLine();
        builder.AppendLine("Required options:");
        builder.AppendLine("  --tenant-id <tenant-guid>");
        builder.AppendLine("  --client-id <app-guid>");
        builder.AppendLine("  --sender-mailbox <smtp-address>");
        builder.AppendLine("  Either --certificate-path <pfx-path> [--certificate-password <password>] or --certificate-thumbprint <thumbprint>");
        builder.AppendLine();
        builder.AppendLine("Send-only options:");
        builder.AppendLine("  --recipients <smtp1;smtp2>");
        builder.AppendLine("  --subject <text>");
        builder.AppendLine("  --body <text>");
        builder.AppendLine();
        builder.AppendLine("Optional options:");
        builder.AppendLine("  --smtp-host <host>                Default: smtp.office365.com");
        builder.AppendLine("  --smtp-port <port>                Default: 587");
        builder.AppendLine("  --timeout-seconds <seconds>       Default: 100");
        builder.AppendLine("  --from-display-name <name>");
        builder.AppendLine("  --protocol-log-path <path>");
        builder.AppendLine("  --verbose");
        builder.AppendLine();
        builder.AppendLine("Environment variables use the SENDASAPP_ prefix. See README.md for the full list.");
        Console.WriteLine(builder.ToString());
    }
}
