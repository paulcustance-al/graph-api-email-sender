using Azure.Identity;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Graph.Users.Item.SendMail;

namespace GraphEmailSender;

class Program
{
    static async Task Main(string[] args)
    {
        Console.WriteLine("=== Azure Graph API Email Sender ===\n");

        // Load configuration
        var config = AppConfig.Load();

        // Build the Graph client
        var graphClient = GraphClientFactory.Create(config);

        // Build the email message
        var email = new EmailMessage
        {
            To      = ["recipient@example.com"],
            Subject = "Hello from Microsoft Graph API!",
            Body    = "<h1>It works!</h1><p>This email was sent via the <strong>Microsoft Graph API</strong> from a C# console app.</p>",
            IsHtml  = true,
        };

        // Send the email
        var sender = new EmailSender(graphClient, config.SenderEmail);

        Console.WriteLine($"Sending email to: {string.Join(", ", email.To)}");
        Console.WriteLine($"Subject: {email.Subject}\n");

        await sender.SendAsync(email);

        Console.WriteLine("Email sent successfully!");
    }
}

// ─── Configuration ────────────────────────────────────────────────────────────

record AppConfig(string TenantId, string ClientId, string ClientSecret, string SenderEmail)
{
    public static AppConfig Load() => new(
        TenantId:     Env("AZURE_TENANT_ID"),
        ClientId:     Env("AZURE_CLIENT_ID"),
        ClientSecret: Env("AZURE_CLIENT_SECRET"),
        SenderEmail:  Env("SENDER_EMAIL")          // e.g. user@yourdomain.com
    );

    static string Env(string key) =>
        Environment.GetEnvironmentVariable(key)
        ?? throw new InvalidOperationException(
            $"Environment variable '{key}' is not set. " +
            "See README.md for setup instructions.");
}

// ─── Graph client factory ─────────────────────────────────────────────────────

static class GraphClientFactory
{
    public static GraphServiceClient Create(AppConfig config)
    {
        // ClientSecretCredential uses the app-only (client credentials) flow.
        // The app must have the Mail.Send application permission in Azure AD.
        var credential = new ClientSecretCredential(
            config.TenantId,
            config.ClientId,
            config.ClientSecret);

        return new GraphServiceClient(credential);
    }
}

// ─── Email model ──────────────────────────────────────────────────────────────

record EmailMessage
{
    public required IEnumerable<string> To      { get; init; }
    public IEnumerable<string>?         Cc      { get; init; }
    public IEnumerable<string>?         Bcc     { get; init; }
    public required string              Subject { get; init; }
    public required string              Body    { get; init; }
    public bool                         IsHtml  { get; init; } = false;
}

// ─── Email sender ─────────────────────────────────────────────────────────────

class EmailSender(GraphServiceClient graphClient, string senderEmail)
{
    public async Task SendAsync(EmailMessage email, CancellationToken ct = default)
    {
        var message = new Message
        {
            Subject = email.Subject,
            Body = new ItemBody
            {
                ContentType = email.IsHtml ? BodyType.Html : BodyType.Text,
                Content     = email.Body,
            },
            ToRecipients  = ToRecipientList(email.To),
            CcRecipients  = ToRecipientList(email.Cc),
            BccRecipients = ToRecipientList(email.Bcc),
        };

        var requestBody = new SendMailPostRequestBody { Message = message, SaveToSentItems = true };

        // Send on behalf of the mailbox owner identified by senderEmail.
        // Requires Mail.Send application permission.
        await graphClient
            .Users[senderEmail]
            .SendMail
            .PostAsync(requestBody, cancellationToken: ct);
    }

    static List<Recipient>? ToRecipientList(IEnumerable<string>? addresses) =>
        addresses?
            .Select(a => new Recipient
            {
                EmailAddress = new EmailAddress { Address = a }
            })
            .ToList();
}
