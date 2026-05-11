using MailKit.Net.Smtp;
using MimeKit;

namespace TeamXP_API.Services;

public class EmailSenderService
{
    private readonly IConfiguration _configuration;

    public EmailSenderService(IConfiguration configuration)
    {
        _configuration = configuration;
    }

    public async Task EnviarAsync(string toEmail, string subject, string htmlBody)
    {
        var host = _configuration["MailSettings:Host"];
        var port = int.TryParse(_configuration["MailSettings:Port"], out var p) ? p : 587;
        var user = _configuration["MailSettings:UserName"];
        var pass = _configuration["MailSettings:Password"];
        var from = _configuration["MailSettings:FromEmail"];
        var fromName = _configuration["MailSettings:FromName"] ?? "TeamXP";

        if (string.IsNullOrWhiteSpace(host)
            || string.IsNullOrWhiteSpace(user)
            || string.IsNullOrWhiteSpace(pass)
            || string.IsNullOrWhiteSpace(from))
            throw new InvalidOperationException("MailSettings no está configurado correctamente.");

        var message = new MimeMessage();
        message.From.Add(new MailboxAddress(fromName, from));
        message.To.Add(MailboxAddress.Parse(toEmail));
        message.Subject = subject;
        message.Body = new TextPart("html") { Text = htmlBody };

        using var client = new SmtpClient();
        await client.ConnectAsync(host, port, MailKit.Security.SecureSocketOptions.StartTls);
        await client.AuthenticateAsync(user, pass);
        await client.SendAsync(message);
        await client.DisconnectAsync(true);
    }
}
