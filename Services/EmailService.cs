using MailKit.Net.Smtp;
using MimeKit;
using ExcelEditor.Models;

namespace ExcelEditor.Services;

public class EmailService
{
    private readonly EmailConfig _config;

    public EmailService(EmailConfig config)
    {
        _config = config;
    }

    /// <summary>
    /// Sends the output file as an email attachment if email is enabled.
    /// </summary>
    public void SendReport(string outputFilePath)
    {
        if (!_config.Enabled)
        {
            Console.WriteLine("  Email: skipped (disabled in config)");
            return;
        }

        if (_config.ToAddresses == null || _config.ToAddresses.Count == 0)
        {
            Console.WriteLine("  Email: skipped (no recipients configured)");
            return;
        }

        try
        {
            var message = new MimeMessage();
            message.From.Add(new MailboxAddress(_config.FromName, _config.FromAddress));

            foreach (var to in _config.ToAddresses)
            {
                message.To.Add(MailboxAddress.Parse(to));
            }

            message.Subject = _config.Subject;

            var body = new TextPart("plain") { Text = _config.Body };

            var attachment = new MimePart("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            {
                Content = new MimeContent(File.OpenRead(outputFilePath)),
                ContentDisposition = new ContentDisposition(ContentDisposition.Attachment),
                ContentTransferEncoding = ContentEncoding.Base64,
                FileName = Path.GetFileName(outputFilePath)
            };

            var multipart = new Multipart("mixed") { body, attachment };
            message.Body = multipart;

            using var client = new SmtpClient();
            client.Connect(_config.SmtpHost, _config.SmtpPort, _config.UseSsl);

            if (!string.IsNullOrEmpty(_config.Username))
            {
                client.Authenticate(_config.Username, _config.Password);
            }

            client.Send(message);
            client.Disconnect(true);

            Console.WriteLine($"  Email sent to: {string.Join(", ", _config.ToAddresses)}");
        }
        catch (Exception ex)
        {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine($"  ERROR sending email: {ex.Message}");
            Console.ResetColor();
        }
    }
}
