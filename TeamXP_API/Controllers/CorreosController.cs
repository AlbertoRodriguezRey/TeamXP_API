using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using System.Security.Claims;
using TeamXP_API.Services;
using TeamXP_API.ViewModels;

namespace TeamXP_API.Controllers;

[ApiController]
[Route("api/[controller]")]
public class CorreosController : ControllerBase
{
    private readonly EmailSenderService _emailSender;
    private readonly IConfiguration _configuration;

    public CorreosController(EmailSenderService emailSender, IConfiguration configuration)
    {
        _emailSender = emailSender;
        _configuration = configuration;
    }

    [Authorize(Roles = "Admin,Coach")]
    [HttpPost("enviar")]
    public async Task<IActionResult> Enviar([FromBody] EnviarCorreoViewModel model)
    {
        try
        {
            await _emailSender.EnviarAsync(model.Destino, model.Asunto, model.Mensaje.Replace("\n", "<br/>"));
            return Ok(new { message = "Correo enviado correctamente." });
        }
        catch (Exception ex)
        {
            return StatusCode(500, new { message = $"No se pudo enviar el correo: {ex.Message}" });
        }
    }

    [Authorize(Roles = "Cliente")]
    [HttpPost("contactarmonitor")]
    public async Task<IActionResult> ContactarMonitor([FromBody] ContactarMonitorViewModel model)
    {
        var emailCliente = User.FindFirstValue(ClaimTypes.Email)
            ?? User.FindFirst("UsuarioEmail")?.Value
            ?? "cliente@desconocido";

        var emailMonitor = _configuration["MailSettings:MonitorEmail"];
        if (string.IsNullOrWhiteSpace(emailMonitor))
            emailMonitor = _configuration["MailSettings:FromEmail"];

        if (string.IsNullOrWhiteSpace(emailMonitor))
            return BadRequest(new { message = "No hay correo de monitor configurado." });

        var asunto = $"[Contacto Cliente] {model.Asunto}";
        var body = $"<p><strong>Cliente:</strong> {emailCliente}</p><p><strong>Mensaje:</strong></p><p>{model.Mensaje.Replace("\n", "<br/>")}</p>";

        try
        {
            await _emailSender.EnviarAsync(emailMonitor, asunto, body);
            return Ok(new { message = "Tu mensaje se ha enviado al monitor." });
        }
        catch (Exception ex)
        {
            return StatusCode(500, new { message = $"No se pudo enviar el mensaje: {ex.Message}" });
        }
    }
}
