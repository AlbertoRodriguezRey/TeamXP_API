using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using System.Security.Claims;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class HomeController : ControllerBase
    {
        [HttpGet]
        public IActionResult Index()
        {
            var rol = User.FindFirstValue(ClaimTypes.Role)
                ?? User.FindFirst("UsuarioRol")?.Value
                ?? string.Empty;

            return Ok(new { rol, message = "API TeamXP" });
        }

        [Authorize]
        [HttpGet("miperfil")]
        public IActionResult MiPerfil()
        {
            var rol = User.FindFirstValue(ClaimTypes.Role)
                ?? User.FindFirst("UsuarioRol")?.Value
                ?? string.Empty;

            var email = User.FindFirstValue(ClaimTypes.Email)
                ?? User.FindFirst("UsuarioEmail")?.Value
                ?? string.Empty;

            return Ok(new { rol, email });
        }

        [HttpGet("privacy")]
        public IActionResult Privacy()
        {
            return Ok(new { message = "Política de privacidad" });
        }
    }
}
