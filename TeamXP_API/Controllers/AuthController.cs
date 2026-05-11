using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Caching.Distributed;
using Microsoft.IdentityModel.Tokens;
using System.IdentityModel.Tokens.Jwt;
using System.Security.Claims;
using System.Text;
using TeamXP_API.Helpers;
using TeamXP_API.Repositories;
using TeamXP_API.Services;
using TeamXP_API.ViewModels;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class AuthController : ControllerBase
    {
        private RepositoryUsuarios repoUsuarios;
        private RepositoryClientes repoClientes;
        private IDistributedCache cache;
        private EmailSenderService emailSender;
        private IConfiguration configuration;

        public AuthController(RepositoryUsuarios repoUsuarios, RepositoryClientes repoClientes, IDistributedCache cache, EmailSenderService emailSender, IConfiguration configuration)
        {
            this.repoUsuarios = repoUsuarios;
            this.repoClientes = repoClientes;
            this.cache = cache;
            this.emailSender = emailSender;
            this.configuration = configuration;
        }

        [HttpPost("login")]
        public async Task<IActionResult> Login([FromBody] LoginViewModel model)
        {
            var emailNormalizado = model.Email.Trim().ToLowerInvariant();
            var usuario = await this.repoUsuarios.FindUsuarioByEmailAsync(emailNormalizado);

            if (usuario == null || !usuario.Activo || usuario.Eliminado)
                return Unauthorized(new { message = "Email o contraseña incorrectos" });

            bool passwordValido = PasswordHelper.VerifyPasswordHash(
                model.Password,
                usuario.PasswordHash,
                usuario.PasswordSalt);

            if (!passwordValido)
                return Unauthorized(new { message = "Email o contraseña incorrectos" });

            usuario.UltimoAcceso = DateTime.Now;
            await this.repoUsuarios.ActualizarUsuarioAsync(usuario);

            var token = GenerarToken(usuario);

            return Ok(new
            {
                message = "Login exitoso",
                token,
                usuario = new
                {
                    usuario.Id,
                    usuario.Email,
                    Rol = usuario.Rol?.Nombre
                }
            });
        }

        private string GenerarToken(UsuarioSeguridad usuario)
        {
            var jwtKey = this.configuration["Jwt:Key"]!;
            var jwtIssuer = this.configuration["Jwt:Issuer"] ?? "TeamXP";
            var jwtAudience = this.configuration["Jwt:Audience"] ?? "TeamXP";

            var claims = new[]
            {
                new Claim(ClaimTypes.NameIdentifier, usuario.Id.ToString()),
                new Claim(ClaimTypes.Email, usuario.Email),
                new Claim(ClaimTypes.Role, usuario.Rol?.Nombre ?? string.Empty)
            };

            var key = new SymmetricSecurityKey(Encoding.UTF8.GetBytes(jwtKey));
            var creds = new SigningCredentials(key, SecurityAlgorithms.HmacSha256);

            var token = new JwtSecurityToken(
                issuer: jwtIssuer,
                audience: jwtAudience,
                claims: claims,
                expires: DateTime.UtcNow.AddHours(8),
                signingCredentials: creds);

            return new JwtSecurityTokenHandler().WriteToken(token);
        }

        [HttpPost("logout")]
        public IActionResult Logout()
        {
            return Ok(new { message = "Sesión cerrada correctamente" });
        }

        [HttpPost("forgotpassword")]
        public async Task<IActionResult> ForgotPassword([FromBody] ForgotPasswordViewModel model)
        {
            var emailNormalizado = model.Email.Trim().ToLowerInvariant();
            var usuario = await this.repoUsuarios.FindUsuarioByEmailAsync(emailNormalizado);

            if (usuario != null && usuario.Activo && !usuario.Eliminado)
            {
                var codigo = Random.Shared.Next(100000, 999999).ToString();
                var cacheKey = $"pwd-reset:{emailNormalizado}";

                await this.cache.SetStringAsync(cacheKey, codigo, new DistributedCacheEntryOptions
                {
                    AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(10)
                });

                var body = $"<p>Tu código de verificación para restablecer contraseña es:</p><h2>{codigo}</h2><p>Caduca en 10 minutos.</p>";
                await this.emailSender.EnviarAsync(usuario.Email, "TeamXP - Código de verificación", body);
            }

            return Ok(new { message = "Si el email existe, se ha enviado un código de verificación." });
        }

        [HttpPost("resetpassword")]
        public async Task<IActionResult> ResetPassword([FromBody] ResetPasswordViewModel model)
        {
            var email = model.Email.Trim().ToLowerInvariant();
            var cacheKey = $"pwd-reset:{email}";
            var codigoGuardado = await this.cache.GetStringAsync(cacheKey);

            if (string.IsNullOrWhiteSpace(codigoGuardado) || !codigoGuardado.Equals(model.Codigo.Trim(), StringComparison.Ordinal))
                return BadRequest(new { message = "Código inválido o expirado." });

            var usuario = await this.repoUsuarios.FindUsuarioByEmailAsync(email);
            if (usuario == null || usuario.Eliminado || !usuario.Activo)
                return NotFound(new { message = "No se encontró el usuario." });

            PasswordHelper.CreatePasswordHash(model.NuevaPassword, out var hash, out var salt);
            usuario.PasswordHash = hash;
            usuario.PasswordSalt = salt;
            usuario.UltimoAcceso = DateTime.Now;
            await this.repoUsuarios.ActualizarUsuarioAsync(usuario);
            await this.cache.RemoveAsync(cacheKey);

            return Ok(new { message = "Contraseña actualizada correctamente. Ya puedes iniciar sesión." });
        }

        [HttpPost("register")]
        public async Task<IActionResult> Register([FromBody] RegisterViewModel model)
        {
            var emailNormalizado = model.Email.Trim().ToLowerInvariant();
            bool emailExiste = await this.repoUsuarios.ExisteEmailAsync(emailNormalizado);
            if (emailExiste)
                return Conflict(new { message = "El email ya está registrado" });

            PasswordHelper.CreatePasswordHash(
                model.Password,
                out byte[] passwordHash,
                out byte[] passwordSalt);

            var usuario = new UsuarioSeguridad
            {
                Email = emailNormalizado,
                PasswordHash = passwordHash,
                PasswordSalt = passwordSalt,
                RolId = 2,
                Activo = true,
                FechaCreacion = DateTime.Now
            };

            await this.repoUsuarios.InsertarUsuarioAsync(usuario);

            var cliente = new ClientePerfil
            {
                UsuarioSeguridadId = usuario.Id,
                NombreCompleto = model.NombreCompleto,
                TerminosAceptados = model.AceptaTerminos,
                FechaCreacion = DateTime.Now
            };

            await this.repoClientes.InsertarClienteAsync(cliente);

            return Ok(new { message = "Registro exitoso. Ya puedes iniciar sesión." });
        }
    }
}
