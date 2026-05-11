using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using System.Security.Claims;
using System.Text;
using TeamXP_API.Data;
using TeamXP_API.Services;
using TeamXP_API.ViewModels;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class ArchivosController : ControllerBase
    {
        private readonly TeamXPDbContext _context;
        private readonly BlobStorageService _blob;

        public ArchivosController(TeamXPDbContext context, BlobStorageService blob)
        {
            _context = context;
            _blob = blob;
        }

        [HttpGet("miscarpetas")]
        public async Task<IActionResult> MisCarpetas()
        {
            var usuarioId = ObtenerUsuarioActualId();
            if (usuarioId <= 0)
                return Unauthorized();

            var cliente = await _context.ClientesPerfil
                .AsNoTracking()
                .FirstOrDefaultAsync(c => !c.Eliminado && c.UsuarioSeguridadId == usuarioId);

            if (cliente == null)
                return NotFound(new { message = "No se encontró el cliente asociado al usuario actual." });

            return Ok(new { clienteId = cliente.Id });
        }

        [HttpGet("carpetascliente")]
        public async Task<IActionResult> CarpetasCliente(int clienteId)
        {
            if (!await TieneAccesoClienteAsync(clienteId))
                return Forbid();

            var cliente = await _context.ClientesPerfil
                .AsNoTracking()
                .FirstOrDefaultAsync(c => c.Id == clienteId && !c.Eliminado);

            if (cliente == null)
                return NotFound(new { message = "Cliente no encontrado." });

            var carpetas = await _context.CarpetasCliente
                .AsNoTracking()
                .Where(c => c.ClienteId == clienteId && !c.Eliminado && c.Activo)
                .OrderBy(c => c.Orden)
                .ThenBy(c => c.Nombre)
                .ToListAsync();

            return Ok(new
            {
                clienteId,
                clienteNombre = cliente.NombreCompleto,
                esAdminOCoach = EsAdminOCoach(),
                carpetas
            });
        }

        [HttpPost("crearcarpeta")]
        public async Task<IActionResult> CrearCarpeta([FromQuery] int clienteId, [FromQuery] string nombre)
        {
            if (!EsAdminOCoach())
                return Forbid();

            var nombreNormalizado = (nombre ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(nombreNormalizado))
                return BadRequest(new { message = "El nombre de carpeta es obligatorio." });

            bool existe = await _context.CarpetasCliente
                .AnyAsync(c => c.ClienteId == clienteId && !c.Eliminado && c.Nombre == nombreNormalizado);

            if (existe)
                return Conflict(new { message = "Ya existe una carpeta con ese nombre para este cliente." });

            int siguienteOrden = await _context.CarpetasCliente
                .Where(c => c.ClienteId == clienteId && !c.Eliminado)
                .Select(c => (int?)c.Orden)
                .MaxAsync() ?? 0;

            var carpeta = new CarpetaCliente
            {
                ClienteId = clienteId,
                Nombre = nombreNormalizado,
                Orden = siguienteOrden + 1,
                Activo = true,
                FechaCreacion = DateTime.UtcNow
            };

            _context.CarpetasCliente.Add(carpeta);
            await _context.SaveChangesAsync();

            return Ok(new { message = "Carpeta creada correctamente.", carpeta });
        }

        [HttpGet("carpeta/{carpetaId}")]
        public async Task<IActionResult> Carpeta(int carpetaId)
        {
            var carpeta = await _context.CarpetasCliente
                .AsNoTracking()
                .Include(c => c.Cliente)
                .FirstOrDefaultAsync(c => c.Id == carpetaId && !c.Eliminado && c.Activo);

            if (carpeta == null)
                return NotFound(new { message = "Carpeta no encontrada." });

            if (!await TieneAccesoClienteAsync(carpeta.ClienteId))
                return Forbid();

            var archivos = await _context.ArchivosProgreso
                .AsNoTracking()
                .Where(a => !a.Eliminado && a.CarpetaId == carpetaId)
                .OrderByDescending(a => a.FechaSubida)
                .ToListAsync();

            var esClienteDueno = await EsClienteDuenoAsync(carpeta.ClienteId);
            var model = new CarpetaArchivosViewModel
            {
                Carpeta = carpeta,
                ClienteNombre = carpeta.Cliente.NombreCompleto,
                Archivos = archivos,
                PuedeSubir = esClienteDueno,
                PuedeBorrar = EsAdminOCoach() || esClienteDueno
            };

            return Ok(model);
        }

        [HttpPost("subirimagen")]
        [Consumes("multipart/form-data")]
        public async Task<IActionResult> SubirImagen([FromForm] int carpetaId, [FromForm] IFormFile archivo, [FromForm] string? tipoVista = null)
        {
            var carpeta = await _context.CarpetasCliente
                .AsNoTracking()
                .FirstOrDefaultAsync(c => c.Id == carpetaId && !c.Eliminado && c.Activo);

            if (carpeta == null)
                return NotFound(new { message = "Carpeta no encontrada." });

            if (!await EsClienteDuenoAsync(carpeta.ClienteId))
                return StatusCode(403, new { message = "Solo el cliente dueño puede subir imágenes en esta carpeta." });

            if (archivo == null || archivo.Length == 0)
                return BadRequest(new { message = "Selecciona una imagen válida." });

            if (archivo.Length > 10 * 1024 * 1024)
                return BadRequest(new { message = "La imagen supera el tamaño máximo permitido (10MB)." });

            var extension = Path.GetExtension(archivo.FileName).ToLowerInvariant();
            var extensionesPermitidas = new[] { ".jpg", ".jpeg", ".png", ".webp" };
            if (!extensionesPermitidas.Contains(extension))
                return BadRequest(new { message = "Formato no permitido. Usa: .jpg, .jpeg, .png o .webp." });

            if (!archivo.ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase))
                return BadRequest(new { message = "Solo se permiten archivos de imagen." });

            var nombreCliente = await _context.ClientesPerfil
                .AsNoTracking()
                .Where(c => c.Id == carpeta.ClienteId && !c.Eliminado)
                .Select(c => c.NombreCompleto)
                .FirstOrDefaultAsync();

            if (string.IsNullOrWhiteSpace(nombreCliente))
                return StatusCode(500, new { message = "No se pudo resolver el nombre del cliente para guardar la imagen." });

            var nombreBase = NormalizarNombreArchivo(nombreCliente);
            var fileName = $"{nombreBase}_{DateTime.UtcNow:yyyyMMddHHmmssfff}{extension}";
            var blobPath = $"clientes/{carpeta.ClienteId}/{carpetaId}/{fileName}";

            string urlBlob;
            await using (var stream = archivo.OpenReadStream())
            {
                urlBlob = await _blob.SubirArchivoAsync(stream, blobPath, archivo.ContentType);
            }

            _context.ArchivosProgreso.Add(new ArchivoProgreso
            {
                ClienteId = carpeta.ClienteId,
                CarpetaId = carpetaId,
                NombreOriginal = archivo.FileName,
                RutaServidor = urlBlob,
                TipoVista = string.IsNullOrWhiteSpace(tipoVista) ? null : tipoVista.Trim(),
                TipoArchivo = extension,
                MimeType = archivo.ContentType,
                TamanoBytes = archivo.Length,
                FechaSubida = DateTime.UtcNow
            });

            await _context.SaveChangesAsync();

            return Ok(new { message = "Imagen subida correctamente.", ruta = urlBlob });
        }

        [HttpDelete("eliminarimagen/{archivoId}")]
        public async Task<IActionResult> EliminarImagen(int archivoId)
        {
            var archivo = await _context.ArchivosProgreso
                .FirstOrDefaultAsync(a => a.Id == archivoId && !a.Eliminado);

            if (archivo == null)
                return NotFound(new { message = "La imagen no existe o ya fue eliminada." });

            if (!await TieneAccesoClienteAsync(archivo.ClienteId))
                return Forbid();

            if (!string.IsNullOrWhiteSpace(archivo.RutaServidor))
                await _blob.EliminarArchivoAsync(archivo.RutaServidor);

            archivo.Eliminado = true;
            archivo.FechaEliminacion = DateTime.UtcNow;
            await _context.SaveChangesAsync();

            return Ok(new { message = "Imagen eliminada correctamente.", carpetaId = archivo.CarpetaId });
        }

        private int ObtenerUsuarioActualId()
        {
            var userIdClaim = User.FindFirstValue(ClaimTypes.NameIdentifier)
                ?? User.FindFirst("UsuarioId")?.Value;

            if (int.TryParse(userIdClaim, out int userId))
                return userId;

            return 0;
        }

        private string ObtenerRolActual()
        {
            return User.FindFirstValue(ClaimTypes.Role)
                ?? User.FindFirst("UsuarioRol")?.Value
                ?? string.Empty;
        }

        private bool EsAdminOCoach()
        {
            var rol = ObtenerRolActual();
            return rol == "Admin" || rol == "Coach";
        }

        private async Task<bool> EsClienteDuenoAsync(int clienteId)
        {
            var usuarioId = ObtenerUsuarioActualId();
            if (usuarioId <= 0)
                return false;

            return await _context.ClientesPerfil
                .AsNoTracking()
                .AnyAsync(c => !c.Eliminado && c.Id == clienteId && c.UsuarioSeguridadId == usuarioId);
        }

        private async Task<bool> TieneAccesoClienteAsync(int clienteId)
        {
            if (EsAdminOCoach())
                return true;

            return await EsClienteDuenoAsync(clienteId);
        }

        private static string NormalizarNombreArchivo(string nombre)
        {
            var sb = new StringBuilder();

            foreach (var ch in nombre.Trim())
            {
                if (char.IsLetterOrDigit(ch))
                    sb.Append(ch);
                else if (ch == ' ' || ch == '-' || ch == '_')
                    sb.Append('_');
            }

            var resultado = sb.ToString().Trim('_');
            return string.IsNullOrWhiteSpace(resultado) ? "cliente" : resultado;
        }
    }
}
