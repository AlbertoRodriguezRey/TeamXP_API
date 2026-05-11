using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Caching.Distributed;
using System.Security.Claims;
using TeamXP_API.Repositories;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    [Authorize]
    public class ClientesController : ControllerBase
    {
        private RepositoryClientes repo;
        private IDistributedCache cache;

        public ClientesController(RepositoryClientes repo, IDistributedCache cache)
        {
            this.repo = repo;
            this.cache = cache;
        }

        [HttpGet("{id}")]
        public async Task<IActionResult> Details(int id)
        {
            ClientePerfil cliente = await this.repo.FindClienteConMacrosAsync(id);
            if (cliente == null)
                return NotFound();
            return Ok(cliente);
        }

        [HttpPost]
        public async Task<IActionResult> Create([FromBody] ClientePerfil cliente)
        {
            await this.repo.InsertarClienteAsync(cliente);
            await this.cache.RemoveAsync("clientes_activos");
            return CreatedAtAction(nameof(Details), new { id = cliente.Id }, new { message = "Cliente creado correctamente", cliente });
        }

        [HttpPut("{id}")]
        public async Task<IActionResult> Edit(int id, [FromBody] ClientePerfil cliente)
        {
            if (id != cliente.Id)
                return BadRequest("El id de la ruta no coincide con el del objeto.");
            await this.repo.ActualizarClienteAsync(cliente);
            await this.cache.RemoveAsync($"cliente_{cliente.Id}");
            await this.cache.RemoveAsync("clientes_activos");
            return Ok(new { message = "Cliente actualizado correctamente" });
        }

        [Authorize(Roles = "Admin")]
        [HttpDelete("{id}")]
        public async Task<IActionResult> Delete(int id)
        {
            ClientePerfil cliente = await this.repo.FindClienteAsync(id);
            if (cliente == null)
                return NotFound();
            int? usuarioActualId = ObtenerUsuarioActualId();
            await this.repo.EliminarClienteAsync(id, usuarioActualId);
            await this.cache.RemoveAsync($"cliente_{id}");
            await this.cache.RemoveAsync("clientes_activos");
            return Ok(new { message = "Cliente eliminado correctamente" });
        }

        private int? ObtenerUsuarioActualId()
        {
            var userIdClaim = User.FindFirstValue(ClaimTypes.NameIdentifier)
                ?? User.FindFirst("UsuarioId")?.Value;
            if (int.TryParse(userIdClaim, out int userId))
                return userId;
            return null;
        }
    }
}
