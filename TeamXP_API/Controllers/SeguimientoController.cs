using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using TeamXP_API.Repositories;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    [Authorize]
    public class SeguimientoController : ControllerBase
    {
        private RepositorySeguimiento repo;

        public SeguimientoController(RepositorySeguimiento repo)
        {
            this.repo = repo;
        }

        [HttpGet]
        public async Task<IActionResult> Index(int clienteId)
        {
            List<SeguimientoDiario> seguimientos = await this.repo.GetSeguimientosByClienteAsync(clienteId);
            return Ok(new { clienteId, seguimientos });
        }

        [HttpGet("{id}")]
        public async Task<IActionResult> Details(int id)
        {
            SeguimientoDiario seguimiento = await this.repo.FindSeguimientoAsync(id);
            if (seguimiento == null)
                return NotFound();
            return Ok(seguimiento);
        }

        [HttpPost]
        public async Task<IActionResult> Create([FromBody] SeguimientoDiario seguimiento)
        {
            await this.repo.InsertarSeguimientoAsync(seguimiento);
            return CreatedAtAction(nameof(Details), new { id = seguimiento.Id }, new { message = "Seguimiento creado correctamente", seguimiento });
        }

        [HttpPut("{id}")]
        public async Task<IActionResult> Edit(int id, [FromBody] SeguimientoDiario seguimiento)
        {
            if (id != seguimiento.Id)
                return BadRequest("El id de la ruta no coincide con el del objeto.");
            await this.repo.ActualizarSeguimientoAsync(seguimiento);
            return Ok(new { message = "Seguimiento actualizado correctamente" });
        }

        [HttpDelete("{id}")]
        public async Task<IActionResult> Delete(int id)
        {
            SeguimientoDiario seguimiento = await this.repo.FindSeguimientoAsync(id);
            if (seguimiento == null)
                return NotFound();
            await this.repo.EliminarSeguimientoAsync(id);
            return Ok(new { message = "Seguimiento eliminado correctamente" });
        }

        [HttpGet("estadisticas")]
        public async Task<IActionResult> Estadisticas(int clienteId)
        {
            DateTime fechaInicio = DateTime.Now.AddDays(-30);
            DateTime fechaFin = DateTime.Now;
            List<SeguimientoDiario> seguimientos =
                await this.repo.GetSeguimientosRangoFechasAsync(clienteId, fechaInicio, fechaFin);
            return Ok(new { clienteId, fechaInicio, fechaFin, seguimientos });
        }
    }
}
