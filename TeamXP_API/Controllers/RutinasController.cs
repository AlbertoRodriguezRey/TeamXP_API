using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using TeamXP_API.Repositories;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    [Authorize]
    public class RutinasController : ControllerBase
    {
        private RepositoryRutinas repo;

        public RutinasController(RepositoryRutinas repo)
        {
            this.repo = repo;
        }

        [HttpGet]
        public async Task<IActionResult> Index(int clienteId)
        {
            List<RutinaEjercicios> rutinas = await this.repo.GetRutinasByClienteAsync(clienteId);
            return Ok(new { clienteId, rutinas });
        }

        [HttpGet("pordia")]
        public async Task<IActionResult> PorDia(int clienteId, string dia)
        {
            if (string.IsNullOrEmpty(dia))
                return BadRequest("El parámetro 'dia' es requerido.");
            List<RutinaEjercicios> rutinas = await this.repo.GetRutinasByDiaAsync(clienteId, dia);
            return Ok(new { clienteId, dia, rutinas });
        }

        [HttpGet("{id}")]
        public async Task<IActionResult> Details(int id)
        {
            RutinaEjercicios rutina = await this.repo.FindRutinaConProgresionAsync(id);
            if (rutina == null)
                return NotFound();
            return Ok(rutina);
        }

        [HttpPost]
        public async Task<IActionResult> Create([FromBody] RutinaEjercicios rutina)
        {
            await this.repo.InsertarRutinaAsync(rutina);
            return CreatedAtAction(nameof(Details), new { id = rutina.Id }, new { message = "Rutina creada correctamente", rutina });
        }

        [HttpPut("{id}")]
        public async Task<IActionResult> Edit(int id, [FromBody] RutinaEjercicios rutina)
        {
            if (id != rutina.Id)
                return BadRequest("El id de la ruta no coincide con el del objeto.");
            await this.repo.ActualizarRutinaAsync(rutina);
            return Ok(new { message = "Rutina actualizada correctamente" });
        }

        [HttpDelete("{id}")]
        public async Task<IActionResult> Delete(int id)
        {
            RutinaEjercicios rutina = await this.repo.FindRutinaAsync(id);
            if (rutina == null)
                return NotFound();
            await this.repo.EliminarRutinaAsync(id);
            return Ok(new { message = "Rutina eliminada correctamente" });
        }
    }
}
