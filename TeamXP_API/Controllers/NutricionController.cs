using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using TeamXP_API.Repositories;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    [Authorize]
    public class NutricionController : ControllerBase
    {
        private RepositoryNutricion repo;

        public NutricionController(RepositoryNutricion repo)
        {
            this.repo = repo;
        }

        [HttpGet]
        public async Task<IActionResult> Index(int clienteId)
        {
            List<PlanNutricional> plan = await this.repo.GetPlanByClienteAsync(clienteId);
            return Ok(new { clienteId, plan });
        }

        [HttpGet("porcomida")]
        public async Task<IActionResult> PorComida(int clienteId, string comida)
        {
            if (string.IsNullOrEmpty(comida))
                return BadRequest("El parámetro 'comida' es requerido.");
            List<PlanNutricional> plan = await this.repo.GetPlanByComidaAsync(clienteId, comida);
            return Ok(new { clienteId, comida, plan });
        }

        [HttpGet("{id}")]
        public async Task<IActionResult> Details(int id)
        {
            PlanNutricional plan = await this.repo.FindPlanAsync(id);
            if (plan == null)
                return NotFound();
            return Ok(plan);
        }

        [HttpPost]
        public async Task<IActionResult> Create([FromBody] PlanNutricional plan)
        {
            await this.repo.InsertarPlanAsync(plan);
            return CreatedAtAction(nameof(Details), new { id = plan.Id }, new { message = "Plan nutricional creado correctamente", plan });
        }

        [HttpPut("{id}")]
        public async Task<IActionResult> Edit(int id, [FromBody] PlanNutricional plan)
        {
            if (id != plan.Id)
                return BadRequest("El id de la ruta no coincide con el del objeto.");
            await this.repo.ActualizarPlanAsync(plan);
            return Ok(new { message = "Plan nutricional actualizado correctamente" });
        }

        [HttpDelete("{id}")]
        public async Task<IActionResult> Delete(int id)
        {
            PlanNutricional plan = await this.repo.FindPlanAsync(id);
            if (plan == null)
                return NotFound();
            await this.repo.EliminarPlanAsync(id);
            return Ok(new { message = "Plan nutricional eliminado correctamente" });
        }
    }
}
