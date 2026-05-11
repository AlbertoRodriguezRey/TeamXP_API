using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using TeamXP_API.Repositories;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    [Authorize]
    public class FeedbackController : ControllerBase
    {
        private RepositoryFeedback repo;

        public FeedbackController(RepositoryFeedback repo)
        {
            this.repo = repo;
        }

        [HttpGet]
        public async Task<IActionResult> Index(int clienteId)
        {
            List<RevisionFeedback> feedbacks = await this.repo.GetFeedbacksByClienteAsync(clienteId);
            return Ok(new { clienteId, feedbacks });
        }

        [Authorize(Roles = "Admin,Coach")]
        [HttpGet("pendientes")]
        public async Task<IActionResult> Pendientes()
        {
            List<RevisionFeedback> feedbacks = await this.repo.GetFeedbacksPendientesAsync();
            return Ok(feedbacks);
        }

        [HttpGet("{id}")]
        public async Task<IActionResult> Details(int id)
        {
            RevisionFeedback feedback = await this.repo.FindFeedbackAsync(id);
            if (feedback == null)
                return NotFound();
            return Ok(feedback);
        }

        [HttpPost]
        public async Task<IActionResult> Create([FromBody] RevisionFeedback feedback)
        {
            await this.repo.InsertarFeedbackAsync(feedback);
            return CreatedAtAction(nameof(Details), new { id = feedback.Id }, new { message = "Feedback creado correctamente", feedback });
        }

        [HttpPut("{id}")]
        public async Task<IActionResult> Edit(int id, [FromBody] RevisionFeedback feedback)
        {
            if (id != feedback.Id)
                return BadRequest("El id de la ruta no coincide con el del objeto.");
            await this.repo.ActualizarFeedbackAsync(feedback);
            return Ok(new { message = "Feedback actualizado correctamente" });
        }

        [HttpDelete("{id}")]
        public async Task<IActionResult> Delete(int id)
        {
            RevisionFeedback feedback = await this.repo.FindFeedbackAsync(id);
            if (feedback == null)
                return NotFound();
            await this.repo.EliminarFeedbackAsync(id);
            return Ok(new { message = "Feedback eliminado correctamente" });
        }

        [HttpPatch("{id}/completar")]
        public async Task<IActionResult> Completar(int id)
        {
            RevisionFeedback feedback = await this.repo.FindFeedbackAsync(id);
            if (feedback == null)
                return NotFound();
            feedback.Estado = "Completado";
            feedback.FechaCompletado = DateTime.Now;
            await this.repo.ActualizarFeedbackAsync(feedback);
            return Ok(new { message = "Feedback marcado como completado" });
        }
    }
}
