using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using TeamXP_API.Repositories;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    [Authorize]
    public class RecursosController : ControllerBase
    {
        private RepositoryRecursos repo;

        public RecursosController(RepositoryRecursos repo)
        {
            this.repo = repo;
        }

        [AllowAnonymous]
        [HttpGet]
        public async Task<IActionResult> Index()
        {
            List<RecursoFAQ> recursos = await this.repo.GetRecursosAsync();
            return Ok(recursos);
        }

        [AllowAnonymous]
        [HttpGet("porcategoria")]
        public async Task<IActionResult> PorCategoria(string categoria)
        {
            if (string.IsNullOrEmpty(categoria))
                return BadRequest("El parámetro 'categoria' es requerido.");
            List<RecursoFAQ> recursos = await this.repo.GetRecursosByCategoriaAsync(categoria);
            return Ok(new { categoria, recursos });
        }

        [AllowAnonymous]
        [HttpGet("{id}")]
        public async Task<IActionResult> Details(int id)
        {
            RecursoFAQ recurso = await this.repo.FindRecursoAsync(id);
            if (recurso == null)
                return NotFound();
            return Ok(recurso);
        }

        [Authorize(Roles = "Admin,Coach")]
        [HttpPost]
        public async Task<IActionResult> Create([FromBody] RecursoFAQ recurso)
        {
            await this.repo.InsertarRecursoAsync(recurso);
            return CreatedAtAction(nameof(Details), new { id = recurso.Id }, new { message = "Recurso creado correctamente", recurso });
        }

        [Authorize(Roles = "Admin,Coach")]
        [HttpPut("{id}")]
        public async Task<IActionResult> Edit(int id, [FromBody] RecursoFAQ recurso)
        {
            if (id != recurso.Id)
                return BadRequest("El id de la ruta no coincide con el del objeto.");
            await this.repo.ActualizarRecursoAsync(recurso);
            return Ok(new { message = "Recurso actualizado correctamente" });
        }

        [Authorize(Roles = "Admin,Coach")]
        [HttpDelete("{id}")]
        public async Task<IActionResult> Delete(int id)
        {
            RecursoFAQ recurso = await this.repo.FindRecursoAsync(id);
            if (recurso == null)
                return NotFound();
            await this.repo.EliminarRecursoAsync(id);
            return Ok(new { message = "Recurso eliminado correctamente" });
        }
    }
}
