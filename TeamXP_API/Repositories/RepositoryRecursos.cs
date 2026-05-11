using Microsoft.AspNetCore.DataProtection;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Caching.Distributed;
using TeamXP_API.Data;
using TeamXP_API.Extensions;
using TeamXPNuget.Models;

namespace TeamXP_API.Repositories
{
    public class RepositoryRecursos
    {
        private TeamXPDbContext context;
        private IDistributedCache cache;
        private IDataProtector protector;

        public RepositoryRecursos(TeamXPDbContext context, IDistributedCache cache, IDataProtectionProvider dataProtectionProvider)
        {
            this.context = context;
            this.cache = cache;
            this.protector = dataProtectionProvider.CreateProtector("ProyectoTeamXP.Cache.Recursos.v1");
        }

        public async Task<List<RecursoFAQ>> GetRecursosAsync()
        {
            const string cacheKey = "recursos_activos";
            var recursosCacheados = await this.cache.GetObjectAsync<List<RecursoFAQ>>(this.protector, cacheKey);
            if (recursosCacheados != null)
                return recursosCacheados;

            var consulta = from datos in this.context.RecursosFAQ.AsNoTracking()
                           where datos.Activo
                           orderby datos.Categoria, datos.Titulo
                           select datos;

            var recursos = await consulta.ToListAsync();
            await this.cache.SetObjectAsync(this.protector, cacheKey, recursos, new DistributedCacheEntryOptions
            {
                AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(15),
                SlidingExpiration = TimeSpan.FromMinutes(5)
            });

            return recursos;
        }

        public async Task<List<RecursoFAQ>> GetRecursosByCategoriaAsync(string categoria)
        {
            var recursos = await this.GetRecursosAsync();
            return recursos
                .Where(r => string.Equals(r.Categoria, categoria, StringComparison.OrdinalIgnoreCase) && r.Activo)
                .OrderBy(r => r.Titulo)
                .ToList();
        }

        public async Task<RecursoFAQ> FindRecursoAsync(int id)
        {
            var cacheKey = $"recurso_{id}";
            var recursoCacheado = await this.cache.GetObjectAsync<RecursoFAQ>(this.protector, cacheKey);
            if (recursoCacheado != null)
                return recursoCacheado;

            var consulta = from datos in this.context.RecursosFAQ.AsNoTracking()
                           where datos.Id == id
                           select datos;

            var recurso = await consulta.FirstOrDefaultAsync();
            if (recurso != null)
            {
                await this.cache.SetObjectAsync(this.protector, cacheKey, recurso, new DistributedCacheEntryOptions
                {
                    AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(15),
                    SlidingExpiration = TimeSpan.FromMinutes(5)
                });
            }

            return recurso;
        }

        public async Task InsertarRecursoAsync(RecursoFAQ recurso)
        {
            this.context.RecursosFAQ.Add(recurso);
            await this.context.SaveChangesAsync();
            await this.cache.RemoveAsync("recursos_activos");
        }

        public async Task ActualizarRecursoAsync(RecursoFAQ recurso)
        {
            this.context.RecursosFAQ.Update(recurso);
            await this.context.SaveChangesAsync();
            await this.cache.RemoveAsync("recursos_activos");
            await this.cache.RemoveAsync($"recurso_{recurso.Id}");
        }

        public async Task EliminarRecursoAsync(int id)
        {
            var recurso = await this.context.RecursosFAQ.FirstOrDefaultAsync(r => r.Id == id);
            if (recurso != null)
            {
                this.context.RecursosFAQ.Remove(recurso);
                await this.context.SaveChangesAsync();
                await this.cache.RemoveAsync("recursos_activos");
                await this.cache.RemoveAsync($"recurso_{id}");
            }
        }
    }
}
