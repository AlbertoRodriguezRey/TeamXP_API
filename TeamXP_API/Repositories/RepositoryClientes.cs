using Microsoft.AspNetCore.DataProtection;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Caching.Distributed;
using TeamXP_API.Data;
using TeamXP_API.Extensions;
using TeamXPNuget.Models;

namespace TeamXP_API.Repositories
{
    public class RepositoryClientes
    {
        private TeamXPDbContext context;
        private IDistributedCache cache;
        private IDataProtector protector;

        public RepositoryClientes(TeamXPDbContext context, IDistributedCache cache, IDataProtectionProvider dataProtectionProvider)
        {
            this.context = context;
            this.cache = cache;
            this.protector = dataProtectionProvider.CreateProtector("ProyectoTeamXP.Cache.Clientes.v1");
        }

        public async Task<List<ClientePerfil>> GetClientesAsync()
        {
            const string cacheKey = "clientes_activos";
            var clientesCacheados = await this.cache.GetObjectAsync<List<ClientePerfil>>(this.protector, cacheKey);
            if (clientesCacheados != null)
                return clientesCacheados;

            var consulta = from datos in this.context.ClientesPerfil.AsNoTracking().Include(c => c.UsuarioSeguridad)
                           where !datos.Eliminado
                           select datos;

            var clientes = await consulta.ToListAsync();
            await this.cache.SetObjectAsync(this.protector, cacheKey, clientes, new DistributedCacheEntryOptions
            {
                AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(10),
                SlidingExpiration = TimeSpan.FromMinutes(3)
            });

            return clientes;
        }

        public async Task<ClientePerfil> FindClienteAsync(int id)
        {
            var cacheKey = $"cliente_{id}";
            var clienteCacheado = await this.cache.GetObjectAsync<ClientePerfil>(this.protector, cacheKey);
            if (clienteCacheado != null)
                return clienteCacheado;

            var consulta = from datos in this.context.ClientesPerfil.AsNoTracking().Include(c => c.UsuarioSeguridad)
                           where datos.Id == id && !datos.Eliminado
                           select datos;

            var cliente = await consulta.FirstOrDefaultAsync();
            if (cliente != null)
            {
                await this.cache.SetObjectAsync(this.protector, cacheKey, cliente, new DistributedCacheEntryOptions
                {
                    AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(10),
                    SlidingExpiration = TimeSpan.FromMinutes(3)
                });
            }

            return cliente;
        }

        public async Task<ClientePerfil> FindClienteByUsuarioIdAsync(int usuarioId)
        {
            var consulta = from datos in this.context.ClientesPerfil.Include(c => c.UsuarioSeguridad)
                           where datos.UsuarioSeguridadId == usuarioId && !datos.Eliminado
                           select datos;
            return await consulta.FirstOrDefaultAsync();
        }

        public async Task<ClientePerfil> FindClienteConMacrosAsync(int id)
        {
            var consulta = from datos in this.context.ClientesPerfil
                               .Include(c => c.UsuarioSeguridad)
                               .Include(c => c.Macros)
                           where datos.Id == id && !datos.Eliminado
                           select datos;
            return await consulta.FirstOrDefaultAsync();
        }

        public async Task InsertarClienteAsync(ClientePerfil cliente)
        {
            this.context.ClientesPerfil.Add(cliente);
            await this.context.SaveChangesAsync();
            await this.cache.RemoveAsync("clientes_activos");
        }

        public async Task ActualizarClienteAsync(ClientePerfil cliente)
        {
            this.context.ClientesPerfil.Update(cliente);
            await this.context.SaveChangesAsync();
            await this.cache.RemoveAsync("clientes_activos");
            await this.cache.RemoveAsync($"cliente_{cliente.Id}");
        }

        public async Task EliminarClienteAsync(int id, int? usuarioActualId = null)
        {
            var cliente = await this.context.ClientesPerfil
                .Include(c => c.UsuarioSeguridad)
                .FirstOrDefaultAsync(c => c.Id == id && !c.Eliminado);

            if (cliente != null)
            {
                var rutinaIds = await this.context.RutinaEjercicios
                    .Where(r => r.ClienteId == id)
                    .Select(r => r.Id)
                    .ToListAsync();

                if (rutinaIds.Count > 0)
                {
                    var progresiones = await this.context.ProgresionSeries
                        .Where(p => rutinaIds.Contains(p.RutinaEjercicioId))
                        .ToListAsync();

                    if (progresiones.Count > 0)
                        this.context.ProgresionSeries.RemoveRange(progresiones);
                }

                var rutinas = await this.context.RutinaEjercicios.Where(r => r.ClienteId == id).ToListAsync();
                if (rutinas.Count > 0)
                    this.context.RutinaEjercicios.RemoveRange(rutinas);

                var archivos = await this.context.ArchivosProgreso.Where(a => a.ClienteId == id).ToListAsync();
                if (archivos.Count > 0)
                    this.context.ArchivosProgreso.RemoveRange(archivos);

                var carpetas = await this.context.CarpetasCliente.Where(c => c.ClienteId == id).ToListAsync();
                if (carpetas.Count > 0)
                    this.context.CarpetasCliente.RemoveRange(carpetas);

                var macros = await this.context.ClienteMacros.Where(m => m.ClienteId == id).ToListAsync();
                if (macros.Count > 0)
                    this.context.ClienteMacros.RemoveRange(macros);

                var seguimientos = await this.context.SeguimientoDiario.Where(s => s.ClienteId == id).ToListAsync();
                if (seguimientos.Count > 0)
                    this.context.SeguimientoDiario.RemoveRange(seguimientos);

                var medidas = await this.context.MedidasCorporales.Where(m => m.ClienteId == id).ToListAsync();
                if (medidas.Count > 0)
                    this.context.MedidasCorporales.RemoveRange(medidas);

                var notas = await this.context.NotasSemanalesCoach.Where(n => n.ClienteId == id).ToListAsync();
                if (notas.Count > 0)
                    this.context.NotasSemanalesCoach.RemoveRange(notas);

                var planes = await this.context.PlanNutricional.Where(p => p.ClienteId == id).ToListAsync();
                if (planes.Count > 0)
                    this.context.PlanNutricional.RemoveRange(planes);

                var revisiones = await this.context.RevisionesFeedback.Where(r => r.ClienteId == id).ToListAsync();
                if (revisiones.Count > 0)
                    this.context.RevisionesFeedback.RemoveRange(revisiones);

                var usuario = cliente.UsuarioSeguridad;

                this.context.ClientesPerfil.Remove(cliente);

                if (usuario != null)
                {
                    var tieneMasPerfiles = await this.context.ClientesPerfil
                        .AnyAsync(c => c.UsuarioSeguridadId == usuario.Id && c.Id != id);

                    if (!tieneMasPerfiles)
                    {
                        var rolAdminId = await this.context.Roles
                            .Where(r => r.Nombre == "Admin")
                            .Select(r => r.Id)
                            .FirstOrDefaultAsync();

                        var esUsuarioActual = usuarioActualId.HasValue && usuario.Id == usuarioActualId.Value;
                        var esAdmin = rolAdminId > 0 && usuario.RolId == rolAdminId;

                        if (!esUsuarioActual && !esAdmin)
                            this.context.UsuariosSeguridad.Remove(usuario);
                    }
                }

                await this.context.SaveChangesAsync();
                await this.cache.RemoveAsync("clientes_activos");
                await this.cache.RemoveAsync($"cliente_{id}");
            }
        }
    }
}
