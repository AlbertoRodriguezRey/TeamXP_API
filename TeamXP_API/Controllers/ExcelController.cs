using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using System.Globalization;
using System.Security.Claims;
using System.Text;
using System.Text.Json;
using TeamXP_API.Data;
using TeamXP_API.Helpers;
using TeamXP_API.Services;
using TeamXPNuget.Models;

namespace TeamXP_API.Controllers;

[ApiController]
[Route("api/[controller]")]
public class ExcelController : ControllerBase
{
    private readonly ExcelImportExportService _excelService;
    private readonly TeamXPDbContext _context;
    private readonly IWebHostEnvironment _environment;
    private readonly EmailSenderService _emailSender;

    public ExcelController(ExcelImportExportService excelService, TeamXPDbContext context, IWebHostEnvironment environment, EmailSenderService emailSender)
    {
        _excelService = excelService;
        _context = context;
        _environment = environment;
        _emailSender = emailSender;
    }

    [HttpGet]
    public IActionResult Index() => Ok(new { message = "Excel API" });

    // ── Importar desde archivo subido ──
    [HttpPost("importarexcel")]
    public async Task<IActionResult> ImportarExcel(IFormFile archivo, [FromForm] string? emailObjetivo)
    {
        if (archivo == null || archivo.Length == 0)
            return BadRequest(new { message = "Por favor selecciona un archivo válido" });

        var extension = Path.GetExtension(archivo.FileName).ToLower();
        if (extension is not ".xlsx" and not ".xls" and not ".csv")
            return BadRequest(new { message = "El archivo debe ser un Excel (.xlsx, .xls) o CSV (.csv)" });

        try
        {
            var usuarioId = ObtenerUsuarioActualId();
            var rolActual = ObtenerRolActual();
            string? correoCredenciales = null;
            string? passwordTemporal = null;

            if (!string.IsNullOrWhiteSpace(emailObjetivo))
            {
                if (!string.Equals(rolActual, "Admin", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(rolActual, "Coach", StringComparison.OrdinalIgnoreCase))
                    return StatusCode(403, new { message = "Solo Admin/Coach puede importar asignando email objetivo." });

                correoCredenciales = emailObjetivo.Trim();
                passwordTemporal = "12345";
                usuarioId = await ObtenerOCrearUsuarioParaImportacionPorEmail(correoCredenciales, passwordTemporal);
            }

            using var stream = archivo.OpenReadStream();

            Stream processingStream = extension == ".csv"
                ? await _excelService.ConvertirCsvAExcel(stream)
                : stream;

            try
            {
                // Modo dinámico primero; si falla, fallback automático a plantilla fija.
                var resultado = await _excelService.ImportarExcelConFallback(processingStream, usuarioId);

                if (resultado.Success)
                {
                    if (extension == ".xlsx")
                        await GuardarPlantillaDesdeImportacion(archivo);

                    await GuardarJsonExcelExtraDesdeImportacion(resultado.ClienteId, archivo, extension);

                    if (!string.IsNullOrWhiteSpace(correoCredenciales) && !string.IsNullOrWhiteSpace(passwordTemporal))
                    {
                        try
                        {
                            await EnviarCorreoCredencialesImportacion(correoCredenciales, passwordTemporal);
                            return Ok(new { message = $"{resultado.Message}. Se han enviado credenciales al cliente por correo.", clienteId = resultado.ClienteId });
                        }
                        catch
                        {
                            return Ok(new { message = $"{resultado.Message}. Contraseña temporal para el cliente: {passwordTemporal}", clienteId = resultado.ClienteId });
                        }
                    }

                    return Ok(new { message = resultado.Message, clienteId = resultado.ClienteId });
                }

                return BadRequest(new { message = resultado.Message });
            }
            finally
            {
                if (processingStream != stream)
                    processingStream.Dispose();
            }
        }
        catch (Exception ex)
        {
            return StatusCode(500, new { message = $"Error al importar: {ex.Message}" });
        }
    }

    [HttpGet("exportarexcel")]
    public async Task<IActionResult> ExportarExcel(int clienteId)
    {
        if (!await TieneAccesoClienteAsync(clienteId))
            return Forbid();

        try
        {
            var excelBytes = await _excelService.ExportarExcel(clienteId);
            var cliente = await _context.ClientesPerfil.FindAsync(clienteId);

            var nombreArchivo = $"{cliente?.NombreCompleto ?? "Cliente"}_Seguimiento_{DateTime.Now:yyyyMMdd}.xlsx";
            return File(excelBytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", nombreArchivo);
        }
        catch (Exception ex)
        {
            return StatusCode(500, new { message = $"Error al exportar: {ex.Message}" });
        }
    }

    // ── DIAGNÓSTICO: Ver exactamente qué lee EPPlus del Excel ──
    [HttpPost("diagnostico")]
    public async Task<IActionResult> Diagnostico(IFormFile archivo)
    {
        if (archivo == null || archivo.Length == 0)
            return BadRequest(new { message = "Selecciona un archivo para diagnosticar" });

        try
        {
            using var stream = archivo.OpenReadStream();
            var extension = Path.GetExtension(archivo.FileName).ToLower();

            Stream processingStream = extension == ".csv"
                ? await _excelService.ConvertirCsvAExcel(stream)
                : stream;

            var todasLasCeldas = ExcelCellReader.LeerTodasLasCeldas(processingStream);

            if (processingStream != stream) processingStream.Dispose();

            return Ok(todasLasCeldas);
        }
        catch (Exception ex)
        {
            return StatusCode(500, new { message = $"Error al leer: {ex.Message}" });
        }
    }

    [HttpGet("midetalle")]
    public async Task<IActionResult> MiDetalle()
    {
        var usuarioId = ObtenerUsuarioActualId();
        var cliente = await _context.ClientesPerfil
            .Where(c => !c.Eliminado && c.UsuarioSeguridadId == usuarioId)
            .Select(c => new { c.Id })
            .FirstOrDefaultAsync();

        if (cliente == null)
            return NotFound(new { message = "No se encontró perfil de cliente para el usuario actual." });

        return Ok(new { clienteId = cliente.Id });
    }

    [HttpGet("detalle")]
    public async Task<IActionResult> Detalle(int clienteId)
    {
        if (!await TieneAccesoClienteAsync(clienteId))
            return Forbid();

        var cliente = await _context.ClientesPerfil
            .Include(c => c.Macros)
            .Include(c => c.SeguimientoDiario)
            .FirstOrDefaultAsync(c => c.Id == clienteId && !c.Eliminado);

        if (cliente == null)
            return NotFound(new { message = "Cliente no encontrado" });

        if (!string.IsNullOrWhiteSpace(cliente.JsonExcelExtra))
            cliente.JsonExcelExtra = NormalizarJsonExcelExtra(cliente.JsonExcelExtra);

        var medidas = await _context.Set<MedidaCorporal>()
            .Where(m => m.ClienteId == clienteId)
            .OrderBy(m => m.NumeroSemana)
            .ToListAsync();

        return Ok(new { cliente, medidas });
    }

    [HttpPut("actualizarmedida")]
    public async Task<IActionResult> ActualizarMedida([FromBody] MedidaCorporalEditInput input)
    {
        if (!await TieneAccesoClienteAsync(input.ClienteId))
            return Forbid();

        if (!ModelState.IsValid)
            return BadRequest(new { message = "Datos de medida inválidos." });

        var medida = await _context.MedidasCorporales
            .FirstOrDefaultAsync(m => m.Id == input.Id && m.ClienteId == input.ClienteId);

        if (medida == null)
            return NotFound(new { message = "No se encontró la medida a modificar." });

        medida.Fecha = input.Fecha;
        medida.Pecho = input.Pecho;
        medida.Brazo = input.Brazo;
        medida.CinturaSobreOmbligo = input.CinturaSobreOmbligo;
        medida.CinturaOmbligo = input.CinturaOmbligo;
        medida.CinturaBajoOmbligo = input.CinturaBajoOmbligo;
        medida.Cadera = input.Cadera;
        medida.Muslos = input.Muslos;

        await _context.SaveChangesAsync();

        return Ok(new { message = "Medida actualizada correctamente." });
    }

    [HttpPut("actualizarseguimiento")]
    public async Task<IActionResult> ActualizarSeguimiento([FromBody] SeguimientoDiarioEditInput input)
    {
        if (!await TieneAccesoClienteAsync(input.ClienteId))
            return Forbid();

        if (!ModelState.IsValid)
            return BadRequest(new { message = "Datos de seguimiento inválidos." });

        var seguimiento = await _context.SeguimientoDiario
            .FirstOrDefaultAsync(s => s.Id == input.Id && s.ClienteId == input.ClienteId);

        if (seguimiento == null)
            return NotFound(new { message = "No se encontró el registro de seguimiento." });

        seguimiento.Fecha = input.Fecha;
        seguimiento.NumeroSemana = input.NumeroSemana;
        seguimiento.Peso = input.Peso;
        seguimiento.HoraPesaje = TimeSpan.TryParse(input.HoraPesaje, out var hora) ? hora : null;
        seguimiento.Proteina = input.Proteina;
        seguimiento.Grasa = input.Grasa;
        seguimiento.Carbohidratos = input.Carbohidratos;
        seguimiento.TotalCalorias = input.TotalCalorias;
        seguimiento.DiaEntreno = string.IsNullOrWhiteSpace(input.DiaEntreno) ? null : input.DiaEntreno.Trim();
        seguimiento.RendimientoSesion = string.IsNullOrWhiteSpace(input.RendimientoSesion) ? null : input.RendimientoSesion.Trim();
        seguimiento.HorasSueno = input.HorasSueno;
        seguimiento.CalidadSueno = string.IsNullOrWhiteSpace(input.CalidadSueno) ? null : input.CalidadSueno.Trim();
        seguimiento.Apetito = string.IsNullOrWhiteSpace(input.Apetito) ? null : input.Apetito.Trim();
        seguimiento.NivelEstres = string.IsNullOrWhiteSpace(input.NivelEstres) ? null : input.NivelEstres.Trim();
        seguimiento.PasosRealizados = input.PasosRealizados;
        seguimiento.DuracionCardio = string.IsNullOrWhiteSpace(input.DuracionCardio) ? null : input.DuracionCardio.Trim();
        seguimiento.EntrenoRealizado = input.EntrenoRealizado;
        seguimiento.CardioRealizado = input.CardioRealizado;
        seguimiento.Notas = string.IsNullOrWhiteSpace(input.Notas) ? null : input.Notas.Trim();

        await _context.SaveChangesAsync();

        return Ok(new { message = "Seguimiento actualizado correctamente." });
    }

    [HttpPut("actualizarperfil")]
    public async Task<IActionResult> ActualizarPerfil([FromBody] ClientePerfilEditInput input)
    {
        if (!await TieneAccesoClienteAsync(input.ClienteId))
            return Forbid();

        if (!ModelState.IsValid)
            return BadRequest(new { message = "Datos de perfil inválidos." });

        var cliente = await _context.ClientesPerfil
            .FirstOrDefaultAsync(c => c.Id == input.ClienteId && !c.Eliminado);

        if (cliente == null)
            return NotFound(new { message = "No se encontró el perfil del cliente." });

        cliente.NombreCompleto = input.NombreCompleto.Trim();
        cliente.Edad = input.Edad;
        cliente.PesoInicial = input.PesoInicial;
        cliente.FechaInicioPrograma = input.FechaInicioPrograma;
        cliente.Objetivos = string.IsNullOrWhiteSpace(input.Objetivos) ? null : input.Objetivos.Trim();
        cliente.ObjetivoPasos = string.IsNullOrWhiteSpace(input.ObjetivoPasos) ? null : input.ObjetivoPasos.Trim();
        cliente.ObjetivoCardio = string.IsNullOrWhiteSpace(input.ObjetivoCardio) ? null : input.ObjetivoCardio.Trim();
        cliente.Suplementacion = string.IsNullOrWhiteSpace(input.Suplementacion) ? null : input.Suplementacion.Trim();
        cliente.FechaModificacion = DateTime.UtcNow;

        await _context.SaveChangesAsync();

        return Ok(new { message = "Perfil actualizado correctamente." });
    }

    [HttpPut("actualizarmacros")]
    public async Task<IActionResult> ActualizarMacros([FromBody] ClienteMacrosEditInput input)
    {
        if (!await TieneAccesoClienteAsync(input.ClienteId))
            return Forbid();

        if (!ModelState.IsValid)
            return BadRequest(new { message = "Datos de macros inválidos." });

        var cliente = await _context.ClientesPerfil
            .FirstOrDefaultAsync(c => c.Id == input.ClienteId && !c.Eliminado);

        if (cliente == null)
            return NotFound(new { message = "No se encontró el cliente." });

        var tipoDiaNormalizado = input.TipoDia.Trim().ToUpperInvariant();
        var macros = await _context.ClienteMacros
            .FirstOrDefaultAsync(m => m.ClienteId == input.ClienteId && m.TipoDia == tipoDiaNormalizado);

        if (macros == null)
        {
            macros = new ClienteMacros
            {
                ClienteId = input.ClienteId,
                TipoDia = tipoDiaNormalizado
            };
            _context.ClienteMacros.Add(macros);
        }

        macros.Proteina = input.Proteina;
        macros.Grasa = input.Grasa;
        macros.Carbohidratos = input.Carbohidratos;
        macros.Calorias = input.Calorias;

        await _context.SaveChangesAsync();

        return Ok(new { message = $"Macros de {tipoDiaNormalizado} actualizados correctamente." });
    }

    [HttpPut("actualizarceldaextra")]
    public async Task<IActionResult> ActualizarCeldaExtra([FromBody] ExcelExtraCellEditInput input)
    {
        if (!await TieneAccesoClienteAsync(input.ClienteId))
            return Forbid();

        if (!ModelState.IsValid)
            return BadRequest(new { success = false, message = "Datos de edición de celda inválidos." });

        var cliente = await _context.ClientesPerfil
            .FirstOrDefaultAsync(c => c.Id == input.ClienteId && !c.Eliminado);

        if (cliente == null)
            return NotFound(new { success = false, message = "No se encontró el cliente." });

        if (string.IsNullOrWhiteSpace(cliente.JsonExcelExtra))
            return BadRequest(new { success = false, message = "El cliente no tiene hojas extra importadas para editar." });

        var jsonNormalizado = NormalizarJsonExcelExtra(cliente.JsonExcelExtra);
        var payload = JsonSerializer.Deserialize<ExcelExtrasPayload>(jsonNormalizado,
            new JsonSerializerOptions { PropertyNameCaseInsensitive = true });

        if (payload?.Sheets == null || !payload.Sheets.Any())
            return BadRequest(new { success = false, message = "No se pudieron cargar las hojas extra para edición." });

        var hoja = payload.Sheets.FirstOrDefault(s =>
            s.SheetName.Equals(input.SheetName, StringComparison.OrdinalIgnoreCase));

        if (hoja == null)
            return NotFound(new { success = false, message = $"No se encontró la hoja '{input.SheetName}'." });

        var celda = hoja.Cells.FirstOrDefault(c => c.Row == input.Row && c.Col == input.Col);
        if (celda == null)
        {
            // Cell didn't exist (was blank in the original Excel) — create it on first edit.
            celda = new CellData { Row = input.Row, Col = input.Col };
            hoja.Cells.Add(celda);
        }

        var nuevoValor = input.Value?.Trim() ?? string.Empty;
        celda.RawText = nuevoValor;
        celda.Value = nuevoValor;
        celda.Formula = null;

        if (hoja.SheetName.Contains("FEEDBACK", StringComparison.OrdinalIgnoreCase))
            hoja.FeedbackContent = ConstruirFeedbackDesdeCeldas(hoja.Cells);

        cliente.JsonExcelExtra = JsonSerializer.Serialize(payload);
        cliente.FechaModificacion = DateTime.UtcNow;

        await _context.SaveChangesAsync();

        return Ok(new { success = true, message = $"Celda {ConvertirColumnaAExcel(input.Col)}{input.Row} actualizada correctamente." });
    }

    [HttpGet("listarclientes")]
    public async Task<IActionResult> ListarClientes()
    {
        var rolActual = ObtenerRolActual();
        if (!(rolActual == "Admin" || rolActual == "Coach"))
            return Forbid();

        var clientes = await _context.ClientesPerfil
            .Where(c => !c.Eliminado)
            .OrderByDescending(c => c.FechaCreacion)
            .ToListAsync();

        return Ok(clientes);
    }

    [HttpPost("extraerrutinajson")]
    public IActionResult ExtraerRutinaJSON(IFormFile archivo)
    {
        if (archivo == null || archivo.Length == 0)
        {
            return BadRequest("Selecciona un archivo válido");
        }

        try
        {
            using var stream = archivo.OpenReadStream();
            var categorias = ExcelCellReader.LeerTodasLasCeldas(stream);
            return Ok(categorias);
        }
        catch (Exception ex)
        {
            return StatusCode(500, $"Error al extraer la rutina: {ex.Message}");
        }
    }

    [HttpPost("extraerfaqjson")]
    public IActionResult ExtraerFaqJSON(IFormFile archivo)
    {
        if (archivo == null || archivo.Length == 0)
        {
            return BadRequest("Selecciona un archivo válido");
        }

        try
        {
            using var stream = archivo.OpenReadStream();
            var faq = ExcelCellReader.LeerTodasLasCeldas(stream);
            return Ok(faq);
        }
        catch (Exception ex)
        {
            return StatusCode(500, $"Error al extraer FAQ: {ex.Message}");
        }
    }

    [HttpPost("extraerfeedbackjson")]
    public async Task<IActionResult> ExtraerFeedbackJSON(IFormFile archivo)
    {
        if (archivo == null || archivo.Length == 0)
        {
            return BadRequest("Selecciona un archivo válido");
        }

        var extension = Path.GetExtension(archivo.FileName).ToLowerInvariant();
        if (extension is not ".xlsx" and not ".xls" and not ".csv")
        {
            return BadRequest("El archivo debe ser un Excel (.xlsx, .xls) o CSV (.csv)");
        }

        try
        {
            using var stream = archivo.OpenReadStream();

            Stream processingStream = extension == ".csv"
                ? await _excelService.ConvertirCsvAExcel(stream)
                : stream;

            try
            {
                var feedback = ExcelCellReader.LeerTodasLasCeldas(processingStream);
                return Ok(feedback);
            }
            finally
            {
                if (processingStream != stream)
                {
                    processingStream.Dispose();
                }
            }
        }
        catch (Exception ex)
        {
            return StatusCode(500, $"Error al extraer FEEDBACK: {ex.Message}");
        }
    }

    private static string NormalizarJsonExcelExtra(string json)
    {
        try
        {
            var payload = JsonSerializer.Deserialize<ExcelExtrasPayload>(json,
                new JsonSerializerOptions { PropertyNameCaseInsensitive = true });

            if (payload?.Sheets != null && payload.Sheets.Any())
            {
                foreach (var sheet in payload.Sheets)
                {
                    if (EsHojaFeedback(sheet.SheetName, sheet.Cells)
                        && (sheet.FeedbackContent == null || !sheet.FeedbackContent.Periodos.Any()))
                    {
                        sheet.FeedbackContent = ConstruirFeedbackDesdeCeldas(sheet.Cells);
                    }

                    if (EsHojaFaq(sheet.SheetName, sheet.Cells)
                        && sheet.FaqContent == null)
                    {
                        sheet.FaqContent = ConstruirFaqDesdeCeldas(sheet.Cells);
                    }

                    if (EsHojaEntrenamiento(sheet.SheetName, sheet.Cells)
                        && (sheet.Sections == null || !sheet.Sections.Any()))
                    {
                        sheet.Sections = CrearSeccionesEntrenamiento(sheet.Cells ?? new List<CellData>());
                    }
                }

                return JsonSerializer.Serialize(payload);
            }

            var legacy = JsonSerializer.Deserialize<Dictionary<string, List<CellData>>>(json,
                new JsonSerializerOptions { PropertyNameCaseInsensitive = true });

            if (legacy == null || legacy.Count == 0)
                return json;

            var nuevo = new ExcelExtrasPayload
            {
                Sheets = legacy.Select(kvp =>
                {
                    var sheet = new ExcelExtraSheet
                    {
                        SheetName = kvp.Key,
                        Cells = kvp.Value ?? new List<CellData>(),
                        Sections = new List<ExcelExtraSection>()
                    };

                    if (EsHojaFeedback(sheet.SheetName, sheet.Cells))
                        sheet.FeedbackContent = ConstruirFeedbackDesdeCeldas(sheet.Cells);

                    if (EsHojaFaq(sheet.SheetName, sheet.Cells))
                        sheet.FaqContent = ConstruirFaqDesdeCeldas(sheet.Cells);

                    if (EsHojaEntrenamiento(sheet.SheetName, sheet.Cells))
                        sheet.Sections = CrearSeccionesEntrenamiento(sheet.Cells);

                    return sheet;
                }).ToList()
            };

            return JsonSerializer.Serialize(nuevo);
        }
        catch
        {
            return json;
        }
    }

    private static FaqData ConstruirFaqDesdeCeldas(List<CellData>? celdas)
    {
        var data = new FaqData();
        if (celdas == null || !celdas.Any()) return data;

        bool enRpe = false;

        var filas = celdas.GroupBy(c => c.Row).OrderBy(g => g.Key);
        foreach (var fila in filas)
        {
            var celdaTextos = fila.Where(c => !string.IsNullOrWhiteSpace(c.RawText))
                                  .OrderBy(c => c.Col)
                                  .ToList();

            if (!celdaTextos.Any()) continue;

            var todoElTexto = string.Join(" ", celdaTextos.Select(c => c.RawText).Distinct()).ToUpperInvariant();

            // Detectar el inicio de la tabla RPE
            if (todoElTexto.Contains("RELACIÓN RPE") || todoElTexto.Contains("TABLA DE RPE"))
            {
                enRpe = true;
                continue;
            }

            if (enRpe && (todoElTexto.Contains("ESFUERZO MÁXIMO") || todoElTexto.Contains("QUE SALGA") || todoElTexto.Contains("SEGURO QUE SALEN")))
            {
                var valores = celdaTextos.Select(x => x.RawText!.Trim()).Distinct().ToList();
                if (valores.Count >= 3)
                {
                    data.TablaEsfuerzo.Add(new FaqRpe
                    {
                        Rpe = valores[0],
                        Significado = valores[1],
                        Rir = valores[2]
                    });
                }
                continue;
            }

            // Si no estamos en RPE, buscar bloques de FAQ
            var tituloIzq = celdaTextos.FirstOrDefault(c => c.Col == 2)?.RawText?.Trim();
            var contIzq = celdaTextos.FirstOrDefault(c => c.Col > 2 && c.Col < 9 && c.RawText != tituloIzq)?.RawText?.Trim();

            var tituloDer = celdaTextos.FirstOrDefault(c => (c.Col == 9 || c.Col == 10) && c.RawText != tituloIzq && c.RawText != contIzq)?.RawText?.Trim();
            var contDer = celdaTextos.FirstOrDefault(c => c.Col > 10 && c.Col < 15 && c.RawText != tituloDer && c.RawText != tituloIzq && c.RawText != contIzq)?.RawText?.Trim();

            var links = celdaTextos.Where(c => c.Col >= 15 &&
                    !string.Equals(c.RawText, tituloIzq) &&
                    !string.Equals(c.RawText, contIzq) &&
                    !string.Equals(c.RawText, tituloDer) &&
                    !string.Equals(c.RawText, contDer) &&
                    !c.RawText!.Contains("LINKs", StringComparison.OrdinalIgnoreCase))
                .Select(c => c.RawText!.Trim())
                .Distinct()
                .ToList();

            // Ignorar los títulos principales enteros de la fila
            if (tituloIzq != null && (tituloIzq.Equals("ENTRENAMIENTO", StringComparison.OrdinalIgnoreCase) ||
                                      tituloIzq.Equals("NUTRICIÓN", StringComparison.OrdinalIgnoreCase) ||
                                      tituloIzq.Equals("NUTRICION", StringComparison.OrdinalIgnoreCase)))
                continue;

            if (!string.IsNullOrEmpty(tituloIzq) && !string.IsNullOrEmpty(contIzq))
            {
                string tIzqUp = tituloIzq.ToUpperInvariant();
                string tDerUp = (tituloDer ?? "").ToUpperInvariant();

                bool isNutri = tIzqUp.Contains("COMIDA") || tIzqUp.Contains("EDULCORANTE") || tIzqUp.Contains("CALORÍA") || tIzqUp.Contains("ALIMENTO") ||
                               tDerUp.Contains("CUADRAR") || tDerUp.Contains("COCINA") || tDerUp.Contains("VARIACIONES") || tDerUp.Contains("MACRO");

                if (isNutri)
                {
                    data.Nutricion.Add(new FaqNutricion { Tema = tituloIzq, Contenido = contIzq });
                    if (!string.IsNullOrEmpty(tituloDer) && !string.IsNullOrEmpty(contDer))
                        data.Nutricion.Add(new FaqNutricion { Tema = tituloDer, Contenido = contDer });
                }
                else
                {
                    var ent1 = new FaqEntrenamiento { Titulo = tituloIzq, Contenido = contIzq };
                    if (links.Any()) ent1.Links.AddRange(links);
                    data.Entrenamiento.Add(ent1);

                    if (!string.IsNullOrEmpty(tituloDer) && !string.IsNullOrEmpty(contDer))
                        data.Entrenamiento.Add(new FaqEntrenamiento { Titulo = tituloDer, Contenido = contDer });
                }
            }
        }

        return data;
    }

    private static FeedbackData ConstruirFeedbackDesdeCeldas(List<CellData>? celdas)
    {
        var data = new FeedbackData();

        if (celdas == null || celdas.Count == 0)
            return data;

        var mapa = celdas
            .Where(c => !string.IsNullOrWhiteSpace(c.RawText) || c.Value != null)
            .GroupBy(c => (c.Row, c.Col))
            .ToDictionary(g => g.Key, g => g.First());

        string Leer(int row, int col)
            => mapa.TryGetValue((row, col), out var celda)
                ? (celda.RawText ?? celda.Value?.ToString() ?? string.Empty)
                : string.Empty;

        string Combinar(string a, string b)
            => string.Join(" ", new[] { a, b }.Where(x => !string.IsNullOrWhiteSpace(x)).Select(x => x.Trim())).Trim();

        var etiquetas = new Dictionary<int, string>
        {
            [10] = "FECHA",
            [11] = "ÉXITOS",
            [12] = "ENTRENAMIENTO",
            [13] = "GASTO CALÓRICO",
            [14] = "NUTRICIÓN",
            [15] = "ASPECTO FÍSICO",
            [16] = "ESTADO DE ÁNIMO",
            [17] = "APOYO/TRABAJO",
            [18] = "PRÓXIMAS SEMANAS",
            [19] = "OTROS COMENTARIOS"
        };

        var bloques = new[]
        {
            new { Col = 3, Nombre = "SEMANAS 1 y 2" },
            new { Col = 5, Nombre = "SEMANAS 3 y 4" },
            new { Col = 7, Nombre = "SEMANAS 5 y 6" },
            new { Col = 9, Nombre = "SEMANAS 7 y 8" },
            new { Col = 11, Nombre = "SEMANAS 9 y 10" },
            new { Col = 13, Nombre = "SEMANAS 11 y 12" }
        };

        foreach (var b in bloques)
        {
            var titulo = string.Join(" ", new[]
            {
                Leer(8, b.Col), Leer(8, b.Col + 1), Leer(9, b.Col), Leer(9, b.Col + 1)
            }
            .Where(t => !string.IsNullOrWhiteSpace(t))
            .Select(t => t.Trim())
            .Distinct()).Trim();

            if (string.IsNullOrWhiteSpace(titulo))
                titulo = b.Nombre;

            var fecha = Combinar(Leer(10, b.Col), Leer(10, b.Col + 1));

            var periodo = new FeedbackPeriod
            {
                NombrePeriodo = titulo,
                Fecha = fecha
            };

            for (int row = 10; row <= 19; row++)
            {
                var parametro = Leer(row, 1);
                if (string.IsNullOrWhiteSpace(parametro)) parametro = Leer(row, 2);
                if (string.IsNullOrWhiteSpace(parametro)) parametro = etiquetas[row];

                periodo.Respuestas.Add(new FeedbackItem
                {
                    Parametro = parametro,
                    Dato1 = Leer(row, b.Col),
                    Dato2 = Leer(row, b.Col + 1)
                });
            }

            data.Periodos.Add(periodo);
        }

        return data;
    }

    private static bool EsHojaEntrenamiento(string sheetName, List<CellData>? cells)
    {
        if (sheetName.Contains("UP", StringComparison.OrdinalIgnoreCase)
            || sheetName.Contains("LOW", StringComparison.OrdinalIgnoreCase)
            || sheetName.Contains("FBD", StringComparison.OrdinalIgnoreCase)
            || sheetName.Contains("VALHALLA", StringComparison.OrdinalIgnoreCase)
            || sheetName.Contains("RUTINA", StringComparison.OrdinalIgnoreCase)
            || sheetName.Contains("WORKOUT", StringComparison.OrdinalIgnoreCase))
            return true;

        if (cells == null || cells.Count == 0)
            return false;

        int marcadores = 0;
        if (ContieneTexto(cells, "RIR")) marcadores++;
        if (ContieneTexto(cells, "SERIES") || ContieneTexto(cells, "SERIE")) marcadores++;
        if (ContieneTexto(cells, "REPS") || ContieneTexto(cells, "REPETICIONES")) marcadores++;
        if (ContieneTexto(cells, "PROGRESS CHECK") || ContieneTexto(cells, "SEMANA 1")) marcadores++;

        return marcadores >= 2;
    }

    private static bool EsHojaFeedback(string sheetName, List<CellData>? cells)
    {
        if (sheetName.Contains("FEEDBACK", StringComparison.OrdinalIgnoreCase))
            return true;

        if (cells == null || cells.Count == 0)
            return false;

        int marcadores = 0;
        if (ContieneTexto(cells, "PROXIMAS SEMANAS")) marcadores++;
        if (ContieneTexto(cells, "ASPECTO FISICO")) marcadores++;
        if (ContieneTexto(cells, "SEMANAS 1 Y 2")) marcadores++;
        if (ContieneTexto(cells, "OTROS COMENTARIOS")) marcadores++;

        return marcadores >= 2;
    }

    private static bool EsHojaFaq(string sheetName, List<CellData>? cells)
    {
        if (sheetName.Contains("FAQ", StringComparison.OrdinalIgnoreCase))
            return true;

        if (cells == null || cells.Count == 0)
            return false;

        int marcadores = 0;
        if (ContieneTexto(cells, "RELACION RPE") || ContieneTexto(cells, "TABLA DE RPE")) marcadores++;
        if (ContieneTexto(cells, "ENTRENAMIENTO")) marcadores++;
        if (ContieneTexto(cells, "NUTRICION")) marcadores++;

        return marcadores >= 2;
    }

    private static List<ExcelExtraSection> CrearSeccionesEntrenamiento(List<CellData> cells)
    {
        if (cells == null || cells.Count == 0)
            return new List<ExcelExtraSection>();

        var utiles = cells
            .Where(c => !string.IsNullOrWhiteSpace(c.RawText) || c.Value != null)
            .OrderBy(c => c.Row)
            .ThenBy(c => c.Col)
            .ToList();

        if (!utiles.Any())
            return new List<ExcelExtraSection>();

        int minCol = utiles.Min(c => c.Col);
        int maxCol = Math.Max(124, utiles.Max(c => c.Col));

        bool EsFilaEjercicio(int row)
        {
            var fila = utiles.Where(c => c.Row == row).ToList();
            if (!fila.Any()) return false;

            var nombreEjercicio = fila.FirstOrDefault(c => c.Col == 3)?.RawText?.Trim()
                ?? fila.FirstOrDefault(c => c.Col == 3)?.Value?.ToString()?.Trim();

            if (string.IsNullOrWhiteSpace(nombreEjercicio))
                return false;

            var nombreNorm = NormalizarTexto(nombreEjercicio);
            var bloqueados = new[] { "SEMANA", "LOAD", "RIR", "SERIE", "REPS", "PROGRESS", "CHECK", "EJERCICIO", "WEEK" };
            if (bloqueados.Any(nombreNorm.Contains))
                return false;

            bool tieneSeriesRepsBase = fila.Any(c => (c.Col == 6 || c.Col == 7) &&
                (!string.IsNullOrWhiteSpace(c.RawText) || c.Value != null));

            bool tieneBloqueSemanal = fila.Any(c => c.Col >= 9 && c.Col <= 124 &&
                (!string.IsNullOrWhiteSpace(c.RawText) || c.Value != null));

            return tieneSeriesRepsBase || tieneBloqueSemanal;
        }

        var filasEjercicio = utiles
            .Select(c => c.Row)
            .Distinct()
            .Where(EsFilaEjercicio)
            .OrderBy(r => r)
            .ToList();

        var secciones = new List<ExcelExtraSection>();

        if (filasEjercicio.Any())
        {
            var clusters = new List<(int Start, int End)>();
            int inicio = filasEjercicio[0];
            int fin = filasEjercicio[0];

            for (int i = 1; i < filasEjercicio.Count; i++)
            {
                if (filasEjercicio[i] - fin <= 3)
                {
                    fin = filasEjercicio[i];
                }
                else
                {
                    clusters.Add((inicio, fin));
                    inicio = filasEjercicio[i];
                    fin = filasEjercicio[i];
                }
            }
            clusters.Add((inicio, fin));

            for (int i = 0; i < clusters.Count; i++)
            {
                var cl = clusters[i];
                int startRow = Math.Max(1, cl.Start - 1);
                int endRow = cl.End + 1;

                string titulo = $"BLOQUE {i + 1}";
                for (int r = cl.Start; r >= Math.Max(1, cl.Start - 4); r--)
                {
                    var candidato = utiles
                        .Where(c => c.Row == r && c.Col <= 4 && !string.IsNullOrWhiteSpace(c.RawText))
                        .Select(c => c.RawText!.Trim())
                        .FirstOrDefault();

                    if (!string.IsNullOrWhiteSpace(candidato))
                    {
                        titulo = candidato;
                        break;
                    }
                }

                var secCells = utiles
                    .Where(c => c.Row >= startRow && c.Row <= endRow)
                    .ToList();

                if (!secCells.Any()) continue;

                secciones.Add(new ExcelExtraSection
                {
                    Title = titulo,
                    StartRow = startRow,
                    EndRow = endRow,
                    StartCol = minCol,
                    EndCol = maxCol,
                    Cells = secCells,
                    Exercises = new List<ExcelExerciseProgress>()
                });
            }
        }

        if (secciones.Any())
            return secciones;

        // Fallback para layouts clásicos si no se detectaron clusters.
        int minColFallback = cells.Min(c => c.Col);
        int maxColFallback = Math.Max(124, cells.Max(c => c.Col));

        var bloques = new[]
        {
            new { Title = "TORSO", StartRow = 6, EndRow = 12 },
            new { Title = "PIERNA + BRAZO", StartRow = 18, EndRow = 26 },
            new { Title = "FULL BODY", StartRow = 32, EndRow = 40 }
        };

        return bloques
            .Select(b => new ExcelExtraSection
            {
                Title = b.Title,
                StartRow = b.StartRow,
                EndRow = b.EndRow,
                StartCol = minColFallback,
                EndCol = maxColFallback,
                Cells = cells
                    .Where(c => c.Row >= b.StartRow && c.Row <= b.EndRow)
                    .OrderBy(c => c.Row)
                    .ThenBy(c => c.Col)
                    .ToList(),
                Exercises = new List<ExcelExerciseProgress>()
            })
            .Where(s => s.Cells.Any())
            .ToList();
    }

    private int ObtenerUsuarioActualId()
    {
        var userIdClaim = User.FindFirstValue(ClaimTypes.NameIdentifier)
            ?? User.FindFirst("UsuarioId")?.Value;

        if (int.TryParse(userIdClaim, out int userId))
            return userId;

        return 0;
    }

    private async Task<bool> TieneAccesoClienteAsync(int clienteId)
    {
        var rolActual = ObtenerRolActual();
        if (rolActual == "Admin" || rolActual == "Coach")
            return true;

        if (rolActual != "Cliente")
            return false;

        var usuarioId = ObtenerUsuarioActualId();
        return await _context.ClientesPerfil
            .AnyAsync(c => !c.Eliminado && c.Id == clienteId && c.UsuarioSeguridadId == usuarioId);
    }

    private string ObtenerRolActual()
    {
        return User.FindFirstValue(ClaimTypes.Role)
            ?? User.FindFirst("UsuarioRol")?.Value
            ?? string.Empty;
    }

    private static string ConvertirColumnaAExcel(int col)
    {
        if (col < 1) return "A";

        var letras = string.Empty;
        while (col > 0)
        {
            col--;
            letras = (char)('A' + (col % 26)) + letras;
            col /= 26;
        }

        return letras;
    }

    private async Task GuardarPlantillaDesdeImportacion(IFormFile archivo)
    {
        try
        {
            var carpetaTemplates = Path.Combine(_environment.WebRootPath ?? _environment.ContentRootPath, "templates");
            Directory.CreateDirectory(carpetaTemplates);

            var rutaPlantilla = Path.Combine(carpetaTemplates, "plantilla-seguimiento.xlsx");
            using var stream = new FileStream(rutaPlantilla, FileMode.Create, FileAccess.Write, FileShare.None);
            await archivo.CopyToAsync(stream);
        }
        catch
        {
            // Si falla el guardado de plantilla, no bloqueamos la importación de datos
        }
    }

    private async Task GuardarJsonExcelExtraDesdeImportacion(int clienteId, IFormFile archivo, string extension)
    {
        try
        {
            using var stream = archivo.OpenReadStream();
            Stream processingStream = extension == ".csv"
                ? await _excelService.ConvertirCsvAExcel(stream)
                : stream;

            try
            {
                var todasLasCeldas = ExcelCellReader.LeerTodasLasCeldas(processingStream);

                // Identificar la hoja principal para no incluirla en los extras.
                var nombreHojaPrincipal = _excelService.ObtenerNombreHojaPrincipal(todasLasCeldas);

                var payload = new ExcelExtrasPayload
                {
                    Sheets = todasLasCeldas
                        .Where(kvp => !string.Equals(kvp.Key, nombreHojaPrincipal, StringComparison.OrdinalIgnoreCase))
                        .Select(kvp =>
                        {
                            var cells = kvp.Value ?? new List<CellData>();
                            var sheet = new ExcelExtraSheet
                            {
                                SheetName = kvp.Key,
                                Cells = cells,
                                Sections = new List<ExcelExtraSection>()
                            };

                            if (EsHojaEntrenamiento(kvp.Key, cells))
                                sheet.Sections = CrearSeccionesEntrenamiento(cells);

                            if (EsHojaFaq(kvp.Key, cells))
                                sheet.FaqContent = ConstruirFaqDesdeCeldas(cells);

                            if (EsHojaFeedback(kvp.Key, cells))
                                sheet.FeedbackContent = ConstruirFeedbackDesdeCeldas(cells);

                            return sheet;
                        })
                        .ToList()
                };

                var cliente = await _context.ClientesPerfil
                    .FirstOrDefaultAsync(c => c.Id == clienteId && !c.Eliminado);

                if (cliente == null)
                    return;

                cliente.JsonExcelExtra = JsonSerializer.Serialize(payload);
                cliente.FechaModificacion = DateTime.UtcNow;
                await _context.SaveChangesAsync();
            }
            finally
            {
                if (processingStream != stream)
                    processingStream.Dispose();
            }
        }
        catch
        {
            // No bloquear importación principal si falla el guardado del JSON extra
        }
    }

    private static bool ContieneTexto(IEnumerable<CellData>? celdas, string texto)
    {
        if (celdas == null) return false;
        var objetivo = NormalizarTexto(texto);
        return celdas.Any(c => NormalizarTexto(c.RawText ?? c.Value?.ToString()).Contains(objetivo, StringComparison.Ordinal));
    }

    private static string NormalizarTexto(string? texto)
    {
        if (string.IsNullOrWhiteSpace(texto))
            return string.Empty;

        var descompuesto = texto.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(descompuesto.Length);
        bool ultimoFueEspacio = false;

        foreach (var ch in descompuesto)
        {
            var categoria = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (categoria == UnicodeCategory.NonSpacingMark)
                continue;

            if (char.IsWhiteSpace(ch))
            {
                if (!ultimoFueEspacio)
                {
                    sb.Append(' ');
                    ultimoFueEspacio = true;
                }
                continue;
            }

            ultimoFueEspacio = false;
            sb.Append(char.ToUpperInvariant(ch));
        }

        return sb.ToString().Trim();
    }

    private async Task<int> ObtenerOCrearUsuarioParaImportacionPorEmail(string email, string passwordTemporal)
    {
        var usuario = await _context.UsuariosSeguridad
            .FirstOrDefaultAsync(u => u.Email == email);

        PasswordHelper.CreatePasswordHash(passwordTemporal, out var hash, out var salt);

        if (usuario == null)
        {
            var rolClienteId = await _context.Roles
                .Where(r => r.Nombre == "Cliente")
                .Select(r => r.Id)
                .FirstOrDefaultAsync();

            if (rolClienteId <= 0)
                rolClienteId = 2;

            usuario = new UsuarioSeguridad
            {
                Email = email,
                PasswordHash = hash,
                PasswordSalt = salt,
                RolId = rolClienteId,
                FechaCreacion = DateTime.UtcNow,
                Activo = true,
                Eliminado = false
            };

            _context.UsuariosSeguridad.Add(usuario);
        }
        else
        {
            usuario.PasswordHash = hash;
            usuario.PasswordSalt = salt;
            usuario.Activo = true;
            usuario.Eliminado = false;
            usuario.FechaEliminacion = null;
            usuario.UsuarioEliminacion = null;
        }

        await _context.SaveChangesAsync();
        return usuario.Id;
    }

    private async Task EnviarCorreoCredencialesImportacion(string email, string passwordTemporal)
    {
        var asunto = "Credenciales de acceso TeamXP";
        var mensaje = $@"
            <p>Hola,</p>
            <p>Se ha creado/actualizado tu acceso en TeamXP.</p>
            <p><strong>Usuario:</strong> {email}<br/>
            <strong>Contraseña temporal:</strong> {passwordTemporal}</p>
            <p>Por seguridad, cambia tu contraseña tras iniciar sesión.</p>";

        await _emailSender.EnviarAsync(email, asunto, mensaje);
    }
}
