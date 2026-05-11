using TeamXPNuget.Models;

namespace TeamXP_API.ViewModels
{
    public class CarpetaArchivosViewModel
    {
        public CarpetaCliente Carpeta { get; set; } = null!;
        public string ClienteNombre { get; set; } = string.Empty;
        public List<ArchivoProgreso> Archivos { get; set; } = new();
        public bool PuedeSubir { get; set; }
        public bool PuedeBorrar { get; set; }
    }
}
