using System.ComponentModel.DataAnnotations;

namespace TeamXP_API.ViewModels;

public class ContactarMonitorViewModel
{
    [Required(ErrorMessage = "El asunto es obligatorio")]
    public string Asunto { get; set; } = string.Empty;

    [Required(ErrorMessage = "El mensaje es obligatorio")]
    public string Mensaje { get; set; } = string.Empty;
}
