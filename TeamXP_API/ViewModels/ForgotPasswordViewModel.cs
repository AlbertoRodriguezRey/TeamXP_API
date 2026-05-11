using System.ComponentModel.DataAnnotations;

namespace TeamXP_API.ViewModels;

public class ForgotPasswordViewModel
{
    [Required(ErrorMessage = "El email es obligatorio")]
    [EmailAddress(ErrorMessage = "Formato de email inválido")]
    public string Email { get; set; } = string.Empty;
}
