using Azure.Identity;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.EntityFrameworkCore;
using Microsoft.IdentityModel.Tokens;
using Scalar.AspNetCore;
using System.Text;
using TeamXP_API.Data;
using TeamXP_API.Repositories;
using TeamXP_API.Services;


var builder = WebApplication.CreateBuilder(args);

// Azure Key Vault
var keyVaultUri = builder.Configuration["KeyVault:Uri"]
    ?? throw new InvalidOperationException("Falta KeyVault:Uri en la configuración.");
builder.Configuration.AddAzureKeyVault(new Uri(keyVaultUri), new DefaultAzureCredential());

// JWT Authentication — el secret en Key Vault se llama "Jwt"
var jwtKey = builder.Configuration["Jwt"]
    ?? throw new InvalidOperationException("Falta el secret 'Jwt' en Key Vault.");
var jwtIssuer = builder.Configuration["Jwt:Issuer"] ?? "TeamXP";
var jwtAudience = builder.Configuration["Jwt:Audience"] ?? "TeamXP";

builder.Services.AddAuthentication(JwtBearerDefaults.AuthenticationScheme)
    .AddJwtBearer(options =>
    {
        options.TokenValidationParameters = new TokenValidationParameters
        {
            ValidateIssuer = true,
            ValidateAudience = true,
            ValidateLifetime = true,
            ValidateIssuerSigningKey = true,
            ValidIssuer = jwtIssuer,
            ValidAudience = jwtAudience,
            IssuerSigningKey = new SymmetricSecurityKey(Encoding.UTF8.GetBytes(jwtKey))
        };
    });

builder.Services.AddAuthorization();

// Distributed cache (en memoria; sustituye por Redis si lo necesitas)
builder.Services.AddDistributedMemoryCache();

// El secret en Key Vault se llama "TeamXPDatabase"
string connectionString = builder.Configuration["TeamXPDatabase"]
    ?? builder.Configuration.GetConnectionString("TeamXPDatabase")
    ?? throw new InvalidOperationException("Falta el secret 'TeamXPDatabase' en Key Vault.");
builder.Services.AddDbContext<TeamXPDbContext>(options => options.UseSqlServer(connectionString));

builder.Services.AddScoped<RepositoryUsuarios>();
builder.Services.AddScoped<RepositoryClientes>();
builder.Services.AddScoped<RepositorySeguimiento>();
builder.Services.AddScoped<RepositoryNutricion>();
builder.Services.AddScoped<RepositoryRutinas>();
builder.Services.AddScoped<RepositoryFeedback>();
builder.Services.AddScoped<RepositoryRecursos>();
builder.Services.AddScoped<ExcelImportExportService>();
builder.Services.AddScoped<EmailSenderService>();
builder.Services.AddSingleton<BlobStorageService>();
builder.Services.AddControllers()
    .AddJsonOptions(options =>
    {
        options.JsonSerializerOptions.ReferenceHandler = System.Text.Json.Serialization.ReferenceHandler.IgnoreCycles;
        options.JsonSerializerOptions.MaxDepth = 256;
    });

// Needed for the OpenAPI/Scalar endpoint (minimal API) to also handle circular refs
builder.Services.ConfigureHttpJsonOptions(options =>
{
    options.SerializerOptions.ReferenceHandler = System.Text.Json.Serialization.ReferenceHandler.IgnoreCycles;
    options.SerializerOptions.MaxDepth = 256;
});

builder.Services.AddOpenApi();

// CORS
builder.Services.AddCors(options =>
{
    options.AddPolicy("AllowFrontend", policy =>
    {
        var origins = builder.Configuration.GetSection("Cors:AllowedOrigins").Get<string[]>()
            ?? ["http://localhost:3000", "http://localhost:5173"];
        policy.WithOrigins(origins)
              .AllowAnyHeader()
              .AllowAnyMethod()
              .AllowCredentials();
    });
});

var app = builder.Build();

// Reparar hashes falsos del seed SQL al arrancar
using (var scope = app.Services.CreateScope())
{
    var dbContext = scope.ServiceProvider.GetRequiredService<TeamXPDbContext>();
    // Llama aquí al método que repara los hashes, asumimos que existe en tu contexto.
    await DatabaseSeeder.SeedAsync(dbContext);
}

// Configure the HTTP request pipeline.
if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Home/Error");
    app.UseHsts();
}

app.MapOpenApi();
app.MapScalarApiReference();
app.MapGet("/", () => Results.Redirect("/scalar/")).ExcludeFromDescription();

app.UseHttpsRedirection();

app.UseCors("AllowFrontend");

// Forzar InvariantCulture para el model binding de decimales (evita que "70.3" se parsee como 703)
System.Globalization.CultureInfo.DefaultThreadCurrentCulture = System.Globalization.CultureInfo.InvariantCulture;
System.Globalization.CultureInfo.DefaultThreadCurrentUICulture = System.Globalization.CultureInfo.InvariantCulture;

// Session ANTES de Authorization (la sesión debe estar disponible durante la autorización)
//app.UseSession();
app.UseAuthentication();
app.UseAuthorization();

app.MapControllers();

app.Run();
