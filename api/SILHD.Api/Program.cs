// SIL Help Desk - API del portal de soporte (Wix)
// Corre como servicio de Windows en la PC del SQL y solo escucha en 127.0.0.1;
// Cloudflare Tunnel la publica en api.silsoporte.com.
// Toda llamada (salvo /salud) exige el encabezado X-SIL-Key.
// La API solo ejecuta los SP SIL_HD_spPortal_* (script 012) con el login silhd_api.

using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.RateLimiting;
using Microsoft.AspNetCore.RateLimiting;
using Microsoft.Data.SqlClient;
using SILHD.Api;

var builder = WebApplication.CreateBuilder(new WebApplicationOptions
{
    Args = args,
    ContentRootPath = AppContext.BaseDirectory   // el servicio arranca en System32
});

// Secretos solo en la PC (cadena de conexión y llave): appsettings.Local.json, fuera del repo.
builder.Configuration.AddJsonFile("appsettings.Local.json", optional: true, reloadOnChange: false);
builder.Host.UseWindowsService(o => o.ServiceName = "SILHD.Api");

var puerto = builder.Configuration.GetValue("Portal:Puerto", 5080);
builder.WebHost.ConfigureKestrel(k =>
{
    k.ListenLocalhost(puerto);
    k.Limits.MaxRequestBodySize = 256 * 1024;
});

builder.Services.ConfigureHttpJsonOptions(o =>
{
    o.SerializerOptions.PropertyNamingPolicy = JsonNamingPolicy.CamelCase;
    o.SerializerOptions.DictionaryKeyPolicy = JsonNamingPolicy.CamelCase;
});

builder.Services.AddRateLimiter(o =>
{
    o.RejectionStatusCode = StatusCodes.Status429TooManyRequests;
    o.AddFixedWindowLimiter("portal", l =>
    {
        l.PermitLimit = builder.Configuration.GetValue("Portal:LlamadasPorMinuto", 120);
        l.Window = TimeSpan.FromMinutes(1);
        l.QueueLimit = 0;
    });
});

var cadena = builder.Configuration.GetConnectionString("SILHD")
    ?? throw new InvalidOperationException("Falta ConnectionStrings:SILHD en appsettings.Local.json");
var llave = builder.Configuration["Portal:ApiKey"] ?? "";
if (llave.Length < 32)
    throw new InvalidOperationException("Portal:ApiKey falta o tiene menos de 32 caracteres (appsettings.Local.json)");

builder.Services.AddSingleton(new Db(cadena));
builder.Services.AddHttpClient();
builder.Services.AddSingleton<SILHD.Api.Telegram>();
builder.Services.AddSingleton<Silvia>();

var app = builder.Build();
var log = app.Logger;

app.UseRateLimiter();

// Llave de la API (comparación en tiempo constante)
var llaveBytes = Encoding.UTF8.GetBytes(llave);
app.Use(async (ctx, next) =>
{
    // /salud es pública; /telegram/webhook se valida con su propio secreto (encabezado de Telegram)
    if (ctx.Request.Path.Equals("/salud", StringComparison.OrdinalIgnoreCase) ||
        ctx.Request.Path.Equals("/telegram/webhook", StringComparison.OrdinalIgnoreCase))
    {
        await next();
        return;
    }
    var recibida = Encoding.UTF8.GetBytes(ctx.Request.Headers["X-SIL-Key"].ToString());
    if (!CryptographicOperations.FixedTimeEquals(recibida, llaveBytes))
    {
        ctx.Response.StatusCode = StatusCodes.Status401Unauthorized;
        await ctx.RequestServices.GetRequiredService<Db>().BitacoraAsync(null, "LLAVE", "DENEGADO", ctx.Request.Path);
        await ctx.Response.WriteAsJsonAsync(new { error = "No autorizado." });
        return;
    }
    await next();
});

// Errores de los SP (THROW 500xx) a códigos HTTP; el resto, 500 sin detalles hacia afuera.
app.Use(async (ctx, next) =>
{
    try
    {
        await next();
    }
    catch (SqlException ex) when (ex.Number is >= 50010 and <= 50019)
    {
        var codigo = ex.Number switch
        {
            50010 => StatusCodes.Status403Forbidden,       // sin acceso / sin póliza vigente
            50011 => StatusCodes.Status429TooManyRequests, // límite de tickets por hora
            50012 => StatusCodes.Status409Conflict,        // sin horas disponibles
            50013 => StatusCodes.Status404NotFound,        // ticket no encontrado
            _ => StatusCodes.Status400BadRequest
        };
        ctx.Response.StatusCode = codigo;
        await ctx.RequestServices.GetRequiredService<Db>().BitacoraAsync(null, "RECHAZO", "DENEGADO", $"{ctx.Request.Path} {codigo}: {ex.Message}");
        await ctx.Response.WriteAsJsonAsync(new { error = ex.Message });
    }
    catch (DatoInvalido ex)
    {
        ctx.Response.StatusCode = StatusCodes.Status400BadRequest;
        await ctx.RequestServices.GetRequiredService<Db>().BitacoraAsync(null, "RECHAZO", "DENEGADO", $"{ctx.Request.Path} 400: {ex.Message}");
        await ctx.Response.WriteAsJsonAsync(new { error = ex.Message });
    }
    catch (Exception ex)
    {
        log.LogError(ex, "Error en {Ruta}", ctx.Request.Path);
        await ctx.RequestServices.GetRequiredService<Db>().BitacoraAsync(null, "ERROR", "ERROR", $"{ctx.Request.Path}: {ex.GetType().Name}");
        ctx.Response.StatusCode = StatusCodes.Status500InternalServerError;
        await ctx.Response.WriteAsJsonAsync(new { error = "Error interno. Intenta de nuevo en unos minutos." });
    }
});

// ---------------------------------------------------------------------
// Rutas
// ---------------------------------------------------------------------
app.MapGet("/salud", async (Db db) =>
{
    var ok = await db.PruebaAsync();
    return Results.Json(new { ok, hora = DateTime.Now }, statusCode: ok ? 200 : 503);
});

var portal = app.MapGroup("/portal").RequireRateLimiting("portal");

// Estado del acceso y saldo de la póliza
portal.MapPost("/estado", async (SolicitudCorreo s, Db db) =>
{
    var correo = Validar.Correo(s.Correo);
    var r = await db.SpAsync("SIL_HD_spPortal_Estado", ("@Correo", correo));
    var fila = r[0].FirstOrDefault();
    await db.BitacoraAsync(correo, "ESTADO", fila?["Acceso"] is true ? "OK" : "DENEGADO", fila?["Motivo"]?.ToString());
    return Results.Ok(fila);
});

// Alta de ticket
portal.MapPost("/tickets/crear", async (SolicitudTicket s, Db db, SILHD.Api.Telegram tg, Silvia silvia) =>
{
    var correo = Validar.Correo(s.Correo);
    var titulo = Validar.Texto(s.Titulo, "titulo", 150);
    var descripcion = Validar.Texto(s.Descripcion, "descripcion", 8000);
    var (idTicket, folio) = await db.TicketCrearAsync(correo, titulo, descripcion, s.IdCategoria, s.IdPrioridad);
    await db.BitacoraAsync(correo, "TICKET_CREAR", "OK", null, folio);
    // Carlos se entera de todo ticket nuevo; SILvia contesta en segundo plano y el portal consulta /tickets/detalle
    _ = Task.Run(async () =>
    {
        await tg.AvisarTicketAsync(folio, silvia.Activa ? "🆕 Nuevo ticket del portal (lo atiende SILvia)" : "🆕 Nuevo ticket del portal");
        await silvia.TurnoAsync(correo, folio, tg);
    });
    return Results.Ok(new { idTicket, folio, silvia = silvia.Activa });
});

// Tickets del cliente
portal.MapPost("/tickets", async (SolicitudCorreo s, Db db) =>
{
    var correo = Validar.Correo(s.Correo);
    var r = await db.SpAsync("SIL_HD_spPortal_MisTickets", ("@Correo", correo));
    return Results.Ok(r[0]);
});

// Detalle de un ticket (solo seguimiento visible al cliente)
portal.MapPost("/tickets/detalle", async (SolicitudFolio s, Db db, Silvia silvia) =>
{
    var correo = Validar.Correo(s.Correo);
    var folio = Validar.Folio(s.Folio);
    var r = await db.SpAsync("SIL_HD_spPortal_TicketDetalle", ("@Correo", correo), ("@Folio", folio));
    return Results.Ok(new { ticket = r[0].FirstOrDefault(), seguimiento = r.Count > 1 ? r[1] : new(), silviaEscribiendo = silvia.Escribiendo(folio) });
});

// Mensaje del cliente en un ticket
portal.MapPost("/tickets/mensaje", async (SolicitudMensaje s, Db db, SILHD.Api.Telegram tg, Silvia silvia) =>
{
    var correo = Validar.Correo(s.Correo);
    var folio = Validar.Folio(s.Folio);
    var texto = Validar.Texto(s.Texto, "texto", 8000);
    await db.SpAsync("SIL_HD_spPortal_Mensaje", ("@Correo", correo), ("@Folio", folio), ("@Autor", "CLIENTE"), ("@Texto", texto));
    await db.BitacoraAsync(correo, "MENSAJE", "OK", null, folio);
    // Si SILvia lleva el ticket, contesta ella (y avisa a Carlos solo si escala); si ya lo tiene una persona, avisa a Carlos
    _ = Task.Run(async () =>
    {
        if (!await silvia.TurnoAsync(correo, folio, tg))
            await tg.AvisarTicketAsync(folio, "💬 El cliente escribió:\n" + (texto.Length > 600 ? texto[..600] + "…" : texto));
    });
    return Results.Ok(new { ok = true });
});

// El cliente confirma que la IA lo resolvió: descuenta MinutosMinimoIA y cierra
portal.MapPost("/tickets/resuelto", async (SolicitudFolio s, Db db) =>
{
    var correo = Validar.Correo(s.Correo);
    var folio = Validar.Folio(s.Folio);
    await db.SpAsync("SIL_HD_spPortal_ResueltoIA", ("@Correo", correo), ("@Folio", folio));
    await db.BitacoraAsync(correo, "RESUELTO_IA", "OK", null, folio);
    return Results.Ok(new { ok = true });
});

// Webhook del bot SILvia: solo con el secreto que Telegram manda en su encabezado
app.MapPost("/telegram/webhook", async (HttpRequest req, SILHD.Api.Telegram tg) =>
{
    if (!tg.SecretoValido(req.Headers["X-Telegram-Bot-Api-Secret-Token"]))
        return Results.Unauthorized();
    var upd = await req.ReadFromJsonAsync<JsonElement>();
    try { await tg.ProcesarAsync(upd); }
    catch (Exception ex) { log.LogWarning("Webhook de Telegram: {Error}", ex.Message); }
    return Results.Ok();   // siempre 200 para que Telegram no reintente
}).RequireRateLimiting("portal");

app.Lifetime.ApplicationStarted.Register(() =>
    _ = Task.Run(() => app.Services.GetRequiredService<SILHD.Api.Telegram>().RegistrarWebhookAsync()));

app.Run();

// ---------------------------------------------------------------------
// Tipos de las solicitudes
// ---------------------------------------------------------------------
namespace SILHD.Api
{
    public record SolicitudCorreo(string? Correo);
    public record SolicitudFolio(string? Correo, string? Folio);
    public record SolicitudMensaje(string? Correo, string? Folio, string? Texto);
    public record SolicitudTicket(string? Correo, string? Titulo, string? Descripcion, int? IdCategoria, byte? IdPrioridad);

    public class DatoInvalido(string mensaje) : Exception(mensaje);

    public static partial class Validar
    {
        [GeneratedRegex(@"^[^@\s]+@[^@\s]+\.[^@\s]+$")]
        private static partial Regex ReCorreo();

        [GeneratedRegex(@"^HD-\d{4}-\d{4,6}$")]
        private static partial Regex ReFolio();

        public static string Correo(string? v)
        {
            v = v?.Trim().ToLowerInvariant();
            if (string.IsNullOrEmpty(v) || v.Length > 150 || !ReCorreo().IsMatch(v))
                throw new DatoInvalido("Correo no válido.");
            return v;
        }

        public static string Folio(string? v)
        {
            v = v?.Trim().ToUpperInvariant();
            if (string.IsNullOrEmpty(v) || !ReFolio().IsMatch(v))
                throw new DatoInvalido("Folio no válido.");
            return v;
        }

        public static string Texto(string? v, string campo, int max)
        {
            v = v?.Trim();
            if (string.IsNullOrEmpty(v)) throw new DatoInvalido($"Falta {campo}.");
            if (v.Length > max) throw new DatoInvalido($"{campo} excede {max} caracteres.");
            return v;
        }
    }
}
