using System.Net;
using System.Net.Http.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;

namespace SILHD.Api;

/// <summary>
/// Bot SILvia (@SILviaSoporteBot): avisa a Carlos y recibe sus acciones (Tomar, Cerrar, responder, /pendientes).
/// Solo acepta acciones del chat ChatIdCarlos. Sin token configurado, no hace nada.
/// </summary>
public sealed partial class Telegram
{
    private readonly HttpClient _http;
    private readonly Db _db;
    private readonly ILogger<Telegram> _log;
    private readonly string _token;
    private readonly long _chatCarlos;
    private readonly byte[] _secreto;

    // Telegram rechaza campos en null (p. ej. "reply_markup": null) con 400: no se mandan.
    private static readonly JsonSerializerOptions Json = new() { DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull };

    public bool Activo => _token.Length > 0 && _chatCarlos != 0;
    public string Secreto { get; }
    public string? UrlWebhook { get; }

    public Telegram(IConfiguration cfg, IHttpClientFactory http, Db db, ILogger<Telegram> log)
    {
        _http = http.CreateClient("telegram");
        _http.Timeout = TimeSpan.FromSeconds(15);
        _db = db;
        _log = log;
        _token = cfg["Telegram:Token"] ?? "";
        _chatCarlos = cfg.GetValue<long>("Telegram:ChatIdCarlos");
        Secreto = cfg["Telegram:WebhookSecret"] ?? "";
        _secreto = Encoding.UTF8.GetBytes(Secreto);
        UrlWebhook = cfg["Telegram:WebhookUrl"];
    }

    [GeneratedRegex(@"HD-\d{4}-\d{4,6}")]
    private static partial Regex ReFolio();

    private static string H(object? v) => WebUtility.HtmlEncode(v?.ToString() ?? "");

    public bool SecretoValido(string? recibido) =>
        _secreto.Length >= 16 && CryptographicOperations.FixedTimeEquals(Encoding.UTF8.GetBytes(recibido ?? ""), _secreto);

    private async Task<JsonElement?> LlamarAsync(string metodo, object cuerpo)
    {
        if (_token.Length == 0) return null;
        try
        {
            var r = await _http.PostAsJsonAsync($"https://api.telegram.org/bot{_token}/{metodo}", cuerpo, Json);
            var json = await r.Content.ReadFromJsonAsync<JsonElement>();
            if (!r.IsSuccessStatusCode)
                _log.LogWarning("Telegram {Metodo} respondió {Codigo}", metodo, (int)r.StatusCode);
            return json;
        }
        catch (Exception ex)
        {
            _log.LogWarning("Telegram {Metodo} falló: {Error}", metodo, ex.GetType().Name);
            return null;
        }
    }

    public Task EnviarAsync(string html, object? botones = null) =>
        LlamarAsync("sendMessage", new
        {
            chat_id = _chatCarlos,
            text = html,
            parse_mode = "HTML",
            disable_web_page_preview = true,
            reply_markup = botones
        });

    /// <summary>Registra el webhook al arrancar (si hay URL y secreto).</summary>
    public async Task RegistrarWebhookAsync()
    {
        if (!Activo || string.IsNullOrEmpty(UrlWebhook) || _secreto.Length < 16) return;
        await LlamarAsync("setWebhook", new
        {
            url = UrlWebhook,
            secret_token = Secreto,
            allowed_updates = new[] { "message", "callback_query" },
            drop_pending_updates = false
        });
        _log.LogInformation("Webhook de Telegram registrado");
    }

    /// <summary>Aviso de un ticket a Carlos, con botones. Nunca lanza excepción.</summary>
    public async Task AvisarTicketAsync(string folio, string encabezado)
    {
        if (!Activo) return;
        try
        {
            var r = await _db.SpAsync("SIL_HD_spPortal_Aviso", ("@Folio", folio));
            var t = r[0].FirstOrDefault();
            if (t is null) return;
            var sb = new StringBuilder();
            sb.Append($"<b>{H(encabezado)}</b>\n");
            sb.Append($"<b>{H(t["Folio"])}</b> · {H(t["Prioridad"])} · {H(t["Estatus"])}\n");
            sb.Append($"Cliente: {H(t["ClienteNombre"])} ({H(t["Cliente"])})\n");
            if (t["Contacto"] is not null) sb.Append($"Contacto: {H(t["Contacto"])} {H(t["ContactoCorreo"])}\n");
            sb.Append($"Categoría: {H(t["Categoria"])}\n");
            if (t["HorasRestantes"] is not null) sb.Append($"Saldo póliza: {H(t["HorasRestantes"])} h\n");
            sb.Append($"\n<b>{H(t["Titulo"])}</b>\n{H(t["Descripcion"])}\n");
            sb.Append("\n<i>Responde a este mensaje para contestarle al cliente.</i>");
            await EnviarAsync(sb.ToString(), Botones(folio));
        }
        catch (Exception ex)
        {
            _log.LogWarning("Aviso de Telegram para {Folio} falló: {Error}", folio, ex.Message);
        }
    }

    private static object Botones(string folio) => new
    {
        inline_keyboard = new[]
        {
            new object[]
            {
                new { text = "✋ Tomar", callback_data = $"tomar:{folio}" },
                new { text = "✅ Cerrar", callback_data = $"cerrar:{folio}" }
            }
        }
    };

    /// <summary>Procesa una actualización del webhook. Ignora todo lo que no venga del chat de Carlos.</summary>
    public async Task ProcesarAsync(JsonElement upd)
    {
        if (!Activo) return;

        if (upd.TryGetProperty("callback_query", out var cb))
        {
            var chat = cb.GetProperty("message").GetProperty("chat").GetProperty("id").GetInt64();
            var id = cb.GetProperty("id").GetString();
            if (chat != _chatCarlos) return;
            var datos = cb.TryGetProperty("data", out var d) ? d.GetString() ?? "" : "";
            var partes = datos.Split(':', 2);
            var respuesta = "Acción no reconocida";
            if (partes.Length == 2 && ReFolio().IsMatch(partes[1]))
            {
                var folio = partes[1];
                try
                {
                    switch (partes[0])
                    {
                        case "tomar":
                            await _db.SpAsync("SIL_HD_spTelegram_Tomar", ("@Folio", folio));
                            respuesta = $"{folio}: tuyo, En proceso";
                            break;
                        case "cerrar":
                            await _db.SpAsync("SIL_HD_spTelegram_Cerrar", ("@Folio", folio));
                            respuesta = $"{folio}: cerrado";
                            break;
                    }
                    await _db.BitacoraAsync(null, "TELEGRAM_" + partes[0].ToUpperInvariant(), "OK", null, folio);
                }
                catch (Exception ex)
                {
                    respuesta = $"{folio}: no se pudo ({ex.Message})";
                }
            }
            await LlamarAsync("answerCallbackQuery", new { callback_query_id = id, text = respuesta });
            await EnviarAsync(H(respuesta));
            return;
        }

        if (!upd.TryGetProperty("message", out var msg)) return;
        if (msg.GetProperty("chat").GetProperty("id").GetInt64() != _chatCarlos) return;
        var texto = msg.TryGetProperty("text", out var tx) ? tx.GetString()?.Trim() ?? "" : "";
        if (texto.Length == 0) return;

        if (texto.StartsWith("/pendientes", StringComparison.OrdinalIgnoreCase) || texto.StartsWith("/start", StringComparison.OrdinalIgnoreCase))
        {
            var r = await _db.SpAsync("SIL_HD_spTelegram_Pendientes");
            if (r[0].Count == 0)
            {
                await EnviarAsync("No hay tickets abiertos. 🎉");
                return;
            }
            var sb = new StringBuilder("<b>Tickets abiertos</b>\n");
            foreach (var f in r[0])
                sb.Append($"\n<b>{H(f["Folio"])}</b> · {H(f["Prioridad"])} · {H(f["Estatus"])} · {H(f["DiasAntiguedad"])} d\n{H(f["ClienteNombre"])}: {H(f["Titulo"])}\n");
            await EnviarAsync(sb.ToString());
            return;
        }

        // Respuesta a un aviso: el texto va al cliente como nota visible
        if (msg.TryGetProperty("reply_to_message", out var orig) &&
            orig.TryGetProperty("text", out var ot) && ReFolio().Match(ot.GetString() ?? "") is { Success: true } m)
        {
            var folio = m.Value;
            if (texto.Length > 4000) texto = texto[..4000];
            try
            {
                await _db.SpAsync("SIL_HD_spTelegram_Responder", ("@Folio", folio), ("@Texto", texto));
                await _db.BitacoraAsync(null, "TELEGRAM_RESPONDER", "OK", null, folio);
                await EnviarAsync($"Enviado a {H(folio)} como respuesta visible al cliente.");
            }
            catch (Exception ex)
            {
                await EnviarAsync($"{H(folio)}: no se pudo guardar ({H(ex.Message)}).");
            }
            return;
        }

        await EnviarAsync("Para contestarle a un cliente, responde al aviso del ticket. Escribe /pendientes para ver los tickets abiertos.");
    }
}
