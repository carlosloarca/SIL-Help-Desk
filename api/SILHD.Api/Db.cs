using System.Data;
using Microsoft.Data.SqlClient;

namespace SILHD.Api;

/// <summary>
/// Acceso a SQL Server: solo procedimientos almacenados, siempre con parámetros.
/// </summary>
public sealed class Db(string cadena)
{
    public async Task<bool> PruebaAsync()
    {
        try
        {
            await using var cn = new SqlConnection(cadena);
            await cn.OpenAsync();
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>Ejecuta un SP y devuelve todos sus conjuntos de resultados como filas (columna → valor).</summary>
    public async Task<List<List<Dictionary<string, object?>>>> SpAsync(string sp, params (string Nombre, object? Valor)[] parametros)
    {
        await using var cn = new SqlConnection(cadena);
        await cn.OpenAsync();
        await using var cmd = new SqlCommand(sp, cn) { CommandType = CommandType.StoredProcedure, CommandTimeout = 30 };
        foreach (var (nombre, valor) in parametros)
            cmd.Parameters.AddWithValue(nombre, valor ?? DBNull.Value);

        var conjuntos = new List<List<Dictionary<string, object?>>>();
        await using var rd = await cmd.ExecuteReaderAsync();
        do
        {
            var filas = new List<Dictionary<string, object?>>();
            while (await rd.ReadAsync())
            {
                var fila = new Dictionary<string, object?>(rd.FieldCount);
                for (var i = 0; i < rd.FieldCount; i++)
                    fila[rd.GetName(i)] = rd.IsDBNull(i) ? null : rd.GetValue(i);
                filas.Add(fila);
            }
            conjuntos.Add(filas);
        } while (await rd.NextResultAsync());
        if (conjuntos.Count == 0) conjuntos.Add(new());
        return conjuntos;
    }

    public async Task<(int IdTicket, string Folio)> TicketCrearAsync(string correo, string titulo, string descripcion, int? idCategoria, byte? idPrioridad)
    {
        await using var cn = new SqlConnection(cadena);
        await cn.OpenAsync();
        await using var cmd = new SqlCommand("SIL_HD_spPortal_TicketCrear", cn) { CommandType = CommandType.StoredProcedure, CommandTimeout = 30 };
        cmd.Parameters.Add("@Correo", SqlDbType.NVarChar, 150).Value = correo;
        cmd.Parameters.Add("@Titulo", SqlDbType.NVarChar, 150).Value = titulo;
        cmd.Parameters.Add("@Descripcion", SqlDbType.NVarChar, -1).Value = descripcion;
        cmd.Parameters.Add("@IdCategoria", SqlDbType.Int).Value = (object?)idCategoria ?? DBNull.Value;
        cmd.Parameters.Add("@IdPrioridad", SqlDbType.TinyInt).Value = (object?)idPrioridad ?? DBNull.Value;
        var pId = cmd.Parameters.Add("@IdTicket", SqlDbType.Int);
        pId.Direction = ParameterDirection.Output;
        var pFolio = cmd.Parameters.Add("@Folio", SqlDbType.VarChar, 15);
        pFolio.Direction = ParameterDirection.Output;
        await cmd.ExecuteNonQueryAsync();
        return ((int)pId.Value, (string)pFolio.Value);
    }

    /// <summary>Bitácora de la API; si falla no detiene la llamada.</summary>
    public async Task BitacoraAsync(string? correo, string accion, string resultado, string? detalle, string? folio = null)
    {
        try
        {
            await SpAsync("SIL_HD_spPortal_Bitacora",
                ("@Correo", correo), ("@Accion", accion), ("@Resultado", resultado),
                ("@Detalle", detalle is { Length: > 500 } ? detalle[..500] : detalle), ("@Folio", folio));
        }
        catch
        {
            // la bitácora nunca debe tumbar la respuesta al cliente
        }
    }
}
