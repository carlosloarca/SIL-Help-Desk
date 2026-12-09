Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Data
Imports System.Data.SqlClient
Imports System.Text

Namespace HelpDesk

''' <summary>Técnico activo en la sesión (lo asigna la pantalla principal o la app de pólizas).</summary>
Public Module HDSesion
    Public Property IdTecnicoActual As Integer?
End Module

''' <summary>Datos de un ticket para alta/edición.</summary>
Public Class HDTicket
    Public Property IdTicket As Integer
    Public Property Folio As String = ""
    Public Property Cliente As String = ""
    Public Property Contacto As String = ""
    Public Property ContactoCorreo As String = ""
    Public Property ContactoTelefono As String = ""
    Public Property IdCanal As Integer
    Public Property IdCategoria As Integer
    Public Property IdPrioridad As Integer = 2
    Public Property IdEstatus As Integer = 1
    Public Property IdTecnico As Integer?
    Public Property Titulo As String = ""
    Public Property Descripcion As String = ""
    Public Property FechaAlta As DateTime?
    Public Property FechaPrimeraRespuesta As DateTime?
    Public Property FechaCierre As DateTime?
    Public Property Horas As Decimal
    Public Property HorasCobro As Decimal
End Class

''' <summary>Filtros de la lista principal. Nothing = sin filtro.</summary>
Public Class HDFiltroTickets
    ''' <summary>-1 = solo activos (no cerrados), 0 = todos, >0 = un estatus.</summary>
    Public Property IdEstatus As Integer = -1
    Public Property IdPrioridad As Integer?
    Public Property IdTecnico As Integer?
    Public Property Cliente As String = ""
    Public Property Texto As String = ""
End Class

Public Module HDTickets

    Public Const ESTATUS_ABIERTO As Integer = 1
    Public Const ESTATUS_CERRADO As Integer = 4

    ' ---------------- Catálogos ----------------
    Public Function Canales() As DataTable
        Return Tabla("SELECT IdCanal AS Id, Nombre FROM dbo.SIL_HD_Canales WHERE Activo = 1 ORDER BY Orden, Nombre")
    End Function

    Public Function Categorias() As DataTable
        Return Tabla("SELECT IdCategoria AS Id, Nombre FROM dbo.SIL_HD_Categorias WHERE Activo = 1 ORDER BY Orden, Nombre")
    End Function

    Public Function Prioridades() As DataTable
        Return Tabla("SELECT CAST(IdPrioridad AS INT) AS Id, Nombre, ColorHex FROM dbo.SIL_HD_Prioridades ORDER BY IdPrioridad")
    End Function

    Public Function Estatus() As DataTable
        Return Tabla("SELECT CAST(IdEstatus AS INT) AS Id, Nombre, EsCerrado FROM dbo.SIL_HD_Estatus ORDER BY Orden")
    End Function

    Public Function Tecnicos() As DataTable
        Return Tabla("SELECT IdTecnico AS Id, Nombre FROM dbo.SIL_HD_vTecnicos WHERE Activo = 1 ORDER BY Nombre")
    End Function

    ''' <summary>Clientes de MyBusiness (solo lectura).</summary>
    Public Function Clientes() As DataTable
        Return Tabla("SELECT CAST(CLIENTE AS NVARCHAR(50)) AS Id, " &
                     "CAST(CLIENTE AS NVARCHAR(50)) + N' - ' + ISNULL(CAST(NOMBRE AS NVARCHAR(200)), N'') AS Nombre, " &
                     "CAST(CORREO AS NVARCHAR(200)) AS Correo " &
                     "FROM dbo.clients ORDER BY NOMBRE")
    End Function

    Public Function CorreoCliente(cliente As String) As String
        Dim o = Escalar("SELECT CAST(CORREO AS NVARCHAR(200)) FROM dbo.clients WHERE CLIENTE = @c", P("@c", cliente))
        If o Is Nothing OrElse o Is DBNull.Value Then Return ""
        Return CStr(o)
    End Function

    ' ---------------- Lista ----------------
    Public Function Listar(f As HDFiltroTickets) As DataTable
        Dim sql As New StringBuilder()
        Dim ps As New List(Of SqlParameter)()
        sql.Append("SELECT IdTicket, Folio, FechaAlta, DiasAntiguedad, Cliente, ClienteNombre, Titulo, Prioridad, IdPrioridad, ColorHex, ")
        sql.Append("Estatus, IdEstatus, EsCerrado, Tecnico, Canal, Categoria, Horas, HorasCobro, FechaCierre ")
        sql.Append("FROM dbo.SIL_HD_vTickets WHERE 1 = 1 ")

        If f.IdEstatus = -1 Then
            sql.Append("AND EsCerrado = 0 ")
        ElseIf f.IdEstatus > 0 Then
            sql.Append("AND IdEstatus = @est ")
            ps.Add(P("@est", f.IdEstatus))
        End If
        If f.IdPrioridad.HasValue Then
            sql.Append("AND IdPrioridad = @pri ")
            ps.Add(P("@pri", f.IdPrioridad.Value))
        End If
        If f.IdTecnico.HasValue Then
            If f.IdTecnico.Value = 0 Then
                sql.Append("AND IdTecnico IS NULL ")
            Else
                sql.Append("AND IdTecnico = @tec ")
                ps.Add(P("@tec", f.IdTecnico.Value))
            End If
        End If
        If Not String.IsNullOrWhiteSpace(f.Cliente) Then
            sql.Append("AND (Cliente LIKE @cli OR ClienteNombre LIKE @cli) ")
            ps.Add(P("@cli", "%" & f.Cliente.Trim() & "%"))
        End If
        If Not String.IsNullOrWhiteSpace(f.Texto) Then
            sql.Append("AND (Folio LIKE @txt OR Titulo LIKE @txt OR Contacto LIKE @txt) ")
            ps.Add(P("@txt", "%" & f.Texto.Trim() & "%"))
        End If
        sql.Append("ORDER BY EsCerrado, IdPrioridad DESC, FechaAlta")
        Return Tabla(sql.ToString(), ps.ToArray())
    End Function

    ' ---------------- Ticket ----------------
    Public Function Obtener(idTicket As Integer) As HDTicket
        Dim dt = Tabla("SELECT t.*, ISNULL(h.Horas, 0) AS Horas, ISNULL(h.HorasCobro, 0) AS HorasCobro FROM dbo.SIL_HD_Tickets t " &
                       "LEFT JOIN dbo.SIL_HD_vHorasTicket h ON h.IdTicket = t.IdTicket WHERE t.IdTicket = @id",
                       P("@id", idTicket))
        If dt.Rows.Count = 0 Then Return Nothing
        Dim r = dt.Rows(0)
        Return New HDTicket With {
            .IdTicket = Ent(r, "IdTicket"),
            .Folio = Txt(r, "Folio"),
            .Cliente = Txt(r, "Cliente"),
            .Contacto = Txt(r, "Contacto"),
            .ContactoCorreo = Txt(r, "ContactoCorreo"),
            .ContactoTelefono = Txt(r, "ContactoTelefono"),
            .IdCanal = Ent(r, "IdCanal"),
            .IdCategoria = Ent(r, "IdCategoria"),
            .IdPrioridad = Ent(r, "IdPrioridad"),
            .IdEstatus = Ent(r, "IdEstatus"),
            .IdTecnico = EntN(r, "IdTecnico"),
            .Titulo = Txt(r, "Titulo"),
            .Descripcion = Txt(r, "Descripcion"),
            .FechaAlta = FechaN(r, "FechaAlta"),
            .FechaPrimeraRespuesta = FechaN(r, "FechaPrimeraRespuesta"),
            .FechaCierre = FechaN(r, "FechaCierre"),
            .Horas = Convert.ToDecimal(r("Horas")),
            .HorasCobro = Convert.ToDecimal(r("HorasCobro"))
        }
    End Function

    ''' <summary>Da de alta el ticket; regresa IdTicket y llena t.Folio.</summary>
    Public Function Insertar(t As HDTicket) As Integer
        Using cn = Conexion(), cmd As New SqlCommand("dbo.SIL_HD_spTicket_Insertar", cn)
            cmd.CommandType = CommandType.StoredProcedure
            cmd.Parameters.Add(P("@Cliente", t.Cliente))
            cmd.Parameters.Add(P("@Contacto", t.Contacto))
            cmd.Parameters.Add(P("@ContactoCorreo", t.ContactoCorreo))
            cmd.Parameters.Add(P("@ContactoTelefono", t.ContactoTelefono))
            cmd.Parameters.Add(P("@IdCanal", t.IdCanal))
            cmd.Parameters.Add(P("@IdCategoria", t.IdCategoria))
            cmd.Parameters.Add(P("@IdPrioridad", t.IdPrioridad))
            cmd.Parameters.Add(P("@IdTecnico", If(t.IdTecnico.HasValue, CObj(t.IdTecnico.Value), Nothing)))
            cmd.Parameters.Add(P("@Titulo", t.Titulo))
            cmd.Parameters.Add(P("@Descripcion", t.Descripcion))
            cmd.Parameters.Add(P("@IdTecnicoAlta", If(HDSesion.IdTecnicoActual.HasValue, CObj(HDSesion.IdTecnicoActual.Value), Nothing)))
            Dim pId As New SqlParameter("@IdTicket", SqlDbType.Int) With {.Direction = ParameterDirection.Output}
            Dim pFolio As New SqlParameter("@Folio", SqlDbType.VarChar, 15) With {.Direction = ParameterDirection.Output}
            cmd.Parameters.Add(pId)
            cmd.Parameters.Add(pFolio)
            cn.Open()
            cmd.ExecuteNonQuery()
            t.IdTicket = CInt(pId.Value)
            t.Folio = CStr(pFolio.Value)
            Return t.IdTicket
        End Using
    End Function

    ''' <summary>Actualiza el ticket. El historial de estatus/técnico y las fechas los pone el trigger.</summary>
    Public Sub Actualizar(t As HDTicket)
        Ejecutar("UPDATE dbo.SIL_HD_Tickets SET " &
                 "Cliente = @Cliente, Contacto = @Contacto, ContactoCorreo = @ContactoCorreo, ContactoTelefono = @ContactoTelefono, " &
                 "IdCanal = @IdCanal, IdCategoria = @IdCategoria, IdPrioridad = @IdPrioridad, IdEstatus = @IdEstatus, " &
                 "IdTecnico = @IdTecnico, Titulo = @Titulo, Descripcion = @Descripcion, IdTecnicoModifico = @Mod " &
                 "WHERE IdTicket = @IdTicket",
                 P("@Cliente", t.Cliente), P("@Contacto", t.Contacto), P("@ContactoCorreo", t.ContactoCorreo),
                 P("@ContactoTelefono", t.ContactoTelefono), P("@IdCanal", t.IdCanal), P("@IdCategoria", t.IdCategoria),
                 P("@IdPrioridad", t.IdPrioridad), P("@IdEstatus", t.IdEstatus),
                 P("@IdTecnico", If(t.IdTecnico.HasValue, CObj(t.IdTecnico.Value), Nothing)),
                 P("@Titulo", t.Titulo), P("@Descripcion", t.Descripcion),
                 P("@Mod", If(HDSesion.IdTecnicoActual.HasValue, CObj(HDSesion.IdTecnicoActual.Value), Nothing)),
                 P("@IdTicket", t.IdTicket))
    End Sub

    Public Sub CambiarEstatus(idTicket As Integer, idEstatus As Integer)
        Ejecutar("UPDATE dbo.SIL_HD_Tickets SET IdEstatus = @e, IdTecnicoModifico = @m WHERE IdTicket = @id",
                 P("@e", idEstatus),
                 P("@m", If(HDSesion.IdTecnicoActual.HasValue, CObj(HDSesion.IdTecnicoActual.Value), Nothing)),
                 P("@id", idTicket))
    End Sub

    ' ---------------- Seguimiento ----------------
    Public Function Seguimiento(idTicket As Integer) As DataTable
        Return Tabla("SELECT s.IdSeguimiento, s.Fecha, s.Tipo, s.VisibleCliente, s.Texto, ISNULL(t.Nombre, N'') AS Tecnico " &
                     "FROM dbo.SIL_HD_Seguimiento s LEFT JOIN dbo.SIL_HD_vTecnicos t ON t.IdTecnico = s.IdTecnico " &
                     "WHERE s.IdTicket = @id ORDER BY s.Fecha, s.IdSeguimiento", P("@id", idTicket))
    End Function

    Public Sub AgregarNota(idTicket As Integer, texto As String, visibleCliente As Boolean)
        Using cn = Conexion(), cmd As New SqlCommand("dbo.SIL_HD_spSeguimiento_Agregar", cn)
            cmd.CommandType = CommandType.StoredProcedure
            cmd.Parameters.Add(P("@IdTicket", idTicket))
            cmd.Parameters.Add(P("@IdTecnico", If(HDSesion.IdTecnicoActual.HasValue, CObj(HDSesion.IdTecnicoActual.Value), Nothing)))
            cmd.Parameters.Add(P("@Texto", texto))
            cmd.Parameters.Add(P("@VisibleCliente", visibleCliente))
            cn.Open()
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    ''' <summary>
    ''' Tickets activos de un cliente, para un combo en la captura de soportes (pólizas):
    ''' al guardar el soporte, grabar SIL_Soportes.IdTicket con el Id elegido.
    ''' </summary>
    Public Function TicketsActivosCliente(cliente As String) As DataTable
        Return Tabla("SELECT IdTicket AS Id, Folio + N' - ' + Titulo AS Nombre FROM dbo.SIL_HD_vTickets " &
                     "WHERE Cliente = @c AND EsCerrado = 0 ORDER BY FechaAlta DESC", P("@c", cliente))
    End Function

    ''' <summary>Liga (o desliga con Nothing) un registro de SIL_Soportes a un ticket.</summary>
    Public Sub LigarSoporte(sqlLlaveSoporte As String, valorLlave As Object, idTicket As Integer?)
        ' sqlLlaveSoporte: nombre de la columna PK de SIL_Soportes (p.ej. "IdSoporte"). Se valida contra el catálogo.
        Dim existe = Escalar("SELECT COUNT(*) FROM sys.columns WHERE object_id = OBJECT_ID('dbo.SIL_Soportes') AND name = @n",
                             P("@n", sqlLlaveSoporte))
        If CInt(existe) = 0 Then Throw New ArgumentException("Columna inexistente en SIL_Soportes: " & sqlLlaveSoporte)
        Ejecutar("UPDATE dbo.SIL_Soportes SET IdTicket = @t WHERE [" & sqlLlaveSoporte.Replace("]", "]]") & "] = @k",
                 P("@t", If(idTicket.HasValue, CObj(idTicket.Value), Nothing)), P("@k", valorLlave))
    End Sub

    ''' <summary>Ticket ligado a un registro de SIL_Soportes (Nothing si no tiene o si la columna no existe).</summary>
    Public Function TicketDeSoporte(idSoporte As Integer) As Integer?
        Dim o = Escalar("IF COL_LENGTH('dbo.SIL_Soportes', 'IdTicket') IS NOT NULL " &
                        "EXEC sys.sp_executesql N'SELECT IdTicket FROM dbo.SIL_Soportes WHERE IdSoporte = @id', N'@id INT', @id = @id",
                        P("@id", idSoporte))
        If o Is Nothing OrElse o Is DBNull.Value Then Return Nothing
        Return Convert.ToInt32(o)
    End Function

    ''' <summary>
    ''' True si la base actual ya tiene las tablas del Help Desk (scripts 001+).
    ''' La app de pólizas lo usa para ocultar el Help Desk sin fallar en bases donde aún no se instala.
    ''' </summary>
    Public Function Disponible() As Boolean
        Try
            Dim o = Escalar("SELECT CASE WHEN OBJECT_ID('dbo.SIL_HD_Tickets', 'U') IS NOT NULL " &
                            "AND COL_LENGTH('dbo.SIL_Soportes', 'IdTicket') IS NOT NULL THEN 1 ELSE 0 END")
            Return Convert.ToInt32(o) = 1
        Catch ex As SqlException
            Return False
        End Try
    End Function

    ' ---------------- Configuración (SIL_HD_Config, script 003) ----------------
    Public Function Config(clave As String, Optional porOmision As String = "") As String
        Dim o = Escalar("IF OBJECT_ID('dbo.SIL_HD_Config', 'U') IS NOT NULL " &
                        "EXEC sys.sp_executesql N'SELECT Valor FROM dbo.SIL_HD_Config WHERE Clave = @k', N'@k VARCHAR(50)', @k = @k",
                        P("@k", clave))
        If o Is Nothing OrElse o Is DBNull.Value Then Return porOmision
        Return CStr(o)
    End Function

    Public Sub GuardarConfig(clave As String, valor As String)
        Ejecutar("MERGE dbo.SIL_HD_Config AS t USING (SELECT @k AS Clave) AS s ON t.Clave = s.Clave " &
                 "WHEN MATCHED THEN UPDATE SET Valor = @v, FechaModificacion = SYSDATETIME() " &
                 "WHEN NOT MATCHED THEN INSERT (Clave, Valor) VALUES (@k, @v);",
                 P("@k", clave), P("@v", valor))
    End Sub

    ''' <summary>Solo el historial visible para el cliente (para correo y PDF). Nunca notas internas.</summary>
    Public Function SeguimientoVisible(idTicket As Integer) As DataTable
        Return Tabla("SELECT s.Fecha, s.Tipo, s.Texto FROM dbo.SIL_HD_Seguimiento s " &
                     "WHERE s.IdTicket = @id AND s.VisibleCliente = 1 ORDER BY s.Fecha, s.IdSeguimiento", P("@id", idTicket))
    End Function

    ''' <summary>Entrada interna en el seguimiento (p. ej. "Correo enviado a ...").</summary>
    Public Sub RegistrarInterno(idTicket As Integer, tipo As String, texto As String)
        Ejecutar("INSERT INTO dbo.SIL_HD_Seguimiento (IdTicket, IdTecnico, Tipo, VisibleCliente, Texto) VALUES (@id, @tec, @tipo, 0, @txt)",
                 P("@id", idTicket),
                 P("@tec", If(HDSesion.IdTecnicoActual.HasValue, CObj(HDSesion.IdTecnicoActual.Value), Nothing)),
                 P("@tipo", tipo), P("@txt", texto))
    End Sub

    Public Function NombreCliente(cliente As String) As String
        Dim o = Escalar("SELECT CAST(NOMBRE AS NVARCHAR(200)) FROM dbo.clients WHERE CLIENTE = @c", P("@c", cliente))
        If o Is Nothing OrElse o Is DBNull.Value Then Return cliente
        ' Algunos nombres vienen capturados entre comillas en MyBusiness
        Return CStr(o).Trim().Trim(""""c).Trim()
    End Function

    Public Function NombreEstatus(idEstatus As Integer) As String
        Dim o = Escalar("SELECT Nombre FROM dbo.SIL_HD_Estatus WHERE IdEstatus = @e", P("@e", idEstatus))
        If o Is Nothing OrElse o Is DBNull.Value Then Return ""
        Return CStr(o)
    End Function

    Public Function NombreTecnico(idTecnico As Integer?) As String
        If Not idTecnico.HasValue Then Return ""
        Dim o = Escalar("SELECT Nombre FROM dbo.SIL_HD_vTecnicos WHERE IdTecnico = @t", P("@t", idTecnico.Value))
        If o Is Nothing OrElse o Is DBNull.Value Then Return ""
        Return CStr(o)
    End Function

End Module

End Namespace
