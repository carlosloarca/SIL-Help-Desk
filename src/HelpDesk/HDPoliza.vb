Option Strict On
Option Explicit On
Option Infer On

Imports System.Data
Imports System.Data.SqlClient

Namespace HelpDesk

    ''' <summary>Datos de póliza de un cliente (SIL_HD_PolizaCliente, script 004).</summary>
    Public Class HDPolizaCliente
        Public Property Cliente As String = ""
        Public Property Existe As Boolean
        Public Property ConPoliza As Boolean
        Public Property VigenciaInicio As DateTime?
        Public Property VigenciaFin As DateTime?
        Public Property Renovable As Boolean
        Public Property Notas As String = ""
        ''' <summary>dbo.prods.ARTICULO de la línea POLIZAS (vacío = sin artículo).</summary>
        Public Property Articulo As String = ""
    End Class

    ''' <summary>
    ''' Póliza del cliente y usuarios del portal.
    ''' Las horas contratadas son las recargas del módulo de pólizas (dbo.SIL_Recargas);
    ''' aquí no se duplican. Nunca se manejan precios.
    ''' </summary>
    Public Module HDPoliza

        ''' <summary>True si la base ya tiene el script 004.</summary>
        Public Function Disponible() As Boolean
            Try
                Dim o = Escalar("SELECT CASE WHEN OBJECT_ID('dbo.SIL_HD_PolizaCliente', 'U') IS NOT NULL " &
                                "AND OBJECT_ID('dbo.SIL_HD_PortalUsuarios', 'U') IS NOT NULL THEN 1 ELSE 0 END")
                Return Convert.ToInt32(o) = 1
            Catch ex As SqlException
                Return False
            End Try
        End Function

        Public Function Obtener(cliente As String) As HDPolizaCliente
            Dim pol As New HDPolizaCliente With {.Cliente = cliente}
            Dim dt = Tabla("SELECT ConPoliza, VigenciaInicio, VigenciaFin, Renovable, Notas, Articulo FROM dbo.SIL_HD_PolizaCliente WHERE Cliente = @c",
                           P("@c", cliente))
            If dt.Rows.Count = 0 Then Return pol
            Dim r = dt.Rows(0)
            pol.Existe = True
            pol.ConPoliza = Convert.ToBoolean(r("ConPoliza"))
            pol.VigenciaInicio = FechaN(r, "VigenciaInicio")
            pol.VigenciaFin = FechaN(r, "VigenciaFin")
            pol.Renovable = Convert.ToBoolean(r("Renovable"))
            pol.Notas = Txt(r, "Notas")
            pol.Articulo = Txt(r, "Articulo")
            Return pol
        End Function

        Private Function FechaParam(f As DateTime?) As Object
            If f.HasValue Then Return f.Value.Date
            Return Nothing
        End Function

        Public Sub Guardar(pol As HDPolizaCliente)
            If pol.VigenciaInicio.HasValue AndAlso pol.VigenciaFin.HasValue AndAlso pol.VigenciaFin.Value.Date < pol.VigenciaInicio.Value.Date Then
                Throw New ArgumentException("El fin de la vigencia no puede ser anterior al inicio.")
            End If
            Ejecutar("MERGE dbo.SIL_HD_PolizaCliente AS t USING (SELECT @c AS Cliente) AS s ON t.Cliente = s.Cliente " &
                     "WHEN MATCHED THEN UPDATE SET ConPoliza = @con, VigenciaInicio = @ini, VigenciaFin = @fin, Renovable = @ren, Articulo = @art, " &
                     "  Notas = @notas, FechaModificacion = SYSDATETIME() " &
                     "WHEN NOT MATCHED THEN INSERT (Cliente, ConPoliza, VigenciaInicio, VigenciaFin, Renovable, Notas, Articulo) " &
                     "  VALUES (@c, @con, @ini, @fin, @ren, @notas, @art);",
                     P("@c", pol.Cliente), P("@con", pol.ConPoliza), P("@ini", FechaParam(pol.VigenciaInicio)),
                     P("@fin", FechaParam(pol.VigenciaFin)), P("@ren", pol.Renovable), P("@notas", pol.Notas),
                     P("@art", If(String.IsNullOrWhiteSpace(pol.Articulo), Nothing, pol.Articulo)))
            pol.Existe = True
        End Sub

        ''' <summary>Artículos de MyBusiness de la línea POLIZAS (Id = ARTICULO, Nombre = clave - descripción, Horas del paquete).</summary>
        Public Function ArticulosPoliza() As DataTable
            Dim dt = Tabla("SELECT ARTICULO AS Id, ARTICULO + ' - ' + ISNULL(DESCRIP, '') AS Nombre, ISNULL(DESCRIP, '') AS Descrip " &
                           "FROM dbo.prods WHERE LINEA = 'POLIZAS' ORDER BY ARTICULO")
            dt.Columns.Add("Horas", GetType(Decimal))
            For Each r As DataRow In dt.Rows
                r("Horas") = HorasDeArticulo(CStr(r("Id")), CStr(r("Descrip")))
            Next
            Return dt
        End Function

        ''' <summary>Horas del paquete según la clave (POL10H) o la descripción ("10 HORAS"). 0 si no las define.</summary>
        Public Function HorasDeArticulo(articulo As String, descrip As String) As Decimal
            For Each texto In {If(descrip, ""), If(articulo, "")}
                Dim m = System.Text.RegularExpressions.Regex.Match(texto, "(\d+(?:[.,]\d+)?)\s*(?:H\b|HR|HRS|HORA)", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                If m.Success Then Return Decimal.Parse(m.Groups(1).Value.Replace(",", "."), Globalization.CultureInfo.InvariantCulture)
            Next
            Return 0D
        End Function

        ''' <summary>Resultset 1: saldo (puede venir vacío). Resultset 2: horas por ticket.</summary>
        Public Function Saldo(cliente As String) As DataSet
            Using cn = Conexion(), cmd As New SqlCommand("dbo.SIL_HD_spSaldoPoliza", cn)
                cmd.CommandType = CommandType.StoredProcedure
                cmd.Parameters.Add(P("@Cliente", cliente))
                Dim ds As New DataSet()
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(ds)
                End Using
                Return ds
            End Using
        End Function

        ''' <summary>Recargas del cliente (sin observaciones internas).</summary>
        Public Function Recargas(cliente As String) As DataTable
            Return Tabla("SELECT IdRecarga, Fecha, Horas, Folio FROM dbo.SIL_Recargas WHERE Cliente = @c ORDER BY Fecha DESC, IdRecarga DESC",
                         P("@c", cliente))
        End Function

        ''' <summary>Agrega horas a la póliza: una recarga en dbo.SIL_Recargas (módulo de pólizas).</summary>
        Public Sub AgregarHoras(cliente As String, horas As Decimal, fecha As DateTime, folio As String)
            If horas = 0D Then Throw New ArgumentException("Captura las horas.")
            Ejecutar("INSERT INTO dbo.SIL_Recargas (Cliente, Fecha, Horas, Folio) VALUES (@c, @f, @h, @folio)",
                     P("@c", cliente), P("@f", fecha.Date), P("@h", horas), P("@folio", folio))
        End Sub

        ' ---------------- Usuarios del portal ----------------
        Public Function UsuariosPortal(cliente As String) As DataTable
            Return Tabla("SELECT IdUsuario, Correo, Nombre, Activo, FechaInvitacion, FechaAlta, FechaUltimoAcceso " &
                         "FROM dbo.SIL_HD_PortalUsuarios WHERE Cliente = @c ORDER BY Activo DESC, Correo", P("@c", cliente))
        End Function

        Public Sub AgregarUsuarioPortal(cliente As String, correo As String, nombre As String)
            Dim c = If(correo, "").Trim()
            If c.Length = 0 OrElse Not c.Contains("@") OrElse c.Contains(" ") Then Throw New ArgumentException("Correo no válido.")
            Dim otro = Escalar("SELECT Cliente FROM dbo.SIL_HD_PortalUsuarios WHERE Correo = @m", P("@m", c))
            If otro IsNot Nothing AndAlso otro IsNot DBNull.Value Then
                Throw New InvalidOperationException("Ese correo ya tiene acceso al portal (cliente " & CStr(otro) & ").")
            End If
            Ejecutar("INSERT INTO dbo.SIL_HD_PortalUsuarios (Cliente, Correo, Nombre) VALUES (@c, @m, @n)",
                     P("@c", cliente), P("@m", c), P("@n", If(nombre, "").Trim()))
        End Sub

        Public Sub CambiarActivoUsuario(idUsuario As Integer, activo As Boolean)
            Ejecutar("UPDATE dbo.SIL_HD_PortalUsuarios SET Activo = @a WHERE IdUsuario = @id", P("@a", activo), P("@id", idUsuario))
        End Sub

    End Module

End Namespace
