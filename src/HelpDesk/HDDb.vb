Option Strict On
Option Explicit On
Option Infer On

Imports System.Configuration
Imports System.Data
Imports System.Data.SqlClient

Namespace HelpDesk

''' <summary>
''' Acceso a datos del Help Desk. Todas las consultas son parametrizadas.
''' La cadena de conexión se lee de App.config (connectionStrings / name="SILHD").
''' Si la aplicación de pólizas ya tiene su cadena en Datos.vb, basta con
''' asignar HDDb.CadenaConexion al arrancar la aplicación.
''' </summary>
Public Module HDDb

    Private _cadena As String

    Public Property CadenaConexion As String
        Get
            If String.IsNullOrWhiteSpace(_cadena) Then
                Dim cs = ConfigurationManager.ConnectionStrings("SILHD")
                If cs Is Nothing OrElse String.IsNullOrWhiteSpace(cs.ConnectionString) Then
                    Throw New ConfigurationErrorsException("Falta la cadena de conexión 'SILHD' en App.config.")
                End If
                _cadena = cs.ConnectionString
            End If
            Return _cadena
        End Get
        Set(value As String)
            _cadena = value
        End Set
    End Property

    Public Function Conexion() As SqlConnection
        Return New SqlConnection(CadenaConexion)
    End Function

    ''' <summary>Crea un parámetro; Nothing / cadena vacía se envían como NULL.</summary>
    Public Function P(nombre As String, valor As Object) As SqlParameter
        Dim v As Object = valor
        If v Is Nothing Then
            v = DBNull.Value
        ElseIf TypeOf v Is String AndAlso String.IsNullOrWhiteSpace(CStr(v)) Then
            v = DBNull.Value
        End If
        Return New SqlParameter(nombre, v)
    End Function

    Public Function Tabla(sql As String, ParamArray parametros() As SqlParameter) As DataTable
        Using cn = Conexion(), cmd As New SqlCommand(sql, cn)
            cmd.CommandTimeout = 60
            If parametros IsNot Nothing Then cmd.Parameters.AddRange(parametros)
            Dim dt As New DataTable()
            Using da As New SqlDataAdapter(cmd)
                da.Fill(dt)
            End Using
            Return dt
        End Using
    End Function

    Public Function Escalar(sql As String, ParamArray parametros() As SqlParameter) As Object
        Using cn = Conexion(), cmd As New SqlCommand(sql, cn)
            If parametros IsNot Nothing Then cmd.Parameters.AddRange(parametros)
            cn.Open()
            Return cmd.ExecuteScalar()
        End Using
    End Function

    Public Function Ejecutar(sql As String, ParamArray parametros() As SqlParameter) As Integer
        Using cn = Conexion(), cmd As New SqlCommand(sql, cn)
            If parametros IsNot Nothing Then cmd.Parameters.AddRange(parametros)
            cn.Open()
            Return cmd.ExecuteNonQuery()
        End Using
    End Function

    ' ---- Lectura segura de DataRow ----
    Public Function Txt(r As DataRow, col As String) As String
        If r.IsNull(col) Then Return ""
        Return Convert.ToString(r(col))
    End Function

    Public Function Ent(r As DataRow, col As String) As Integer
        If r.IsNull(col) Then Return 0
        Return Convert.ToInt32(r(col))
    End Function

    Public Function EntN(r As DataRow, col As String) As Integer?
        If r.IsNull(col) Then Return Nothing
        Return Convert.ToInt32(r(col))
    End Function

    Public Function FechaN(r As DataRow, col As String) As DateTime?
        If r.IsNull(col) Then Return Nothing
        Return Convert.ToDateTime(r(col))
    End Function

End Module

End Namespace
