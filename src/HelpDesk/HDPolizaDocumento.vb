Option Strict On
Option Explicit On
Option Infer On

Imports System.Data
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports QuestPDF.Fluent
Imports QuestPDF.Helpers
Imports QuestPDF.Infrastructure

Namespace HelpDesk

    ''' <summary>Póliza formal emitida (SIL_HD_PolizaDocumento, script 007).</summary>
    Public Class HDPolizaDoc
        Public Property IdDocumento As Integer
        Public Property Folio As String = ""
        Public Property Cliente As String = ""
        Public Property ClienteNombre As String = ""
        Public Property Fecha As DateTime = DateTime.Today
        Public Property Lugar As String = ""
        Public Property Atencion As String = ""
        Public Property Servicio As String = ""
        Public Property Articulo As String = ""
        Public Property Horas As Decimal
        ''' <summary>Precio sin IVA.</summary>
        Public Property Precio As Decimal
        Public Property IvaPct As Decimal = 16D
        Public Property Vigencia As String = ""
        Public Property IdRecarga As Integer?
        Public Property ArchivoPDF As String = ""

        Public ReadOnly Property Iva As Decimal
            Get
                Return Math.Round(Precio * IvaPct / 100D, 2, MidpointRounding.AwayFromZero)
            End Get
        End Property

        Public ReadOnly Property Total As Decimal
            Get
                Return Precio + Iva
            End Get
        End Property
    End Class

    ''' <summary>
    ''' Póliza de Servicio y Soporte Técnico en PDF (formato SIL con logo),
    ''' basada en la plantilla de Carlos. Los textos fijos de la empresa salen de SIL_HD_Config.
    ''' </summary>
    Public Module HDPolizaDocumento

        Private Const AZUL_OSC As String = "#133B5F"
        Private Const AZUL_MED As String = "#226D89"
        Private Const AZUL_CLA As String = "#88BFC9"
        Private Const AZUL_LAV As String = "#EEF5F7"
        Private Const GRIS As String = "#7F8C8D"

        Public ReadOnly Mx As CultureInfo = CultureInfo.GetCultureInfo("es-MX")

        Public Function Disponible() As Boolean
            Try
                Return Convert.ToInt32(Escalar("SELECT CASE WHEN OBJECT_ID('dbo.SIL_HD_PolizaDocumento', 'U') IS NOT NULL THEN 1 ELSE 0 END")) = 1
            Catch ex As SqlException
                Return False
            End Try
        End Function

        Public Function Carpeta() As String
            Dim c = HDTickets.Config("PolizaCarpeta").Trim()
            If c.Length = 0 Then c = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SIL_Polizas")
            Directory.CreateDirectory(c)
            Return c
        End Function

        Public Function FechaLarga(f As DateTime) As String
            Return f.ToString("d 'de' MMMM 'de' yyyy", Mx)
        End Function

        Public Function Dinero(v As Decimal) As String
            Return "$" & v.ToString("#,##0.00", CultureInfo.InvariantCulture) & " MXN"
        End Function

        Private Function NumeroHoras(h As Decimal) As String
            Return h.ToString("0.##", CultureInfo.InvariantCulture)
        End Function

        ''' <summary>Póliza nueva con los valores por omisión (lugar, servicio, IVA, vigencia, último precio del artículo).</summary>
        Public Function Nueva(cliente As String, articulo As String, horas As Decimal) As HDPolizaDoc
            Dim d As New HDPolizaDoc With {
                .Cliente = cliente,
                .ClienteNombre = HDTickets.NombreCliente(cliente),
                .Articulo = If(articulo, ""),
                .Horas = horas,
                .Lugar = HDTickets.Config("PolizaLugar", "Ciudad López Mateos, Estado de México"),
                .Servicio = HDTickets.Config("PolizaServicio", "MyBusiness POS"),
                .Vigencia = HDTickets.Config("PolizaVigencia", "Sin caducidad; las horas estarán vigentes a su favor hasta agotarlas.")
            }
            Dim iva As Decimal
            If Decimal.TryParse(HDTickets.Config("PolizaIvaPct", "16"), NumberStyles.Number, CultureInfo.InvariantCulture, iva) Then d.IvaPct = iva
            ' Contacto: el de la última póliza del cliente
            Dim atn = Escalar("SELECT TOP (1) Atencion FROM dbo.SIL_HD_PolizaDocumento WHERE Cliente = @c ORDER BY Fecha DESC, IdDocumento DESC", P("@c", cliente))
            If atn IsNot Nothing AndAlso atn IsNot DBNull.Value Then d.Atencion = CStr(atn)
            d.Precio = UltimoPrecio(d.Articulo, horas)
            Return d
        End Function

        ''' <summary>Precio (sin IVA) de la última póliza emitida con el mismo artículo y horas; 0 si no hay.</summary>
        Public Function UltimoPrecio(articulo As String, horas As Decimal) As Decimal
            Dim o = Escalar("SELECT TOP (1) Precio FROM dbo.SIL_HD_PolizaDocumento " &
                            "WHERE ISNULL(Articulo, '') = @a AND Horas = @h AND Precio > 0 ORDER BY Fecha DESC, IdDocumento DESC",
                            P("@a", If(articulo, "")), P("@h", horas))
            If o Is Nothing OrElse o Is DBNull.Value Then Return 0D
            Return Convert.ToDecimal(o)
        End Function

        ''' <summary>
        ''' Guarda la póliza y le asigna folio POL-AAAA-0001. Si registrarHoras = True, también agrega
        ''' las horas al saldo (dbo.SIL_Recargas) en la misma transacción.
        ''' </summary>
        Public Sub Guardar(d As HDPolizaDoc, registrarHoras As Boolean)
            If d.Horas <= 0D Then Throw New ArgumentException("Captura las horas de la póliza.")
            If d.Precio < 0D Then Throw New ArgumentException("El precio no puede ser negativo.")
            Using cn = Conexion()
                cn.Open()
                Using tx = cn.BeginTransaction(IsolationLevel.Serializable)
                    Dim anio = d.Fecha.Year
                    Dim prefijo = String.Format("POL-{0}-", anio)
                    Dim ultimo As Integer
                    Using cmd As New SqlCommand("SELECT ISNULL(MAX(CAST(RIGHT(Folio, 4) AS INT)), 0) FROM dbo.SIL_HD_PolizaDocumento WITH (UPDLOCK, HOLDLOCK) WHERE Folio LIKE @p + '%'", cn, tx)
                        cmd.Parameters.Add(P("@p", prefijo))
                        ultimo = Convert.ToInt32(cmd.ExecuteScalar())
                    End Using
                    d.Folio = prefijo & (ultimo + 1).ToString("0000")

                    If registrarHoras Then
                        Using cmd As New SqlCommand("INSERT INTO dbo.SIL_Recargas (Cliente, Fecha, Horas, Folio) VALUES (@c, @f, @h, @folio); SELECT CAST(SCOPE_IDENTITY() AS INT);", cn, tx)
                            cmd.Parameters.Add(P("@c", d.Cliente))
                            cmd.Parameters.Add(P("@f", d.Fecha.Date))
                            cmd.Parameters.Add(P("@h", d.Horas))
                            cmd.Parameters.Add(P("@folio", d.Folio))
                            Dim o = cmd.ExecuteScalar()
                            d.IdRecarga = If(o Is Nothing OrElse o Is DBNull.Value, CType(Nothing, Integer?), Convert.ToInt32(o))
                        End Using
                    End If

                    Using cmd As New SqlCommand("INSERT INTO dbo.SIL_HD_PolizaDocumento (Folio, Cliente, Fecha, Lugar, Atencion, Servicio, Articulo, Horas, Precio, IvaPct, Vigencia, IdRecarga) " &
                                                "VALUES (@folio, @c, @f, @l, @a, @s, @art, @h, @p, @iva, @v, @rec); SELECT CAST(SCOPE_IDENTITY() AS INT);", cn, tx)
                        cmd.Parameters.Add(P("@folio", d.Folio))
                        cmd.Parameters.Add(P("@c", d.Cliente))
                        cmd.Parameters.Add(P("@f", d.Fecha.Date))
                        cmd.Parameters.Add(P("@l", d.Lugar))
                        cmd.Parameters.Add(P("@a", d.Atencion))
                        cmd.Parameters.Add(P("@s", d.Servicio))
                        cmd.Parameters.Add(P("@art", If(String.IsNullOrWhiteSpace(d.Articulo), Nothing, d.Articulo)))
                        cmd.Parameters.Add(P("@h", d.Horas))
                        cmd.Parameters.Add(P("@p", d.Precio))
                        cmd.Parameters.Add(P("@iva", d.IvaPct))
                        cmd.Parameters.Add(P("@v", d.Vigencia))
                        cmd.Parameters.Add(P("@rec", If(d.IdRecarga.HasValue, CObj(d.IdRecarga.Value), Nothing)))
                        d.IdDocumento = Convert.ToInt32(cmd.ExecuteScalar())
                    End Using
                    tx.Commit()
                End Using
            End Using
        End Sub

        Public Sub MarcarPDF(idDocumento As Integer, archivo As String)
            Ejecutar("UPDATE dbo.SIL_HD_PolizaDocumento SET ArchivoPDF = @a WHERE IdDocumento = @id", P("@a", archivo), P("@id", idDocumento))
        End Sub

        Public Sub MarcarEnviado(idDocumento As Integer, para As String)
            Ejecutar("UPDATE dbo.SIL_HD_PolizaDocumento SET EnviadoA = @p, FechaEnvio = SYSDATETIME() WHERE IdDocumento = @id", P("@p", para), P("@id", idDocumento))
        End Sub

        Public Function Listar(cliente As String) As DataTable
            Return Tabla("SELECT IdDocumento, Folio, Fecha, Horas, Precio, IvaPct, CAST(ROUND(Precio * (1 + IvaPct / 100.0), 2) AS DECIMAL(12,2)) AS Total, " &
                         "Atencion, ArchivoPDF, EnviadoA, FechaEnvio FROM dbo.SIL_HD_PolizaDocumento WHERE Cliente = @c ORDER BY Fecha DESC, IdDocumento DESC",
                         P("@c", cliente))
        End Function

        Public Function Obtener(idDocumento As Integer) As HDPolizaDoc
            Dim dt = Tabla("SELECT * FROM dbo.SIL_HD_PolizaDocumento WHERE IdDocumento = @id", P("@id", idDocumento))
            If dt.Rows.Count = 0 Then Return Nothing
            Dim r = dt.Rows(0)
            Return New HDPolizaDoc With {
                .IdDocumento = Ent(r, "IdDocumento"), .Folio = Txt(r, "Folio"), .Cliente = Txt(r, "Cliente"),
                .ClienteNombre = HDTickets.NombreCliente(Txt(r, "Cliente")),
                .Fecha = Convert.ToDateTime(r("Fecha")), .Lugar = Txt(r, "Lugar"), .Atencion = Txt(r, "Atencion"),
                .Servicio = Txt(r, "Servicio"), .Articulo = Txt(r, "Articulo"), .Horas = Convert.ToDecimal(r("Horas")),
                .Precio = Convert.ToDecimal(r("Precio")), .IvaPct = Convert.ToDecimal(r("IvaPct")), .Vigencia = Txt(r, "Vigencia"),
                .IdRecarga = EntN(r, "IdRecarga"), .ArchivoPDF = Txt(r, "ArchivoPDF")
            }
        End Function

        ' ======================= Documento =======================

        Public Function Crear(d As HDPolizaDoc) As IDocument
            QuestPDF.Settings.License = LicenseType.Community
            Dim logoBytes = HDReportePDF.Logo
            Dim firma = HDTickets.Config("PolizaFirma", "Ing. Sergio Carlos Loarca")
            Dim puesto = HDTickets.Config("PolizaPuesto", "Consultor Especialista MyBusiness POS")
            Dim horario = HDTickets.Config("PolizaHorario", "lunes a viernes de 9:00 a.m. a 6:00 p.m.")
            Dim respuesta = HDTickets.Config("PolizaRespuesta", "36")
            Dim servicio = If(String.IsNullOrWhiteSpace(d.Servicio), "MyBusiness POS", d.Servicio)

            Return Document.Create(
              Sub(doc)
                  doc.Page(
                    Sub(page)
                        page.Size(PageSizes.Letter)
                        page.Margin(40)
                        page.DefaultTextStyle(Function(x) x.FontSize(10).FontFamily("Segoe UI").FontColor("#2C3E50").LineHeight(1.3F))

                        page.Header().Column(
                          Sub(h)
                              h.Item().Row(
                                Sub(r)
                                    If logoBytes IsNot Nothing Then r.ConstantItem(58).Height(58).Image(logoBytes).FitArea()
                                    r.RelativeItem().PaddingLeft(12).AlignMiddle().Column(
                                      Sub(c)
                                          c.Item().Text("Soluciones Integrales Loarca").FontSize(15).Bold().FontColor(AZUL_OSC)
                                          c.Item().Text("MyBusiness POS · Specialist Consultant").FontColor(AZUL_MED)
                                          c.Item().Text("www.soportemybusiness.com").FontSize(8.5F).FontColor(GRIS)
                                      End Sub)
                                    r.ConstantItem(150).AlignRight().AlignMiddle().Column(
                                      Sub(c)
                                          c.Item().AlignRight().Text("PÓLIZA").FontSize(13).Bold().FontColor(AZUL_OSC)
                                          c.Item().AlignRight().Text(If(String.IsNullOrEmpty(d.Folio), "(borrador)", d.Folio)).FontColor(AZUL_MED)
                                      End Sub)
                                End Sub)
                              h.Item().PaddingTop(8).Height(5).Background(AZUL_OSC)
                              h.Item().Height(2).Background(AZUL_CLA)
                          End Sub)

                        page.Content().PaddingVertical(14).Column(
                          Sub(col)
                              col.Spacing(9)
                              col.Item().AlignCenter().Text("Póliza de Servicio y Soporte Técnico").FontSize(16).Bold().FontColor(AZUL_OSC)

                              Seccion(col, "Información General")
                              col.Item().Background(AZUL_LAV).Padding(10).Table(
                                Sub(tb)
                                    tb.ColumnsDefinition(Sub(cd)
                                                             cd.ConstantColumn(80)
                                                             cd.RelativeColumn()
                                                         End Sub)
                                    For Each par In {({"Fecha", FechaLarga(d.Fecha)}), ({"Lugar", d.Lugar}), ({"Cliente", d.ClienteNombre}),
                                                     ({"At'n", d.Atencion}), ({"Servicio", servicio})}
                                        tb.Cell().PaddingVertical(1).Text(par(0) & ":").Bold().FontColor(AZUL_MED)
                                        tb.Cell().PaddingVertical(1).Text(If(String.IsNullOrWhiteSpace(par(1)), "-", par(1)))
                                    Next
                                End Sub)
                              col.Item().Text("Por este medio presento los términos formales de la póliza de servicio y soporte técnico.")

                              Seccion(col, "Puntos Clave de la Póliza")
                              Vineta(col, "Horas contratadas", String.Format("Se han asignado {0} horas de servicio.", NumeroHoras(d.Horas)))
                              Vineta(col, "Tipo de servicio", String.Format("Especializado en el software {0} y desarrollos existentes.", servicio))
                              Vineta(col, "Soporte presencial", "No se incluye este tipo de soporte (las visitas se cotizan de forma independiente).")
                              Vineta(col, "Soporte remoto", "Soporte 100% remoto incluido vía TeamViewer o AnyDesk.")
                              Vineta(col, "Vigencia de la póliza", d.Vigencia)

                              Seccion(col, "Alcance y Contenido")
                              Vineta(col, Nothing, String.Format("Revisión y mantenimiento exclusivo del software {0}.", servicio))
                              Vineta(col, Nothing, "Mantenimiento de desarrollos existentes (incluyendo los correspondientes a la migración).")
                              Vineta(col, Nothing, "Elaboración básica de reportes y revisión de la información contenida en reportes preexistentes.")
                              Vineta(col, "Exclusiones", "No incluye soporte a redes, mantenimiento de hardware, ni la creación de desarrollos completamente nuevos.")

                              Seccion(col, "Niveles de Atención")
                              Vineta(col, "Horario", "Soporte remoto disponible de " & horario.TrimEnd("."c, " "c) & ".")
                              Vineta(col, "Tiempo de respuesta", String.Format("El tiempo de respuesta máximo para las solicitudes es de {0} horas hábiles (no es atención inmediata).", respuesta))

                              ' Título y primer párrafo juntos (evita el título solo al pie de la hoja)
                              col.Item().ShowEntire().Column(
                                Sub(c2)
                                    c2.Spacing(6)
                                    Seccion(c2, "Control y Reporte de Actividades (Bitácora)")
                                    c2.Item().Text("Toda actividad será registrada rigurosamente en una bitácora de servicio. Para garantizar transparencia total, " &
                                                   "se entregará un reporte por evento al finalizar cada intervención. Este reporte detallará:")
                                End Sub)
                              Vineta(col, Nothing, "Fecha de la atención.")
                              Vineta(col, Nothing, "Descripción técnica de lo realizado.")
                              Vineta(col, Nothing, "Tiempo exacto consumido.")
                              Vineta(col, Nothing, "Saldo de horas restante.")
                              col.Item().Text("Las horas se irán descontando progresivamente de su saldo a favor.")

                              Seccion(col, "Condiciones Comerciales")
                              col.Item().Table(
                                Sub(tb)
                                    tb.ColumnsDefinition(Sub(cd)
                                                             cd.RelativeColumn()
                                                             cd.ConstantColumn(170)
                                                         End Sub)
                                    tb.Cell().Background(AZUL_OSC).Padding(5).Text("Concepto").FontColor("#FFFFFF").Bold()
                                    tb.Cell().Background(AZUL_OSC).Padding(5).AlignRight().Text("Costo").FontColor("#FFFFFF").Bold()
                                    tb.Cell().BorderBottom(1).BorderColor(AZUL_CLA).Padding(5).Text(String.Format("Póliza {0} horas", NumeroHoras(d.Horas)))
                                    tb.Cell().BorderBottom(1).BorderColor(AZUL_CLA).Padding(5).AlignRight().Text(Dinero(d.Precio) & " + IVA")
                                    tb.Cell().Background(AZUL_LAV).Padding(5).Text(String.Format("Costo Total con IVA ({0}%)", d.IvaPct.ToString("0.##", CultureInfo.InvariantCulture))).Bold()
                                    tb.Cell().Background(AZUL_LAV).Padding(5).AlignRight().Text(Dinero(d.Total)).Bold().FontColor(AZUL_OSC)
                                End Sub)
                              col.Item().Text(Sub(t)
                                                  t.Span("Condición de activación: ").Bold().FontColor(AZUL_MED)
                                                  t.Span("Pago 100% anticipado a la activación.")
                                              End Sub)

                              col.Item().PaddingTop(26).ShowEntire().Column(
                                Sub(c)
                                    c.Item().Text("Atentamente,")
                                    c.Item().PaddingTop(30).Width(230).BorderTop(1).BorderColor(AZUL_OSC).PaddingTop(4).Text(firma).Bold().FontColor(AZUL_OSC)
                                    c.Item().Text(puesto).FontColor(AZUL_MED)
                                End Sub)
                          End Sub)

                        page.Footer().Column(
                          Sub(f)
                              f.Item().Height(1).Background(AZUL_CLA)
                              f.Item().PaddingTop(4).Row(
                                Sub(r)
                                    r.RelativeItem().Text("Ing. Carlos Loarca | MyBusiness POS | Specialist Consultant | WhatsApp: 5514119710 | hola@soportemybusiness.com").FontSize(7.5F).FontColor(GRIS)
                                    r.ConstantItem(60).AlignRight().Text(
                                      Sub(x)
                                          x.DefaultTextStyle(Function(st) st.FontSize(7.5F).FontColor(GRIS))
                                          x.Span("Pág. ")
                                          x.CurrentPageNumber()
                                          x.Span(" / ")
                                          x.TotalPages()
                                      End Sub)
                                End Sub)
                          End Sub)
                    End Sub)
              End Sub)
        End Function

        Private Sub Seccion(col As ColumnDescriptor, titulo As String)
            col.Item().PaddingTop(6).BorderBottom(1.5F).BorderColor(AZUL_CLA).PaddingBottom(2).Text(titulo).FontSize(11.5F).Bold().FontColor(AZUL_OSC)
        End Sub

        Private Sub Vineta(col As ColumnDescriptor, negrita As String, texto As String)
            col.Item().PaddingLeft(8).Row(
              Sub(r)
                  r.ConstantItem(12).Text("●").FontColor(AZUL_MED).FontSize(8)
                  r.RelativeItem().Text(
                    Sub(t)
                        If Not String.IsNullOrEmpty(negrita) Then t.Span(negrita & ": ").Bold()
                        t.Span(If(texto, ""))
                    End Sub)
              End Sub)
        End Sub

        ''' <summary>Genera el PDF en la carpeta de pólizas y regresa la ruta.</summary>
        Public Function GenerarPDF(d As HDPolizaDoc) As String
            Dim nombre = String.Format("Poliza_{0}_{1}.pdf", If(String.IsNullOrEmpty(d.Folio), "borrador", d.Folio), ArchivoSeguro(d.ClienteNombre))
            Dim archivo = Path.Combine(Carpeta(), nombre)
            Crear(d).GeneratePdf(archivo)
            If d.IdDocumento > 0 Then MarcarPDF(d.IdDocumento, archivo)
            d.ArchivoPDF = archivo
            Return archivo
        End Function

        Public Function ArchivoSeguro(texto As String) As String
            Dim s = If(texto, "").Trim()
            For Each c In Path.GetInvalidFileNameChars()
                s = s.Replace(c, "_"c)
            Next
            s = s.Replace(" "c, "_"c)
            If s.Length > 40 Then s = s.Substring(0, 40)
            Return s
        End Function

        ''' <summary>Correo ya redactado para enviar la póliza (HTML con la paleta SIL).</summary>
        Public Function CorreoPoliza(d As HDPolizaDoc) As (Asunto As String, Mensaje As String)
            Dim saludo = If(String.IsNullOrWhiteSpace(d.Atencion), "Estimado cliente", "Estimado(a) " & d.Atencion)
            Dim asunto = String.Format("Póliza de Servicio y Soporte Técnico {0} - {1}", d.Folio, d.ClienteNombre)
            Dim msg = saludo & ":" & vbCrLf & vbCrLf &
                      String.Format("Por este medio le hago llegar la Póliza de Servicio y Soporte Técnico {0} para {1}, " &
                                    "con {2} horas de soporte remoto especializado en {3}.", d.Folio, d.ClienteNombre, NumeroHoras(d.Horas), If(String.IsNullOrWhiteSpace(d.Servicio), "MyBusiness POS", d.Servicio)) & vbCrLf & vbCrLf &
                      String.Format("El costo es de {0} + IVA ({1} con IVA). La póliza se activa con el pago 100% anticipado; " &
                                    "una vez confirmado, sus horas quedarán disponibles y recibirá un reporte por cada atención con el tiempo consumido y su saldo.", Dinero(d.Precio), Dinero(d.Total)) & vbCrLf & vbCrLf &
                      "Adjunto encontrará el documento en PDF. Quedo a sus órdenes para cualquier duda." & vbCrLf & vbCrLf &
                      "Atentamente," & vbCrLf & HDTickets.Config("PolizaFirma", "Ing. Sergio Carlos Loarca") & vbCrLf &
                      HDTickets.Config("PolizaPuesto", "Consultor Especialista MyBusiness POS")
            Return (asunto, msg)
        End Function

    End Module

End Namespace
