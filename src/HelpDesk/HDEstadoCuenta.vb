Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Data
Imports System.Linq
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports QuestPDF.Fluent
Imports QuestPDF.Helpers
Imports QuestPDF.Infrastructure

Namespace HelpDesk

    ''' <summary>
    ''' Estado de cuenta de horas de la póliza de un cliente (dentro de la vigencia):
    ''' saldo, gráfico de consumo por mes y bitácora con saldo corrido.
    ''' El tiempo que se muestra es el aplicado (el que se descuenta del saldo). Sin precios.
    ''' </summary>
    Public Module HDEstadoCuenta

        Private Const AZUL_OSC As String = "#133B5F"
        Private Const AZUL_MED As String = "#226D89"
        Private Const AZUL_CLA As String = "#88BFC9"
        Private Const AZUL_LAV As String = "#EEF5F7"
        Private Const GRIS As String = "#7F8C8D"
        Private Const VERDE As String = "#2E9E5B"
        Private Const ROJO As String = "#D64545"

        Public Class Datos
            Public Cliente As String = ""
            Public ClienteNombre As String = ""
            Public VigenciaInicio As DateTime?
            Public VigenciaFin As DateTime?
            Public Contratadas As Decimal
            Public Usadas As Decimal
            Public Restantes As Decimal
            ''' <summary>Fecha, Tipo (RECARGA/SERVICIO), Referencia, Concepto, Descripcion, Horas (+ recarga / - servicio), Saldo.</summary>
            Public Movimientos As DataTable
            ''' <summary>Mes (DateTime día 1), Horas usadas.</summary>
            Public PorMes As DataTable
        End Class

        Public Function Obtener(cliente As String) As Datos
            Dim d As New Datos With {.Cliente = cliente, .ClienteNombre = HDTickets.NombreCliente(cliente)}
            Dim s = Tabla("SELECT VigenciaInicio, VigenciaFin, HorasContratadas, HorasUsadas, HorasRestantes FROM dbo.SIL_HD_vSaldoPoliza WHERE Cliente = @c", P("@c", cliente))
            If s.Rows.Count > 0 Then
                Dim r = s.Rows(0)
                d.VigenciaInicio = FechaN(r, "VigenciaInicio")
                d.VigenciaFin = FechaN(r, "VigenciaFin")
                d.Contratadas = Convert.ToDecimal(r("HorasContratadas"))
                d.Usadas = Convert.ToDecimal(r("HorasUsadas"))
                d.Restantes = Convert.ToDecimal(r("HorasRestantes"))
            End If

            Dim ini As Object = If(d.VigenciaInicio.HasValue, CObj(d.VigenciaInicio.Value.Date), Nothing)
            Dim fin As Object = If(d.VigenciaFin.HasValue, CObj(d.VigenciaFin.Value.Date), Nothing)

            Dim mov = Tabla(
                "SELECT CAST(r.Fecha AS DATETIME) AS Fecha, 0 AS Orden, 'RECARGA' AS Tipo, ISNULL(r.Folio, '') AS Referencia, " &
                "       N'Horas contratadas' AS Concepto, N'' AS Descripcion, CAST(r.Horas AS DECIMAL(10,2)) AS Horas " &
                "  FROM dbo.SIL_Recargas r " &
                " WHERE r.Cliente = @c AND (@ini IS NULL OR r.Fecha >= @ini) AND (@fin IS NULL OR r.Fecha <= @fin) " &
                "UNION ALL " &
                "SELECT ISNULL(CAST(s.Fecha AS DATETIME), s.HoraInicio), 1, 'SERVICIO', ISNULL(t.Folio, ''), " &
                "       CAST(ISNULL(s.Concepto, '') AS NVARCHAR(200)) + CASE WHEN s.NoCobrable = 1 THEN N' (cortesía)' ELSE N'' END, " &
                "       CAST(ISNULL(s.Descripcion, '') AS NVARCHAR(4000)), " &
                "       CAST(CASE WHEN s.NoCobrable = 1 THEN 0 ELSE -ISNULL(s.MinutosCobro, 0) / 60.0 END AS DECIMAL(10,2)) " &
                "  FROM dbo.SIL_Soportes s LEFT JOIN dbo.SIL_HD_Tickets t ON t.IdTicket = s.IdTicket " &
                " WHERE s.Cliente = @c AND s.HoraFin IS NOT NULL " &
                "   AND (@ini IS NULL OR s.Fecha >= @ini) AND (@fin IS NULL OR s.Fecha <= @fin) " &
                "ORDER BY Fecha, Orden",
                P("@c", cliente), P("@ini", ini), P("@fin", fin))
            mov.Columns.Add("Saldo", GetType(Decimal))
            Dim saldo = 0D
            For Each r As DataRow In mov.Rows
                saldo += Convert.ToDecimal(r("Horas"))
                r("Saldo") = saldo
            Next
            d.Movimientos = mov

            d.PorMes = Tabla(
                "SELECT DATEFROMPARTS(YEAR(s.Fecha), MONTH(s.Fecha), 1) AS Mes, " &
                "       CAST(SUM(CAST(s.MinutosCobro AS DECIMAL(18,2))) / 60.0 AS DECIMAL(10,2)) AS Horas " &
                "  FROM dbo.SIL_Soportes s " &
                " WHERE s.Cliente = @c AND s.HoraFin IS NOT NULL AND s.NoCobrable = 0 AND s.Fecha IS NOT NULL " &
                "   AND (@ini IS NULL OR s.Fecha >= @ini) AND (@fin IS NULL OR s.Fecha <= @fin) " &
                "   AND s.Fecha >= DATEADD(MONTH, -11, DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1)) " &
                " GROUP BY DATEFROMPARTS(YEAR(s.Fecha), MONTH(s.Fecha), 1) ORDER BY Mes",
                P("@c", cliente), P("@ini", ini), P("@fin", fin))
            Return d
        End Function

        Public Function FmtH(horas As Decimal) As String
            Dim m = CInt(Math.Round(horas * 60D))
            Return String.Format("{0}{1}:{2:00} h", If(m < 0, "-", ""), Math.Abs(m) \ 60, Math.Abs(m) Mod 60)
        End Function

        Private Function Inv(v As Double) As String
            Return v.ToString("0.##", CultureInfo.InvariantCulture)
        End Function

        ''' <summary>Dona: usadas vs. disponibles.</summary>
        Public Function SvgDona(d As Datos) As String
            Dim total = CDbl(Math.Max(d.Contratadas, 0D))
            Dim usadas = CDbl(Math.Max(d.Usadas, 0D))
            Dim frac = If(total > 0, Math.Min(usadas / total, 1.0), If(usadas > 0, 1.0, 0.0))
            Dim r = 60.0, c = 2 * Math.PI * r
            Dim colorUso = If(frac >= 1.0, ROJO, If(frac >= 0.8, "#F0B429", AZUL_MED))
            Dim sb As New StringBuilder()
            sb.Append("<svg xmlns='http://www.w3.org/2000/svg' width='180' height='180' viewBox='0 0 180 180'>")
            sb.AppendFormat("<circle cx='90' cy='90' r='{0}' fill='none' stroke='{1}' stroke-width='22'/>", Inv(r), AZUL_LAV)
            sb.AppendFormat("<circle cx='90' cy='90' r='{0}' fill='none' stroke='{1}' stroke-width='22' stroke-dasharray='{2} {3}' transform='rotate(-90 90 90)'/>",
                            Inv(r), colorUso, Inv(c * frac), Inv(c))
            sb.AppendFormat("<text x='90' y='88' text-anchor='middle' font-family='Segoe UI, Arial' font-size='24' font-weight='bold' fill='{0}'>{1}%</text>", AZUL_OSC, Inv(Math.Round(frac * 100)))
            sb.AppendFormat("<text x='90' y='108' text-anchor='middle' font-family='Segoe UI, Arial' font-size='11' fill='{0}'>utilizado</text>", GRIS)
            sb.Append("</svg>")
            Return sb.ToString()
        End Function

        ''' <summary>Barras: horas utilizadas por mes (últimos 12 meses dentro de la vigencia).</summary>
        Public Function SvgBarras(d As Datos) As String
            Dim ancho = 340.0, alto = 170.0, izq = 30.0, abajo = 24.0, arriba = 14.0
            Dim meses As New List(Of DateTime)
            Dim valores As New Dictionary(Of DateTime, Double)
            For Each r As DataRow In d.PorMes.Rows
                Dim m = Convert.ToDateTime(r("Mes"))
                meses.Add(m) : valores(m) = Convert.ToDouble(r("Horas"))
            Next
            Dim sb As New StringBuilder()
            sb.AppendFormat("<svg xmlns='http://www.w3.org/2000/svg' width='{0}' height='{1}' viewBox='0 0 {0} {1}'>", Inv(ancho), Inv(alto))
            If meses.Count = 0 Then
                sb.AppendFormat("<text x='{0}' y='{1}' text-anchor='middle' font-family='Segoe UI, Arial' font-size='11' fill='{2}'>Sin consumo registrado</text>", Inv(ancho / 2), Inv(alto / 2), GRIS)
                sb.Append("</svg>")
                Return sb.ToString()
            End If
            Dim maximo = Math.Max(1.0, valores.Values.Max())
            Dim tope = Math.Ceiling(maximo)
            Dim areaAlto = alto - abajo - arriba
            Dim paso = (ancho - izq - 6) / meses.Count
            Dim barra = Math.Min(34.0, paso * 0.62)
            ' Líneas guía
            For i = 0 To 2
                Dim v = tope * i / 2
                Dim y = arriba + areaAlto - areaAlto * v / tope
                sb.AppendFormat("<line x1='{0}' y1='{1}' x2='{2}' y2='{1}' stroke='{3}' stroke-width='0.6'/>", Inv(izq), Inv(y), Inv(ancho - 4), AZUL_LAV)
                sb.AppendFormat("<text x='{0}' y='{1}' text-anchor='end' font-family='Segoe UI, Arial' font-size='8' fill='{2}'>{3}h</text>", Inv(izq - 4), Inv(y + 3), GRIS, Inv(v))
            Next
            For i = 0 To meses.Count - 1
                Dim v = valores(meses(i))
                Dim h = areaAlto * v / tope
                Dim x = izq + paso * i + (paso - barra) / 2
                Dim y = arriba + areaAlto - h
                sb.AppendFormat("<rect x='{0}' y='{1}' width='{2}' height='{3}' rx='2' fill='{4}'/>", Inv(x), Inv(y), Inv(barra), Inv(Math.Max(h, 0.5)), AZUL_MED)
                sb.AppendFormat("<text x='{0}' y='{1}' text-anchor='middle' font-family='Segoe UI, Arial' font-size='7.5' fill='{2}'>{3}</text>", Inv(x + barra / 2), Inv(y - 3), AZUL_OSC, FmtH(CDec(v)).Replace(" h", ""))
                sb.AppendFormat("<text x='{0}' y='{1}' text-anchor='middle' font-family='Segoe UI, Arial' font-size='7.5' fill='{2}'>{3}</text>", Inv(x + barra / 2), Inv(alto - 8), GRIS,
                                meses(i).ToString("MMM yy", HDPolizaDocumento.Mx))
            Next
            sb.Append("</svg>")
            Return sb.ToString()
        End Function

        Public Function Crear(d As Datos) As IDocument
            QuestPDF.Settings.License = LicenseType.Community
            Dim logoBytes = HDReportePDF.Logo
            Dim vig = If(d.VigenciaInicio.HasValue,
                         "Vigencia: " & d.VigenciaInicio.Value.ToString("dd/MM/yyyy") & If(d.VigenciaFin.HasValue, " al " & d.VigenciaFin.Value.ToString("dd/MM/yyyy"), " en adelante"),
                         "Vigencia: sin caducidad (hasta agotar las horas)")
            Dim dona = SvgDona(d)
            Dim barras = SvgBarras(d)

            Return Document.Create(
              Sub(doc)
                  doc.Page(
                    Sub(page)
                        page.Size(PageSizes.Letter)
                        page.Margin(32)
                        page.DefaultTextStyle(Function(x) x.FontSize(9.5F).FontFamily("Segoe UI").FontColor("#2C3E50"))

                        page.Header().Column(
                          Sub(h)
                              h.Item().Row(
                                Sub(r)
                                    If logoBytes IsNot Nothing Then r.ConstantItem(52).Height(52).Image(logoBytes).FitArea()
                                    r.RelativeItem().PaddingLeft(10).Column(
                                      Sub(c)
                                          c.Item().Text("Soluciones Integrales Loarca").FontSize(15).Bold().FontColor(AZUL_OSC)
                                          c.Item().Text("MyBusiness POS · Specialist Consultant").FontColor(AZUL_MED)
                                          c.Item().Text("www.soportemybusiness.com").FontSize(8.5F).FontColor(GRIS)
                                      End Sub)
                                    r.ConstantItem(200).AlignRight().Column(
                                      Sub(c)
                                          c.Item().AlignRight().Text("ESTADO DE CUENTA DE HORAS").FontSize(12).Bold().FontColor(AZUL_OSC)
                                          c.Item().AlignRight().Text("Corte al " & DateTime.Now.ToString("dd/MM/yyyy HH:mm")).FontColor(GRIS)
                                      End Sub)
                                End Sub)
                              h.Item().PaddingTop(8).Height(5).Background(AZUL_OSC)
                              h.Item().Height(2).Background(AZUL_CLA)
                          End Sub)

                        page.Content().PaddingVertical(12).Column(
                          Sub(col)
                              col.Spacing(10)
                              col.Item().Background(AZUL_LAV).Padding(10).Column(
                                Sub(c)
                                    c.Item().Text("CLIENTE").FontSize(7.5F).Bold().FontColor(AZUL_MED)
                                    c.Item().Text(d.ClienteNombre).FontSize(12).Bold().FontColor(AZUL_OSC)
                                    c.Item().Text("Clave: " & d.Cliente & "   ·   " & vig).FontSize(8.5F)
                                End Sub)

                              col.Item().Row(
                                Sub(r)
                                    r.Spacing(8)
                                    Tarjeta(r.RelativeItem(), "HORAS CONTRATADAS", FmtH(d.Contratadas), AZUL_OSC)
                                    Tarjeta(r.RelativeItem(), "HORAS UTILIZADAS", FmtH(d.Usadas), AZUL_MED)
                                    Tarjeta(r.RelativeItem(), "SALDO DISPONIBLE", FmtH(d.Restantes), If(d.Restantes <= 0D, ROJO, VERDE))
                                End Sub)

                              col.Item().Border(1).BorderColor(AZUL_CLA).Padding(8).Row(
                                Sub(r)
                                    r.ConstantItem(150).Column(
                                      Sub(c)
                                          c.Item().Text("CONSUMO DE LA PÓLIZA").FontSize(7.5F).Bold().FontColor(AZUL_MED)
                                          c.Item().PaddingTop(4).Width(130).Height(130).Svg(SvgImage.FromText(dona))
                                      End Sub)
                                    r.RelativeItem().PaddingLeft(10).Column(
                                      Sub(c)
                                          c.Item().Text("HORAS UTILIZADAS POR MES").FontSize(7.5F).Bold().FontColor(AZUL_MED)
                                          c.Item().PaddingTop(4).Height(130).Svg(SvgImage.FromText(barras))
                                      End Sub)
                                End Sub)

                              col.Item().Text("MOVIMIENTOS (BITÁCORA DE SERVICIO)").FontSize(7.5F).Bold().FontColor(AZUL_MED)
                              col.Item().Table(
                                Sub(tb)
                                    tb.ColumnsDefinition(
                                      Sub(cd)
                                          cd.ConstantColumn(62)
                                          cd.ConstantColumn(78)
                                          cd.RelativeColumn()
                                          cd.ConstantColumn(58)
                                          cd.ConstantColumn(58)
                                      End Sub)
                                    tb.Header(
                                      Sub(hd)
                                          For Each tit In {"Fecha", "Referencia", "Descripción", "Tiempo", "Saldo"}
                                              hd.Cell().Background(AZUL_OSC).Padding(4).Text(tit).FontColor("#FFFFFF").Bold().FontSize(8.5F)
                                          Next
                                      End Sub)
                                    Dim i = 0
                                    For Each m As DataRow In d.Movimientos.Rows
                                        Dim bg = If(i Mod 2 = 0, "#FFFFFF", AZUL_LAV) : i += 1
                                        Dim horas = Convert.ToDecimal(m("Horas"))
                                        Dim esRecarga = Txt(m, "Tipo") = "RECARGA"
                                        Dim desc = Txt(m, "Descripcion")
                                        ' La fila completa en una sola celda con ShowEntire: no se parte entre hojas
                                        tb.Cell().ColumnSpan(5).ShowEntire().Background(bg).Row(
                                          Sub(fila)
                                              fila.ConstantItem(62).Padding(4).Text(Convert.ToDateTime(m("Fecha")).ToString("dd/MM/yyyy"))
                                              fila.ConstantItem(78).Padding(4).Text(Txt(m, "Referencia")).FontColor(AZUL_MED)
                                              fila.RelativeItem().Padding(4).Column(
                                                Sub(c)
                                                    c.Item().Text(Txt(m, "Concepto")).Bold().FontColor(If(esRecarga, VERDE, AZUL_OSC))
                                                    If desc.Length > 0 Then c.Item().Text(desc).FontSize(8.5F)
                                                End Sub)
                                              fila.ConstantItem(58).Padding(4).AlignRight().Text(If(esRecarga, "+", "") & FmtH(horas)).FontColor(If(esRecarga, VERDE, "#2C3E50"))
                                              fila.ConstantItem(58).Padding(4).AlignRight().Text(FmtH(Convert.ToDecimal(m("Saldo")))).Bold()
                                          End Sub)
                                    Next
                                End Sub)
                              col.Item().Text("El tiempo mostrado es el aplicado a su póliza; las atenciones de cortesía no descuentan horas.").FontSize(8).FontColor(GRIS)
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

        Private Sub Tarjeta(cont As IContainer, titulo As String, valor As String, color As String)
            cont.Border(1).BorderColor(AZUL_CLA).Padding(8).Column(
              Sub(c)
                  c.Item().Text(titulo).FontSize(7).Bold().FontColor(AZUL_MED)
                  c.Item().PaddingTop(2).Text(valor).FontSize(15).Bold().FontColor(color)
              End Sub)
        End Sub

        Public Function GenerarPDF(d As Datos) As String
            Dim archivo = Path.Combine(HDPolizaDocumento.Carpeta(),
                                       String.Format("EstadoCuenta_{0}_{1:yyyyMMdd_HHmm}.pdf", HDPolizaDocumento.ArchivoSeguro(d.ClienteNombre), DateTime.Now))
            Crear(d).GeneratePdf(archivo)
            Return archivo
        End Function

        Public Function Correo(d As Datos) As (Asunto As String, Mensaje As String)
            Dim asunto = String.Format("Estado de cuenta de su póliza de soporte - {0}", d.ClienteNombre)
            Dim msg = "Estimado cliente:" & vbCrLf & vbCrLf &
                      String.Format("Le comparto el estado de cuenta de su póliza de soporte al {0}.", DateTime.Today.ToString("d 'de' MMMM 'de' yyyy", HDPolizaDocumento.Mx)) & vbCrLf & vbCrLf &
                      String.Format("Horas contratadas: {0}" & vbCrLf & "Horas utilizadas: {1}" & vbCrLf & "Saldo disponible: {2}", FmtH(d.Contratadas), FmtH(d.Usadas), FmtH(d.Restantes)) & vbCrLf & vbCrLf &
                      "En el PDF adjunto encontrará el detalle de cada atención con su fecha, descripción, tiempo aplicado y saldo." & vbCrLf & vbCrLf &
                      "Quedo a sus órdenes." & vbCrLf & vbCrLf &
                      "Atentamente," & vbCrLf & HDTickets.Config("PolizaFirma", "Ing. Sergio Carlos Loarca") & vbCrLf &
                      HDTickets.Config("PolizaPuesto", "Consultor Especialista MyBusiness POS")
            Return (asunto, msg)
        End Function

    End Module

End Namespace
