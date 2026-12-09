Option Strict On
Option Explicit On
Option Infer On

Imports System.Data
Imports System.IO
Imports QuestPDF.Fluent
Imports QuestPDF.Helpers
Imports QuestPDF.Infrastructure

Namespace HelpDesk

    ''' <summary>
    ''' PDF del ticket (QuestPDF, licencia Community), mismo estilo que el reporte de pólizas.
    ''' Incluye datos del ticket, historial VISIBLE para el cliente y horas reales.
    ''' Nunca notas internas, precios ni horas de cobro.
    ''' </summary>
    Public Module HDReportePDF

        Private Const AZUL_OSC As String = "#133B5F"
        Private Const AZUL_MED As String = "#226D89"
        Private Const AZUL_CLA As String = "#88BFC9"
        Private Const AZUL_LAV As String = "#EEF5F7"
        Private Const GRIS As String = "#7F8C8D"

        ''' <summary>Logo (PNG/JPG en bytes). En pólizas: HDReportePDF.Logo = Recursos.LogoBytes().</summary>
        Public Property Logo As Byte()

        Public Property CarpetaPDF As String =
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SIL_HelpDesk")

        Private Function FmtHoras(horas As Decimal) As String
            Dim m = CInt(Math.Round(horas * 60D))
            Return String.Format("{0}:{1:00} h", m \ 60, Math.Abs(m Mod 60))
        End Function

        Private Function FmtFecha(f As DateTime?) As String
            Return If(f.HasValue, f.Value.ToString("dd/MM/yyyy HH:mm"), "-")
        End Function

        Private Function TipoLegible(tipo As String) As String
            Select Case tipo
                Case "ALTA" : Return "Apertura"
                Case "ESTATUS" : Return "Estatus"
                Case Else : Return "Seguimiento"
            End Select
        End Function

        ''' <summary>Genera el PDF y regresa la ruta del archivo.</summary>
        Public Function Generar(idTicket As Integer) As String
            QuestPDF.Settings.License = LicenseType.Community

            Dim t = HDTickets.Obtener(idTicket)
            If t Is Nothing Then Throw New InvalidOperationException("El ticket ya no existe.")
            Dim cliente = HDTickets.NombreCliente(t.Cliente)
            Dim estatus = HDTickets.NombreEstatus(t.IdEstatus)
            Dim tecnico = HDTickets.NombreTecnico(t.IdTecnico)
            Dim prioridad = ""
            For Each r As DataRow In HDTickets.Prioridades().Rows
                If Ent(r, "Id") = t.IdPrioridad Then prioridad = Txt(r, "Nombre")
            Next
            Dim hist = HDTickets.SeguimientoVisible(idTicket)

            Directory.CreateDirectory(CarpetaPDF)
            Dim archivo = Path.Combine(CarpetaPDF, String.Format("Ticket_{0}.pdf", t.Folio))
            Dim logoBytes = Logo

            Document.Create(
              Sub(doc)
                  doc.Page(
                    Sub(page)
                        page.Size(PageSizes.Letter)
                        page.Margin(32)
                        page.DefaultTextStyle(Function(x) x.FontSize(9.5F).FontFamily("Segoe UI").FontColor("#2C3E50"))

                        ' ---------- Encabezado ----------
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
                                    r.ConstantItem(170).AlignRight().Column(
                                      Sub(c)
                                          c.Item().AlignRight().Text("REPORTE DE TICKET").FontSize(12).Bold().FontColor(AZUL_OSC)
                                          c.Item().AlignRight().Text("Folio  " & t.Folio).FontColor(AZUL_MED)
                                          c.Item().AlignRight().Text(DateTime.Now.ToString("dd/MM/yyyy")).FontColor(GRIS)
                                      End Sub)
                                End Sub)
                              h.Item().PaddingTop(8).Height(5).Background(AZUL_OSC)
                              h.Item().Height(2).Background(AZUL_CLA)
                          End Sub)

                        ' ---------- Contenido ----------
                        page.Content().PaddingVertical(14).Column(
                          Sub(col)
                              col.Spacing(12)

                              col.Item().Background(AZUL_LAV).Padding(10).Row(
                                Sub(r)
                                    r.RelativeItem().Column(
                                      Sub(c)
                                          c.Item().Text("CLIENTE").FontSize(7.5F).Bold().FontColor(AZUL_MED)
                                          c.Item().Text(cliente).FontSize(12).Bold().FontColor(AZUL_OSC)
                                          c.Item().Text("Clave: " & t.Cliente).FontSize(8.5F)
                                          If t.Contacto.Length > 0 Then c.Item().Text("Contacto: " & t.Contacto).FontSize(8.5F)
                                      End Sub)
                                    r.ConstantItem(170).Column(
                                      Sub(c)
                                          c.Item().Text("ATIENDE").FontSize(7.5F).Bold().FontColor(AZUL_MED)
                                          c.Item().Text(If(tecnico.Length > 0, tecnico, "(sin asignar)")).Bold()
                                      End Sub)
                                End Sub)

                              col.Item().Row(
                                Sub(r)
                                    r.Spacing(8)
                                    Tarjeta(r.RelativeItem(), "ESTATUS", estatus, AZUL_OSC)
                                    Tarjeta(r.RelativeItem(), "PRIORIDAD", prioridad, AZUL_OSC)
                                    Tarjeta(r.RelativeItem(), "ALTA", FmtFecha(t.FechaAlta), AZUL_OSC)
                                    Tarjeta(r.RelativeItem(), "CIERRE", FmtFecha(t.FechaCierre), AZUL_OSC)
                                    Tarjeta(r.RelativeItem(), "HORAS REALES", FmtHoras(t.Horas), AZUL_MED)
                                End Sub)

                              col.Item().Column(
                                Sub(c)
                                    c.Item().Text(t.Titulo.ToUpper()).FontSize(11).Bold().FontColor(AZUL_OSC)
                                    If t.Descripcion.Length > 0 Then
                                        c.Item().PaddingTop(4).BorderLeft(3).BorderColor(AZUL_CLA).PaddingLeft(10).Text(t.Descripcion).LineHeight(1.35F)
                                    End If
                                End Sub)

                              col.Item().Text("HISTORIAL").FontSize(7.5F).Bold().FontColor(AZUL_MED)
                              col.Item().Table(
                                Sub(tb)
                                    tb.ColumnsDefinition(
                                      Sub(cd)
                                          cd.ConstantColumn(88)
                                          cd.ConstantColumn(72)
                                          cd.RelativeColumn()
                                      End Sub)
                                    tb.Header(
                                      Sub(hd)
                                          For Each tit In {"Fecha", "Tipo", "Detalle"}
                                              hd.Cell().Background(AZUL_OSC).Padding(4).Text(tit).FontColor("#FFFFFF").Bold().FontSize(8.5F)
                                          Next
                                      End Sub)
                                    Dim i = 0
                                    For Each hr As DataRow In hist.Rows
                                        Dim bg = If(i Mod 2 = 0, "#FFFFFF", AZUL_LAV) : i += 1
                                        tb.Cell().Background(bg).Padding(4).Text(Convert.ToDateTime(hr("Fecha")).ToString("dd/MM/yy HH:mm"))
                                        tb.Cell().Background(bg).Padding(4).Text(TipoLegible(Txt(hr, "Tipo"))).FontColor(AZUL_MED)
                                        tb.Cell().Background(bg).Padding(4).Text(Txt(hr, "Texto"))
                                    Next
                                End Sub)
                          End Sub)

                        ' ---------- Pie ----------
                        page.Footer().Column(
                          Sub(f)
                              f.Item().Height(1).Background(AZUL_CLA)
                              f.Item().PaddingTop(4).Row(
                                Sub(r)
                                    r.RelativeItem().Text("Ing. Carlos Loarca | MyBusiness POS | Specialist Consultant | WhatsApp: 5514119710").FontSize(7.5F).FontColor(GRIS)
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
              End Sub).GeneratePdf(archivo)

            Return archivo
        End Function

        Private Sub Tarjeta(cont As IContainer, titulo As String, valor As String, color As String)
            cont.Border(1).BorderColor(AZUL_CLA).Padding(8).Column(
              Sub(c)
                  c.Item().Text(titulo).FontSize(7).Bold().FontColor(AZUL_MED)
                  c.Item().PaddingTop(2).Text(If(String.IsNullOrEmpty(valor), "-", valor)).FontSize(11).Bold().FontColor(color)
              End Sub)
        End Sub

    End Module

End Namespace
