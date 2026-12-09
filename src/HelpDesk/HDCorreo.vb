Option Strict On
Option Explicit On
Option Infer On

Imports System.Data
Imports System.Net
Imports System.Text

Namespace HelpDesk

    ''' <summary>
    ''' Envío real de un correo HTML. Lo pone la aplicación anfitriona al arrancar
    ''' (en pólizas: HDCorreo.Enviador = AddressOf CorreoSMTP.EnviarHtml).
    ''' cc vacío = sin copia. adjunto Nothing = sin archivo.
    ''' </summary>
    Public Delegate Sub HDEnviadorCorreo(para As String, cc As String, asunto As String, html As String, adjunto As String)

    ''' <summary>
    ''' Correo al cliente al abrir y al cerrar un ticket.
    ''' Solo incluye folio, título, estatus y el historial VISIBLE para el cliente:
    ''' nunca notas internas, precios ni minutos de cobro.
    ''' </summary>
    Public Module HDCorreo

        Public Property Enviador As HDEnviadorCorreo

        ''' <summary>Abre la configuración del correo saliente (en pólizas: frmConfigSMTP). Nothing = no disponible.</summary>
        Public Property AbrirConfiguracion As Action

        ''' <summary>
        ''' Envía un documento (póliza, estado de cuenta) con el texto del mensaje convertido a HTML con la paleta SIL.
        ''' cc Nothing = la copia del perfil SMTP; "" = sin copia.
        ''' </summary>
        Public Sub EnviarDocumento(para As String, cc As String, asunto As String, mensaje As String, adjunto As String)
            If Enviador Is Nothing Then Throw New InvalidOperationException("El envío de correo no está configurado en esta aplicación (ábrela desde Pólizas SIL).")
            If String.IsNullOrWhiteSpace(para) Then Throw New ArgumentException("Captura el correo del destinatario.")
            Enviador.Invoke(para.Trim(), cc, asunto, HtmlDocumento(asunto, mensaje), adjunto)
        End Sub

        ''' <summary>Cuerpo HTML de un mensaje de texto libre, con encabezado y pie SIL.</summary>
        Public Function HtmlDocumento(titulo As String, mensaje As String) As String
            Dim sb As New StringBuilder()
            sb.Append("<div style='font-family:Segoe UI,Arial,sans-serif;max-width:640px;margin:auto;color:#2C3E50'>")
            sb.Append("<div style='background:#133B5F;color:#fff;padding:16px 20px;border-bottom:4px solid #88BFC9'>")
            sb.Append("<div style='font-size:18px;font-weight:bold'>Soluciones Integrales Loarca</div>")
            sb.AppendFormat("<div style='font-size:12px;color:#88BFC9'>{0}</div></div>", H(titulo))
            sb.AppendFormat("<div style='padding:20px;background:#fff;font-size:14px;line-height:1.5'>{0}", H(mensaje))
            sb.Append("<p style='font-size:12px;color:#7F8C8D;margin-top:18px'>Ing. Carlos Loarca | MyBusiness POS | Specialist Consultant | WhatsApp: 5514119710<br>www.soportemybusiness.com</p>")
            sb.Append("</div></div>")
            Return sb.ToString()
        End Function

        ''' <summary>True si la aplicación tiene con qué enviar correos.</summary>
        Public ReadOnly Property Configurado As Boolean
            Get
                Return Enviador IsNot Nothing
            End Get
        End Property

        ''' <summary>Correo de contacto del ticket; si no hay, el CORREO del cliente en MyBusiness.</summary>
        Public Function Destinatario(t As HDTicket) As String
            If Not String.IsNullOrWhiteSpace(t.ContactoCorreo) Then Return t.ContactoCorreo.Trim()
            Return HDTickets.CorreoCliente(t.Cliente).Trim()
        End Function

        ''' <summary>
        ''' Envía el correo de apertura (cierre = False) o de cierre y lo registra en el seguimiento
        ''' como entrada interna. Regresa el destinatario. Lanza excepción si no se pudo enviar.
        ''' </summary>
        ''' <param name="paraManual">Destinatario en lugar del del ticket (Nothing = el del ticket).</param>
        ''' <param name="ccManual">CC en lugar de SIL_HD_Config.CorreoCC (Nothing = configuración, "" = sin copia).</param>
        Public Function Enviar(idTicket As Integer, cierre As Boolean,
                               Optional adjunto As String = Nothing,
                               Optional paraManual As String = Nothing,
                               Optional ccManual As String = Nothing) As String
            If Enviador Is Nothing Then Throw New InvalidOperationException("El envío de correo no está configurado en esta aplicación.")
            Dim t = HDTickets.Obtener(idTicket)
            If t Is Nothing Then Throw New InvalidOperationException("El ticket ya no existe.")

            Dim para = If(String.IsNullOrWhiteSpace(paraManual), Destinatario(t), paraManual.Trim())
            If para.Length = 0 Then
                Throw New InvalidOperationException("El ticket no tiene correo de contacto y el cliente no tiene CORREO en MyBusiness.")
            End If
            Dim cc = If(ccManual, HDTickets.Config("CorreoCC")).Trim()

            Dim asunto = String.Format("{0} - {1} - {2}", t.Folio, If(cierre, "Ticket cerrado", "Ticket abierto"), t.Titulo)
            Enviador.Invoke(para, cc, asunto, ConstruirHtml(t, cierre), adjunto)

            Dim nota As New StringBuilder()
            nota.Append("Correo de ").Append(If(cierre, "cierre", "apertura")).Append(" enviado a ").Append(para)
            If cc.Length > 0 Then nota.Append(" (CC ").Append(cc).Append(")")
            If Not String.IsNullOrEmpty(adjunto) Then nota.Append(" con PDF adjunto")
            HDTickets.RegistrarInterno(idTicket, "CORREO", nota.ToString())
            Return para
        End Function

        Private Function H(texto As String) As String
            Return WebUtility.HtmlEncode(If(texto, "")).Replace(vbCrLf, "<br>").Replace(vbLf, "<br>")
        End Function

        Private Function TipoLegible(tipo As String) As String
            Select Case tipo
                Case "ALTA" : Return "Apertura"
                Case "ESTATUS" : Return "Estatus"
                Case Else : Return "Seguimiento"
            End Select
        End Function

        ''' <summary>Cuerpo HTML con la paleta SIL. Público para poder revisarlo sin enviar.</summary>
        Public Function ConstruirHtml(t As HDTicket, cierre As Boolean) As String
            Dim cliente = HDTickets.NombreCliente(t.Cliente)
            Dim estatus = HDTickets.NombreEstatus(t.IdEstatus)
            Dim hist = HDTickets.SeguimientoVisible(t.IdTicket)

            Dim filas As New StringBuilder()
            Dim i = 0
            For Each r As DataRow In hist.Rows
                Dim bg = If(i Mod 2 = 0, "#FFFFFF", "#EEF5F7") : i += 1
                filas.AppendFormat("<tr style='background:{0}'><td style='padding:6px 8px;white-space:nowrap;vertical-align:top'>{1:dd/MM/yyyy HH:mm}</td>" &
                                   "<td style='padding:6px 8px;vertical-align:top;color:#226D89'>{2}</td><td style='padding:6px 8px'>{3}</td></tr>",
                                   bg, Convert.ToDateTime(r("Fecha")), TipoLegible(Txt(r, "Tipo")), H(Txt(r, "Texto")))
            Next

            Dim intro = If(cierre,
                "Le informamos que su ticket de soporte ha sido <b>cerrado</b>. Si el problema persiste, responda a este correo citando el folio.",
                "Hemos recibido su solicitud de soporte y abrimos el siguiente ticket. Le mantendremos informado sobre su avance.")

            Dim sb As New StringBuilder()
            sb.Append("<div style='font-family:Segoe UI,Arial,sans-serif;max-width:640px;margin:auto;color:#2C3E50'>")
            sb.Append("<div style='background:#133B5F;color:#fff;padding:16px 20px;border-bottom:4px solid #88BFC9'>")
            sb.Append("<div style='font-size:18px;font-weight:bold'>Soluciones Integrales Loarca</div>")
            sb.AppendFormat("<div style='font-size:12px;color:#88BFC9'>Help Desk · {0}</div></div>", If(cierre, "Ticket cerrado", "Ticket abierto"))
            sb.Append("<div style='padding:20px;background:#fff'>")
            sb.AppendFormat("<p>Estimado(a) <b>{0}</b>:</p><p>{1}</p>", H(cliente), intro)
            sb.Append("<table style='width:100%;border-collapse:collapse;font-size:13px'>")
            sb.AppendFormat("<tr style='background:#EEF5F7'><td style='padding:8px;width:130px'>Folio</td><td style='padding:8px'><b>{0}</b></td></tr>", H(t.Folio))
            sb.AppendFormat("<tr><td style='padding:8px'>Asunto</td><td style='padding:8px'>{0}</td></tr>", H(t.Titulo))
            sb.AppendFormat("<tr style='background:#EEF5F7'><td style='padding:8px'>Estatus</td><td style='padding:8px;color:#226D89;font-weight:bold'>{0}</td></tr>", H(estatus))
            If t.FechaAlta.HasValue Then
                sb.AppendFormat("<tr><td style='padding:8px'>Fecha de alta</td><td style='padding:8px'>{0:dd/MM/yyyy HH:mm}</td></tr>", t.FechaAlta.Value)
            End If
            If cierre AndAlso t.FechaCierre.HasValue Then
                sb.AppendFormat("<tr style='background:#EEF5F7'><td style='padding:8px'>Fecha de cierre</td><td style='padding:8px'>{0:dd/MM/yyyy HH:mm}</td></tr>", t.FechaCierre.Value)
            End If
            sb.Append("</table>")
            If filas.Length > 0 Then
                sb.Append("<div style='margin-top:18px;font-size:12px;font-weight:bold;color:#226D89'>SEGUIMIENTO</div>")
                sb.Append("<table style='width:100%;border-collapse:collapse;font-size:12.5px;margin-top:4px'>")
                sb.Append("<tr style='background:#133B5F;color:#fff'><td style='padding:6px 8px'>Fecha</td><td style='padding:6px 8px'>Tipo</td><td style='padding:6px 8px'>Detalle</td></tr>")
                sb.Append(filas.ToString())
                sb.Append("</table>")
            End If
            sb.Append("<p style='font-size:12px;color:#7F8C8D;margin-top:18px'>Ing. Carlos Loarca | MyBusiness POS | Specialist Consultant | WhatsApp: 5514119710<br>www.soportemybusiness.com</p>")
            sb.Append("</div></div>")
            Return sb.ToString()
        End Function

    End Module

End Namespace
