Option Strict On
Option Explicit On
Option Infer On

Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms

Namespace HelpDesk

    ''' <summary>
    ''' Envío de un documento por correo: pregunta a quién se manda y muestra el
    ''' mensaje ya redactado para editarlo. Se envía con el perfil SMTP predeterminado de pólizas.
    ''' </summary>
    Public Class FrmHDEnviarCorreo
        Inherits Form

        Private ReadOnly txtPara As TextBox = Caja()
        Private ReadOnly txtCC As TextBox = Caja()
        Private ReadOnly txtAsunto As TextBox = Caja()
        Private ReadOnly txtMensaje As TextBox = Caja(True)
        Private ReadOnly _adjunto As String

        ''' <summary>Destinatario(s) con los que se envió (después de DialogResult.OK).</summary>
        Public ReadOnly Property EnviadoA As String
            Get
                Return txtPara.Text.Trim()
            End Get
        End Property

        Public Sub New(para As String, asunto As String, mensaje As String, adjunto As String)
            _adjunto = adjunto
            Text = "Enviar por correo - SIL"
            AplicarForm(Me)
            StartPosition = FormStartPosition.CenterParent
            Size = New Size(720, 600)
            MinimumSize = New Size(600, 480)

            txtPara.Text = If(para, "")
            txtCC.Text = HDTickets.Config("CorreoCC")
            txtAsunto.Text = asunto
            txtMensaje.Text = mensaje
            txtMensaje.Dock = DockStyle.Fill
            txtMensaje.Font = New Font("Segoe UI", 10.0F)

            Dim tabla As New TableLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 2, .Padding = New Padding(10, 10, 10, 0)}
            tabla.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 70))
            tabla.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
            For Each par In {Tuple.Create("Para", txtPara), Tuple.Create("CC", txtCC), Tuple.Create("Asunto", txtAsunto)}
                par.Item2.Dock = DockStyle.Fill
                tabla.Controls.Add(Etiqueta(par.Item1))
                tabla.Controls.Add(par.Item2)
            Next
            Dim ayuda = Etiqueta("Varios correos: sepáralos con ;    ·    CC vacío = sin copia")
            ayuda.Margin = New Padding(3, 2, 3, 6)
            tabla.Controls.Add(New Label With {.AutoSize = True})
            tabla.Controls.Add(ayuda)

            Dim lblAdj = Etiqueta("Adjunto: " & If(String.IsNullOrEmpty(adjunto), "(ninguno)", Path.GetFileName(adjunto)))
            lblAdj.Dock = DockStyle.Top
            lblAdj.Padding = New Padding(10, 0, 0, 4)
            lblAdj.ForeColor = SilCeleste
            lblAdj.Cursor = Cursors.Hand
            If Not String.IsNullOrEmpty(adjunto) Then AddHandler lblAdj.Click, Sub() FrmHDVistaPrevia.AbrirArchivo(adjunto)

            Dim cuerpo As New Panel With {.Dock = DockStyle.Fill, .Padding = New Padding(10, 4, 10, 4)}
            cuerpo.Controls.Add(txtMensaje)

            Dim botones As New FlowLayoutPanel With {.Dock = DockStyle.Bottom, .AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Padding = New Padding(8)}
            Dim btnEnviar = Boton("Enviar", True)
            Dim btnCancelar = Boton("Cancelar")
            botones.Controls.Add(btnEnviar)
            botones.Controls.Add(btnCancelar)
            If HDCorreo.AbrirConfiguracion IsNot Nothing Then
                Dim btnCfg = Boton("Configurar correo…")
                AddHandler btnCfg.Click, Sub() HDCorreo.AbrirConfiguracion.Invoke()
                botones.Controls.Add(btnCfg)
            End If

            Controls.Add(cuerpo)
            Controls.Add(lblAdj)
            Controls.Add(tabla)
            Controls.Add(botones)

            AcceptButton = Nothing
            CancelButton = btnCancelar
            AddHandler btnCancelar.Click, Sub() Close()
            AddHandler btnEnviar.Click, Sub() Enviar()
        End Sub

        Private Sub Enviar()
            If txtPara.Text.Trim().Length = 0 OrElse Not txtPara.Text.Contains("@") Then
                MessageBox.Show("Captura el correo del destinatario.", "SIL", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                txtPara.Focus()
                Return
            End If
            Try
                Cursor = Cursors.WaitCursor
                Enabled = False
                HDCorreo.EnviarDocumento(txtPara.Text, txtCC.Text.Trim(), txtAsunto.Text.Trim(), txtMensaje.Text, _adjunto)
                DialogResult = DialogResult.OK
                MessageBox.Show("Correo enviado a " & txtPara.Text.Trim() & ".", "SIL", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Close()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo enviar el correo.", ex)
            Finally
                Enabled = True
                Cursor = Cursors.Default
            End Try
        End Sub

    End Class

End Namespace
