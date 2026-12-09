Option Strict On
Option Explicit On
Option Infer On

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace HelpDesk

    ''' <summary>
    ''' Póliza nueva: captura los datos del documento, muestra la vista preliminar,
    ''' guarda (folio POL-AAAA-0001), registra las horas en el saldo, genera el PDF
    ''' y pregunta a qué correo se manda con el mensaje ya redactado.
    ''' </summary>
    Public Class FrmHDPolizaDocumento
        Inherits Form

        Private ReadOnly _cliente As String
        Private ReadOnly _idRecargaExistente As Integer?
        Private _dtArticulos As DataTable

        Private ReadOnly dtpFecha As New DateTimePicker With {.Format = DateTimePickerFormat.Long, .Width = 260}
        Private ReadOnly txtLugar As TextBox = Caja()
        Private ReadOnly txtAtn As TextBox = Caja()
        Private ReadOnly txtServicio As TextBox = Caja()
        Private ReadOnly cbArticulo As ComboBox = Combo(False)
        Private ReadOnly numHoras As New NumericUpDown With {.Minimum = 0, .Maximum = 9999, .DecimalPlaces = 2, .Width = 90}
        Private ReadOnly numPrecio As New NumericUpDown With {.Minimum = 0, .Maximum = 99999999, .DecimalPlaces = 2, .Width = 130, .ThousandsSeparator = True}
        Private ReadOnly numIva As New NumericUpDown With {.Minimum = 0, .Maximum = 100, .DecimalPlaces = 2, .Width = 70}
        Private ReadOnly lblTotal As New Label With {.AutoSize = True, .Font = New Font("Segoe UI Semibold", 12.0F)}
        Private ReadOnly txtVigencia As TextBox = Caja(True)
        Private ReadOnly chkRegistrar As CheckBox = Casilla("Registrar estas horas en el saldo del cliente (recarga)")

        ''' <param name="idRecargaExistente">Si las horas ya se agregaron con "Agregar horas", su IdRecarga (no se vuelven a registrar).</param>
        Public Sub New(cliente As String, articulo As String, horas As Decimal, Optional idRecargaExistente As Integer? = Nothing)
            _cliente = cliente
            _idRecargaExistente = idRecargaExistente
            Text = "Póliza nueva - SIL"
            AplicarForm(Me)
            StartPosition = FormStartPosition.CenterParent
            Size = New Size(760, 640)
            MinimumSize = New Size(680, 600)

            Dim d = HDPolizaDocumento.Nueva(cliente, articulo, horas)

            For Each n In {numHoras, numPrecio, numIva}
                n.BackColor = ColEntrada : n.ForeColor = ColTexto
            Next
            txtLugar.Width = 420 : txtAtn.Width = 420 : txtServicio.Width = 420
            txtVigencia.Width = 560 : txtVigencia.Height = 54
            cbArticulo.Width = 330

            Dim enc As New Panel With {.Dock = DockStyle.Top, .Height = 54, .BackColor = SilAzul}
            enc.Controls.Add(New Label With {.Text = "Póliza de Servicio y Soporte Técnico", .Font = FuenteTitulo, .ForeColor = Color.White, .AutoSize = True, .Location = New Point(14, 6)})
            enc.Controls.Add(New Label With {.Text = cliente & "  ·  " & d.ClienteNombre, .ForeColor = SilCeleste, .AutoSize = True, .Location = New Point(16, 32)})

            Dim t As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2, .Padding = New Padding(14, 12, 14, 0), .AutoScroll = True}
            t.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 120))
            t.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
            Agregar(t, "Fecha", dtpFecha)
            Agregar(t, "Lugar", txtLugar)
            Agregar(t, "At'n", txtAtn)
            Agregar(t, "Servicio", txtServicio)
            Agregar(t, "Póliza (artículo)", cbArticulo)
            Agregar(t, "Horas", numHoras)
            Dim filaPrecio As New FlowLayoutPanel With {.AutoSize = True, .Margin = New Padding(0)}
            filaPrecio.Controls.AddRange(New Control() {numPrecio, Etiqueta("+ IVA"), numIva, Etiqueta("%   Total con IVA:"), lblTotal})
            Agregar(t, "Precio sin IVA", filaPrecio)
            Agregar(t, "Vigencia", txtVigencia)
            t.Controls.Add(New Label With {.AutoSize = True})
            t.Controls.Add(chkRegistrar)
            Dim nota = Etiqueta("Horario, tiempo de respuesta, firma y lugar por omisión salen de la configuración (SIL_HD_Config, claves Poliza*).")
            nota.MaximumSize = New Size(560, 0)
            t.Controls.Add(New Label With {.AutoSize = True})
            t.Controls.Add(nota)

            Dim botones As New FlowLayoutPanel With {.Dock = DockStyle.Bottom, .AutoSize = True, .FlowDirection = FlowDirection.RightToLeft, .Padding = New Padding(8)}
            Dim btnGuardar = Boton("Guardar, generar PDF y enviar…", True)
            Dim btnPrevia = Boton("Vista preliminar")
            Dim btnCancelar = Boton("Cancelar")
            botones.Controls.AddRange(New Control() {btnGuardar, btnPrevia, btnCancelar})

            Controls.Add(t)
            Controls.Add(enc)
            Controls.Add(botones)
            CancelButton = btnCancelar

            ' Valores
            dtpFecha.Value = d.Fecha
            txtLugar.Text = d.Lugar
            txtAtn.Text = d.Atencion
            txtServicio.Text = d.Servicio
            numHoras.Value = Math.Min(numHoras.Maximum, Math.Max(0D, d.Horas))
            numPrecio.Value = d.Precio
            numIva.Value = d.IvaPct
            txtVigencia.Text = d.Vigencia
            chkRegistrar.Checked = Not _idRecargaExistente.HasValue
            chkRegistrar.Enabled = Not _idRecargaExistente.HasValue
            If _idRecargaExistente.HasValue Then chkRegistrar.Text = "Las horas ya se registraron con ""Agregar horas"""

            _dtArticulos = HDPoliza.ArticulosPoliza()
            Dim sinArt = _dtArticulos.NewRow()
            sinArt("Id") = "" : sinArt("Nombre") = "(sin artículo)" : sinArt("Descrip") = "" : sinArt("Horas") = 0D
            _dtArticulos.Rows.InsertAt(sinArt, 0)
            cbArticulo.DisplayMember = "Nombre"
            cbArticulo.ValueMember = "Id"
            cbArticulo.DataSource = _dtArticulos
            cbArticulo.SelectedValue = If(articulo, "")
            Totales()

            AddHandler numPrecio.ValueChanged, Sub() Totales()
            AddHandler numIva.ValueChanged, Sub() Totales()
            AddHandler cbArticulo.SelectionChangeCommitted, Sub() ArticuloElegido()
            AddHandler numHoras.ValueChanged, Sub()
                                                  If numPrecio.Value = 0D Then
                                                      Dim p = HDPolizaDocumento.UltimoPrecio(Convert.ToString(cbArticulo.SelectedValue), numHoras.Value)
                                                      If p > 0D Then numPrecio.Value = p
                                                  End If
                                              End Sub
            AddHandler btnCancelar.Click, Sub() Close()
            AddHandler btnPrevia.Click, Sub() VistaPrevia()
            AddHandler btnGuardar.Click, Sub() GuardarYEnviar()
        End Sub

        Private Shared Sub Agregar(t As TableLayoutPanel, etiquetaTexto As String, c As Control)
            t.Controls.Add(Etiqueta(etiquetaTexto))
            c.Margin = New Padding(3, 4, 3, 4)
            t.Controls.Add(c)
        End Sub

        Private Sub ArticuloElegido()
            Dim drv = TryCast(cbArticulo.SelectedItem, DataRowView)
            If drv Is Nothing Then Return
            Dim h = If(drv("Horas") Is DBNull.Value, 0D, Convert.ToDecimal(drv("Horas")))
            If h > 0D Then numHoras.Value = Math.Min(numHoras.Maximum, h)
            Dim p = HDPolizaDocumento.UltimoPrecio(Convert.ToString(cbArticulo.SelectedValue), numHoras.Value)
            If p > 0D Then numPrecio.Value = p
        End Sub

        Private Sub Totales()
            Dim d = Leer()
            lblTotal.Text = HDPolizaDocumento.Dinero(d.Total)
            lblTotal.ForeColor = SilCeleste
        End Sub

        Private Function Leer() As HDPolizaDoc
            Return New HDPolizaDoc With {
                .Cliente = _cliente,
                .ClienteNombre = HDTickets.NombreCliente(_cliente),
                .Fecha = dtpFecha.Value.Date,
                .Lugar = txtLugar.Text.Trim(),
                .Atencion = txtAtn.Text.Trim(),
                .Servicio = txtServicio.Text.Trim(),
                .Articulo = Convert.ToString(cbArticulo.SelectedValue),
                .Horas = numHoras.Value,
                .Precio = numPrecio.Value,
                .IvaPct = numIva.Value,
                .Vigencia = txtVigencia.Text.Trim(),
                .IdRecarga = _idRecargaExistente
            }
        End Function

        Private Sub VistaPrevia()
            Using f As New FrmHDVistaPrevia("Póliza (borrador)", HDPolizaDocumento.Crear(Leer()), Nothing, Nothing)
                f.ShowDialog(Me)
            End Using
        End Sub

        Private Sub GuardarYEnviar()
            Dim d = Leer()
            If d.Horas <= 0D Then
                MessageBox.Show("Captura las horas de la póliza.", "SIL", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If d.Precio = 0D AndAlso MessageBox.Show("La póliza va sin precio ($0.00). ¿Continuar?", "SIL", MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return
            Dim archivo As String
            Try
                Cursor = Cursors.WaitCursor
                HDPolizaDocumento.Guardar(d, chkRegistrar.Checked AndAlso chkRegistrar.Enabled)
                archivo = HDPolizaDocumento.GenerarPDF(d)
            Catch ex As Exception
                Cursor = Cursors.Default
                FrmHDTickets.MostrarError("No se pudo guardar la póliza.", ex)
                Return
            End Try
            Cursor = Cursors.Default
            DialogResult = DialogResult.OK

            Dim enviar As Action = Sub() EnviarPoliza(d, archivo)
            Using f As New FrmHDVistaPrevia("Póliza " & d.Folio, HDPolizaDocumento.Crear(d), archivo, enviar)
                AddHandler f.Shown, Sub(s, e) EnviarPoliza(d, archivo, f)
                f.ShowDialog(Me)
            End Using
            Close()
        End Sub

        ''' <summary>Pregunta a quién se manda la póliza, con el correo ya redactado.</summary>
        Public Shared Sub EnviarPoliza(d As HDPolizaDoc, archivo As String, Optional dueno As IWin32Window = Nothing)
            Dim correo = HDPolizaDocumento.CorreoPoliza(d)
            Using f As New FrmHDEnviarCorreo(HDTickets.CorreoCliente(d.Cliente).Trim(), correo.Asunto, correo.Mensaje, archivo)
                If f.ShowDialog(dueno) = DialogResult.OK Then HDPolizaDocumento.MarcarEnviado(d.IdDocumento, f.EnviadoA)
            End Using
        End Sub

    End Class

End Namespace
