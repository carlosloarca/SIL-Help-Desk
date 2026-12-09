Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Data
Imports System.Diagnostics
Imports System.Drawing
Imports System.Windows.Forms

Namespace HelpDesk

''' <summary>Alta, edición y seguimiento de un ticket.</summary>
Public Class FrmHDTicket
    Inherits Form

    Private _idTicket As Integer?
    Private _ticket As HDTicket
    Private _dtClientes As DataTable

    ' Encabezado
    Private ReadOnly lblFolio As New Label()
    Private ReadOnly lblFechas As New Label()

    ' Datos
    Private ReadOnly cbCliente As ComboBox = Combo(True)
    Private ReadOnly txtContacto As TextBox = Caja()
    Private ReadOnly txtCorreo As TextBox = Caja()
    Private ReadOnly txtTelefono As TextBox = Caja()
    Private ReadOnly cbCanal As ComboBox = Combo()
    Private ReadOnly cbCategoria As ComboBox = Combo()
    Private ReadOnly cbPrioridad As ComboBox = Combo()
    Private ReadOnly cbEstatus As ComboBox = Combo()
    Private ReadOnly cbTecnico As ComboBox = Combo()
    Private ReadOnly txtTitulo As TextBox = Caja()
    Private ReadOnly txtDescripcion As TextBox = Caja(True)

    Private ReadOnly btnGuardar As Button = Boton("Guardar", True)
    Private ReadOnly btnCerrarTicket As Button = Boton("Cerrar ticket")
    Private ReadOnly btnReabrir As Button = Boton("Reabrir")
    Private ReadOnly btnSalir As Button = Boton("Salir")
    Private ReadOnly btnPdf As Button = Boton("PDF")
    Private ReadOnly chkCorreo As CheckBox = Casilla("Enviar correo al cliente")
    Private ReadOnly chkAdjuntar As CheckBox = Casilla("Adjuntar PDF al correo de cierre")

    ' Seguimiento
    Private ReadOnly gridSeg As New DataGridView()
    Private ReadOnly txtNota As TextBox = Caja(True)
    Private ReadOnly chkVisible As CheckBox = Casilla("Visible para el cliente")
    Private ReadOnly btnAgregarNota As Button = Boton("Agregar nota", True)
    Private ReadOnly grpSeguimiento As New Panel()

    Public Sub New(idTicket As Integer?)
        _idTicket = idTicket
        Text = If(idTicket.HasValue, "Ticket", "Nuevo ticket") & " - SIL Help Desk"
        AplicarForm(Me)
        StartPosition = FormStartPosition.CenterParent
        Size = New Size(1060, 820)
        MinimumSize = New Size(900, 680)
        KeyPreview = True
        ConstruirPantalla()
    End Sub

    Private Sub ConstruirPantalla()
        ' ===== Seguimiento (Fill) =====
        grpSeguimiento.Dock = DockStyle.Fill
        grpSeguimiento.Padding = New Padding(12, 4, 12, 12)

        gridSeg.Dock = DockStyle.Fill
        EstilizarGrid(gridSeg)
        gridSeg.AutoGenerateColumns = False
        gridSeg.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        gridSeg.Columns.Add(ColumnaTexto("Fecha", "Fecha", 120, "dd/MM/yyyy HH:mm"))
        gridSeg.Columns.Add(ColumnaTexto("Tipo", "Tipo", 90))
        gridSeg.Columns.Add(ColumnaTexto("Tecnico", "Técnico", 110))
        gridSeg.Columns.Add(ColumnaTexto("Visibilidad", "Visibilidad", 95))
        Dim cTexto = ColumnaTexto("Texto", "Nota", 400)
        cTexto.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
        cTexto.DefaultCellStyle.WrapMode = DataGridViewTriState.True
        gridSeg.Columns.Add(cTexto)
        For Each c As DataGridViewColumn In gridSeg.Columns
            c.SortMode = DataGridViewColumnSortMode.NotSortable
        Next

        Dim panelNota As New TableLayoutPanel With {
            .Dock = DockStyle.Bottom, .Height = 96, .ColumnCount = 2, .RowCount = 2,
            .Padding = New Padding(0, 6, 0, 0)
        }
        panelNota.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        panelNota.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 190))
        panelNota.RowStyles.Add(New RowStyle(SizeType.Percent, 50))
        panelNota.RowStyles.Add(New RowStyle(SizeType.Percent, 50))
        txtNota.Dock = DockStyle.Fill
        panelNota.Controls.Add(txtNota, 0, 0)
        panelNota.SetRowSpan(txtNota, 2)
        chkVisible.Anchor = AnchorStyles.Left
        panelNota.Controls.Add(chkVisible, 1, 0)
        btnAgregarNota.Anchor = AnchorStyles.Left Or AnchorStyles.Top
        panelNota.Controls.Add(btnAgregarNota, 1, 1)

        Dim lblSeg = Etiqueta("SEGUIMIENTO  (las notas internas se muestran en ámbar y nunca se envían al cliente)")
        lblSeg.Dock = DockStyle.Top
        lblSeg.Font = FuenteNegrita
        lblSeg.ForeColor = SilCeleste

        grpSeguimiento.Controls.Add(gridSeg)
        grpSeguimiento.Controls.Add(panelNota)
        grpSeguimiento.Controls.Add(lblSeg)
        Controls.Add(grpSeguimiento)

        ' ===== Botones (Top, debajo de los datos) =====
        Dim barra As New FlowLayoutPanel With {
            .Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(8, 0, 8, 4),
            .FlowDirection = FlowDirection.RightToLeft
        }
        chkCorreo.Checked = True
        chkAdjuntar.Checked = True
        chkCorreo.Margin = New Padding(12, 9, 4, 4)
        chkAdjuntar.Margin = New Padding(12, 9, 4, 4)
        ' Sin enviador (proyecto de prueba independiente) no se ofrecen las casillas de correo
        chkCorreo.Visible = HDCorreo.Configurado
        chkAdjuntar.Visible = HDCorreo.Configurado
        AddHandler chkCorreo.CheckedChanged, Sub() chkAdjuntar.Enabled = chkCorreo.Checked
        barra.Controls.AddRange(New Control() {btnSalir, btnGuardar, btnCerrarTicket, btnReabrir, btnPdf, chkAdjuntar, chkCorreo})
        Controls.Add(barra)

        ' ===== Datos (Top) =====
        Dim t As New TableLayoutPanel With {
            .Dock = DockStyle.Top, .AutoSize = True, .ColumnCount = 4,
            .Padding = New Padding(12, 8, 12, 4), .BackColor = ColPanel
        }
        t.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 105))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 105))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))

        Dim fila = 0
        Agregar(t, fila, "Cliente *", cbCliente, Nothing, Nothing, True) : fila += 1
        Agregar(t, fila, "Contacto", txtContacto, "Correo contacto", txtCorreo) : fila += 1
        Agregar(t, fila, "Teléfono", txtTelefono, "Canal *", cbCanal) : fila += 1
        Agregar(t, fila, "Categoría *", cbCategoria, "Prioridad *", cbPrioridad) : fila += 1
        Agregar(t, fila, "Estatus", cbEstatus, "Técnico", cbTecnico) : fila += 1
        Agregar(t, fila, "Título *", txtTitulo, Nothing, Nothing, True) : fila += 1
        txtDescripcion.Height = 90
        Agregar(t, fila, "Descripción", txtDescripcion, Nothing, Nothing, True) : fila += 1
        t.RowCount = fila
        Controls.Add(t)

        ' ===== Encabezado (Top) =====
        Dim enc As New Panel With {.Dock = DockStyle.Top, .Height = 64, .BackColor = SilAzul}
        lblFolio.Font = FuenteTitulo
        lblFolio.ForeColor = Color.White
        lblFolio.AutoSize = True
        lblFolio.Location = New Point(14, 8)
        lblFechas.ForeColor = SilCeleste
        lblFechas.AutoSize = True
        lblFechas.Location = New Point(16, 38)
        enc.Controls.Add(lblFolio)
        enc.Controls.Add(lblFechas)
        Controls.Add(enc)

        ' ===== Eventos =====
        AddHandler Load, AddressOf AlCargar
        AddHandler btnGuardar.Click, Sub() Guardar()
        AddHandler btnCerrarTicket.Click, Sub() CerrarTicket()
        AddHandler btnReabrir.Click, Sub() Reabrir()
        AddHandler btnSalir.Click, Sub() Close()
        AddHandler btnPdf.Click, Sub() AbrirPdf()
        AddHandler btnAgregarNota.Click, Sub() AgregarNota()
        AddHandler gridSeg.DataBindingComplete, AddressOf PintarSeguimiento
        AddHandler cbCliente.SelectionChangeCommitted, AddressOf ClienteElegido
        AddHandler KeyDown, AddressOf Atajos
    End Sub

    Private Shared Sub Agregar(t As TableLayoutPanel, fila As Integer, etq1 As String, c1 As Control,
                               etq2 As String, c2 As Control, Optional ancho As Boolean = False)
        Dim tb = TryCast(c1, TextBox)
        If tb IsNot Nothing AndAlso tb.Multiline Then
            c1.Anchor = AnchorStyles.Left Or AnchorStyles.Right Or AnchorStyles.Top
        Else
            c1.Dock = DockStyle.Fill
        End If
        c1.Margin = New Padding(3, 4, 12, 4)
        t.Controls.Add(Etiqueta(etq1), 0, fila)
        t.Controls.Add(c1, 1, fila)
        If ancho Then
            t.SetColumnSpan(c1, 3)
        ElseIf c2 IsNot Nothing Then
            c2.Dock = DockStyle.Fill
            c2.Margin = New Padding(3, 4, 3, 4)
            t.Controls.Add(Etiqueta(etq2), 2, fila)
            t.Controls.Add(c2, 3, fila)
        End If
    End Sub

    Private Sub AlCargar(sender As Object, e As EventArgs)
        Try
            _dtClientes = HDTickets.Clientes()
            cbCliente.DisplayMember = "Nombre"
            cbCliente.ValueMember = "Id"
            cbCliente.DataSource = _dtClientes
            cbCliente.AutoCompleteMode = AutoCompleteMode.SuggestAppend
            cbCliente.AutoCompleteSource = AutoCompleteSource.ListItems
            cbCliente.SelectedIndex = -1

            LlenarCombo(cbCanal, HDTickets.Canales())
            LlenarCombo(cbCategoria, HDTickets.Categorias())
            LlenarCombo(cbPrioridad, HDTickets.Prioridades())
            LlenarCombo(cbEstatus, HDTickets.Estatus())
            LlenarCombo(cbTecnico, HDTickets.Tecnicos(), "(Sin asignar)")

            If _idTicket.HasValue Then
                CargarTicket()
            Else
                _ticket = New HDTicket()
                Seleccionar(cbPrioridad, 2)
                Seleccionar(cbEstatus, HDTickets.ESTATUS_ABIERTO)
                cbEstatus.Enabled = False
                If HDSesion.IdTecnicoActual.HasValue Then Seleccionar(cbTecnico, HDSesion.IdTecnicoActual.Value)
                lblFolio.Text = "Nuevo ticket"
                lblFechas.Text = "El folio HD-AAAA-#### se asigna al guardar."
                ModoEdicion(False)
                cbCliente.Select()
            End If
        Catch ex As Exception
            FrmHDTickets.MostrarError("No se pudo cargar el ticket.", ex)
            Close()
        End Try
    End Sub

    Private Sub CargarTicket()
        _ticket = HDTickets.Obtener(_idTicket.Value)
        If _ticket Is Nothing Then Throw New InvalidOperationException("El ticket ya no existe.")
        Dim tk = _ticket
        cbCliente.SelectedValue = tk.Cliente
        If cbCliente.SelectedIndex < 0 Then cbCliente.Text = tk.Cliente
        txtContacto.Text = tk.Contacto
        txtCorreo.Text = tk.ContactoCorreo
        txtTelefono.Text = tk.ContactoTelefono
        Seleccionar(cbCanal, tk.IdCanal)
        Seleccionar(cbCategoria, tk.IdCategoria)
        Seleccionar(cbPrioridad, tk.IdPrioridad)
        Seleccionar(cbEstatus, tk.IdEstatus)
        cbEstatus.Enabled = True
        If tk.IdTecnico.HasValue Then Seleccionar(cbTecnico, tk.IdTecnico.Value) Else Seleccionar(cbTecnico, Nothing)
        txtTitulo.Text = tk.Titulo
        txtDescripcion.Text = tk.Descripcion

        Text = tk.Folio & " - SIL Help Desk"
        lblFolio.Text = tk.Folio & "   ·   " & Convert.ToString(cbEstatus.Text)
        lblFechas.Text = String.Format("Alta: {0}     Primera respuesta: {1}     Cierre: {2}     Horas reales: {3:0.00}     Horas cobro: {4:0.00}",
                                       FormatoFecha(tk.FechaAlta), FormatoFecha(tk.FechaPrimeraRespuesta),
                                       FormatoFecha(tk.FechaCierre), tk.Horas, tk.HorasCobro)
        ModoEdicion(True)
        CargarSeguimiento()
    End Sub

    Private Shared Function FormatoFecha(f As DateTime?) As String
        If Not f.HasValue Then Return "-"
        Return f.Value.ToString("dd/MM/yyyy HH:mm")
    End Function

    Private Sub ModoEdicion(existe As Boolean)
        Dim cerrado = existe AndAlso _ticket IsNot Nothing AndAlso _ticket.IdEstatus = HDTickets.ESTATUS_CERRADO
        btnCerrarTicket.Visible = existe AndAlso Not cerrado
        btnReabrir.Visible = cerrado
        btnPdf.Visible = existe
        grpSeguimiento.Enabled = existe
        If Not existe Then gridSeg.DataSource = Nothing
    End Sub

    Private Sub CargarSeguimiento()
        Dim dt = HDTickets.Seguimiento(_ticket.IdTicket)
        dt.Columns.Add("Visibilidad", GetType(String))
        For Each r As DataRow In dt.Rows
            r("Visibilidad") = If(Convert.ToBoolean(r("VisibleCliente")), "Cliente", "Interna")
        Next
        gridSeg.DataSource = dt
        Try
            If gridSeg.Rows.Count > 0 Then gridSeg.FirstDisplayedScrollingRowIndex = gridSeg.Rows.Count - 1
        Catch ex As InvalidOperationException
            ' La rejilla aún no tiene área visible; no es crítico.
        End Try
    End Sub

    Private Sub PintarSeguimiento(sender As Object, e As EventArgs)
        For Each row As DataGridViewRow In gridSeg.Rows
            Dim drv = TryCast(row.DataBoundItem, DataRowView)
            If drv Is Nothing Then Continue For
            Dim visible = Convert.ToBoolean(drv("VisibleCliente"))
            Dim tipo = Convert.ToString(drv("Tipo"))
            If Not visible Then
                row.DefaultCellStyle.BackColor = ColInterna
                row.DefaultCellStyle.ForeColor = ColorTranslator.FromHtml("#F3D98B")
            ElseIf tipo <> "NOTA" Then
                row.DefaultCellStyle.ForeColor = SilCeleste
            End If
        Next
    End Sub

    Private Sub ClienteElegido(sender As Object, e As EventArgs)
        Dim drv = TryCast(cbCliente.SelectedItem, DataRowView)
        If drv Is Nothing Then Return
        If String.IsNullOrWhiteSpace(txtCorreo.Text) Then txtCorreo.Text = Convert.ToString(drv("Correo"))
    End Sub

    ''' <summary>Devuelve la clave CLIENTE elegida o tecleada (valida que exista en clients).</summary>
    Private Function ClienteSeleccionado() As String
        Dim v = cbCliente.SelectedValue
        If v IsNot Nothing AndAlso v IsNot DBNull.Value AndAlso cbCliente.SelectedIndex >= 0 Then Return Convert.ToString(v)
        Dim tecleado = cbCliente.Text.Trim()
        If tecleado.Length = 0 OrElse _dtClientes Is Nothing Then Return Nothing
        For Each r As DataRow In _dtClientes.Rows
            If String.Equals(Txt(r, "Id"), tecleado, StringComparison.OrdinalIgnoreCase) OrElse
               String.Equals(Txt(r, "Nombre"), tecleado, StringComparison.OrdinalIgnoreCase) Then
                Return Txt(r, "Id")
            End If
        Next
        Return Nothing
    End Function

    Private Function Validar() As Boolean
        Dim errores As New List(Of String)()
        If ClienteSeleccionado() Is Nothing Then errores.Add("Elige un cliente de la lista.")
        If Not ValorEntero(cbCanal).HasValue Then errores.Add("Elige el canal.")
        If Not ValorEntero(cbCategoria).HasValue Then errores.Add("Elige la categoría.")
        If Not ValorEntero(cbPrioridad).HasValue Then errores.Add("Elige la prioridad.")
        If txtTitulo.Text.Trim().Length = 0 Then errores.Add("Captura el título.")
        If txtTitulo.Text.Trim().Length > 150 Then errores.Add("El título admite máximo 150 caracteres.")
        If errores.Count = 0 Then Return True
        MessageBox.Show(String.Join(Environment.NewLine, errores), "Faltan datos", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        Return False
    End Function

    Private Sub Guardar()
        If Not Validar() Then Return
        Try
            Dim tk = _ticket
            Dim estatusAnterior = tk.IdEstatus
            tk.Cliente = ClienteSeleccionado()
            tk.Contacto = txtContacto.Text.Trim()
            tk.ContactoCorreo = txtCorreo.Text.Trim()
            tk.ContactoTelefono = txtTelefono.Text.Trim()
            tk.IdCanal = ValorEntero(cbCanal).Value
            tk.IdCategoria = ValorEntero(cbCategoria).Value
            tk.IdPrioridad = ValorEntero(cbPrioridad).Value
            tk.IdEstatus = If(ValorEntero(cbEstatus), HDTickets.ESTATUS_ABIERTO)
            tk.IdTecnico = ValorEntero(cbTecnico)
            tk.Titulo = txtTitulo.Text.Trim()
            tk.Descripcion = txtDescripcion.Text.Trim()

            If _idTicket.HasValue Then
                HDTickets.Actualizar(tk)
                CargarTicket()
                ' Cambio a Cerrado desde el combo de estatus: correo de cierre
                If tk.IdEstatus = HDTickets.ESTATUS_CERRADO AndAlso estatusAnterior <> HDTickets.ESTATUS_CERRADO Then
                    EnviarCorreo(True)
                End If
            Else
                _idTicket = HDTickets.Insertar(tk)
                MessageBox.Show("Ticket creado con folio " & tk.Folio, "SIL Help Desk", MessageBoxButtons.OK, MessageBoxIcon.Information)
                CargarTicket()
                EnviarCorreo(False)
            End If
        Catch ex As Exception
            FrmHDTickets.MostrarError("No se pudo guardar el ticket.", ex)
        End Try
    End Sub

    ''' <summary>
    ''' Correo de apertura o cierre si la casilla está marcada. Nunca bloquea:
    ''' si falla, avisa y deja constancia interna en el seguimiento.
    ''' </summary>
    Private Sub EnviarCorreo(cierre As Boolean)
        If Not HDCorreo.Configurado OrElse Not chkCorreo.Checked OrElse Not _idTicket.HasValue Then Return
        Dim id = _idTicket.Value
        Try
            Cursor = Cursors.WaitCursor
            Dim adjunto As String = Nothing
            If cierre AndAlso chkAdjuntar.Checked Then adjunto = HDReportePDF.Generar(id)
            Dim para = HDCorreo.Enviar(id, cierre, adjunto)
            CargarTicket()
        Catch ex As Exception
            Try
                HDTickets.RegistrarInterno(id, "CORREO", "No se pudo enviar el correo de " & If(cierre, "cierre", "apertura") & ": " &
                                           If(ex.Message.Length > 400, ex.Message.Substring(0, 400), ex.Message))
                CargarTicket()
            Catch
                ' Si tampoco se puede registrar, basta con el aviso.
            End Try
            MessageBox.Show("El ticket se guardó, pero no se pudo enviar el correo al cliente." & Environment.NewLine & Environment.NewLine & ex.Message,
                            "SIL Help Desk", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        Finally
            Cursor = Cursors.Default
        End Try
    End Sub

    Private Sub AbrirPdf()
        If Not _idTicket.HasValue Then Return
        Try
            Cursor = Cursors.WaitCursor
            Dim archivo = HDReportePDF.Generar(_idTicket.Value)
            Process.Start(New ProcessStartInfo(archivo) With {.UseShellExecute = True})
        Catch ex As Exception
            FrmHDTickets.MostrarError("No se pudo generar el PDF.", ex)
        Finally
            Cursor = Cursors.Default
        End Try
    End Sub

    Private Sub AgregarNota()
        If Not _idTicket.HasValue Then Return
        Dim texto = txtNota.Text.Trim()
        If texto.Length = 0 Then
            txtNota.Select()
            Return
        End If
        Try
            HDTickets.AgregarNota(_idTicket.Value, texto, chkVisible.Checked)
            txtNota.Clear()
            chkVisible.Checked = False
            CargarTicket()
        Catch ex As Exception
            FrmHDTickets.MostrarError("No se pudo agregar la nota.", ex)
        End Try
    End Sub

    Private Sub CerrarTicket()
        If Not _idTicket.HasValue Then Return
        Dim msg = "¿Cerrar el ticket " & _ticket.Folio & "?"
        If txtNota.Text.Trim().Length > 0 Then msg &= Environment.NewLine & "La nota capturada se agregará antes de cerrar."
        If MessageBox.Show(msg, "Cerrar ticket", MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return
        Try
            If txtNota.Text.Trim().Length > 0 Then
                HDTickets.AgregarNota(_idTicket.Value, txtNota.Text.Trim(), chkVisible.Checked)
                txtNota.Clear()
            End If
            HDTickets.CambiarEstatus(_idTicket.Value, HDTickets.ESTATUS_CERRADO)
            CargarTicket()
            EnviarCorreo(True)
        Catch ex As Exception
            FrmHDTickets.MostrarError("No se pudo cerrar el ticket.", ex)
        End Try
    End Sub

    Private Sub Reabrir()
        If Not _idTicket.HasValue Then Return
        Try
            HDTickets.CambiarEstatus(_idTicket.Value, 2) ' En proceso
            CargarTicket()
        Catch ex As Exception
            FrmHDTickets.MostrarError("No se pudo reabrir el ticket.", ex)
        End Try
    End Sub

    Private Sub Atajos(sender As Object, e As KeyEventArgs)
        If e.Control AndAlso e.KeyCode = Keys.S Then
            e.SuppressKeyPress = True
            Guardar()
        ElseIf e.Control AndAlso e.KeyCode = Keys.Enter AndAlso txtNota.Focused Then
            e.SuppressKeyPress = True
            AgregarNota()
        ElseIf e.KeyCode = Keys.Escape Then
            Close()
        End If
    End Sub

End Class

End Namespace
