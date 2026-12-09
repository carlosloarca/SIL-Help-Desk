Option Strict On
Option Explicit On
Option Infer On

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace HelpDesk

    ''' <summary>
    ''' "Póliza y portal del cliente": con póliza sí/no, vigencia, renovable, horas
    ''' (contratadas = recargas de pólizas, usadas = minutos de cobro), horas por ticket
    ''' y correos con acceso al portal. Los precios solo aparecen en la póliza formal (PDF).
    ''' </summary>
    Public Class FrmHDPolizaCliente
        Inherits Form

        Private _cliente As String
        Private _dtClientes As DataTable
        Private _cargando As Boolean

        Private ReadOnly lblCliente As New Label()
        Private ReadOnly cbCliente As ComboBox = Combo(True)

        ' Póliza
        Private ReadOnly chkConPoliza As CheckBox = Casilla("Cliente con póliza de soporte")
        Private ReadOnly cbArticulo As ComboBox = Combo(False)
        Private ReadOnly lblArticuloHoras As New Label()
        Private _dtArticulos As DataTable
        Private ReadOnly dtpIni As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .ShowCheckBox = True, .Width = 130}
        Private ReadOnly dtpFin As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .ShowCheckBox = True, .Width = 130}
        Private ReadOnly chkRenovable As CheckBox = Casilla("Renovable")
        Private ReadOnly txtNotas As TextBox = Caja()
        Private ReadOnly btnGuardar As Button = Boton("Guardar póliza", True)

        ' Horas
        Private ReadOnly lblContratadas As New Label()
        Private ReadOnly lblUsadas As New Label()
        Private ReadOnly lblRestantes As New Label()
        Private ReadOnly lblVigente As New Label()
        Private ReadOnly numHoras As New NumericUpDown With {.Minimum = -999, .Maximum = 999, .DecimalPlaces = 2, .Value = 10, .Width = 80}
        Private ReadOnly dtpRecarga As New DateTimePicker With {.Format = DateTimePickerFormat.Short, .Width = 110}
        Private ReadOnly txtFolio As TextBox = Caja()
        Private ReadOnly btnAgregarHoras As Button = Boton("Agregar horas")
        Private ReadOnly gridRecargas As New DataGridView()
        Private ReadOnly gridTickets As New DataGridView()

        ' Portal
        Private ReadOnly gridUsuarios As New DataGridView()
        Private ReadOnly txtCorreo As TextBox = Caja()
        Private ReadOnly txtNombre As TextBox = Caja()
        Private ReadOnly btnAgregarUsuario As Button = Boton("Agregar correo")
        Private ReadOnly btnActivo As Button = Boton("Activar / desactivar")
        Private ReadOnly btnInvitar As Button = Boton("Enviar invitación")

        ' Pólizas formales (PDF), estado de cuenta y correo
        Private ReadOnly btnPolizaNueva As Button = Boton("Póliza nueva (PDF)…", True)
        Private ReadOnly btnEstadoCuenta As Button = Boton("Estado de cuenta…")
        Private ReadOnly btnConfigCorreo As Button = Boton("Configurar correo…")
        Private ReadOnly gridDocumentos As New DataGridView()
        Private ReadOnly tip As New ToolTip()

        Public Sub New(Optional cliente As String = Nothing)
            _cliente = cliente
            Text = "Póliza y portal del cliente - SIL"
            AplicarForm(Me)
            StartPosition = FormStartPosition.CenterScreen
            Size = New Size(1180, 780)
            MinimumSize = New Size(1000, 660)
            KeyPreview = True
            ConstruirPantalla()
        End Sub

        Private Shared Function Titulo(texto As String) As Label
            Dim l = Etiqueta(texto)
            l.Font = FuenteNegrita
            l.ForeColor = SilCeleste
            l.Dock = DockStyle.Top
            l.Margin = New Padding(3, 10, 3, 4)
            Return l
        End Function

        Private Shared Function Fila(ParamArray controles() As Control) As FlowLayoutPanel
            Dim f As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .WrapContents = True, .Margin = New Padding(0)}
            f.Controls.AddRange(controles)
            Return f
        End Function

        Private Shared Function Tarjeta(lbl As Label, titulo As String) As Panel
            Dim p As New Panel With {.Width = 150, .Height = 62, .BackColor = ColEntrada, .Margin = New Padding(3, 3, 8, 3)}
            Dim t = Etiqueta(titulo)
            t.Location = New Point(8, 6)
            t.Margin = New Padding(0)
            lbl.Font = New Font("Segoe UI Semibold", 16.0F)
            lbl.ForeColor = Color.White
            lbl.AutoSize = True
            lbl.Location = New Point(6, 24)
            p.Controls.Add(t)
            p.Controls.Add(lbl)
            Return p
        End Function

        Private Shared Sub PrepararGrid(g As DataGridView, alto As Integer)
            EstilizarGrid(g)
            g.AutoGenerateColumns = False
            g.Dock = DockStyle.Top
            g.Height = alto
        End Sub

        Private Sub ConstruirPantalla()
            ' ===== Columnas =====
            Dim cuerpo As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2, .RowCount = 1, .Padding = New Padding(8)}
            cuerpo.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
            cuerpo.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
            Dim izq As New Panel With {.Dock = DockStyle.Fill, .AutoScroll = True, .Padding = New Padding(6)}
            Dim der As New Panel With {.Dock = DockStyle.Fill, .AutoScroll = True, .Padding = New Padding(6)}
            cuerpo.Controls.Add(izq, 0, 0)
            cuerpo.Controls.Add(der, 1, 0)

            ' --- Izquierda: póliza, horas, recargas (se agregan al revés por Dock = Top) ---
            PrepararGrid(gridRecargas, 170)
            gridRecargas.Columns.Add(ColumnaTexto("Fecha", "Fecha", 100, "dd/MM/yyyy"))
            gridRecargas.Columns.Add(ColumnaTexto("Horas", "Horas", 80, "0.00", DataGridViewContentAlignment.MiddleRight))
            Dim cFolio = ColumnaTexto("Folio", "Folio / referencia", 160)
            cFolio.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            gridRecargas.Columns.Add(cFolio)

            txtFolio.Width = 140
            dtpRecarga.Value = DateTime.Today
            numHoras.BackColor = ColEntrada : numHoras.ForeColor = ColTexto
            Dim filaRecarga = Fila(Etiqueta("Horas"), numHoras, Etiqueta("Fecha"), dtpRecarga, Etiqueta("Folio"), txtFolio, btnAgregarHoras)

            lblVigente.AutoSize = True
            lblVigente.Margin = New Padding(3, 6, 3, 3)
            Dim filaTarjetas = Fila(Tarjeta(lblContratadas, "CONTRATADAS"), Tarjeta(lblUsadas, "USADAS (cobro)"), Tarjeta(lblRestantes, "RESTANTES"))

            txtNotas.Width = 360
            Dim filaVig = Fila(Etiqueta("Vigencia desde"), dtpIni, Etiqueta("hasta"), dtpFin, chkRenovable)
            Dim filaNotas = Fila(Etiqueta("Notas internas"), txtNotas, btnGuardar)
            Dim ayudaVig = Etiqueta("Sin fecha de inicio = tiempo aire sin vencimiento (como hoy en pólizas). Sin fecha de fin = sin vencimiento.")
            ayudaVig.Dock = DockStyle.Top
            ayudaVig.MaximumSize = New Size(540, 0)

            izq.Controls.Add(gridRecargas)
            izq.Controls.Add(Titulo("RECARGAS DE HORAS"))
            izq.Controls.Add(filaRecarga)
            izq.Controls.Add(Titulo("AGREGAR HORAS A LA PÓLIZA"))
            izq.Controls.Add(Fila(lblVigente))
            izq.Controls.Add(filaTarjetas)
            izq.Controls.Add(Titulo("SALDO DE HORAS (dentro de la vigencia)"))
            izq.Controls.Add(filaNotas)
            izq.Controls.Add(ayudaVig)
            izq.Controls.Add(filaVig)
            cbArticulo.Width = 330
            lblArticuloHoras.AutoSize = True
            lblArticuloHoras.ForeColor = SilCeleste
            lblArticuloHoras.Margin = New Padding(3, 7, 3, 3)
            izq.Controls.Add(Fila(Etiqueta("Póliza (artículo, línea POLIZAS)"), cbArticulo, lblArticuloHoras))
            izq.Controls.Add(Fila(chkConPoliza))
            izq.Controls.Add(Titulo("PÓLIZA"))

            ' --- Derecha: horas por ticket y portal ---
            PrepararGrid(gridTickets, 230)
            gridTickets.Columns.Add(ColumnaTexto("Folio", "Ticket", 110))
            Dim cTit = ColumnaTexto("Titulo", "Título", 200)
            cTit.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            gridTickets.Columns.Add(cTit)
            gridTickets.Columns.Add(ColumnaTexto("Estatus", "Estatus", 100))
            gridTickets.Columns.Add(ColumnaTexto("HorasReales", "Hrs reales", 80, "0.00", DataGridViewContentAlignment.MiddleRight))
            gridTickets.Columns.Add(ColumnaTexto("HorasUsadas", "Hrs usadas", 82, "0.00", DataGridViewContentAlignment.MiddleRight))

            PrepararGrid(gridUsuarios, 170)
            Dim cCorreo = ColumnaTexto("Correo", "Correo", 200)
            cCorreo.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            gridUsuarios.Columns.Add(cCorreo)
            gridUsuarios.Columns.Add(ColumnaTexto("Nombre", "Nombre", 130))
            gridUsuarios.Columns.Add(ColumnaTexto("EstadoTexto", "Acceso", 70))
            gridUsuarios.Columns.Add(ColumnaTexto("FechaInvitacion", "Invitado", 90, "dd/MM/yyyy"))
            gridUsuarios.Columns.Add(ColumnaTexto("FechaUltimoAcceso", "Último acceso", 100, "dd/MM/yyyy"))

            txtCorreo.Width = 220 : txtNombre.Width = 150
            ' Un botón deshabilitado no muestra tooltip: se pone en un panel que sí lo recibe
            btnInvitar.Enabled = False
            Dim envInvitar As New Panel With {.AutoSize = True, .Margin = New Padding(4)}
            btnInvitar.Margin = New Padding(0)
            envInvitar.Controls.Add(btnInvitar)
            tip.SetToolTip(envInvitar, "Disponible cuando el portal esté publicado")
            tip.SetToolTip(btnInvitar, "Disponible cuando el portal esté publicado")

            der.Controls.Add(Fila(btnActivo, envInvitar))
            der.Controls.Add(Fila(Etiqueta("Correo"), txtCorreo, Etiqueta("Nombre"), txtNombre, btnAgregarUsuario))
            der.Controls.Add(gridUsuarios)
            der.Controls.Add(Titulo("CORREOS CON ACCESO AL PORTAL DE CLIENTES"))
            der.Controls.Add(gridTickets)
            der.Controls.Add(Titulo("HORAS POR TICKET (dentro de la vigencia)"))

            PrepararGrid(gridDocumentos, 130)
            gridDocumentos.Columns.Add(ColumnaTexto("Folio", "Póliza", 105))
            gridDocumentos.Columns.Add(ColumnaTexto("Fecha", "Fecha", 85, "dd/MM/yyyy"))
            gridDocumentos.Columns.Add(ColumnaTexto("Horas", "Horas", 60, "0.##", DataGridViewContentAlignment.MiddleRight))
            gridDocumentos.Columns.Add(ColumnaTexto("Total", "Total c/IVA", 95, "$#,##0.00", DataGridViewContentAlignment.MiddleRight))
            Dim cEnv = ColumnaTexto("EnviadoA", "Enviada a", 140)
            cEnv.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            gridDocumentos.Columns.Add(cEnv)
            der.Controls.Add(gridDocumentos)
            der.Controls.Add(Titulo("PÓLIZAS EMITIDAS (doble clic: ver / reenviar)"))
            der.Controls.Add(Fila(btnPolizaNueva, btnEstadoCuenta, btnConfigCorreo))
            der.Controls.Add(Titulo("DOCUMENTOS PARA EL CLIENTE"))

            Controls.Add(cuerpo)

            ' ===== Selector de cliente =====
            cbCliente.Width = 420
            Dim barra As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .BackColor = ColPanel, .Padding = New Padding(8, 6, 8, 6)}
            barra.Controls.Add(Etiqueta("Cliente"))
            barra.Controls.Add(cbCliente)
            Controls.Add(barra)

            ' ===== Encabezado =====
            Dim enc As New Panel With {.Dock = DockStyle.Top, .Height = 54, .BackColor = SilAzul}
            Dim tit As New Label With {.Text = "Póliza y portal del cliente", .Font = FuenteTitulo, .ForeColor = Color.White,
                                       .AutoSize = True, .Location = New Point(14, 6)}
            lblCliente.ForeColor = SilCeleste
            lblCliente.AutoSize = True
            lblCliente.Location = New Point(16, 32)
            enc.Controls.Add(tit)
            enc.Controls.Add(lblCliente)
            Controls.Add(enc)

            ' ===== Eventos =====
            AddHandler Load, AddressOf AlCargar
            AddHandler cbCliente.SelectionChangeCommitted, Sub() ClienteCambio()
            AddHandler cbCliente.KeyDown, Sub(s, e)
                                              If e.KeyCode = Keys.Enter Then e.SuppressKeyPress = True : ClienteCambio()
                                          End Sub
            AddHandler chkConPoliza.CheckedChanged, Sub() HabilitarPoliza()
            AddHandler cbArticulo.SelectionChangeCommitted, Sub() ArticuloElegido()
            AddHandler btnGuardar.Click, Sub() GuardarPoliza()
            AddHandler btnAgregarHoras.Click, Sub() AgregarHoras()
            AddHandler btnAgregarUsuario.Click, Sub() AgregarUsuario()
            AddHandler btnActivo.Click, Sub() CambiarActivo()
            AddHandler btnPolizaNueva.Click, Sub() PolizaNueva(Nothing)
            AddHandler btnEstadoCuenta.Click, Sub() EstadoCuenta()
            AddHandler btnConfigCorreo.Click, Sub()
                                                  If HDCorreo.AbrirConfiguracion IsNot Nothing Then HDCorreo.AbrirConfiguracion.Invoke()
                                              End Sub
            AddHandler gridDocumentos.CellDoubleClick, Sub(s, e)
                                                           If e.RowIndex >= 0 Then VerDocumento()
                                                       End Sub
            AddHandler gridUsuarios.DataBindingComplete, AddressOf PintarUsuarios
            AddHandler KeyDown, Sub(s, e)
                                    If e.KeyCode = Keys.Escape Then Close()
                                End Sub
        End Sub

        Private Sub AlCargar(sender As Object, e As EventArgs)
            Try
                If Not HDPoliza.Disponible() Then
                    MessageBox.Show("La base todavía no tiene el script 004 del Help Desk (póliza y portal).", "SIL",
                                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Close()
                    Return
                End If
                _cargando = True
                _dtClientes = HDTickets.Clientes()
                cbCliente.DisplayMember = "Nombre"
                cbCliente.ValueMember = "Id"
                cbCliente.DataSource = _dtClientes
                cbCliente.AutoCompleteMode = AutoCompleteMode.SuggestAppend
                cbCliente.AutoCompleteSource = AutoCompleteSource.ListItems
                cbCliente.SelectedIndex = -1
                _dtArticulos = HDPoliza.ArticulosPoliza()
                Dim sinArt = _dtArticulos.NewRow()
                sinArt("Id") = "" : sinArt("Nombre") = "(sin artículo)" : sinArt("Descrip") = "" : sinArt("Horas") = 0D
                _dtArticulos.Rows.InsertAt(sinArt, 0)
                cbArticulo.DisplayMember = "Nombre"
                cbArticulo.ValueMember = "Id"
                cbArticulo.DataSource = _dtArticulos
                _cargando = False
                If Not String.IsNullOrWhiteSpace(_cliente) Then
                    cbCliente.SelectedValue = _cliente.Trim()
                    If cbCliente.SelectedIndex < 0 Then
                        MessageBox.Show("No se encontró el cliente " & _cliente & " en MyBusiness.", "SIL", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        _cliente = Nothing
                    End If
                End If
                CargarCliente()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo cargar la póliza.", ex)
            End Try
        End Sub

        Private Sub ClienteCambio()
            If _cargando Then Return
            Dim v = cbCliente.SelectedValue
            If v Is Nothing OrElse v Is DBNull.Value OrElse cbCliente.SelectedIndex < 0 Then Return
            _cliente = Convert.ToString(v)
            CargarCliente()
        End Sub

        Private Sub HabilitarPoliza()
            Dim con = chkConPoliza.Checked
            dtpIni.Enabled = con : dtpFin.Enabled = con : chkRenovable.Enabled = con
        End Sub

        Private Function HorasArticuloElegido() As Decimal
            Dim drv = TryCast(cbArticulo.SelectedItem, DataRowView)
            If drv Is Nothing OrElse drv("Horas") Is DBNull.Value Then Return 0D
            Return Convert.ToDecimal(drv("Horas"))
        End Function

        Private Sub MostrarHorasArticulo()
            Dim h = HorasArticuloElegido()
            lblArticuloHoras.Text = If(h > 0D, String.Format("Paquete de {0:0.##} h", h), "")
        End Sub

        ''' <summary>Al elegir el artículo: marca con póliza, precarga las horas del paquete y una vigencia de un año (si no tenía).</summary>
        Private Sub ArticuloElegido()
            MostrarHorasArticulo()
            If String.IsNullOrEmpty(Convert.ToString(cbArticulo.SelectedValue)) Then Return
            chkConPoliza.Checked = True
            Dim h = HorasArticuloElegido()
            If h > 0D AndAlso h <= numHoras.Maximum Then numHoras.Value = h
            If Not dtpIni.Checked Then
                dtpIni.Value = DateTime.Today : dtpIni.Checked = True
                dtpFin.Value = DateTime.Today.AddYears(1).AddDays(-1) : dtpFin.Checked = True
            End If
            If txtFolio.Text.Trim().Length = 0 Then txtFolio.Text = Convert.ToString(cbArticulo.SelectedValue)
        End Sub

        Private Sub CargarCliente()
            Dim hay = Not String.IsNullOrWhiteSpace(_cliente)
            For Each c As Control In New Control() {chkConPoliza, cbArticulo, dtpIni, dtpFin, chkRenovable, txtNotas, btnGuardar,
                                                    numHoras, dtpRecarga, txtFolio, btnAgregarHoras, txtCorreo, txtNombre,
                                                    btnAgregarUsuario, btnActivo, btnPolizaNueva, btnEstadoCuenta}
                c.Enabled = hay
            Next
            btnConfigCorreo.Enabled = HDCorreo.AbrirConfiguracion IsNot Nothing
            If Not HDPolizaDocumento.Disponible() Then btnPolizaNueva.Enabled = False
            If Not hay Then
                lblCliente.Text = "Elige un cliente"
                Return
            End If
            Try
                lblCliente.Text = _cliente & "  ·  " & HDTickets.NombreCliente(_cliente)
                Dim p = HDPoliza.Obtener(_cliente)
                chkConPoliza.Checked = p.Existe AndAlso p.ConPoliza
                dtpIni.Checked = p.VigenciaInicio.HasValue
                dtpIni.Value = If(p.VigenciaInicio, DateTime.Today)
                dtpFin.Checked = p.VigenciaFin.HasValue
                dtpFin.Value = If(p.VigenciaFin, DateTime.Today.AddYears(1).AddDays(-1))
                chkRenovable.Checked = p.Renovable
                txtNotas.Text = p.Notas
                Dim art = If(p.Articulo, "")
                If art.Length > 0 AndAlso _dtArticulos.Select("Id = '" & art.Replace("'", "''") & "'").Length = 0 Then
                    ' Artículo ligado que ya no está en la línea POLIZAS: se muestra igual
                    Dim extra = _dtArticulos.NewRow()
                    extra("Id") = art : extra("Nombre") = art & " (fuera de la línea POLIZAS)" : extra("Descrip") = "" : extra("Horas") = 0D
                    _dtArticulos.Rows.Add(extra)
                End If
                cbArticulo.SelectedValue = art
                MostrarHorasArticulo()
                HabilitarPoliza()
                CargarSaldo()
                CargarUsuarios()
                CargarDocumentos()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo cargar la póliza del cliente.", ex)
            End Try
        End Sub

        Private Shared Function Hrs(v As Object) As String
            If v Is Nothing OrElse v Is DBNull.Value Then Return "0:00 h"
            Dim m = CInt(Math.Round(Convert.ToDecimal(v) * 60D))
            Return String.Format("{0}{1}:{2:00} h", If(m < 0, "-", ""), Math.Abs(m) \ 60, Math.Abs(m) Mod 60)
        End Function

        Private Sub CargarSaldo()
            Dim ds = HDPoliza.Saldo(_cliente)
            If ds.Tables(0).Rows.Count = 0 Then
                lblContratadas.Text = "-" : lblUsadas.Text = "-" : lblRestantes.Text = "-"
                lblRestantes.ForeColor = Color.White
                lblVigente.Text = "Sin póliza registrada en el Help Desk. Marca la casilla y guarda para darla de alta."
                lblVigente.ForeColor = ColTextoSuave
            Else
                Dim r = ds.Tables(0).Rows(0)
                Dim rest = Convert.ToDecimal(r("HorasRestantes"))
                Dim cont = Convert.ToDecimal(r("HorasContratadas"))
                lblContratadas.Text = Hrs(cont)
                lblUsadas.Text = Hrs(r("HorasUsadas"))
                lblRestantes.Text = Hrs(rest)
                lblRestantes.ForeColor = If(rest <= 0D, ColorTranslator.FromHtml("#FF6B6B"),
                                            If(cont > 0D AndAlso rest <= cont * 0.2D, ColorTranslator.FromHtml("#F0B429"), ColorTranslator.FromHtml("#6FD08C")))
                Dim vig = Convert.ToBoolean(r("Vigente"))
                If Not Convert.ToBoolean(r("ConPoliza")) Then
                    lblVigente.Text = "● Marcado SIN póliza" : lblVigente.ForeColor = ColTextoSuave
                ElseIf vig Then
                    lblVigente.Text = "● Póliza vigente" : lblVigente.ForeColor = ColorTranslator.FromHtml("#6FD08C")
                Else
                    lblVigente.Text = "● Póliza fuera de vigencia" : lblVigente.ForeColor = ColorTranslator.FromHtml("#FF6B6B")
                End If
            End If
            gridTickets.DataSource = If(ds.Tables.Count > 1, ds.Tables(1), Nothing)
            gridRecargas.DataSource = HDPoliza.Recargas(_cliente)
        End Sub

        Private Sub CargarUsuarios()
            Dim dt = HDPoliza.UsuariosPortal(_cliente)
            dt.Columns.Add("EstadoTexto", GetType(String))
            For Each r As DataRow In dt.Rows
                r("EstadoTexto") = If(Convert.ToBoolean(r("Activo")), "Activo", "Inactivo")
            Next
            gridUsuarios.DataSource = dt
        End Sub

        Private Sub PintarUsuarios(sender As Object, e As EventArgs)
            For Each row As DataGridViewRow In gridUsuarios.Rows
                Dim drv = TryCast(row.DataBoundItem, DataRowView)
                If drv IsNot Nothing AndAlso Not Convert.ToBoolean(drv("Activo")) Then row.DefaultCellStyle.ForeColor = ColTextoSuave
            Next
        End Sub

        Private Sub GuardarPoliza()
            Try
                Dim p As New HDPolizaCliente With {
                    .Cliente = _cliente,
                    .ConPoliza = chkConPoliza.Checked,
                    .VigenciaInicio = If(dtpIni.Checked, CType(dtpIni.Value.Date, DateTime?), Nothing),
                    .VigenciaFin = If(dtpFin.Checked, CType(dtpFin.Value.Date, DateTime?), Nothing),
                    .Renovable = chkRenovable.Checked,
                    .Notas = txtNotas.Text.Trim(),
                    .Articulo = Convert.ToString(cbArticulo.SelectedValue)
                }
                HDPoliza.Guardar(p)
                CargarSaldo()
                MessageBox.Show("Póliza guardada.", "SIL", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo guardar la póliza.", ex)
            End Try
        End Sub

        Private Sub AgregarHoras()
            If numHoras.Value = 0D Then Return
            Dim msg = String.Format("¿Agregar {0:0.##} horas a la póliza de {1}?", numHoras.Value, lblCliente.Text)
            If MessageBox.Show(msg, "Agregar horas", MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return
            Try
                HDPoliza.AgregarHoras(_cliente, numHoras.Value, dtpRecarga.Value, txtFolio.Text.Trim())
                Dim horas = numHoras.Value
                txtFolio.Clear()
                CargarSaldo()
                If horas > 0D AndAlso HDPolizaDocumento.Disponible() AndAlso
                   MessageBox.Show("¿Generar la póliza formal en PDF para enviarla al cliente?", "Póliza", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
                    Dim idRec = Escalar("SELECT MAX(IdRecarga) FROM dbo.SIL_Recargas WHERE Cliente = @c", P("@c", _cliente))
                    PolizaNueva(If(idRec Is Nothing OrElse idRec Is DBNull.Value, CType(Nothing, Integer?), Convert.ToInt32(idRec)), horas)
                End If
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudieron agregar las horas.", ex)
            End Try
        End Sub

        Private Sub AgregarUsuario()
            Try
                HDPoliza.AgregarUsuarioPortal(_cliente, txtCorreo.Text, txtNombre.Text)
                txtCorreo.Clear() : txtNombre.Clear()
                CargarUsuarios()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo agregar el correo.", ex)
            End Try
        End Sub

        Private Sub CambiarActivo()
            If gridUsuarios.CurrentRow Is Nothing Then Return
            Dim drv = TryCast(gridUsuarios.CurrentRow.DataBoundItem, DataRowView)
            If drv Is Nothing Then Return
            Try
                HDPoliza.CambiarActivoUsuario(Convert.ToInt32(drv("IdUsuario")), Not Convert.ToBoolean(drv("Activo")))
                CargarUsuarios()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo cambiar el acceso.", ex)
            End Try
        End Sub

        ' ---------------- Pólizas formales y estado de cuenta ----------------
        Private Sub CargarDocumentos()
            If HDPolizaDocumento.Disponible() Then gridDocumentos.DataSource = HDPolizaDocumento.Listar(_cliente)
        End Sub

        ''' <param name="idRecarga">Recarga ya registrada con "Agregar horas" (Nothing = la póliza registra sus horas).</param>
        Private Sub PolizaNueva(idRecarga As Integer?, Optional horas As Decimal = 0D)
            If String.IsNullOrWhiteSpace(_cliente) Then Return
            Try
                Dim art = Convert.ToString(cbArticulo.SelectedValue)
                If horas <= 0D Then horas = HorasArticuloElegido()
                If horas <= 0D Then horas = numHoras.Value
                Using f As New FrmHDPolizaDocumento(_cliente, art, horas, idRecarga)
                    f.ShowDialog(Me)
                End Using
                CargarSaldo()
                CargarDocumentos()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo abrir la póliza nueva.", ex)
            End Try
        End Sub

        Private Sub VerDocumento()
            Dim drv = TryCast(gridDocumentos.CurrentRow?.DataBoundItem, DataRowView)
            If drv Is Nothing Then Return
            Try
                Dim d = HDPolizaDocumento.Obtener(Convert.ToInt32(drv("IdDocumento")))
                If d Is Nothing Then Return
                Dim archivo = d.ArchivoPDF
                If String.IsNullOrEmpty(archivo) OrElse Not IO.File.Exists(archivo) Then archivo = HDPolizaDocumento.GenerarPDF(d)
                Using f As New FrmHDVistaPrevia("Póliza " & d.Folio, HDPolizaDocumento.Crear(d), archivo,
                                                Sub() FrmHDPolizaDocumento.EnviarPoliza(d, archivo))
                    f.ShowDialog(Me)
                End Using
                CargarDocumentos()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo abrir la póliza.", ex)
            End Try
        End Sub

        Private Sub EstadoCuenta()
            If String.IsNullOrWhiteSpace(_cliente) Then Return
            Try
                Cursor = Cursors.WaitCursor
                Dim d = HDEstadoCuenta.Obtener(_cliente)
                Dim archivo = HDEstadoCuenta.GenerarPDF(d)
                Cursor = Cursors.Default
                Dim enviar As Action = Sub()
                                           Dim c = HDEstadoCuenta.Correo(d)
                                           Using fc As New FrmHDEnviarCorreo(HDTickets.CorreoCliente(_cliente).Trim(), c.Asunto, c.Mensaje, archivo)
                                               fc.ShowDialog(Me)
                                           End Using
                                       End Sub
                Using f As New FrmHDVistaPrevia("Estado de cuenta - " & d.ClienteNombre, HDEstadoCuenta.Crear(d), archivo, enviar)
                    f.ShowDialog(Me)
                End Using
            Catch ex As Exception
                Cursor = Cursors.Default
                FrmHDTickets.MostrarError("No se pudo generar el estado de cuenta.", ex)
            End Try
        End Sub

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing Then tip.Dispose()
            MyBase.Dispose(disposing)
        End Sub

    End Class

End Namespace
