Option Strict On
Option Explicit On
Option Infer On

Imports System.Configuration
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace HelpDesk

''' <summary>Pantalla principal del Help Desk: lista de tickets con filtros, colores por prioridad y antigüedad.</summary>
Public Class FrmHDTickets
    Inherits Form

    Private ReadOnly cbYo As ComboBox = Combo()
    Private ReadOnly cbEstatus As ComboBox = Combo()
    Private ReadOnly cbPrioridad As ComboBox = Combo()
    Private ReadOnly cbTecnico As ComboBox = Combo()
    Private ReadOnly txtCliente As TextBox = Caja()
    Private ReadOnly txtBuscar As TextBox = Caja()
    Private ReadOnly btnBuscar As Button = Boton("Buscar")
    Private ReadOnly btnNuevo As Button = Boton("+ Nuevo ticket", True)
    Private ReadOnly btnAbrir As Button = Boton("Abrir")
    Private ReadOnly grid As New DataGridView()
    Private ReadOnly lblEstado As New Label()
    Private ReadOnly tmrRefresco As New System.Windows.Forms.Timer() With {.Interval = 120000}
    Private _cargando As Boolean = True

    Public Sub New()
        Text = "SIL Help Desk - Tickets"
        AplicarForm(Me)
        StartPosition = FormStartPosition.CenterScreen
        Size = New Size(1280, 760)
        MinimumSize = New Size(980, 520)
        KeyPreview = True
        ConstruirPantalla()
    End Sub

    Private Sub ConstruirPantalla()
        ' --- Grid (Fill) ---
        grid.Dock = DockStyle.Fill
        EstilizarGrid(grid)
        grid.AutoGenerateColumns = False
        grid.Columns.Add(ColumnaTexto("Folio", "Folio", 110))
        grid.Columns.Add(ColumnaTexto("FechaAlta", "Alta", 120, "dd/MM/yyyy HH:mm"))
        grid.Columns.Add(ColumnaTexto("DiasAntiguedad", "Días", 55, Nothing, DataGridViewContentAlignment.MiddleCenter))
        grid.Columns.Add(ColumnaTexto("ClienteNombre", "Cliente", 220))
        Dim cTitulo = ColumnaTexto("Titulo", "Título", 300)
        cTitulo.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
        grid.Columns.Add(cTitulo)
        grid.Columns.Add(ColumnaTexto("Prioridad", "Prioridad", 85, Nothing, DataGridViewContentAlignment.MiddleCenter))
        grid.Columns.Add(ColumnaTexto("Estatus", "Estatus", 125))
        grid.Columns.Add(ColumnaTexto("Tecnico", "Técnico", 120))
        grid.Columns.Add(ColumnaTexto("Canal", "Canal", 90))
        grid.Columns.Add(ColumnaTexto("Horas", "Hrs reales", 82, "0.00", DataGridViewContentAlignment.MiddleRight))
        grid.Columns.Add(ColumnaTexto("HorasCobro", "Hrs cobro", 82, "0.00", DataGridViewContentAlignment.MiddleRight))
        Controls.Add(grid)

        ' --- Barra de estado (Bottom) ---
        lblEstado.Dock = DockStyle.Bottom
        lblEstado.Height = 26
        lblEstado.ForeColor = ColTextoSuave
        lblEstado.BackColor = ColPanel
        lblEstado.TextAlign = ContentAlignment.MiddleLeft
        lblEstado.Padding = New Padding(8, 0, 0, 0)
        Controls.Add(lblEstado)

        ' --- Filtros (Top) ---
        Dim filtros As New FlowLayoutPanel With {
            .Dock = DockStyle.Top, .AutoSize = True, .BackColor = ColPanel,
            .Padding = New Padding(8, 6, 8, 6), .WrapContents = True
        }
        cbEstatus.Width = 150 : cbPrioridad.Width = 110 : cbTecnico.Width = 140
        txtCliente.Width = 170 : txtBuscar.Width = 170
        filtros.Controls.AddRange(New Control() {
            Etiqueta("Estatus"), cbEstatus, Etiqueta("Prioridad"), cbPrioridad,
            Etiqueta("Técnico"), cbTecnico, Etiqueta("Cliente"), txtCliente,
            Etiqueta("Folio / título"), txtBuscar, btnBuscar, btnAbrir, btnNuevo})
        Controls.Add(filtros)

        ' --- Encabezado (Top, queda arriba de los filtros) ---
        Dim encabezado As New Panel With {.Dock = DockStyle.Top, .Height = 54, .BackColor = SilAzul}
        Dim ico As New PictureBox With {
            .Image = HDRecursos.ImagenTicket, .SizeMode = PictureBoxSizeMode.Zoom,
            .Size = New Size(32, 32), .Location = New Point(12, 11)
        }
        Dim titulo As New Label With {
            .Text = "Help Desk  ·  Tickets", .Font = FuenteTitulo, .ForeColor = Color.White,
            .AutoSize = True, .Location = New Point(52, 13)
        }
        Dim panelYo As New FlowLayoutPanel With {
            .Dock = DockStyle.Right, .AutoSize = True, .BackColor = Color.Transparent,
            .Padding = New Padding(0, 12, 12, 0), .WrapContents = False
        }
        cbYo.Width = 160
        Dim lblYo = Etiqueta("Técnico en sesión", False)
        lblYo.ForeColor = Color.White
        panelYo.Controls.Add(lblYo)
        panelYo.Controls.Add(cbYo)
        encabezado.Controls.Add(ico)
        encabezado.Controls.Add(titulo)
        encabezado.Controls.Add(panelYo)
        Controls.Add(encabezado)

        ' --- Eventos ---
        AddHandler Load, AddressOf AlCargar
        AddHandler btnBuscar.Click, Sub() Cargar()
        AddHandler btnNuevo.Click, Sub() AbrirTicket(Nothing)
        AddHandler btnAbrir.Click, Sub() AbrirSeleccionado()
        AddHandler grid.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then AbrirSeleccionado()
        AddHandler grid.DataBindingComplete, AddressOf PintarFilas
        AddHandler grid.Sorted, AddressOf PintarFilas
        AddHandler cbEstatus.SelectedIndexChanged, AddressOf FiltroCambio
        AddHandler cbPrioridad.SelectedIndexChanged, AddressOf FiltroCambio
        AddHandler cbTecnico.SelectedIndexChanged, AddressOf FiltroCambio
        AddHandler cbYo.SelectedIndexChanged, Sub() HDSesion.IdTecnicoActual = ValorEntero(cbYo)
        AddHandler txtCliente.KeyDown, AddressOf EnterBusca
        AddHandler txtBuscar.KeyDown, AddressOf EnterBusca
        AddHandler KeyDown, AddressOf Atajos
        AddHandler tmrRefresco.Tick, Sub() Cargar()
    End Sub

    Private Sub AlCargar(sender As Object, e As EventArgs)
        Try
            ' Estatus: Activos (-1) / Todos (0) / cada estatus
            Dim dtE = HDTickets.Estatus()
            Dim rTodos = dtE.NewRow() : rTodos("Id") = 0 : rTodos("Nombre") = "Todos" : rTodos("EsCerrado") = False
            Dim rAct = dtE.NewRow() : rAct("Id") = -1 : rAct("Nombre") = "Activos (no cerrados)" : rAct("EsCerrado") = False
            dtE.Rows.InsertAt(rTodos, 0)
            dtE.Rows.InsertAt(rAct, 0)
            LlenarCombo(cbEstatus, dtE)

            LlenarCombo(cbPrioridad, HDTickets.Prioridades(), "Todas")

            Dim dtT = HDTickets.Tecnicos()
            Dim rSin = dtT.NewRow() : rSin("Id") = 0 : rSin("Nombre") = "(Sin asignar)"
            dtT.Rows.InsertAt(rSin, 0)
            LlenarCombo(cbTecnico, dtT, "Todos")

            LlenarCombo(cbYo, HDTickets.Tecnicos(), "(sin técnico)")
            If HDSesion.IdTecnicoActual.HasValue Then
                Seleccionar(cbYo, HDSesion.IdTecnicoActual.Value)
            Else
                Dim idCfg As Integer
                If Integer.TryParse(ConfigurationManager.AppSettings("SILHD_IdTecnico"), idCfg) Then Seleccionar(cbYo, idCfg)
            End If
            HDSesion.IdTecnicoActual = ValorEntero(cbYo)

            _cargando = False
            Cargar()
            tmrRefresco.Start()
        Catch ex As Exception
            MostrarError("No se pudo conectar con la base de datos.", ex)
        End Try
    End Sub

    Private Sub FiltroCambio(sender As Object, e As EventArgs)
        If Not _cargando Then Cargar()
    End Sub

    Private Sub EnterBusca(sender As Object, e As KeyEventArgs)
        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            Cargar()
        End If
    End Sub

    Private Sub Atajos(sender As Object, e As KeyEventArgs)
        If e.KeyCode = Keys.F5 Then
            Cargar()
        ElseIf e.Control AndAlso e.KeyCode = Keys.N Then
            AbrirTicket(Nothing)
        ElseIf e.KeyCode = Keys.Enter AndAlso grid.Focused Then
            e.SuppressKeyPress = True
            AbrirSeleccionado()
        End If
    End Sub

    Public Sub Cargar()
        If _cargando Then Return
        Try
            Dim idSel = IdSeleccionado()
            Dim f As New HDFiltroTickets With {
                .IdEstatus = If(ValorEntero(cbEstatus), -1),
                .IdPrioridad = ValorEntero(cbPrioridad),
                .IdTecnico = ValorEntero(cbTecnico),
                .Cliente = txtCliente.Text,
                .Texto = txtBuscar.Text
            }
            Dim dt = HDTickets.Listar(f)
            grid.DataSource = dt

            ' Resumen
            Dim abiertos = 0, criticos = 0, viejos = 0
            For Each r As DataRow In dt.Rows
                If Not Convert.ToBoolean(r("EsCerrado")) Then
                    abiertos += 1
                    If Ent(r, "IdPrioridad") = 4 Then criticos += 1
                    If Ent(r, "DiasAntiguedad") >= 7 Then viejos += 1
                End If
            Next
            lblEstado.Text = String.Format("{0} tickets en lista   ·   {1} activos   ·   {2} críticos   ·   {3} con 7+ días   ·   Actualizado {4:HH:mm}   ·   F5 refrescar, Ctrl+N nuevo",
                                           dt.Rows.Count, abiertos, criticos, viejos, DateTime.Now)

            ' Recuperar selección
            If idSel.HasValue Then
                For Each row As DataGridViewRow In grid.Rows
                    Dim drv = TryCast(row.DataBoundItem, DataRowView)
                    If drv IsNot Nothing AndAlso Convert.ToInt32(drv("IdTicket")) = idSel.Value Then
                        row.Selected = True
                        grid.CurrentCell = row.Cells(0)
                        Exit For
                    End If
                Next
            End If
        Catch ex As Exception
            MostrarError("Error al cargar los tickets.", ex)
        End Try
    End Sub

    Private Sub PintarFilas(sender As Object, e As EventArgs)
        Dim colPrioridad = grid.Columns("Prioridad").Index
        Dim colDias = grid.Columns("DiasAntiguedad").Index
        For Each row As DataGridViewRow In grid.Rows
            Dim drv = TryCast(row.DataBoundItem, DataRowView)
            If drv Is Nothing Then Continue For
            Dim cPri = ColorHex(Convert.ToString(drv("ColorHex")))
            Dim cerrado = Convert.ToBoolean(drv("EsCerrado"))
            If cerrado Then
                row.DefaultCellStyle.BackColor = ColPanel
                row.DefaultCellStyle.ForeColor = ColTextoSuave
            Else
                row.DefaultCellStyle.BackColor = Tenue(cPri, 0.22)
                row.DefaultCellStyle.ForeColor = ColTexto
            End If
            Dim celdaPri = row.Cells(colPrioridad)
            celdaPri.Style.BackColor = cPri
            celdaPri.Style.ForeColor = If(cPri.GetBrightness() > 0.6F, Color.Black, Color.White)
            celdaPri.Style.Font = FuenteNegrita

            Dim dias = Convert.ToInt32(drv("DiasAntiguedad"))
            Dim celdaDias = row.Cells(colDias)
            If Not cerrado AndAlso dias >= 7 Then
                celdaDias.Style.ForeColor = ColorTranslator.FromHtml("#FF6B6B")
                celdaDias.Style.Font = FuenteNegrita
            ElseIf Not cerrado AndAlso dias >= 3 Then
                celdaDias.Style.ForeColor = ColorTranslator.FromHtml("#F0B429")
            End If
        Next
    End Sub

    Private Function IdSeleccionado() As Integer?
        If grid.CurrentRow Is Nothing Then Return Nothing
        Dim drv = TryCast(grid.CurrentRow.DataBoundItem, DataRowView)
        If drv Is Nothing Then Return Nothing
        Return Convert.ToInt32(drv("IdTicket"))
    End Function

    Private Sub AbrirSeleccionado()
        Dim id = IdSeleccionado()
        If id.HasValue Then AbrirTicket(id)
    End Sub

    Private Sub AbrirTicket(idTicket As Integer?)
        Using frm As New FrmHDTicket(idTicket)
            frm.ShowDialog(Me)
        End Using
        Cargar()
    End Sub

    Friend Shared Sub MostrarError(mensaje As String, ex As Exception)
        MessageBox.Show(mensaje & Environment.NewLine & Environment.NewLine & ex.Message,
                        "SIL Help Desk", MessageBoxButtons.OK, MessageBoxIcon.Error)
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then tmrRefresco.Dispose()
        MyBase.Dispose(disposing)
    End Sub

End Class

End Namespace
