Option Strict On
Option Explicit On
Option Infer On

Imports System.Drawing
Imports System.Windows.Forms

Namespace HelpDesk

''' <summary>Tema oscuro con paleta SIL (#133B5F, #226D89, #88BFC9) para pantallas por código.</summary>
Public Module HDTema

    Public ReadOnly SilAzul As Color = ColorTranslator.FromHtml("#133B5F")
    Public ReadOnly SilTurquesa As Color = ColorTranslator.FromHtml("#226D89")
    Public ReadOnly SilCeleste As Color = ColorTranslator.FromHtml("#88BFC9")

    Public ReadOnly ColFondo As Color = ColorTranslator.FromHtml("#0F1A24")
    Public ReadOnly ColPanel As Color = ColorTranslator.FromHtml("#16263A")
    Public ReadOnly ColEntrada As Color = ColorTranslator.FromHtml("#1E3248")
    Public ReadOnly ColBorde As Color = ColorTranslator.FromHtml("#2B4560")
    Public ReadOnly ColTexto As Color = ColorTranslator.FromHtml("#E6EEF3")
    Public ReadOnly ColTextoSuave As Color = ColorTranslator.FromHtml("#9DB3C3")
    Public ReadOnly ColInterna As Color = ColorTranslator.FromHtml("#3A2F12")   ' fondo de notas internas

    Public ReadOnly Fuente As New Font("Segoe UI", 9.5F)
    Public ReadOnly FuenteNegrita As New Font("Segoe UI Semibold", 9.5F)
    Public ReadOnly FuenteTitulo As New Font("Segoe UI Semibold", 14.0F)

    Public Function ColorHex(hex As String) As Color
        Try
            If String.IsNullOrWhiteSpace(hex) Then Return SilTurquesa
            Return ColorTranslator.FromHtml(hex.Trim())
        Catch
            Return SilTurquesa
        End Try
    End Function

    ''' <summary>Mezcla un color con el fondo (para teñir filas sin perder legibilidad).</summary>
    Public Function Tenue(c As Color, Optional proporcion As Double = 0.28) As Color
        Dim f = ColFondo
        Return Color.FromArgb(CInt(f.R + (CInt(c.R) - f.R) * proporcion),
                              CInt(f.G + (CInt(c.G) - f.G) * proporcion),
                              CInt(f.B + (CInt(c.B) - f.B) * proporcion))
    End Function

    Public Sub AplicarForm(frm As Form)
        frm.BackColor = ColFondo
        frm.ForeColor = ColTexto
        frm.Font = Fuente
        frm.Icon = HDRecursos.IconoTicket
    End Sub

    Public Function Etiqueta(texto As String, Optional suave As Boolean = True) As Label
        Return New Label With {
            .Text = texto, .AutoSize = True, .ForeColor = If(suave, ColTextoSuave, ColTexto),
            .BackColor = Color.Transparent, .Margin = New Padding(3, 8, 3, 0)
        }
    End Function

    Public Function Caja(Optional multilinea As Boolean = False) As TextBox
        Dim t As New TextBox With {
            .BackColor = ColEntrada, .ForeColor = ColTexto, .BorderStyle = BorderStyle.FixedSingle,
            .Multiline = multilinea, .Font = Fuente
        }
        If multilinea Then t.ScrollBars = ScrollBars.Vertical
        Return t
    End Function

    Public Function Combo(Optional editable As Boolean = False) As ComboBox
        Dim cb As New ComboBox With {
            .BackColor = ColEntrada, .ForeColor = ColTexto, .FlatStyle = FlatStyle.Flat, .Font = Fuente,
            .DropDownStyle = If(editable, ComboBoxStyle.DropDown, ComboBoxStyle.DropDownList)
        }
        ' Dibujo propio para que la lista desplegable también se vea en tema oscuro
        cb.DrawMode = DrawMode.OwnerDrawFixed
        cb.ItemHeight = 20
        AddHandler cb.DrawItem, AddressOf DibujarElementoCombo
        Return cb
    End Function

    Private Sub DibujarElementoCombo(sender As Object, e As DrawItemEventArgs)
        Dim cb = DirectCast(sender, ComboBox)
        Dim seleccionado = (e.State And DrawItemState.Selected) = DrawItemState.Selected
        Dim fondo = If(seleccionado, SilTurquesa, ColEntrada)
        Using b As New SolidBrush(fondo)
            e.Graphics.FillRectangle(b, e.Bounds)
        End Using
        If e.Index >= 0 Then
            Dim texto = cb.GetItemText(cb.Items(e.Index))
            TextRenderer.DrawText(e.Graphics, texto, cb.Font, e.Bounds,
                                  If(seleccionado, Color.White, ColTexto),
                                  TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)
        End If
    End Sub

    Public Function Boton(texto As String, Optional principal As Boolean = False) As Button
        Dim b As New Button With {
            .Text = texto, .FlatStyle = FlatStyle.Flat, .ForeColor = Color.White,
            .BackColor = If(principal, SilTurquesa, SilAzul), .Font = FuenteNegrita,
            .AutoSize = True, .Padding = New Padding(10, 3, 10, 3), .Cursor = Cursors.Hand,
            .Margin = New Padding(4)
        }
        b.FlatAppearance.BorderColor = If(principal, SilCeleste, ColBorde)
        b.FlatAppearance.MouseOverBackColor = SilCeleste
        b.FlatAppearance.MouseDownBackColor = SilTurquesa
        Return b
    End Function

    Public Function Casilla(texto As String) As CheckBox
        Return New CheckBox With {.Text = texto, .AutoSize = True, .ForeColor = ColTexto, .BackColor = Color.Transparent}
    End Function

    Public Sub EstilizarGrid(g As DataGridView)
        g.BackgroundColor = ColPanel
        g.BorderStyle = BorderStyle.None
        g.GridColor = ColBorde
        g.EnableHeadersVisualStyles = False
        g.RowHeadersVisible = False
        g.AllowUserToAddRows = False
        g.AllowUserToDeleteRows = False
        g.AllowUserToResizeRows = False
        g.ReadOnly = True
        g.MultiSelect = False
        g.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        g.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal
        g.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None
        g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
        g.ColumnHeadersHeight = 32
        g.RowTemplate.Height = 28
        g.ColumnHeadersDefaultCellStyle.BackColor = SilAzul
        g.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        g.ColumnHeadersDefaultCellStyle.Font = FuenteNegrita
        g.ColumnHeadersDefaultCellStyle.SelectionBackColor = SilAzul
        g.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False
        g.DefaultCellStyle.BackColor = ColPanel
        g.DefaultCellStyle.ForeColor = ColTexto
        g.DefaultCellStyle.SelectionBackColor = SilTurquesa
        g.DefaultCellStyle.SelectionForeColor = Color.White
        g.DefaultCellStyle.Font = Fuente
    End Sub

    ''' <summary>Carga un combo desde un DataTable con columnas Id / Nombre; opcionalmente agrega una fila inicial.</summary>
    Public Sub LlenarCombo(cb As ComboBox, dt As System.Data.DataTable, Optional textoTodos As String = Nothing, Optional idTodos As Object = Nothing)
        If textoTodos IsNot Nothing Then
            Dim r = dt.NewRow()
            r("Id") = If(idTodos, CObj(DBNull.Value))
            r("Nombre") = textoTodos
            dt.Rows.InsertAt(r, 0)
        End If
        cb.DisplayMember = "Nombre"
        cb.ValueMember = "Id"
        cb.DataSource = dt
    End Sub

    ''' <summary>SelectedValue de un combo como Integer? (DBNull / Nothing = sin valor).</summary>
    Public Function ValorEntero(cb As ComboBox) As Integer?
        Dim v = cb.SelectedValue
        If v Is Nothing OrElse v Is DBNull.Value Then Return Nothing
        Return Convert.ToInt32(v)
    End Function

    ''' <summary>Selecciona en el combo el valor indicado (Nothing = primer elemento).</summary>
    Public Sub Seleccionar(cb As ComboBox, valor As Object)
        If valor Is Nothing Then
            If cb.Items.Count > 0 Then cb.SelectedIndex = 0
        Else
            cb.SelectedValue = valor
        End If
    End Sub

    Public Function ColumnaTexto(propiedad As String, encabezado As String, ancho As Integer,
                                 Optional formato As String = Nothing,
                                 Optional alineacion As DataGridViewContentAlignment = DataGridViewContentAlignment.MiddleLeft) As DataGridViewTextBoxColumn
        Dim c As New DataGridViewTextBoxColumn With {
            .DataPropertyName = propiedad, .Name = propiedad, .HeaderText = encabezado,
            .Width = ancho, .SortMode = DataGridViewColumnSortMode.Automatic
        }
        If formato IsNot Nothing Then c.DefaultCellStyle.Format = formato
        c.DefaultCellStyle.Alignment = alineacion
        Return c
    End Function

End Module

End Namespace
