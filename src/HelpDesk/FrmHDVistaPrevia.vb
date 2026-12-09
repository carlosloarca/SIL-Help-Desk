Option Strict On
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Windows.Forms
Imports QuestPDF.Fluent
Imports QPI = QuestPDF.Infrastructure

Namespace HelpDesk

    ''' <summary>
    ''' Vista preliminar de un documento QuestPDF (páginas como imagen) con botones
    ''' Abrir PDF, Enviar por correo y Cerrar.
    ''' </summary>
    Public Class FrmHDVistaPrevia
        Inherits Form

        Private ReadOnly _doc As QPI.IDocument
        Private ReadOnly _archivo As String
        Private ReadOnly _enviar As Action
        Private ReadOnly pagina As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .AutoScroll = True, .FlowDirection = FlowDirection.TopDown,
                                                             .WrapContents = False, .BackColor = Color.FromArgb(70, 80, 90), .Padding = New Padding(20)}
        Private ReadOnly _imagenes As New List(Of System.Drawing.Image)
        Private _zoom As Double = 1.0

        ''' <param name="archivo">PDF ya generado (Nothing = borrador: sin "Abrir PDF").</param>
        ''' <param name="enviar">Acción del botón Enviar (Nothing = sin botón).</param>
        Public Sub New(titulo As String, doc As QPI.IDocument, archivo As String, enviar As Action)
            _doc = doc : _archivo = archivo : _enviar = enviar
            Text = titulo & " - Vista preliminar"
            AplicarForm(Me)
            StartPosition = FormStartPosition.CenterScreen
            Size = New Size(920, Math.Min(1000, Screen.PrimaryScreen.WorkingArea.Height - 40))
            KeyPreview = True

            Dim barra As New FlowLayoutPanel With {.Dock = DockStyle.Top, .AutoSize = True, .BackColor = SilAzul, .Padding = New Padding(8, 6, 8, 6)}
            Dim lbl As New Label With {.Text = titulo, .Font = FuenteTitulo, .ForeColor = Color.White, .AutoSize = True, .Margin = New Padding(4, 4, 24, 4)}
            barra.Controls.Add(lbl)
            If _enviar IsNot Nothing Then
                Dim btnEnviar = Boton("Enviar por correo…", True)
                AddHandler btnEnviar.Click, Sub() _enviar.Invoke()
                barra.Controls.Add(btnEnviar)
            End If
            If Not String.IsNullOrEmpty(_archivo) Then
                Dim btnPdf = Boton("Abrir PDF")
                AddHandler btnPdf.Click, Sub() AbrirArchivo(_archivo)
                barra.Controls.Add(btnPdf)
                Dim btnCarpeta = Boton("Abrir carpeta")
                AddHandler btnCarpeta.Click, Sub() AbrirArchivo(Path.GetDirectoryName(_archivo))
                barra.Controls.Add(btnCarpeta)
            End If
            Dim btnMenos = Boton("–") : btnMenos.Width = 36
            Dim btnMas = Boton("+") : btnMas.Width = 36
            AddHandler btnMenos.Click, Sub() Zoom(-0.15)
            AddHandler btnMas.Click, Sub() Zoom(0.15)
            barra.Controls.Add(btnMenos)
            barra.Controls.Add(btnMas)
            Dim btnCerrar = Boton("Cerrar")
            AddHandler btnCerrar.Click, Sub() Close()
            barra.Controls.Add(btnCerrar)

            Controls.Add(pagina)
            Controls.Add(barra)
            AddHandler Load, Sub() Cargar()
            AddHandler KeyDown, Sub(s, e)
                                    If e.KeyCode = Keys.Escape Then Close()
                                End Sub
        End Sub

        Public Shared Sub AbrirArchivo(ruta As String)
            Try
                Process.Start(New ProcessStartInfo(ruta) With {.UseShellExecute = True})
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo abrir " & ruta, ex)
            End Try
        End Sub

        Private Sub Cargar()
            Try
                Cursor = Cursors.WaitCursor
                Dim ajustes As New QPI.ImageGenerationSettings With {.ImageFormat = QPI.ImageFormat.Png, .RasterDpi = 110}
                For Each pngBytes In _doc.GenerateImages(ajustes)
                    Using ms As New MemoryStream(pngBytes)
                        _imagenes.Add(New Bitmap(System.Drawing.Image.FromStream(ms)))
                    End Using
                Next
                Pintar()
            Catch ex As Exception
                FrmHDTickets.MostrarError("No se pudo generar la vista preliminar.", ex)
            Finally
                Cursor = Cursors.Default
            End Try
        End Sub

        Private Sub Zoom(delta As Double)
            _zoom = Math.Max(0.4, Math.Min(2.0, _zoom + delta))
            Pintar()
        End Sub

        Private Sub Pintar()
            pagina.SuspendLayout()
            Dim anteriores = pagina.Controls.Cast(Of Control)().ToList()
            pagina.Controls.Clear()
            For Each c In anteriores
                c.Dispose()
            Next
            For Each pagImg In _imagenes
                Dim ancho = CInt(Math.Min(pagImg.Width, 820) * _zoom)
                Dim alto = CInt(pagImg.Height * ancho / CDbl(pagImg.Width))
                Dim pb As New PictureBox With {.Image = pagImg, .SizeMode = PictureBoxSizeMode.Zoom, .Size = New Size(ancho, alto),
                                               .BackColor = Color.White, .Margin = New Padding(0, 0, 0, 16)}
                pagina.Controls.Add(pb)
            Next
            pagina.ResumeLayout()
        End Sub

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing Then
                For Each pagImg In _imagenes
                    pagImg.Dispose()
                Next
            End If
            MyBase.Dispose(disposing)
        End Sub

    End Class

End Namespace
