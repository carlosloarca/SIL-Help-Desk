Option Strict On
Option Explicit On

Imports System.Windows.Forms

''' <summary>Arranque del proyecto de prueba. En la app de pólizas basta con: New FrmHDTickets().Show()</summary>
Public Module Programa

    <STAThread>
    Public Sub Main()
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)
        Application.Run(New FrmHDTickets())
    End Sub

End Module
