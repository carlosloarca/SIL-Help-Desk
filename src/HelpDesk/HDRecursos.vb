Option Strict On
Option Explicit On
Option Infer On

Imports System.Drawing
Imports System.IO

Namespace HelpDesk

''' <summary>
''' Recursos gráficos del Help Desk en Base64 (sin archivos de imagen).
''' Si se prefiere, mover estas constantes al Recursos.vb existente del módulo de pólizas.
''' </summary>
Public Module HDRecursos

    ''' <summary>Ícono de ticket 32x32 PNG (paleta SIL).</summary>
    Private Const ICONO_TICKET_PNG As String =
        "iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAEhklEQVR42r2X22tVRxTGf2tm7zknJlFrjCYhVUML9cFCKwV7sSDVKoi29sHah6K00H+g+H7wXfrQ10JFaalB+mKlxbSWCmkxD71QfBEKlRgSE01vxnPZe8+sPuxcTM7RGHPiwObsA7NnfbPW932zRgAolQwnToQNO97ZmLnih0blDdXwDCA0Z6iIuRZEz0dJ9aOJobPjMzFl5mXdy0f3irWfiESbCBmqgWYOEQMmQjUbVu8/+OunMwOUSkYAOnYe2y3WfYf3aPAewTRx97NZQAlirMVa1Cd7JgdPX5K2ne91Og2/ibHdeB8QLCs5FI+1RoMfS8Q8Z5z648a6nscSHECweB+MdT1O/XGDymFCpogKj2uICiFTVA5HIvTlhBOpJ06Tsq51KxvVgAh9EaALCSciqCo+C02hoohgrEFDHRKNGgVPkpQ4jmhtX0UI+siZUM3Xy9KMcrlCoeDQ+emQqFHw3s3dHDyyl9a2FkI96iXuPgfy/deD/Dp0tQ5ENH+i4lzEwSN76Xmyi0q5ijGyzPorNrIcePt1xm6MM3HzNnEcz4Iw904OIVBsKbKqtYVquZrzwAdCCKjqkp4QAt57VJWklmCtZfXadoKfz6uoEWJF80k6p4QkzRbW74E5jyOLLCBPCPX23hCATz2FtY5yuYo1hkqS0n9xiGqSYhZhpIiQpBlv7trOlu4OqkmKc/G0qnwdKOl45ZgucCqKxQKv7d/J8zu2UaslKDAx+R9eA/IQulRV1j/RTiGOiOKI0eGbnO8f4O/Jf+tMIap3Spi6c5cL576lq3cDG3s6SZOMrvVrHsV2SZOU82cvMnpjnFWtRXTxEoBzjkq5QrVcw1rDVJLSPzBEZQklOLRrO329nUzdKVO+W8EV4lmDeyAAgEq5wou7XmDzU73UqgnORex76dkllyCpZbStbmX3gVf5qn+ALAtYK/OqMMsBEQhBcS7mrXf38/TWPtI0m3bq5fmAK8RM3vqHL89c4ObIBLGb84GozjRiS+/mbrIs74rmVHCFSpKxmC/lJfAcmlZBLc2oVRM2dnfS1t6aS1Hm9tWAhLkdR3F+TIRpTe/ZsW3u40WYp0HpWNNG5sOs7NIkbegjdWdBnnawkcVXEzB51Td1ravT8H06npz9mceHMPvfRpakltStYe5lv7GG8lSFH775cdqWC7iCwxUcGIOKLP6Y/Dd28fS3McWWIlcu/8zI9TFcwc07ludzICiFouOXoauM3hhv6N1L7P8QIyS1lJHro3lP0ECG8xoSVaVQcEzcvM3YyMSyuyIFjEi+c32IhmQGRBzHxK5pnfD9DjKJVPnTGLNF1SuIuRfEMi3gQYiCiJUQwnWD6DlMJKisWLgGFzXFRILoOZOIPRl8Moq1BsWvfPD8YhJ8MpqIPWmmBk/dEuGoGCtirJ0GoSsSWvFirBVjRYSjU4OnbhlKJTM5ePpSSGv7VHRYImdFTNMvKSJGJHJWRYdDWts3OXj6EqWSsVy+rJRKpvLZx3+0d2/9wlsTBOkA7Wju9VyuBfynUVJ9//aVz3+fuZX/D+0ngm+UwnicAAAAAElFTkSuQmCC"

    Private _icono As Icon
    Private _imagen As Image

    Public Function DesdeBase64(base64 As String) As Image
        Dim bytes = Convert.FromBase64String(base64)
        Using ms As New MemoryStream(bytes)
            ' Se copia a un Bitmap nuevo para poder cerrar el stream.
            Using tmp = Image.FromStream(ms)
                Return New Bitmap(tmp)
            End Using
        End Using
    End Function

    Public ReadOnly Property ImagenTicket As Image
        Get
            If _imagen Is Nothing Then _imagen = DesdeBase64(ICONO_TICKET_PNG)
            Return _imagen
        End Get
    End Property

    Public ReadOnly Property IconoTicket As Icon
        Get
            If _icono Is Nothing Then
                Dim bmp = DirectCast(ImagenTicket, Bitmap)
                _icono = Icon.FromHandle(bmp.GetHicon())
            End If
            Return _icono
        End Get
    End Property

End Module

End Namespace
