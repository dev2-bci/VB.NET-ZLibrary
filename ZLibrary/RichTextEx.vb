Imports System.Windows.Forms
Public Class RichTextEx
    Inherits RichTextBox

    Protected Overrides Sub OnHandleCreated(e As EventArgs)
        MyBase.OnHandleCreated(e)
        If MyBase.AutoWordSelection = False Then
            MyBase.AutoWordSelection = True
            MyBase.AutoWordSelection = False
        End If
    End Sub

End Class
