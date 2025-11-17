Public Class z00KeyPress

#Region "TEXTBOX CARET"
    'Public Declare Function GetCaretBlinkTime Lib "user32" _
    '() As Long

    'Public Declare Function SetCaretBlinkTime Lib "user32" _
    '        (ByVal wMSeconds As Long) As Long

    'Public Declare Function GetCaretPos Lib "user32" _
    '        (lpPoint As POINTAPI) As Long

    'Public Declare Function SetCaretPos Lib "user32" _
    '        (ByVal X As Long, ByVal Y As Long) As Long

    'Public Declare Function DestroyCaret Lib "user32" () _
    '        As Long

    'Public Declare Function CreateCaret Lib "user32" _
    '        (ByVal hwnd As Long, ByVal hBitmap As Long, _
    '        ByVal nWidth As Long, ByVal nHeight As Long) _
    '        As Long

    'Public Declare Function ShowCaret Lib "user32" (ByVal _
    '        hwnd As Long) As Long

    'Public Structure POINTAPI
    '    Dim X As Long
    '    Dim Y As Long
    'End Structure

    Public Declare Function GetCaretBlinkTime Lib "user32" Alias "GetCaretBlinkTime" _
   () As Int32

    Public Declare Function SetCaretBlinkTime Lib "user32" Alias "SetCaretBlinkTime" _
            (ByVal wMSeconds As Int32) As Int32

    Public Declare Function GetCaretPos Lib "user32" Alias "GetCaretPos" _
            (lpPoint As POINTAPI) As Int32

    Public Declare Function SetCaretPos Lib "user32" Alias "SetCaretPos" _
            (ByVal X As Int32, ByVal Y As Int32) As Int32

    Public Declare Function DestroyCaret Lib "user32" Alias "DestroyCaret" () _
            As Int32

    Public Declare Function CreateCaret Lib "user32" Alias "CreateCaret" _
            (ByVal hwnd As Int32, ByVal hBitmap As Int32, _
            ByVal nWidth As Int32, ByVal nHeight As Int32) _
            As Int32

    Public Declare Function ShowCaret Lib "user32" Alias "ShowCaret" (ByVal _
            hwnd As Int32) As Int32

    Public Structure POINTAPI
        Dim X As Int32
        Dim Y As Int32
    End Structure

    Dim Blnk&
#End Region

    Public Shared Sub KeyPress_Cursor(ByRef pTextBox As System.Windows.Forms.TextBox)
        Call CreateCaret(pTextBox.Handle, 1, 10, 20)
        Call ShowCaret(pTextBox.Handle)
    End Sub

    Public Sub KeyPress_AlphaNumeric(ByRef e As System.Windows.Forms.KeyPressEventArgs)
        e.KeyChar = Char.ToUpper(e.KeyChar)
    End Sub

    'Function KeyPress_AlphaNumericDash(ByVal KeyAscii As Integer) As Integer
    '    If (KeyAscii < 48) Or (KeyAscii > 57 And KeyAscii < 65) Or (KeyAscii) > 90 Then
    '        Select Case KeyAscii
    '            Case 45
    '                KeyPress_AlphaNumericDash = KeyAscii
    '            Case vbKeyBack
    '                KeyPress_AlphaNumericDash = KeyAscii
    '            Case Else
    '                KeyAscii = 0
    '        End Select
    '    End If
    '    KeyPress_AlphaNumericDash = KeyAscii
    'End Function

    Public Sub KeyPress_AlphaNumericDash(ByRef e As System.Windows.Forms.KeyPressEventArgs)
        KeyPress_AlphaNumeric(e)

        If e.KeyChar = " " Then
            e.KeyChar = Nothing
        End If
    End Sub

    Public Sub KeyPress_Numeric(ByRef e As System.Windows.Forms.KeyPressEventArgs)
        If Not (IsNumeric(e.KeyChar) Or e.KeyChar = vbBack) Then
            e.KeyChar = Nothing
        End If
    End Sub

    Public Sub KeyPress_NumericDecimal(ByRef e As System.Windows.Forms.KeyPressEventArgs)
        If Not (IsNumeric(e.KeyChar) Or e.KeyChar = vbBack Or e.KeyChar = ".") Then
            e.KeyChar = Nothing
        End If
    End Sub

    Public Sub KeyPress_NumericDecimalMinus(ByRef e As System.Windows.Forms.KeyPressEventArgs)
        If Not (IsNumeric(e.KeyChar) Or e.KeyChar = vbBack Or e.KeyChar = "-" Or e.KeyChar = ".") Then
            e.KeyChar = Nothing
        End If
    End Sub

    Public Sub KeyPress_YN(ByRef e As System.Windows.Forms.KeyPressEventArgs)
        KeyPress_AlphaNumeric(e)

        If Not (e.KeyChar = vbBack Or e.KeyChar = "Y" Or e.KeyChar = "N") Then
            e.KeyChar = Nothing
        End If
    End Sub

    'Function KeyReplace_Numeric(ByVal vKey As String) As String
    '    Dim i As Integer, C As String

    '    KeyReplace_Numeric = ""
    '    For i = 1 To Len(vKey)
    '        C = Mid(vKey, i, 1)
    '        If C < "0" Or C > "9" Then C = ""
    '        KeyReplace_Numeric = KeyReplace_Numeric & C
    '    Next i
    'End Function

    'Function KeyReplace_AlphaNumeric(ByVal vKey As String) As String
    '    Dim i As Integer, C As String

    '    KeyReplace_AlphaNumeric = ""
    '    For i = 1 To Len(vKey)
    '        C = Mid(vKey, i, 1)
    '        If (C >= "0" And C <= "9") Or (C >= "a" And C <= "z") Or (C >= "A" And C <= "Z") Then
    '        Else
    '            C = ""
    '        End If
    '        KeyReplace_AlphaNumeric = KeyReplace_AlphaNumeric & C
    '    Next i
    'End Function

End Class
