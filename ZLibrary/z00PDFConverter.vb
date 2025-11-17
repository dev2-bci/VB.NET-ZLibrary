Imports System.IO
Imports System.Threading
Imports GeneralConverter.Converter

Public Class z00PDFConverter

    Dim TMP_TEXT_PATH As String = AppDomain.CurrentDomain.BaseDirectory & "PDF"
    Dim CONVERTER_PASSCODE As String = "84PDF8KPTF52A1AYYP49"

    Public Function ConvertPDFFile(ByVal ModuleName As String, ByVal pPDFFileName As String, ByRef pTextFile As String) As Boolean
        ConvertPDFFile = False

        Dim TmpTextFile As String = TMP_TEXT_PATH & "\" & ModuleName & "TempPDF.txt"

        If Not Directory.Exists(TMP_TEXT_PATH) Then
            Directory.CreateDirectory(TMP_TEXT_PATH)
        End If

        If File.Exists(TmpTextFile) Then
            Kill(TmpTextFile)
        End If

        Call ConvertPDFToText(pPDFFileName, TmpTextFile)
        If Not File.Exists(TmpTextFile) Then MsgBox("Convert PDF File Error !") : Exit Function
        pTextFile = TmpTextFile

        ConvertPDFFile = True

    End Function

    Private Sub ConvertPDFToText(ByVal pPDFFileName As String, ByVal pTextFile As String)

        Dim p As Process = New Process()
        Dim pi As ProcessStartInfo = New ProcessStartInfo()
        pi.Arguments = " ""-$"" """ & CONVERTER_PASSCODE & """ -table """ & pPDFFileName & """ """ & pTextFile & """"
        pi.FileName = AppDomain.CurrentDomain.BaseDirectory & "PDF2TXT\ocr2any"
        p.StartInfo = pi
        p.Start()

        Do Until Not pIsProcessAlive(p.Id)
            Thread.Sleep(200)
        Loop

    End Sub

    Public Function ConvertPDFToExcel(ByVal pPDFFileName As String, ByRef pExcelFile As String) As Boolean
        ConvertPDFToExcel = False
        Try
            Dim tmpPDFFileName As String = TMP_TEXT_PATH & "\" & "tmp.pdf"
            pExcelFile = TMP_TEXT_PATH & "\" & "tmp.xls"

            If File.Exists(tmpPDFFileName) Then
                Kill(tmpPDFFileName)
            End If

            If File.Exists(pExcelFile) Then
                Kill(pExcelFile)
            End If

            File.Copy(pPDFFileName, tmpPDFFileName)

            AsportPDFGetLicense()

            Pdf2Xls(tmpPDFFileName, TMP_TEXT_PATH & "\")

            Kill(tmpPDFFileName)

            ConvertPDFToExcel = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function pIsProcessAlive(ByVal pProcessID As Integer) As Boolean
        pIsProcessAlive = False

        Try
            Process.GetProcessById(pProcessID)
            pIsProcessAlive = True
        Catch ex As Exception
            pIsProcessAlive = False
        End Try

    End Function

    Private Function AsportPDFGetLicense() As Boolean
        Try
            Dim key As Integer = 94

            Dim reader As New StreamReader("license.dat")
            Dim input As String = reader.ReadToEnd()
            reader.Close()
            Dim ms As New MemoryStream(System.Text.Encoding.UTF8.GetBytes(AsportPDFEncodeDecodeLicense(key, input)))

            Dim aspose As New Aspose.Pdf.License
            aspose.SetLicense(ms)

            AsportPDFGetLicense = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function AsportPDFEncodeDecodeLicense(ByVal key As Integer, ByVal input As String) As String
        Try
            Dim chArray() As Char = input.ToCharArray()
            AsportPDFEncodeDecodeLicense = ""
            For i = 0 To chArray.Length - 1
                AsportPDFEncodeDecodeLicense = AsportPDFEncodeDecodeLicense & Chr(Asc(chArray(i)) Xor key)
            Next
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
