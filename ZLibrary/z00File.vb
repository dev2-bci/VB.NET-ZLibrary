' File consist of all the File / Document / Path / Folder related functions

Option Explicit On
Imports System.IO
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Drawing.Imaging

Public Class z00File

    Public Const INVALID_HANDLE_VALUE = -1
    Public Const MAX_PATH = 260

    Public Const REG_NONE As Long = 0
    Public Const REG_SZ As Long = 1
    Public Const REG_EXPAND_SZ As Long = 2
    Public Const REG_BINARY As Long = 3
    Public Const REG_DWORD As Long = 4
    Public Const ERROR_SUCCESS As Long = 0
    Public Const ERROR_ACCESS_DENIED As Long = 5
    Public Const ERROR_NO_MORE_ITEMS As Long = 259
    Public Const HKEY_CLASSES_ROOT As Long = &H80000000

#Region "DOCUMENT"
    Function Document_Array() As Object
        Return Document_Array("SALES")
    End Function

    Function Document_Exist(ByVal vDocument) As Boolean
        Return Document_Exist("SALES", vDocument)
    End Function

    Public Function Document_Array(ByVal acctType As String) As Object

        Dim lsDocType As New List(Of String)

        Try
            Select Case acctType
                Case "SALES"
                    lsDocType.Add("CREDIT NOTE    ARCN   ")
                    lsDocType.Add("DEBIT NOTE     ARDN   ")
                    lsDocType.Add("SALES INVOICE  ARIN   ")
                    lsDocType.Add("SALES JOURNAL  ARSJ   ")
                    If vpMod0270 Then
                        lsDocType.Add("DISCOUNT NOTE  ARDC   ")
                    End If
                Case "PAYABLE"
                    lsDocType.Add("PAYABLE INVOICE  APIN   ")
                    lsDocType.Add("CREDIT NOTE      APCN   ")
            End Select
        Catch ex As Exception
            MsgBox("<z00File.Document_Array> " & ex.Message)
        Finally
            Document_Array = lsDocType.ToArray()
        End Try
    End Function

    Public Function Document_Exist(ByVal acctType As String, ByVal vDocument As String) As Boolean
        Dim retval As Object
        Dim obj As Object

        retval = Document_Array(acctType)
        Document_Exist = False

        Try
            For Each obj In retval

                Dim docType As String = ""
                Dim desc As String = ""
                Call getDocInfoByDocument(obj, docType, desc)

                If vDocument = docType Then
                    vpSearchItem1 = docType
                    vpSearchItem2 = desc
                    Document_Exist = True
                    Exit Function
                End If
            Next
        Catch ex As Exception
            MsgBox("<z00File.Document_Exist> " & ex.Message)
        End Try
    End Function

    Private Sub getDocInfoByDocument(ByVal document As String, ByRef docType As String, ByRef desc As String)
        If document.Trim.Length < 4 Then Exit Sub

        document = document.Trim
        docType = Strings.Right(document, 4)
        desc = Strings.Left(document, document.Length - 4).Trim

    End Sub

    Function SubCode_Exist(ByVal vDocument) As Boolean
        Dim retval As New ArrayList
        Dim STR As String

        retval.Add("DIST")
        retval.Add("ARIN")
        retval.Add("APIN")
        retval.Add("STCK")
        retval.Add("STID")
        retval.Add("GRNT")
        retval.Add("LWCL")
        retval.Add("LWCS")
        retval.Add("LWPF")
        retval.Add("PROJ")
        retval.Add("HPIN")
        retval.Add("HPHS")
        retval.Add("HPCS")
        retval.Add("HPFI")
        retval.Add("HPFS")
        retval.Add("VEST")
        retval.Add("VEIS")
        retval.Add("VEIP")
        retval.Add("VESL")
        retval.Add("VEPU")
        retval.Add("VECM")
        retval.Add("MIIN")
        retval.Add("MIPR")

        SubCode_Exist = False
        Try
            For Each STR In retval
                If vDocument = STR Then
                    SubCode_Exist = True
                    Exit Function
                End If
            Next
        Catch ex As Exception
            MsgBox("<z00File.SubCode_Exist> " & ex.Message)
        End Try
    End Function

    Function File_Copy(ByVal sFileName As String, ByVal dFileName As String, _
  Optional ByVal FailIfDestExists As Boolean = False) As Boolean
        Try
            File.Copy(sFileName, dFileName, FailIfDestExists)
            File_Copy = True
        Catch ex As Exception
            File_Copy = False
        End Try
    End Function

    Function Directory_Exist(ByVal vDirectory As String) As Boolean
        Directory_Exist = False
        Try
            Dim oDir As New Scripting.FileSystemObject
            Directory_Exist = oDir.FolderExists(vDirectory)
            oDir = Nothing
        Catch ex As Exception
            MsgBox("<z00File.Directory_Exist> " & ex.Message)
        End Try
    End Function

    Function isPhoto(ByVal FileName As String) As Boolean
        isPhoto = False
        Try
            Dim fs As System.IO.FileStream
            fs = New System.IO.FileStream(FileName, IO.FileMode.Open, IO.FileAccess.Read)
            Dim tempPicBox As New PictureBox
            tempPicBox.Image = System.Drawing.Image.FromStream(fs)
            fs.Close()
            isPhoto = True
        Catch ex As Exception
            isPhoto = False
        End Try
    End Function

    Function Directory_Create_Full(ByVal vDirectory As String) As String
        Directory_Create_Full = ""
        Try
            Dim LSdir() As String, i As Integer, LSdirToCr8 As String
            LSdir = Split(vDirectory, "\")
            LSdirToCr8 = ""

            For i = LBound(LSdir) To UBound(LSdir) - 1
                LSdirToCr8 = LSdirToCr8 & LSdir(i) & "\"

                If Directory_Exist(LSdirToCr8) = False Then
                    Directory_Create(LSdirToCr8)
                End If
            Next i

        Catch ex As Exception
            MsgBox("<z00File.Directory_Create_Full> " & ex.Message)
        End Try
    End Function

    Function Directory_Create(ByVal vDirectory As String) As String
        Directory_Create = ""
        Try
            Dim s As String
            s = GetPath(vDirectory)
            If Dir(s, vbDirectory) = "" Then
                s = Directory_Create(s)
                MkDir(s)
            End If
            Directory_Create = vDirectory
        Catch ex As Exception
            MsgBox("<z00File.Directory_Create> " & ex.Message & " " & "")
        End Try
    End Function

    Public Function GetPath(ByVal sPath As String) As String
        GetPath = ""
        Try
            GetPath = Left(sPath, InStrRev(sPath, "\", Len(sPath)) - 1)
        Catch ex As Exception
            MsgBox("<z00File.Directory_Create> " & ex.Message)
        End Try
    End Function

    Function File_Valid(ByVal vFile As String)
        Dim x As Integer
        Dim nFile As String

        nFile = ""

        For x = 1 To Len(vFile)
            If Mid(vFile, x, 1) = "\" Or _
                Mid(vFile, x, 1) = "/" Or _
                Mid(vFile, x, 1) = ";" Or _
                Mid(vFile, x, 1) = "*" Or _
                Mid(vFile, x, 1) = "?" Or _
                Mid(vFile, x, 1) = """" Or _
                Mid(vFile, x, 1) = "<" Or _
                Mid(vFile, x, 1) = ">" Or _
                Mid(vFile, x, 1) = "|" Then

                nFile = nFile & "-"
            Else
                nFile = nFile & Mid(vFile, x, 1)
            End If
        Next
        File_Valid = nFile
    End Function
    'no finish
    Function File_Open(ByVal pFileName As String) As Boolean
        File_Open = False
        'Dim lExtension As String
        'Dim lType As String, lCommandLine As String
        'Dim i As Integer = 0

        'File_Open = False
        'lExtension = "." + GetFileExtension(pFileName)

        'If Len(lExtension) > 1 Then
        '    If InStr(1, pFileName, " ") <> 0 Then
        '        pFileName = """" + pFileName + """"
        '    End If

        '    lType = regQuery_A_Key(HKEY_CLASSES_ROOT, lExtension, "")

        '    If lType = "" Then
        '        Exit Function
        '    End If

        '    lCommandLine = regQuery_A_Key(HKEY_CLASSES_ROOT, _
        '    lType + "\shell\open\command", "")

        '    If lCommandLine = "" Then
        '        Exit Function
        '    End If

        '    If Not cls00Regional.String_Replace(lCommandLine, "%1", _
        '        pFileName) Then
        '        lCommandLine = lCommandLine + " " + pFileName
        '    End If

        '    Call Shell(lCommandLine, vbMaximizedFocus)
        '    File_Open = True
        'End If
    End Function

    Public Function GetFileExtension(ByVal pFileName As String) As String
        GetFileExtension = ""
        Dim i As Integer

        i = Len(pFileName)
        While Mid(pFileName, i, 1) <> "."
            i = i - 1
            If i = 0 Then
                Exit Function
            End If
        End While

        GetFileExtension = Right(pFileName, Len(pFileName) - i)
    End Function

    Public Declare Function RegOpenKey Lib "advapi32.dll" _
  Alias "RegOpenKeyA" (ByVal HKey As Long, ByVal lpSubKey As _
  String, ByVal phkResult As Long) As Long

    Public Declare Function RegCloseKey Lib "advapi32.dll" _
    (ByVal HKey As Long) As Long

    ' Public Declare Function RegQueryValueEx Lib "advapi32.dll" _
    'Alias "RegQueryValueExA" (ByVal HKey As Long, _
    'ByVal lpValueName As String, ByVal lpReserved As Long, _
    'ByVal lpType As Long, ByVal lpData As any, ByVal lpcbData As Long) As Long

    Public Function regQuery_A_Key(ByVal HKey As Long, _
                      ByVal sRegKeyPath As String, _
                      ByVal sRegSubKey As String) As Object
        Dim iPos As Integer
        Dim lKeyHandle As Long
        Dim lRet As Long
        Dim lDataType As Long
        Dim lBufferSize As Long
        Dim lBuffer As Long
        Dim sBuffer As String
        Dim arBuffer() As Byte = Nothing

        lKeyHandle = 0
        lBufferSize = 0
        lRet = RegOpenKey(HKey, sRegKeyPath, lKeyHandle)

        If lKeyHandle = 0 Then
            regQuery_A_Key = ""
            lRet = RegCloseKey(lKeyHandle)
            Exit Function
        End If

        'lRet = RegQueryValueEx(lKeyHandle, sRegSubKey, 0&, _
        '                lDataType, ByVal 0&, lBufferSize)

        If lKeyHandle = 0 Then
            regQuery_A_Key = ""
            lRet = RegCloseKey(lKeyHandle)
            Exit Function
        End If

        Select Case lDataType
            Case REG_SZ
                sBuffer = Space(lBufferSize)
                'lRet = RegQueryValueEx(lKeyHandle, sRegSubKey, 0&, 0&, ByVal sBuffer, lBufferSize)

                If lRet <> ERROR_SUCCESS Then
                    regQuery_A_Key = ""
                Else
                    iPos = InStr(1, sBuffer, Chr(0))

                    If iPos > 0 Then
                        regQuery_A_Key = Left(sBuffer, iPos - 1)
                    Else
                        regQuery_A_Key = sBuffer
                    End If
                End If

            Case REG_DWORD
                'lRet = RegQueryValueEx(lKeyHandle, sRegSubKey, _
                '            0&, lDataType, lBuffer, 4&)
                If lRet <> ERROR_SUCCESS Then
                    regQuery_A_Key = ""
                Else
                    regQuery_A_Key = lBuffer
                End If

            Case Else
                regQuery_A_Key = ""
        End Select
        lRet = RegCloseKey(lKeyHandle)
    End Function

    Function IFileType_Exist(vIFileType) As Boolean
        Dim retval As Object
        Dim obj

        retval = IFileType_Array()

        For Each obj In retval
            If vIFileType = Trim(Left(obj, 4)) Then
                IFileType_Exist = True
                Exit Function
            End If
        Next

        IFileType_Exist = False
    End Function

    Function IFileType_Array() As Object
        Dim x(17) As String
        x(0) = "ASF - WINDOW MEDIA FILE"
        x(1) = "AVI - AUDIO VISUAL INTERFACE"
        x(2) = "BMP - BITMAP"
        x(3) = "DWG - AUTOCAD DRAWING"
        x(4) = "EML - MS EMAIL"
        x(5) = "FXR - WINFAX"
        x(6) = "GIF"
        x(7) = "JPG"
        x(8) = "MP3 - MP3 AUDIO"
        x(9) = "MPEG - MPEG VIDEO"
        x(10) = "MPP - MS PROJECT"
        x(11) = "OFT - MS OUTLOOK"
        x(12) = "PDF - ACROBAT"
        x(13) = "PPT - POWERPOINT PRESENTATIONS"
        x(14) = "PPS - POWERPOINT SHOWS"
        x(15) = "TIFF"
        x(16) = "VSD - MS VISIO"

        IFileType_Array = x
    End Function

    Public Function CreateThumbnail(lcFilename As String, lnWidth As Integer, lnHeight As Integer) As Bitmap

        Dim bmpOut As System.Drawing.Bitmap = Nothing

        Try
            Dim loBMP As New Bitmap(lcFilename)
            Dim loFormat As ImageFormat = loBMP.RawFormat

            Dim lnRatio As Decimal
            Dim lnNewWidth As Integer = 0
            Dim lnNewHeight As Integer = 0

            If loBMP.Width < lnWidth AndAlso loBMP.Height < lnHeight Then
                Return loBMP
            End If

            If loBMP.Width > loBMP.Height Then
                lnRatio = CDec(lnWidth) / loBMP.Width
                lnNewWidth = lnWidth
                Dim lnTemp As Decimal = loBMP.Height * lnRatio
                lnNewHeight = CInt(lnTemp)
            Else
                lnRatio = CDec(lnHeight) / loBMP.Height
                lnNewHeight = lnHeight
                Dim lnTemp As Decimal = loBMP.Width * lnRatio
                lnNewWidth = CInt(lnTemp)
            End If


            bmpOut = New Bitmap(lnNewWidth, lnNewHeight)
            Dim g As Graphics = Graphics.FromImage(bmpOut)
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality
            g.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality
            g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality
            g.FillRectangle(Brushes.White, 0, 0, lnNewWidth, lnNewHeight)
            g.DrawImage(loBMP, 0, 0, lnNewWidth, lnNewHeight)

            loBMP.Dispose()
        Catch
            Return Nothing
        End Try
        Return bmpOut
    End Function

    Public Function CreateThumbnail(lnImage As Image, lnWidth As Integer, lnHeight As Integer) As Bitmap

        Dim bmpOut As System.Drawing.Bitmap = Nothing

        Try
            Dim loBMP As New Bitmap(lnImage)
            Dim loFormat As ImageFormat = loBMP.RawFormat

            Dim lnRatio As Decimal
            Dim lnNewWidth As Integer = 0
            Dim lnNewHeight As Integer = 0

            If loBMP.Width < lnWidth AndAlso loBMP.Height < lnHeight Then
                Return loBMP
            End If

            If loBMP.Width > loBMP.Height Then
                lnRatio = CDec(lnWidth) / loBMP.Width
                lnNewWidth = lnWidth
                Dim lnTemp As Decimal = loBMP.Height * lnRatio
                lnNewHeight = CInt(lnTemp)
            Else
                lnRatio = CDec(lnHeight) / loBMP.Height
                lnNewHeight = lnHeight
                Dim lnTemp As Decimal = loBMP.Width * lnRatio
                lnNewWidth = CInt(lnTemp)
            End If


            bmpOut = New Bitmap(lnNewWidth, lnNewHeight)
            Dim g As Graphics = Graphics.FromImage(bmpOut)
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality
            g.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality
            g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality
            g.FillRectangle(Brushes.White, 0, 0, lnNewWidth, lnNewHeight)
            g.DrawImage(loBMP, 0, 0, lnNewWidth, lnNewHeight)

            loBMP.Dispose()
        Catch
            Return Nothing
        End Try
        Return bmpOut
    End Function
#End Region

End Class
