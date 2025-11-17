
Option Explicit On

' Standard Libraries
Imports System.Data.SqlClient
Imports System.Windows.Forms
Imports System.IO
Imports ZSelection
Imports System.Drawing
Imports System.Net
Imports BrightIdeasSoftware
Imports Microsoft.Win32
Imports System.Threading
Imports System.Text
Imports System.Management
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Serialization
Imports ScrollAblePanel

'Imports Microsoft.VisualBasic.PowerPacks.Printing.Compatibility.VB6
Public Class z00Common

    Private Sub pSetScreenBorderColors(ByVal pForm As Form)
        AddHandler pForm.Paint, AddressOf Form_Paint
        AddHandler pForm.SizeChanged, AddressOf Form_SizeChanged
        AddHandler pForm.Shown, AddressOf From_Shown

        If vppSysShowLoading <> "N" Then
            pOpenLoadingForm(pForm)
        End If

        Application.DoEvents()
        pForm.Refresh()
    End Sub

    Public Function pOpenLoadingForm(ByVal pForm As Form) As Boolean
        Try
            Call pCloseLoadingForm(pForm)
            vpLoadingScreen = New f00Loading
            vpLoadingScreen.Location = New Point(Screen.PrimaryScreen.WorkingArea.Width - vpLoadingScreen.Width, Screen.PrimaryScreen.WorkingArea.Height - vpLoadingScreen.Height)
            vpLoadingScreen.ShowInTaskbar = False
            vpLoadingScreen.Show()
            Application.DoEvents()
        Catch ex As Exception
            Throw New Exception("<z00Common.pOpenLoadingForm> " & ex.Message)
        End Try
    End Function

    Private Sub pCloseLoadingForm(ByVal pForm As Form)
        If vppSysShowLoading <> "N" AndAlso Not vpLoadingScreen Is Nothing Then
            If vpLoadingScreen.InvokeRequired Then
                pForm.BeginInvoke(DirectCast(Sub() pCloseLoadingForm(), MethodInvoker))
            Else
                Call pCloseLoadingForm()
            End If
        End If
    End Sub

    Public Sub pCloseLoadingForm()
        If vpLoadingScreen IsNot Nothing Then
            vpLoadingScreen.Close()
            vpLoadingScreen.Dispose()
        End If
    End Sub

    Private Sub Form_Paint(sender As System.Object, e As System.Windows.Forms.PaintEventArgs)
        If vppSysFormOutLineColour.Trim = "" Then Exit Sub
        Form_SizeChanged(sender, Nothing)
        vpBorderColor = ColorTranslator.FromHtml(vppSysFormOutLineColour)
        ControlPaint.DrawBorder(e.Graphics, vpFormRectangle, vpBorderColor, vpBorderWidth, ButtonBorderStyle.Solid, vpBorderColor, vpBorderWidth, ButtonBorderStyle.Solid, vpBorderColor, vpBorderWidth, ButtonBorderStyle.Solid, vpBorderColor, vpBorderWidth, ButtonBorderStyle.Solid)
    End Sub

    Private Sub Form_SizeChanged(sender As Object, e As EventArgs)
        vpFormRectangle = New Rectangle(0, 0, sender.Width - 20, sender.Height - 40)
    End Sub

    Private Sub From_Shown(sender As Object, e As EventArgs)
        Dim CallForm As Form = CType(sender, Form)
        Call pCloseLoadingForm(CallForm)
    End Sub

    Public Sub SetScreenType(ByVal screenType As String)
        SyncLock vpScreenTypeNoUnderline
            vpScreenTypeNoUnderline = screenType
            If vpScreenTypeNoUnderline.Equals(String.Empty) Then
                vpScreenType = ""
            Else
                vpScreenType = "_" & vpScreenTypeNoUnderline
            End If
        End SyncLock
    End Sub

    Public Sub ResetScreenType()
        Call SetScreenType(vpScreenTypeBK)
    End Sub

#Region "Common"

    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE [" & pSqlField & "] LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "([" & pSqlField & "],[" & pSqlField2 & "]) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE [" & pSqlField & "]='" & strSysPrefix & "' AND [" & pSqlField2 & "]='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function VHP01_HPFLTS01_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        VHP01_HPFLTS01_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",ENTRY_NO) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            VHP01_HPFLTS01_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Sub PositionRecordInListView(ByVal pListView As ListView, ByVal pCode As String, ByVal TableName As String, ByVal ItemName As String)
        If pListView.Items.Count < 1 Then Exit Sub

        Dim ds As DataSet = cls00Connection.getDataSet("Select * from " & TableName & " where code = " & pCode)
        Dim item As ListViewItem

        item = pListView.FindItemWithText(GetDsValue(ds, ItemName), False, 0, True)
        If Not item Is Nothing Then
            pListView.Items.Item(item.Index).Selected = True
            pListView.Items.Item(item.Index).EnsureVisible()
        End If
        item = Nothing

        pListView.Select()
    End Sub

    Public Sub PositionRecordInListViewZW(ByVal pListView As ListView, ByVal pCode As String, ByVal TableName As String, ByVal ItemName As String)
        If pListView.Items.Count < 1 Then Exit Sub

        Dim ds As DataSet = cls00Connection.getDataSetZW("Select * from " & TableName & " where code = " & pCode)
        Dim item As ListViewItem

        item = pListView.FindItemWithText(GetDsValue(ds, ItemName), False, 0, True)
        If Not item Is Nothing Then
            pListView.Items.Item(item.Index).Selected = True
            pListView.Items.Item(item.Index).EnsureVisible()
        End If
        item = Nothing

        pListView.Select()
    End Sub

    Public Sub PositionRecordInGrid(ByVal pDataGridView As DataGridView, ByVal pCode As String)
        If pDataGridView.Rows.Count < 1 Then Exit Sub

        'Set all items not selected
        Dim dgvRow As DataGridViewRow = Nothing
        For Each dgvRow In pDataGridView.SelectedRows
            dgvRow.Selected = False
        Next

        Dim dgvCell As DataGridViewCell = Nothing
        For Each dgvCell In pDataGridView.SelectedCells
            dgvCell.Selected = False
        Next

        Dim i As Integer

        For i = 0 To pDataGridView.Rows.Count - 1
            If Not pDataGridView.Rows(i).Cells(0).Value Is Nothing Then
                If pDataGridView.Rows(i).Cells(0).Value.ToString().ToLower = pCode.ToLower Then

                    For j = 0 To pDataGridView.Columns.Count - 1
                        If pDataGridView.Rows(i).Cells(j).Visible = True Then
                            pDataGridView.Rows(i).Cells(j).Selected = True
                            pDataGridView.CurrentCell = pDataGridView.Rows(i).Cells(j)
                            Exit Sub
                        End If
                    Next
                End If
            End If
        Next i
    End Sub

    Public Sub PositionRecordInGrid(ByVal pDataGridView As DataGridView, ByVal pCode As String, ByVal pColumnName As String)
        If pDataGridView.Rows.Count < 1 Then Exit Sub

        If pColumnName = "" Then pColumnName = "Code"

        'Set all items not selected
        Dim dgvRow As DataGridViewRow = Nothing
        For Each dgvRow In pDataGridView.SelectedRows
            dgvRow.Selected = False
        Next

        Dim dgvCell As DataGridViewCell = Nothing
        For Each dgvCell In pDataGridView.SelectedCells
            dgvCell.Selected = False
        Next

        Dim i As Integer

        For i = 0 To pDataGridView.Rows.Count - 1
            If Not pDataGridView.Rows(i).Cells(0).Value Is Nothing Then
                If pDataGridView.Rows(i).Cells(0).Value.ToString().ToLower = pCode.ToLower Then
                    pDataGridView.Rows(i).Cells(pDataGridView.Columns(pColumnName).Index).Selected = True
                    pDataGridView.CurrentCell = pDataGridView.Rows(i).Cells(pDataGridView.Columns(pColumnName).Index)
                    Return
                End If
            End If
        Next i
    End Sub

    Public Sub PositionRecordInGridIndex(ByVal pDataGridView As DataGridView, ByVal pCode As String, Optional index? As Integer = Nothing)
        If pDataGridView.Rows.Count < 1 Then Exit Sub

        'Set all items not selected
        Dim dgvRow As DataGridViewRow = Nothing
        For Each dgvRow In pDataGridView.SelectedRows
            dgvRow.Selected = False
        Next

        Dim dgvCell As DataGridViewCell = Nothing
        For Each dgvCell In pDataGridView.SelectedCells
            dgvCell.Selected = False
        Next

        Dim i As Integer

        For i = 0 To pDataGridView.Rows.Count - 1
            If Not pDataGridView.Rows(i).Cells(0).Value Is Nothing Then
                If pDataGridView.Rows(i).Cells(0).Value.ToString().ToLower = pCode.ToLower Then
                    pDataGridView.Rows(i).Cells(0).Selected = True
                    If index Is Nothing Then
                        pDataGridView.CurrentCell = pDataGridView.Rows(i).Cells(1)
                    Else
                        Dim colindex As Integer = Val(CStr(index))
                        pDataGridView.CurrentCell = pDataGridView.Rows(i).Cells(colindex)
                    End If
                    Return
                End If
            End If
        Next i
    End Sub

    Public Sub pShowImage(ByVal path As String, ByRef picbox As PictureBox, ByVal picName As String)
        If path = "" Then
            picbox.Visible = False
        End If

        If File.Exists(path & "\" & picName & ".jpg") = True Then
            picbox.Visible = True

            picbox.Image = Drawing.Image.FromFile(path & "\" & picName & ".jpg")

        Else
            picbox.Visible = False
        End If

    End Sub

    Public Function pImageNum(ByVal path As String, ByVal picName As String) As Integer
        pImageNum = 0
        If path = "" Or picName = "" Then
            Exit Function
        End If
        Dim Tail As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ", X As String = ""

        For I = 1 To Tail.Length
            X = Right(Left(Tail, I), 1)
            If File.Exists(path & "\" & picName & "-" & X & ".jpg") = True Then
                pImageNum = pImageNum + 1
            End If
        Next I
    End Function

    Public Sub InitMain(ByVal pDrLogin As System.Data.SqlClient.SqlDataReader)
        Try
            Call cls07Parameter.Parameter_Retrieve() ' Retrieve all the SysParameter for usage throughout the program

            Call cls00KeyRead.Modules(pDrLogin) ' Retrieve all the ZSoft Setup Modules for usage throughout the program

            Call cls05GroupAuthority.GroupAuthority_Retrieve(vpGroupAuthority) ' Retrieve all the GroupAuthority for usage throughout the program

            vpSecLevel = cls05GroupAuthority.SecLevel_Retrieve(vpStaffId)

        Catch ex As Exception
            MsgBox("<z00Common.InitMain> " & ex.Message)
        End Try
    End Sub

    Public Function Administrator_Right() As Boolean
        Administrator_Right = True
        cls00Regional.ClearAllSearchItems()
        vpSearchItem1 = ""
        vpSearchItem2 = "ADMINISTRATOR"
        vpSearchItem3 = ""

        Dim f00Security As New f00Security
        f00Security.Text = "ADMINISTRATOR RIGHT"
        f00Security.ShowDialog()

        If vpError = True Then
            Administrator_Right = False
        End If
        f00Security.Close()
        f00Security.Dispose()

        cls00Regional.ClearAllSearchItems()
    End Function

    Public Function InitSqlCode_ZNSetup(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_ZNSetup = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE [" & pSqlField & "] LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "([" & pSqlField & "],[" & pSqlField2 & "],CompanyNo) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 2) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE [" & pSqlField & "]='" & strSysPrefix & "' AND [" & pSqlField2 & "]='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_ZNSetup = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Function InitSqlCode_Language(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        Dim vSqlServer As String = "", vpConnstrLanguage As String = ""
        vSqlServer = cls00CommandLine.getKeyfile
        vpConnstrLanguage = "Persist Security Info=true;Data Source = " & vSqlServer & ";Initial Catalog = " & "ZLANGUAGE" & ";User ID = " & vpDBUserid & ";Password =" & vpDBPassword & " ;"
        InitSqlCode_Language = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE [" & pSqlField & "] LIKE 'SYS-RANDOM%' AND [" & pSqlField2 & "]='" & pSqlField2Value & "'", vpConnstrLanguage) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "([" & pSqlField & "],[" & pSqlField2 & "],EnglishChar,FormName) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & New Random().Next & "','" & New Random().Next & "')"

            If cls00Connection.UpdateData(strInsert, vpConnstrLanguage) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE [" & pSqlField & "]='" & strSysPrefix & "' AND [" & pSqlField2 & "]='" & pSqlField2Value & "' ", vpConnstrLanguage)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_Language = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function GenerateMachineID()
        Dim ComputerName As String = "localhost"
        Dim Scope As ManagementScope
        Scope = New ManagementScope(String.Format("\\{0}\root\CIMV2", ComputerName), Nothing)
        Scope.Connect()
        Dim Query As ObjectQuery = New ObjectQuery("SELECT UUID FROM Win32_ComputerSystemProduct")
        Dim Searcher As ManagementObjectSearcher = New ManagementObjectSearcher("SELECT UUID FROM Win32_ComputerSystemProduct")
        Dim moc As ManagementObjectCollection = Searcher.[Get]()
        Dim mo As ManagementObject = moc.OfType(Of ManagementObject)().FirstOrDefault()
        Return mo("UUID").ToString()
    End Function

    Public Function WebAPIPost(ByVal url As String, ByVal param As Object) As String
        Dim res As String = WebAPIPostDebug(url, param)
        If res.StartsWith("Error: ") Then res = ""
        Return res
    End Function

    Public Function WebAPIPostDebug(ByVal url As String, ByVal param As Object) As String
        Using client As New WebClient
            Try
                client.UseDefaultCredentials = False
                client.Headers.Add(HttpRequestHeader.ContentType, "application/json")
                client.Encoding = System.Text.Encoding.UTF8

                Dim response As String = ""
                Dim setting As JsonSerializerSettings = New JsonSerializerSettings()
                setting.ContractResolver = New CamelCasePropertyNamesContractResolver()
                response = client.UploadString(url, "POST", JsonConvert.SerializeObject(param, setting))
                Return IIf(response Is Nothing, "", response)
            Catch ex As Exception
                Return "Error: " & ex.Message
            End Try
        End Using
    End Function

    Public Sub UIThreadInvoke(ByVal form As Form, action As Action)
        If form.InvokeRequired Then
            form.BeginInvoke(DirectCast(Sub() action(), MethodInvoker))
        Else
            action()
        End If
    End Sub

    Public Function QuickImport(ByVal pVariable As String, ByVal pCase As String) As Boolean
        QuickImport = False
        Try
            If pVariable.Trim.Length > 0 Then
                Dim rocess_ZImportExcel As Integer = Shell("""ZImportExcel.exe""" & " " & vpSqlServer & ",999," & pCase & "," & vpStaffId & "," & vpStaffName & "," & vpGroupAuthority & "," & vpCompanyNo & ", , , ," & pVariable & ",", AppWinStyle.NormalFocus)

                Dim ps = Process.GetProcessById(rocess_ZImportExcel)
                ps.WaitForExit()
                QuickImport = True
            End If
        Catch ex As Exception
            Throw New Exception("<m02Quotation.QuickImport> " & ex.Message)
        End Try
    End Function

    Public Function Open_Excel() As String
        Try
            Dim LSdir As String
            Open_Excel = ""
            Dim OpenFileDialog1 As New OpenFileDialog
            With OpenFileDialog1
                .Filter = "Excel Files (*.xls),(*.xlsx)|*.xls;*.xlsx"
                LSdir = vppDirImportData
                If Strings.Right(LSdir, 1) = "\" Then LSdir = Strings.Left(LSdir, Len(LSdir) - 1)
                .FileName = LSdir
                .Title = "Import"
                If .ShowDialog = DialogResult.OK Then
                    Open_Excel = .FileName
                End If
            End With
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub ProcessNullFieldForTodayAddRecord(ByVal tableName As String, ByVal fieldEntryDate As String, ByVal connstr As String)
        Call cls00Common.pProcessNullFields(tableName, connstr, "[" & fieldEntryDate & "]>CONVERT(DATE, GETDATE())")
    End Sub

    Public Sub BulkCopyGenerateCol(ByRef pdt As DataTable, pColName As String, pType As String)
        Using ColName As New DataColumn
            ColName.DataType = System.Type.GetType(pType)
            ColName.ColumnName = pColName
            pdt.Columns.Add(ColName)
        End Using
    End Sub

#End Region

#Region "Form Control"

    Public Sub pFormTextBoxControlWithCapsControl(ByVal pForm As System.Windows.Forms.Form, ByVal pFormID As String, ByVal pIsApplyCapsOn As Boolean)
        Call pResizeScreen(pForm)
        Call pSetScreenBorderColors(pForm)

        pForm.KeyPreview = True
        pForm.BackColor = vScreenBackColor

        Dim lsTabStop As IList(Of String) = New List(Of String)
        Dim HasScreenTabSetup As Boolean = False
        If vpMod0729 Then
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m07FormSetup WHERE FormID ='" & pFormID & "'")
            For i = 0 To RowCount(dsTmp) - 1
                If CBool(IIf(GetDsValue(dsTmp, "TabStop", i) = "", False, GetDsValue(dsTmp, "TabStop", i))) Then
                    lsTabStop.Add(GetDsValue(dsTmp, "TextBoxID", i))
                End If
                HasScreenTabSetup = True
            Next
        End If

        For Each ctl As Control In pForm.Controls
            Call pFormTextBoxControlForEachControl(ctl, lsTabStop, HasScreenTabSetup, pIsApplyCapsOn)
        Next
    End Sub

    Public Sub pFormTextBoxControl(ByVal pForm As System.Windows.Forms.Form, Optional pFormID As String = "")
        Call pFormTextBoxControlWithCapsControl(pForm, pFormID, True)
    End Sub

    Private Sub pFormTextBoxControlForEachControl(ByVal pControl As Control, ByVal pLsTabStop As IList(Of String), ByVal pHasScreenTabSetup As Boolean, ByVal pIsApplyCapsOn As Boolean)
        If TypeOf pControl Is TextBox Then
            Dim text As TextBox = CType(pControl, TextBox)
            AddHandler text.Enter, AddressOf pFieldEnter
            AddHandler text.Leave, AddressOf pFieldLeave
            If pHasScreenTabSetup Then
                If pLsTabStop.Contains(text.Name) Then
                    AddHandler text.ReadOnlyChanged, AddressOf pReadOnlyChanged_TabStop
                Else
                    AddHandler text.ReadOnlyChanged, AddressOf pReadOnlyChanged_TabNotStop
                End If
            Else
                AddHandler text.ReadOnlyChanged, AddressOf pReadOnlyChanged
            End If
            AddHandler text.GotFocus, AddressOf TextBox_GotFocus
            Call pSetTextInfoByReadOnly(text)
            If pIsApplyCapsOn Then Call pSetCapsOn(text)

        ElseIf TypeOf pControl Is RichTextEx Then
            Dim RichTextEx As RichTextEx = CType(pControl, RichTextEx)
            AddHandler RichTextEx.Enter, AddressOf pFieldEnter
            AddHandler RichTextEx.Leave, AddressOf pFieldLeave
            If pHasScreenTabSetup Then
                If pLsTabStop.Contains(RichTextEx.Name) Then
                    AddHandler RichTextEx.ReadOnlyChanged, AddressOf pReadOnlyChanged_TabStop
                Else
                    AddHandler RichTextEx.ReadOnlyChanged, AddressOf pReadOnlyChanged_TabNotStop
                End If
            Else
                AddHandler RichTextEx.ReadOnlyChanged, AddressOf pReadOnlyChanged
            End If
            AddHandler RichTextEx.GotFocus, AddressOf RTB_GotFocus
            Call pSetTextInfoByReadOnly(RichTextEx)

        ElseIf TypeOf pControl Is MaskedTextBox Then
            Dim text As MaskedTextBox = CType(pControl, MaskedTextBox)
            AddHandler text.Enter, AddressOf pFieldEnter
            AddHandler text.Leave, AddressOf pFieldLeave
            If pHasScreenTabSetup Then
                If pLsTabStop.Contains(text.Name) Then
                    AddHandler text.ReadOnlyChanged, AddressOf pReadOnlyChanged_TabStop
                Else
                    AddHandler text.ReadOnlyChanged, AddressOf pReadOnlyChanged_TabNotStop
                End If
            Else
                AddHandler text.ReadOnlyChanged, AddressOf pReadOnlyChanged
            End If
            AddHandler text.LostFocus, AddressOf mskDate_LostFocus
            AddHandler text.GotFocus, AddressOf mskDate_GotFocus
            Call pSetTextInfoByReadOnly(text)
        ElseIf TypeOf pControl Is DataGridView Then
            Dim dgv As DataGridView = CType(pControl, DataGridView)
            dgv.DefaultCellStyle.BackColor = vGridOddLine
            dgv.AlternatingRowsDefaultCellStyle.BackColor = vGridEvenLine
            dgv.DefaultCellStyle.SelectionBackColor = vGridHighlight
            dgv.DefaultCellStyle.SelectionForeColor = vGridHighlightFont
        ElseIf TypeOf pControl Is ObjectListView Then
            Dim olv As ObjectListView = CType(pControl, ObjectListView)
            olv.UnfocusedSelectedBackColor = System.Drawing.SystemColors.Highlight
            olv.UnfocusedSelectedForeColor = System.Drawing.Color.White
        ElseIf TypeOf pControl Is TabControl Then
            Dim tab As TabControl = CType(pControl, TabControl)
            For i = 0 To tab.TabPages.Count - 1
                For j = 0 To tab.TabPages(i).Controls.Count - 1
                    Call pFormTextBoxControlForEachControl(tab.TabPages(i).Controls(j), pLsTabStop, pHasScreenTabSetup, pIsApplyCapsOn)
                Next
            Next
        ElseIf TypeOf pControl Is GroupBox Then
            Dim grp As GroupBox = CType(pControl, GroupBox)
            For i = 0 To grp.Controls.Count - 1
                Call pFormTextBoxControlForEachControl(grp.Controls(i), pLsTabStop, pHasScreenTabSetup, pIsApplyCapsOn)
            Next
        ElseIf TypeOf pControl Is Panel Then
            Dim pnl As Panel = CType(pControl, Panel)
            For i = 0 To pnl.Controls.Count - 1
                Call pFormTextBoxControlForEachControl(pnl.Controls(i), pLsTabStop, pHasScreenTabSetup, pIsApplyCapsOn)
            Next

        ElseIf TypeOf pControl Is ScrollAblePanelControl Then
            Dim pnl As ScrollAblePanelControl = CType(pControl, ScrollAblePanelControl)
            For i = 0 To pnl.EditablePanel.Controls.Count - 1
                Call pFormTextBoxControlForEachControl(pnl.EditablePanel.Controls(i), pLsTabStop, pHasScreenTabSetup, pIsApplyCapsOn)
            Next
        End If

    End Sub

    Public Sub pClearMaskedTextBoxField(ByVal pForm As System.Windows.Forms.Form, Optional pFormID As String = "")
        For Each pControl As Control In pForm.Controls
            If TypeOf pControl Is MaskedTextBox Then
                Dim MaskedText As MaskedTextBox = CType(pControl, MaskedTextBox)
                AddHandler MaskedText.Enter, AddressOf pFieldEnter
                AddHandler MaskedText.Leave, AddressOf pFieldLeave
                If MaskedText.Text = "01/01/1900" Or MaskedText.Text = "01/01/1990" Or MaskedText.Text = "31/12/2099" Or MaskedText.Text = "31/12/2050" Or MaskedText.Text = "01/01/1950" Then
                    MaskedText.Text = ""
                End If
            End If
        Next
    End Sub

    Private Sub pSetTextInfoByReadOnly(ByVal pControls As Object)
        pControls.TabStop = Not pControls.ReadOnly
        pControls.BackColor = getTexColor(pControls.ReadOnly)
    End Sub

    Private Function getTexColor(ByVal isReadonly As Boolean) As Color
        If isReadonly Then
            If vppSysReadonlyTextColour.Equals("") Then
                Return vTBReadOnlyColor
            Else
                Return ColorTranslator.FromHtml(vppSysReadonlyTextColour)
            End If
        Else
            If vppSysEditableTextColour.Equals("") Then
                Return vTBEditableColor
            Else
                Return ColorTranslator.FromHtml(vppSysEditableTextColour)
            End If
        End If
    End Function

    Public Sub pResizeScreen(ByRef pForm As System.Windows.Forms.Form)
        If pForm.Height > Screen.PrimaryScreen.Bounds.Height Then
            pForm.Height = Screen.PrimaryScreen.Bounds.Height
        End If

        If pForm.Width > Screen.PrimaryScreen.Bounds.Width Then
            pForm.Width = Screen.PrimaryScreen.Bounds.Width
        End If

    End Sub

    Public Sub mskDate_LostFocus(ByVal sender As Object, ByVal e As EventArgs)
        Dim mskDate As MaskedTextBox = DirectCast(sender, MaskedTextBox)
        If mskDate.Mask = "00/00/0000" Or mskDate.Mask = "##/##/####" Then
            If mskDate.Text = vpMaskDate Then
                Exit Sub
            ElseIf Not IsDate(mskDate.Text) Then
                MsgBox("Invalid Date Format !")
                mskDate.Focus()
                mskDate.SelectAll()
            End If
        End If
    End Sub

    Private Sub mskDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        Dim MaskTextBoxController As MaskedTextBox = DirectCast(sender, MaskedTextBox)

        MaskTextBoxController.SelectAll()
    End Sub

    Private Sub RTB_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        Dim TextBoxController As RichTextEx = DirectCast(sender, RichTextEx)
        If TextBoxController.Multiline Then
            TextBoxController.SelectionStart = 0
        Else
            TextBoxController.SelectAll()
        End If
    End Sub

    Private Sub TextBox_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        Dim TextBoxController As TextBox = DirectCast(sender, TextBox)
        If TextBoxController.Multiline Then
            TextBoxController.SelectionStart = 0
        Else
            TextBoxController.SelectAll()
        End If
    End Sub

    Private Sub pSetCapsOn(ByVal pController As TextBox)
        Try
            If pController.Tag IsNot Nothing Then
                If pController.Tag.ToString.ToUpper.Contains("CAPS") Then
                    pController.CharacterCasing = CharacterCasing.Upper
                Else
                    If pController.Multiline OrElse pController.Name.ToLower.Contains("descrip") OrElse pController.Name.ToLower.Contains("comment") _
                            OrElse pController.Name.ToLower.Contains("remark") OrElse pController.PasswordChar = "*" OrElse pController.Name.ToLower.Contains("mail") Then
                        pController.CharacterCasing = CharacterCasing.Normal
                    Else
                        If vppZSoftCapsOn = "N" Then
                            pController.CharacterCasing = CharacterCasing.Normal
                        Else
                            pController.CharacterCasing = CharacterCasing.Upper
                        End If
                    End If
                End If
            Else
                If pController.Multiline OrElse pController.Name.ToLower.Contains("descrip") OrElse pController.Name.ToLower.Contains("comment") _
                           OrElse pController.Name.ToLower.Contains("remark") OrElse pController.PasswordChar = "*" OrElse pController.Name.ToLower.Contains("mail") Then
                    pController.CharacterCasing = CharacterCasing.Normal
                Else
                    If vppZSoftCapsOn = "N" Then
                        pController.CharacterCasing = CharacterCasing.Normal
                    Else
                        pController.CharacterCasing = CharacterCasing.Upper
                    End If
                End If
            End If

        Catch ex As Exception
        End Try
    End Sub

    Public Sub pFieldEnter(ByVal sender As Object, ByVal e As EventArgs) ' Handles TextBox1.Enter
        If sender.ReadOnly = False Then
            If sender.BackColor <> vpFieldColorEnter Then
                vpOrigTextColor = sender.BackColor
            End If
            sender.BackColor = vpFieldColorEnter
        End If
    End Sub

    Public Sub pFieldLeave(ByVal sender As Object, ByVal e As EventArgs) ' Handles TextBox1.KeyPress
        If sender.ReadOnly = False Then
            sender.BackColor = vpOrigTextColor
        End If
    End Sub

    Private Sub pReadOnlyChanged(sender As Object, e As EventArgs)
        sender.TabStop = Not sender.ReadOnly
        sender.BackColor = getTexColor(sender.ReadOnly)
    End Sub

    Private Sub pReadOnlyChanged_TabStop(sender As Object, e As EventArgs)
        Call pReadOnlyChanged(sender, e)
        If Not sender.ReadOnly Then
            If Not vppSysColTabY.Equals(String.Empty) Then
                sender.BackColor = ColorTranslator.FromHtml(vppSysColTabY)
            End If
        End If
    End Sub

    Private Sub pReadOnlyChanged_TabNotStop(sender As Object, e As EventArgs)
        Call pReadOnlyChanged(sender, e)
        If Not sender.ReadOnly Then
            sender.TabStop = False
            If Not vppSysColTabN.Equals(String.Empty) Then
                sender.BackColor = ColorTranslator.FromHtml(vppSysColTabN)
            End If
        End If
    End Sub

    Public Sub pSetTextCaps(ByVal pForm As System.Windows.Forms.Form, ByVal pCapsOn As Boolean)

        For Each ctl As Control In pForm.Controls
            Call pSetTextCapsForEachText(ctl, pCapsOn)
        Next

    End Sub

    Private Sub pSetTextCapsForEachText(ByVal pControl As Control, ByVal pCapsOn As Boolean)
        If TypeOf pControl Is TextBox Then
            Dim text As TextBox = CType(pControl, TextBox)

            If text.Multiline OrElse text.Name.ToLower.Contains("descrip") OrElse text.Name.ToLower.Contains("comment") _
                    OrElse text.Name.ToLower.Contains("remark") OrElse text.Name.ToLower.Contains("mail") Then
                text.CharacterCasing = CharacterCasing.Normal
            Else
                If pCapsOn Then
                    text.CharacterCasing = CharacterCasing.Upper
                Else
                    text.CharacterCasing = CharacterCasing.Normal
                End If
            End If

        ElseIf TypeOf pControl Is TabControl Then
            Dim tab As TabControl = CType(pControl, TabControl)
            For i = 0 To tab.TabPages.Count - 1
                For j = 0 To tab.TabPages(i).Controls.Count - 1
                    Call pSetTextCapsForEachText(tab.TabPages(i).Controls(j), pCapsOn)
                Next
            Next
        ElseIf TypeOf pControl Is GroupBox Then
            Dim grp As GroupBox = CType(pControl, GroupBox)
            For i = 0 To grp.Controls.Count - 1
                Call pSetTextCapsForEachText(grp.Controls(i), pCapsOn)
            Next
        ElseIf TypeOf pControl Is Panel Then
            Dim pnl As Panel = CType(pControl, Panel)
            For i = 0 To pnl.Controls.Count - 1
                Call pSetTextCapsForEachText(pnl.Controls(i), pCapsOn)
            Next
        ElseIf TypeOf pControl Is ScrollAblePanelControl Then
            Dim pnl As ScrollAblePanelControl = CType(pControl, ScrollAblePanelControl)
            For i = 0 To pnl.EditablePanel.Controls.Count - 1
                Call pSetTextCapsForEachText(pnl.EditablePanel.Controls(i), pCapsOn)
            Next
        End If
    End Sub

    Public Sub pScreenSetupDisplayName(ByVal pForm As System.Windows.Forms.Form)
        For Each ctl As Control In pForm.Controls
            Call pScreenSetupDisplayNameByControl(ctl)
        Next
    End Sub

    Private Sub pScreenSetupDisplayNameByControl(ByVal pControl As Control)
        If TypeOf pControl Is TextBox Then
            Dim text As TextBox = CType(pControl, TextBox)
            text.Text = text.Name
        ElseIf TypeOf pControl Is MaskedTextBox Then
            Dim text As MaskedTextBox = CType(pControl, MaskedTextBox)
            text.Mask = ""
            text.Text = text.Name
        ElseIf TypeOf pControl Is RichTextEx Then
            Dim RichTextEx As RichTextEx = CType(pControl, RichTextEx)
            RichTextEx.Text = RichTextEx.Name

        ElseIf TypeOf pControl Is TabControl Then
            Dim tab As TabControl = CType(pControl, TabControl)
            For i = 0 To tab.TabPages.Count - 1
                For j = 0 To tab.TabPages(i).Controls.Count - 1
                    Call pScreenSetupDisplayNameByControl(tab.TabPages(i).Controls(j))
                Next
            Next
        ElseIf TypeOf pControl Is GroupBox Then
            Dim grp As GroupBox = CType(pControl, GroupBox)
            For i = 0 To grp.Controls.Count - 1
                Call pScreenSetupDisplayNameByControl(grp.Controls(i))
            Next
        ElseIf TypeOf pControl Is Panel Then
            Dim pnl As Panel = CType(pControl, Panel)
            For i = 0 To pnl.Controls.Count - 1
                Call pScreenSetupDisplayNameByControl(pnl.Controls(i))
            Next
        ElseIf TypeOf pControl Is ScrollAblePanelControl Then
            Dim pnl As ScrollAblePanelControl = CType(pControl, ScrollAblePanelControl)
            For i = 0 To pnl.EditablePanel.Controls.Count - 1
                Call pScreenSetupDisplayNameByControl(pnl.EditablePanel.Controls(i))
            Next
        End If
    End Sub
#End Region

    Public Sub pInitDataGridViewCol(ByRef vDGVInput As Object, ByRef vDGVColArr As Object)
        vDGVColArr(0, 0) = vDGVInput.Width
        For i = 1 To vDGVInput.Columns.Count
            vDGVColArr(i, 0) = vDGVInput.Columns(i - 1).Width
            vDGVColArr(i, 1) = vDGVInput.Columns(i - 1).Name
        Next
    End Sub

    Public Function pResizeDataGridViewCell(ByRef vDGVInput As Object, ByRef vDGVColArr As Object) As Boolean
        pResizeDataGridViewCell = False
        Dim vCurrWidth As Decimal = vDGVInput.Width
        Dim vInitWidth As Decimal = Val(vDGVColArr(0, 0))
        Dim vRatio As Decimal = cls00Regional.Number_Round(vCurrWidth / vInitWidth, 2)
        For x = 1 To vDGVInput.Columns.Count
            For y = 1 To vDGVInput.Columns.Count
                If vDGVInput.Columns(x - 1).Name = vDGVColArr(y, 1) Then
                    vDGVInput.Columns(x - 1).Width = (Val(vDGVColArr(y, 0))) * vRatio
                    Exit For
                End If
            Next
        Next
        pResizeDataGridViewCell = True
    End Function


#Region "Init Report"

    Public Function Report_InitZW(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String) As Boolean
        Report_InitZW = True  ' Initiate the Report_Init Success
        Dim isZnet As Boolean = False

        Dim tbCurrent As CrystalDecisions.CrystalReports.Engine.Table
        Dim tliCurrent As CrystalDecisions.Shared.TableLogOnInfo
        vpReportTitle = "REPORT-" & Replace(Replace(Replace(UCase(pReport), ".RPT", ""), "/", ""), "\", "") 'FOR REPORT FORM TITLE SHOW 
        Try
            If Not Directory.Exists(vppPathZWRptZNetCustom) And Not Directory.Exists(vppPathZWRptZNet) And Not Directory.Exists(vppPathZWReportCustom) And Not Directory.Exists(vppPathZWReport) Then
                MsgBox("Please run ZSoft_update.bat, or liaise with administrator !!")
                Report_InitZW = False ' Indicate Fail
                Exit Function
            End If
            '' Check file exist for the reports
            If File.Exists(vppPathZWRptZNetCustom & pReport) = True Then
                pReport = vppPathZWRptZNetCustom & pReport
                isZnet = True
            ElseIf File.Exists(vppPathZWRptZNet & pReport) = True Then
                pReport = vppPathZWRptZNet & pReport
                isZnet = True
            ElseIf File.Exists(vppPathZWReportCustom & pReport) = True Then
                pReport = vppPathZWReportCustom & pReport
                isZnet = False
            ElseIf File.Exists(vppPathZWReport & pReport) = True Then
                pReport = vppPathZWReport & pReport
                isZnet = False
            Else
                MsgBox(pReport & " does not Exist !!")
                Report_InitZW = False ' Indicate Fail
                Exit Function
            End If

            ' Load in the Crystal Report and pass in the Parameters values
            pReportDocument.Load(pReport)

            ' Perform Log On Info for each tables in the reports
            For Each tbCurrent In vpReportDocument.Database.Tables
                Dim strDatabaseName As String = ""
                tliCurrent = tbCurrent.LogOnInfo
                With tliCurrent.ConnectionInfo
                    .ServerName = vpSqlServer
                    .UserID = vpDBUserid
                    .Password = vpDBPassword
                    If UCase(tbCurrent.Location) Like "*88*" Then '[ANDREW] ST201202-%146
                        strDatabaseName = vpSqlDatabaseZW88
                    ElseIf UCase(tbCurrent.Location) Like "*REP*" Then
                        strDatabaseName = vpSqlDatabaseZWRep
                    Else
                        strDatabaseName = vpSqlDatabaseZW
                    End If
                End With
                'tbCurrent.LogOnInfo.ConnectionInfo.DatabaseName = strDatabaseName
                tbCurrent.ApplyLogOnInfo(tliCurrent)
                'tbCurrent.Location = strDatabaseName & ".dbo." & tbCurrent.Name
                tbCurrent.Location = strDatabaseName & ".dbo." & tliCurrent.TableName
            Next tbCurrent

            If isZnet Then
                vpReportDocument.SetParameterValue("pStaffID_Report", "[" & vpStaffId & "]")
                vpReportDocument.SetParameterValue("pActDateTime_Report", "[Act-" & Format(Now, "dd/MM/yyyy hh:mm:sstt") & "]")
                vpReportDocument.SetParameterValue("pPath_Report", "[Path-" & pReport & "]")

            End If
            Dim name As String
            For i = 0 To vpReportDocument.ParameterFields.Count - 1
                name = vpReportDocument.ParameterFields(i).Name
                If name = "pGstRegNos" Then
                    vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                ElseIf name = "pCompanyRoc" Then
                    vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
                ElseIf name = "pCompanyName" Then
                    vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
                ElseIf name = "pCompanyAddress" Then
                    vpReportDocument.SetParameterValue("pCompanyAddress", Trim$(vppCompanyAddress) & ", " & Trim$(vppCompanyCountry) & " " & Trim$(vppCompanyPostal))
                ElseIf name = "pCompanyTel" Then
                    vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & Trim$(vppCompanyTel) & " Fax: " & Trim$(vppCompanyFax))
                End If
            Next
        Catch ex As Exception
            MsgBox("<z00Common.Report_InitZW> " & ex.Message)
            Report_InitZW = False ' Indicate Fail
        End Try
    End Function

    Public Function Report_InitSubReportZW(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String, ByRef pSubReport As String) As Boolean
        Report_InitSubReportZW = True  ' Initiate the Report_Init Success
        Dim isZnet As Boolean = False
        Dim isAllDirectExists As Boolean = True

        Dim tbCurrent As CrystalDecisions.CrystalReports.Engine.Table
        Dim tliCurrent As CrystalDecisions.Shared.TableLogOnInfo
        Dim tbCurrent1 As CrystalDecisions.CrystalReports.Engine.Table
        Dim tliCurrent1 As CrystalDecisions.Shared.TableLogOnInfo
        vpReportTitle = "REPORT-" & Replace(Replace(Replace(UCase(pReport), ".RPT", ""), "/", ""), "\", "") 'FOR REPORT FORM TITLE SHOW 
        Try

            If Not Directory.Exists(vppPathZWRptZNetCustom) And Not Directory.Exists(vppPathZWRptZNet) And Not Directory.Exists(vppPathZWReportCustom) And Not Directory.Exists(vppPathZWReport) Then
                MsgBox("Please run ZSoft_update.bat, or liaise with administrator !!")
                Report_InitSubReportZW = False ' Indicate Fail
                Exit Function
            End If

            '' Check file exist for the reports
            If File.Exists(vppPathZWRptZNetCustom & pReport) = True Then
                pReport = vppPathZWRptZNetCustom & pReport
                isZnet = True
            ElseIf File.Exists(vppPathZWRptZNet & pReport) = True Then
                pReport = vppPathZWRptZNet & pReport
                isZnet = True
            ElseIf File.Exists(vppPathZWReportCustom & pReport) = True Then
                pReport = vppPathZWReportCustom & pReport
                isZnet = False
            ElseIf File.Exists(vppPathZWReport & pReport) = True Then
                pReport = vppPathZWReport & pReport
                isZnet = False
            Else
                MsgBox(pReport & " does not Exist !!")
                Report_InitSubReportZW = False ' Indicate Fail
                Exit Function
            End If

            ' Load in the Crystal Report and pass in the Parameters values
            pReportDocument.Load(pReport)

            Dim name As String
            For i = 0 To vpReportDocument.ParameterFields.Count - 1
                name = vpReportDocument.ParameterFields(i).Name
                If name = "pGstRegNos" Then
                    vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                ElseIf name = "pCompanyRoc" Then
                    vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
                ElseIf name = "pCompanyName" Then
                    vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
                ElseIf name = "pCompanyAddress" Then
                    vpReportDocument.SetParameterValue("pCompanyAddress", Trim$(vppCompanyAddress) & ", " & Trim$(vppCompanyCountry) & " " & Trim$(vppCompanyPostal))
                ElseIf name = "pCompanyTel" Then
                    vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & Trim$(vppCompanyTel) & " Fax: " & Trim$(vppCompanyFax))
                End If
            Next

            If isZnet Then
                vpReportDocument.SetParameterValue("pStaffID_Report", "[" & vpStaffId & "]")
                vpReportDocument.SetParameterValue("pActDateTime_Report", "[Act-" & Format(Now, "dd/MM/yyyy hh:mm:sstt") & "]")
                vpReportDocument.SetParameterValue("pPath_Report", "[Path-" & pReport & "]")
            End If

            ' Perform Log On Info for each tables in the reports

            For Each tbCurrent In vpReportDocument.Database.Tables
                Dim strDatabaseName As String = ""
                tliCurrent = tbCurrent.LogOnInfo
                With tliCurrent.ConnectionInfo
                    .ServerName = vpSqlServer
                    .UserID = vpDBUserid
                    .Password = vpDBPassword
                    If UCase(tbCurrent.Location) Like "*88*" Then '[ANDREW] ST201202-%146
                        strDatabaseName = vpSqlDatabaseZW88
                    ElseIf UCase(tbCurrent.Location) Like "*REP*" Then
                        strDatabaseName = vpSqlDatabaseZWRep
                    Else
                        strDatabaseName = vpSqlDatabaseZW
                    End If
                End With
                tbCurrent.ApplyLogOnInfo(tliCurrent)
                tbCurrent.Location = strDatabaseName & ".dbo." & tliCurrent.TableName
            Next tbCurrent
            ' Perform Log On Info for each tables in the reports

            If pSubReport <> "" Then
                Dim SubStr(Split(pSubReport, ",").Count) As String
                For setSu = 0 To Split(pSubReport, ",").Count - 1
                    SubStr(setSu) = Split(pSubReport, ",")(setSu)
                Next

                For Su = 0 To Split(pSubReport, ",").Count - 1
                    For Each tbCurrent1 In vpReportDocument.Subreports(SubStr(Su)).Database.Tables
                        Dim strDatabaseName1 As String = ""
                        'tbCurrent1.LogOnInfo.TableName = ""

                        tliCurrent1 = tbCurrent1.LogOnInfo
                        With tliCurrent1.ConnectionInfo
                            .ServerName = vpSqlServer
                            .UserID = vpDBUserid
                            .Password = vpDBPassword
                            If UCase(tbCurrent1.Location) Like "*88*" Then
                                strDatabaseName1 = vpSqlDatabaseZW88
                            ElseIf UCase(tbCurrent1.Location) Like "*REP*" Then
                                strDatabaseName1 = vpSqlDatabaseZWRep
                            Else
                                strDatabaseName1 = vpSqlDatabaseZW
                            End If
                        End With
                        'tbCurrent1.LogOnInfo.ConnectionInfo.DatabaseName = strDatabaseName1
                        tbCurrent1.ApplyLogOnInfo(tliCurrent1)
                        tbCurrent1.Location = strDatabaseName1 & ".dbo." & tliCurrent1.TableName
                    Next tbCurrent1
                Next
            End If
        Catch ex As Exception
            MsgBox("<z00Common.Report_InitSubReportZW> " & ex.Message)
            Report_InitSubReportZW = False ' Indicate Fail
        End Try
    End Function

#Region "Init Report Special Printer"

    Public Function Report_Init_D4Printer(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String, ByVal pPrinterName As String) As Boolean
        If pPrinterName <> "" Then Shell(String.Format("rundll32 printui.dll,PrintUIEntry /y /n ""{0}""", pPrinterName))
        Report_Init_D4Printer = Report_Init(pReportDocument, pReport)
    End Function

#End Region

#End Region

#Region "Latest new report init function (SUBREPORT NO NEED TO FILL IN NAME ,IT IS AUTOMATIC)"
    Public Function Report_Init(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String) As Boolean
        Return Report_Init(pReportDocument, pReport, False)
    End Function
    Public Function Report_Init(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String, pSimplex As Boolean) As Boolean
        vpReportDocument = New CrystalDecisions.CrystalReports.Engine.ReportDocument
        vpReportDocument.PrintOptions.PrinterName = ""
        Report_Init = True  ' Initiate the Report_Init Success
        Dim isZnet As Boolean = False
        vpReportTitle = "REPORT-" & Replace(Replace(Replace(UCase(pReport), ".RPT", ""), "/", ""), "\", "") 'FOR REPORT FORM TITLE SHOW 
        Try
            If Not Directory.Exists(vppPathRptZNetCustom) And Not Directory.Exists(vppPathRptZNet) And Not Directory.Exists(vppPathReportCustom) And Not Directory.Exists(vppPathReport) Then
                MsgBox("Please run ZSoft_update.bat, or liaise with administrator !!")
                Report_Init = False ' Indicate Fail
                Exit Function
            End If

            ' Check file exist for the reports
            Dim strCustReport = pReport
            If strCustReport Like "*SingaporeCTax.RPT" Then
                strCustReport = strCustReport.Substring(strCustReport.LastIndexOf("\"))
            End If
            If File.Exists(vppPathRptZNetCustom & strCustReport) = True Then
                pReport = vppPathRptZNetCustom & strCustReport
                isZnet = True
            ElseIf File.Exists(vppPathRptZNet & pReport) = True Then
                pReport = vppPathRptZNet & pReport
                isZnet = True
            ElseIf File.Exists(vppPathReportCustom & pReport) = True Then
                pReport = vppPathReportCustom & pReport
                isZnet = False
            ElseIf File.Exists(vppPathReport & pReport) = True Then
                pReport = vppPathReport & pReport
                isZnet = False
            Else
                MsgBox(pReport & " does not Exist !!", vbCritical)
                Report_Init = False ' Indicate Fail
                Exit Function
            End If
            ' Load in the Crystal Report and pass in the Parameters values
            vpReportDocument.Load(pReport)
            If pSimplex Then vpReportDocument.PrintOptions.PrinterDuplex = CrystalDecisions.Shared.PrinterDuplex.Simplex
            Dim name As String
            For i = 0 To vpReportDocument.ParameterFields.Count - 1
                name = vpReportDocument.ParameterFields(i).Name
                If name = "pGstRegNos" Then
                    vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                ElseIf name = "pCompanyRoc" Then
                    vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
                ElseIf name = "pCompanyName" Then
                    vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
                ElseIf name = "pCompanyAddress" Then
                    vpReportDocument.SetParameterValue("pCompanyAddress", Trim$(vppCompanyAddress) & ", " & Trim$(vppCompanyCountry) & " " & Trim$(vppCompanyPostal))
                ElseIf name = "pCompanyTel" Then
                    vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & Trim$(vppCompanyTel) & " Fax: " & Trim$(vppCompanyFax))
                End If
            Next
            '[jiancheng/] 20130816 ST201308-083
            If isZnet Then
                vpReportDocument.SetParameterValue("pStaffID_Report", "[" & vpStaffId & "]")
                vpReportDocument.SetParameterValue("pActDateTime_Report", "[Act-" & Format(Now, "dd/MM/yyyy hh:mm:sstt") & "]")
                vpReportDocument.SetParameterValue("pPath_Report", "[Path-" & pReport & "]")
            End If

            ' Perform Log On Info for each tables in the reports
            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Database.Tables
                With TB.LogOnInfo.ConnectionInfo
                    .ServerName = vpSqlServer
                    .UserID = vpDBUserid
                    .Password = vpDBPassword
                    .DatabaseName = vpSqlDatabase
                End With
                TB.ApplyLogOnInfo(TB.LogOnInfo)
            Next (TB)

            'Sub Report
            For S = 0 To vpReportDocument.ReportDefinition.Sections.Count - 1
                For RO = 0 To vpReportDocument.ReportDefinition.Sections(S).ReportObjects.Count - 1
                    With vpReportDocument.ReportDefinition.Sections(S)
                        If .ReportObjects(RO).Kind = CrystalDecisions.Shared.ReportObjectKind.SubreportObject Then
                            Dim MySubReportObject As CrystalDecisions.CrystalReports.Engine.SubreportObject = CType(.ReportObjects(RO), CrystalDecisions.CrystalReports.Engine.SubreportObject)
                            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Subreports(MySubReportObject.SubreportName).Database.Tables
                                TB.LogOnInfo.ConnectionInfo.ServerName = vpSqlServer
                                TB.LogOnInfo.ConnectionInfo.UserID = vpDBUserid
                                TB.LogOnInfo.ConnectionInfo.Password = vpDBPassword
                                TB.LogOnInfo.ConnectionInfo.DatabaseName = vpSqlDatabase
                                TB.ApplyLogOnInfo(TB.LogOnInfo)
                            Next TB
                        End If
                    End With
                Next RO
            Next S

        Catch ex As Exception
            MsgBox("<z00Common.Report_Init> " & ex.Message)
            Report_Init = False ' Indicate Fail
        End Try
    End Function

    Public Function Report_InitZWDotNet(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String) As Boolean
        vpReportDocument = New CrystalDecisions.CrystalReports.Engine.ReportDocument
        Report_InitZWDotNet = True  ' Initiate the Report_Init Success
        Dim isZnet As Boolean = False
        vpReportTitle = "REPORT-" & Replace(Replace(Replace(UCase(pReport), ".RPT", ""), "/", ""), "\", "") 'FOR REPORT FORM TITLE SHOW 
        Try
            If Not Directory.Exists(vppPathZWRptZNetCustom) And Not Directory.Exists(vppPathZWRptZNet) And Not Directory.Exists(vppPathZWReportCustom) And Not Directory.Exists(vppPathZWReport) Then
                MsgBox("Please run ZSoft_update.bat, or liaise with administrator !!")
                Report_InitZWDotNet = False ' Indicate Fail
                Exit Function
            End If

            '' Check file exist for the reports
            If File.Exists(vppPathZWRptZNetCustom & pReport) = True Then
                pReport = vppPathZWRptZNetCustom & pReport
                isZnet = True
            ElseIf File.Exists(vppPathZWRptZNet & pReport) = True Then
                pReport = vppPathZWRptZNet & pReport
                isZnet = True
            ElseIf File.Exists(vppPathZWReportCustom & pReport) = True Then
                pReport = vppPathZWReportCustom & pReport
                isZnet = False
            ElseIf File.Exists(vppPathZWReport & pReport) = True Then
                pReport = vppPathZWReport & pReport
                isZnet = False
            Else
                MsgBox(pReport & " does not Exist !!", vbCritical)
                Report_InitZWDotNet = False ' Indicate Fail
                Exit Function
            End If
            ' Load in the Crystal Report and pass in the Parameters values
            vpReportDocument.Load(pReport)

            Dim name As String
            For i = 0 To vpReportDocument.ParameterFields.Count - 1
                name = vpReportDocument.ParameterFields(i).Name
                If name = "pGstRegNos" Then
                    vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                ElseIf name = "pCompanyRoc" Then
                    vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
                ElseIf name = "pCompanyName" Then
                    vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
                ElseIf name = "pCompanyAddress" Then
                    vpReportDocument.SetParameterValue("pCompanyAddress", Trim$(vppCompanyAddress) & ", " & Trim$(vppCompanyCountry) & " " & Trim$(vppCompanyPostal))
                ElseIf name = "pCompanyTel" Then
                    vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & Trim$(vppCompanyTel) & " Fax: " & Trim$(vppCompanyFax))
                End If
            Next

            If isZnet Then
                vpReportDocument.SetParameterValue("pStaffID_Report", "[" & vpStaffId & "]")
                vpReportDocument.SetParameterValue("pActDateTime_Report", "[Act-" & Format(Now, "dd/MM/yyyy hh:mm:sstt") & "]")
                vpReportDocument.SetParameterValue("pPath_Report", "[Path-" & pReport & "]")
            End If

            ' Perform Log On Info for each tables in the reports
            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Database.Tables
                Dim strDatabaseName1 As String = ""
                TB.LogOnInfo.ConnectionInfo.ServerName = vpSqlServer

                TB.LogOnInfo.ConnectionInfo.UserID = vpDBUserid
                TB.LogOnInfo.ConnectionInfo.Password = vpDBPassword
                If UCase(TB.Location) Like "*88*" Then 'Eg: VHP88, VHP88_DS, VHP88_APM etc
                    strDatabaseName1 = vpSqlDatabaseZW88
                ElseIf UCase(TB.Location) Like "*REP*" Then 'Eg: VHPREP, VHPREP_DS etc
                    strDatabaseName1 = vpSqlDatabaseZWRep
                ElseIf UCase(TB.Location) Like "*HP*" Or UCase(TB.Location) = "ZWADDCHARGES" Then 'Eg: VHP01, VHP33, VHP21 etc
                    strDatabaseName1 = vpSqlDatabaseZW
                Else 'read the database from zsoft
                    strDatabaseName1 = vpSqlDatabase 'Eg: m02RECV, m21Rental, m14Stock etc
                End If

                'this line crash the system
                'TB.LogOnInfo.ConnectionInfo.DatabaseName = strDatabaseName1

                TB.ApplyLogOnInfo(TB.LogOnInfo)
                TB.Location = strDatabaseName1 & ".dbo." & TB.LogOnInfo.TableName
            Next TB

            'Sub Report
            For S = 0 To vpReportDocument.ReportDefinition.Sections.Count - 1
                For RO = 0 To vpReportDocument.ReportDefinition.Sections(S).ReportObjects.Count - 1
                    With vpReportDocument.ReportDefinition.Sections(S)
                        If .ReportObjects(RO).Kind = CrystalDecisions.Shared.ReportObjectKind.SubreportObject Then
                            Dim MySubReportObject As CrystalDecisions.CrystalReports.Engine.SubreportObject = CType(.ReportObjects(RO), CrystalDecisions.CrystalReports.Engine.SubreportObject)
                            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Subreports(MySubReportObject.SubreportName).Database.Tables
                                Dim strDatabaseName1 As String = ""
                                TB.LogOnInfo.ConnectionInfo.ServerName = vpSqlServer
                                TB.LogOnInfo.ConnectionInfo.UserID = vpDBUserid
                                TB.LogOnInfo.ConnectionInfo.Password = vpDBPassword
                                If UCase(TB.Location) Like "*88*" Then 'Eg: VHP88, VHP88_DS, VHP88_APM etc
                                    strDatabaseName1 = vpSqlDatabaseZW88
                                ElseIf UCase(TB.Location) Like "*REP*" Then 'Eg: VHPREP, VHPREP_DS etc
                                    strDatabaseName1 = vpSqlDatabaseZWRep
                                ElseIf UCase(TB.Location) Like "*HP*" Or UCase(TB.Location) = "ZWADDCHARGES" Then 'Eg: VHP01, VHP33, VHP21 etc
                                    strDatabaseName1 = vpSqlDatabaseZW
                                Else 'read the database from zsoft
                                    strDatabaseName1 = vpSqlDatabase 'Eg: m02RECV, m21Rental, m14Stock etc
                                End If

                                TB.ApplyLogOnInfo(TB.LogOnInfo)
                                TB.Location = strDatabaseName1 & ".dbo." & TB.LogOnInfo.TableName
                            Next TB

                        End If
                    End With
                Next RO
            Next S

        Catch ex As Exception
            MsgBox("<z00Common.Report_InitZWDotNet> " & ex.Message)
            Report_InitZWDotNet = False ' Indicate Fail
        End Try
    End Function

    Public Function Report_Init(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String, ByVal pModule As String) As Boolean
        vpReportDocument = New CrystalDecisions.CrystalReports.Engine.ReportDocument
        vpReportDocument.PrintOptions.PrinterName = ""
        Report_Init = True  ' Initiate the Report_Init Success
        Dim isZnet As Boolean = False
        vpReportTitle = "REPORT-" & Replace(Replace(Replace(UCase(pReport), ".RPT", ""), "/", ""), "\", "") 'FOR REPORT FORM TITLE SHOW 
        Try
            If Not Directory.Exists(vppPathRptZNetCustom) And Not Directory.Exists(vppPathRptZNet) And Not Directory.Exists(vppPathReportCustom) And Not Directory.Exists(vppPathReport) Then
                MsgBox("Please run ZSoft_update.bat, or liaise with administrator !!")
                Report_Init = False ' Indicate Fail
                Exit Function
            End If

            ' Check file exist for the reports
            If File.Exists(vppPathRptZNetCustom & pReport) = True Then
                pReport = vppPathRptZNetCustom & pReport
                isZnet = True
            ElseIf File.Exists(vppPathRptZNet & pReport) = True Then
                pReport = vppPathRptZNet & pReport
                isZnet = True
            ElseIf File.Exists(vppPathReportCustom & pReport) = True Then
                pReport = vppPathReportCustom & pReport
                isZnet = False
            ElseIf File.Exists(vppPathReport & pReport) = True Then
                pReport = vppPathReport & pReport
                isZnet = False
            Else
                MsgBox(pReport & " does not Exist !!")
                Report_Init = False ' Indicate Fail
                Exit Function
            End If
            ' Load in the Crystal Report and pass in the Parameters values
            vpReportDocument.Load(pReport)

            Dim name As String
            For i = 0 To vpReportDocument.ParameterFields.Count - 1
                name = vpReportDocument.ParameterFields(i).Name
                If name = "pGstRegNos" Then
                    vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                ElseIf name = "pCompanyRoc" Then
                    vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
                ElseIf name = "pCompanyName" Then
                    vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
                ElseIf name = "pCompanyAddress" Then
                    vpReportDocument.SetParameterValue("pCompanyAddress", Trim$(vppCompanyAddress) & ", " & Trim$(vppCompanyCountry) & " " & Trim$(vppCompanyPostal))
                ElseIf name = "pCompanyTel" Then
                    vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & Trim$(vppCompanyTel) & " Fax: " & Trim$(vppCompanyFax))
                End If
            Next

            If isZnet Then
                vpReportDocument.SetParameterValue("pStaffID_Report", "[" & vpStaffId & "]")
                vpReportDocument.SetParameterValue("pActDateTime_Report", "[Act-" & Format(Now, "dd/MM/yyyy hh:mm:sstt") & "]")
                vpReportDocument.SetParameterValue("pPath_Report", "[Path-" & pReport & "]")
            End If

            ' Perform Log On Info for each tables in the reports
            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Database.Tables
                Dim strDatabaseName1 As String = ""
                TB.LogOnInfo.ConnectionInfo.ServerName = vpSqlServer
                TB.LogOnInfo.ConnectionInfo.UserID = vpDBUserid
                TB.LogOnInfo.ConnectionInfo.Password = vpDBPassword
                If UCase(TB.Location) Like "*88*" Then 'Eg: VHP88, VHP88_DS, VHP88_APM etc
                    strDatabaseName1 = vpSqlDatabaseZW88
                ElseIf UCase(TB.Location) Like "*REP*" Then 'Eg: VHPREP, VHPREP_DS etc
                    strDatabaseName1 = vpSqlDatabaseZWRep
                ElseIf UCase(TB.Location) Like "*HP*" Or UCase(TB.Location) = "ZWADDCHARGES" Then 'Eg: VHP01, VHP33, VHP21 etc
                    strDatabaseName1 = vpSqlDatabaseZW
                Else 'read the database from zsoft
                    strDatabaseName1 = vpSqlDatabase 'Eg: m02RECV, m21Rental, m14Stock etc
                End If

                TB.ApplyLogOnInfo(TB.LogOnInfo)
                TB.Location = strDatabaseName1 & ".dbo." & TB.LogOnInfo.TableName
            Next TB

            'Sub Report
            For S = 0 To vpReportDocument.ReportDefinition.Sections.Count - 1
                For RO = 0 To vpReportDocument.ReportDefinition.Sections(S).ReportObjects.Count - 1
                    With vpReportDocument.ReportDefinition.Sections(S)
                        If .ReportObjects(RO).Kind = CrystalDecisions.Shared.ReportObjectKind.SubreportObject Then
                            Dim MySubReportObject As CrystalDecisions.CrystalReports.Engine.SubreportObject = CType(.ReportObjects(RO), CrystalDecisions.CrystalReports.Engine.SubreportObject)
                            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Subreports(MySubReportObject.SubreportName).Database.Tables
                                Dim strDatabaseName1 As String = ""
                                TB.LogOnInfo.ConnectionInfo.ServerName = vpSqlServer
                                TB.LogOnInfo.ConnectionInfo.UserID = vpDBUserid
                                TB.LogOnInfo.ConnectionInfo.Password = vpDBPassword
                                If UCase(TB.Location) Like "*88*" Then 'Eg: VHP88, VHP88_DS, VHP88_APM etc
                                    strDatabaseName1 = vpSqlDatabaseZW88
                                ElseIf UCase(TB.Location) Like "*REP*" Then 'Eg: VHPREP, VHPREP_DS etc
                                    strDatabaseName1 = vpSqlDatabaseZWRep
                                ElseIf UCase(TB.Location) Like "*HP*" Or UCase(TB.Location) = "ZWADDCHARGES" Then 'Eg: VHP01, VHP33, VHP21 etc
                                    strDatabaseName1 = vpSqlDatabaseZW
                                Else 'read the database from zsoft
                                    strDatabaseName1 = vpSqlDatabase 'Eg: m02RECV, m21Rental, m14Stock etc
                                End If

                                TB.ApplyLogOnInfo(TB.LogOnInfo)
                                TB.Location = strDatabaseName1 & ".dbo." & TB.LogOnInfo.TableName
                            Next TB
                        End If
                    End With
                Next RO
            Next S

        Catch ex As Exception
            MsgBox("<z00Common.Report_Init> " & ex.Message)
            Report_Init = False ' Indicate Fail
        End Try
    End Function

    Public Function Report_Init_SubCompany(ByVal pReportDocument As CrystalDecisions.CrystalReports.Engine.ReportDocument, ByRef pReport As String, ByRef pSubComp As String) As Boolean
        cls00Connection.setConnStr(vpSqlServer, pSubComp)
        If vpConnStr = "" Or vpConnStrComp = "" Then
            Report_Init_SubCompany = False
            Exit Function
        End If

        Dim TempvpConnStr As String
        Dim TempvppPathRptZNetCustom As String, TempvppPathRptZNet As String, TempvppPathReportCustom As String, TempvppPathReport As String
        Dim TempvppGstRegNos As String, TempvppCompanyRoc As String, TempvppCompanyName As String, TempvppCompanyAddress As String
        Dim TempvppCompanyCountry As String, TempvppCompanyPostal As String, TempvppCompanyTel As String, TempvppCompanyFax As String
        Dim TempvpDBUserid As String, TempvpDBPassword As String, TempvpSqlDatabase As String
        Dim TempvpSqlDatabaseZW As String, TempvpSqlDatabaseZW88 As String, TempvpSqlDatabaseZWRep As String

        Dim ds As DataSet = cls00Connection.getDataSet(" SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pSubComp) & "' ", vpConnStrZMain)
        'Store global variable
        TempvpConnStr = vpConnStr
        TempvppPathRptZNetCustom = vppPathRptZNetCustom
        TempvppPathRptZNet = vppPathRptZNet
        TempvppPathReportCustom = vppPathReportCustom
        TempvppPathReport = vppPathReport
        TempvppGstRegNos = vppGstRegNos
        TempvppCompanyRoc = vppCompanyRoc
        TempvppCompanyName = vppCompanyName
        TempvppCompanyAddress = vppCompanyAddress
        TempvppCompanyCountry = vppCompanyCountry
        TempvppCompanyPostal = vppCompanyPostal
        TempvppCompanyTel = vppCompanyTel
        TempvppCompanyFax = vppCompanyFax
        TempvpDBUserid = vpDBUserid
        TempvpDBPassword = vpDBPassword
        TempvpSqlDatabase = vpSqlDatabase
        TempvpSqlDatabaseZW = vpSqlDatabaseZW
        TempvpSqlDatabaseZW88 = vpSqlDatabaseZW88
        TempvpSqlDatabaseZWRep = vpSqlDatabaseZWRep

        'Temp change global variable
        vpConnStr = vpConnStrComp
        vppPathRptZNetCustom = cls07Parameter.Parameter_Retrieve("PATH-RPT-ZNET-CUSTOM")
        vppPathRptZNet = cls07Parameter.Parameter_Retrieve("PATH-RPT-ZNET")
        vppPathReportCustom = cls07Parameter.Parameter_Retrieve("PATH-REPORT-CUSTOM")
        vppPathReport = cls07Parameter.Parameter_Retrieve("PATH-REPORT")
        vppGstRegNos = cls07Parameter.Parameter_Retrieve("GST-REG-NOS")
        vppCompanyRoc = cls07Parameter.Parameter_Retrieve("COMPANY-ROC")
        vppCompanyName = cls07Parameter.Parameter_Retrieve("COMPANY-NAME")
        vppCompanyAddress = cls07Parameter.Parameter_Retrieve("COMPANY-ADDRESS")
        vppCompanyCountry = cls07Parameter.Parameter_Retrieve("COMPANY-COUNTRY")
        vppCompanyPostal = cls07Parameter.Parameter_Retrieve("COMPANY-POSTAL")
        vppCompanyTel = cls07Parameter.Parameter_Retrieve("COMPANY-TEL")
        vppCompanyFax = cls07Parameter.Parameter_Retrieve("COMPANY-FAX")
        vpSqlServer = cls00Regional.String_Filter(GetDsValue(ds, "ServerName"))
        vpDBUserid = cls00Regional.String_Filter(GetDsValue(ds, "SQLLoginID"))
        vpDBPassword = cls00Regional.String_Filter(GetDsValue(ds, "SQLLoginPWD"))
        vpSqlDatabase = cls00Regional.String_Filter(GetDsValue(ds, "ZADatabase"))
        vpSqlDatabaseZW = cls00Regional.String_Filter(GetDsValue(ds, "ZWDatabaseMain"))
        vpSqlDatabaseZW88 = cls00Regional.String_Filter(GetDsValue(ds, "ZWDatabaseSupport"))
        vpSqlDatabaseZWRep = "VHPREP"

        vpReportDocument = New CrystalDecisions.CrystalReports.Engine.ReportDocument
        vpReportDocument.PrintOptions.PrinterName = ""
        Report_Init_SubCompany = True  ' Initiate the Report_Init Success
        Dim isZnet As Boolean = False
        vpReportTitle = "REPORT-" & Replace(Replace(Replace(UCase(pReport), ".RPT", ""), "/", ""), "\", "") 'FOR REPORT FORM TITLE SHOW 
        Try
            If Not Directory.Exists(vppPathRptZNetCustom) And Not Directory.Exists(vppPathRptZNet) And Not Directory.Exists(vppPathReportCustom) And Not Directory.Exists(vppPathReport) Then
                MsgBox("Please run ZSoft_update.bat, or liaise with administrator !!")
                Report_Init_SubCompany = False ' Indicate Fail
                Exit Function
            End If

            ' Check file exist for the reports
            If File.Exists(vppPathRptZNetCustom & pReport) = True Then
                pReport = vppPathRptZNetCustom & pReport
                isZnet = True
            ElseIf File.Exists(vppPathRptZNet & pReport) = True Then
                pReport = vppPathRptZNet & pReport
                isZnet = True
            ElseIf File.Exists(vppPathReportCustom & pReport) = True Then
                pReport = vppPathReportCustom & pReport
                isZnet = False
            ElseIf File.Exists(vppPathReport & pReport) = True Then
                pReport = vppPathReport & pReport
                isZnet = False
            Else
                MsgBox(pReport & " does not Exist !!", vbCritical)
                Report_Init_SubCompany = False ' Indicate Fail
                Exit Function
            End If
            ' Load in the Crystal Report and pass in the Parameters values
            vpReportDocument.Load(pReport)

            ' Initiate the Standard Parameter for the reports
            Dim name As String
            For i = 0 To vpReportDocument.ParameterFields.Count - 1
                name = vpReportDocument.ParameterFields(i).Name
                If name = "pGstRegNos" Then
                    vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                ElseIf name = "pCompanyRoc" Then
                    vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
                ElseIf name = "pCompanyName" Then
                    vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
                ElseIf name = "pCompanyAddress" Then
                    vpReportDocument.SetParameterValue("pCompanyAddress", Trim$(vppCompanyAddress) & ", " & Trim$(vppCompanyCountry) & " " & Trim$(vppCompanyPostal))
                ElseIf name = "pCompanyTel" Then
                    vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & Trim$(vppCompanyTel) & " Fax: " & Trim$(vppCompanyFax))
                End If
            Next

            If isZnet Then
                vpReportDocument.SetParameterValue("pStaffID_Report", "[" & vpStaffId & "]")
                vpReportDocument.SetParameterValue("pActDateTime_Report", "[Act-" & Format(Now, "dd/MM/yyyy hh:mm:sstt") & "]")
                vpReportDocument.SetParameterValue("pPath_Report", "[Path-" & pReport & "]")
            End If

            ' Perform Log On Info for each tables in the reports
            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Database.Tables
                With TB.LogOnInfo.ConnectionInfo
                    .ServerName = vpSqlServer
                    .UserID = vpDBUserid
                    .Password = vpDBPassword
                    .DatabaseName = vpSqlDatabase
                End With
                TB.ApplyLogOnInfo(TB.LogOnInfo)
            Next (TB)

            'Sub Report
            For S = 0 To vpReportDocument.ReportDefinition.Sections.Count - 1
                For RO = 0 To vpReportDocument.ReportDefinition.Sections(S).ReportObjects.Count - 1
                    With vpReportDocument.ReportDefinition.Sections(S)
                        If .ReportObjects(RO).Kind = CrystalDecisions.Shared.ReportObjectKind.SubreportObject Then
                            Dim MySubReportObject As CrystalDecisions.CrystalReports.Engine.SubreportObject = CType(.ReportObjects(RO), CrystalDecisions.CrystalReports.Engine.SubreportObject)
                            For Each TB As CrystalDecisions.CrystalReports.Engine.Table In vpReportDocument.Subreports(MySubReportObject.SubreportName).Database.Tables
                                TB.LogOnInfo.ConnectionInfo.ServerName = vpSqlServer
                                TB.LogOnInfo.ConnectionInfo.UserID = vpDBUserid
                                TB.LogOnInfo.ConnectionInfo.Password = vpDBPassword
                                ' TB.LogOnInfo.ConnectionInfo.DatabaseName = vpSqlDatabase
                                TB.ApplyLogOnInfo(TB.LogOnInfo)
                            Next TB
                        End If
                    End With
                Next RO
            Next S

            'Restore global variable
            vpConnStr = TempvpConnStr
            vppPathRptZNetCustom = TempvppPathRptZNetCustom
            vppPathRptZNet = TempvppPathRptZNet
            vppPathReportCustom = TempvppPathReportCustom
            vppPathReport = TempvppPathReport
            vppGstRegNos = TempvppGstRegNos
            vppCompanyRoc = TempvppCompanyRoc
            vppCompanyName = TempvppCompanyName
            vppCompanyAddress = TempvppCompanyAddress
            vppCompanyCountry = TempvppCompanyCountry
            vppCompanyPostal = TempvppCompanyPostal
            vppCompanyTel = TempvppCompanyTel
            vppCompanyFax = TempvppCompanyFax
            vpDBUserid = TempvpDBUserid
            vpDBPassword = TempvpDBPassword
            vpSqlDatabase = TempvpSqlDatabase
            vpSqlDatabaseZW = TempvpSqlDatabaseZW
            vpSqlDatabaseZW88 = TempvpSqlDatabaseZW88
            vpSqlDatabaseZWRep = TempvpSqlDatabaseZWRep
        Catch ex As Exception
            MsgBox("<z00Common.Report_Init_SubCompany> " & ex.Message)
            Report_Init_SubCompany = False ' Indicate Fail
        End Try
    End Function
#End Region

    Public Sub ShowDataGridViewColumns(ByRef dgv As DataGridView, ByVal pScreen As String)
        If dgv Is Nothing Then Exit Sub
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m03DataGridColumns where  Screen='" & cls00Regional.String_Filter(pScreen) & "'")
            If RowCount(ds) <= 0 OrElse (GetDsValue(ds, "ShowColumns").Trim = "" AndAlso GetDsValue(ds, "FreezeColumns").Trim.Length = 0) Then
                ds.Dispose()
                Exit Sub
            End If

            Dim UnvisibleDisplayIndex As Integer = 0
            Dim vDisplayIndex As Integer = 0
            Dim lsColumn As IList(Of String) = New List(Of String)(GetDsValue(ds, "ShowColumns").ToUpper.Split(","))
            Dim lsFreezeColumn As IList(Of String) = New List(Of String)(GetDsValue(ds, "FreezeColumns").ToUpper.Split(","))

            If pScreen.ToLower = "05imp" Then
                For i = dgv.Columns.Count - 1 To 0 Step -1
                    dgv.Columns(i).Frozen = False
                    dgv.Columns(i).DisplayIndex = dgv.Columns.Count - 1
                Next

                dgv.Columns("UnSelect").DisplayIndex = vDisplayIndex
                dgv.Columns("UnSelect").Visible = True
                dgv.Columns("UnSelect").Frozen = True

                vDisplayIndex = vDisplayIndex + 1

                For i = 0 To lsFreezeColumn.Count - 1
                    If Not dgv.Columns(lsFreezeColumn(i)) Is Nothing AndAlso Not lsFreezeColumn(i).Trim().ToUpper().Equals("UNSELECT") Then
                        dgv.Columns(lsFreezeColumn(i)).DisplayIndex = vDisplayIndex
                        dgv.Columns(lsFreezeColumn(i)).Frozen = True
                        vDisplayIndex = vDisplayIndex + 1
                    End If
                Next

                For i = 0 To lsColumn.Count - 1
                    If Not dgv.Columns(lsColumn(i)) Is Nothing AndAlso Not lsColumn(i).Trim().ToUpper().Equals("UNSELECT") Then
                        dgv.Columns(lsColumn(i)).DisplayIndex = vDisplayIndex
                        vDisplayIndex = vDisplayIndex + 1
                    End If
                Next

                If lsColumn.Contains("UnSelect".ToUpper) OrElse lsFreezeColumn.Contains("UnSelect".ToUpper) Then
                    UnvisibleDisplayIndex = vDisplayIndex - 1
                Else
                    UnvisibleDisplayIndex = vDisplayIndex
                End If

                For i = 0 To dgv.Columns.Count - 1
                    If Not dgv.Columns(i).Name.ToUpper.Equals("UNSELECT") Then
                        If lsColumn.Contains(dgv.Columns(i).Name.ToUpper) OrElse lsFreezeColumn.Contains(dgv.Columns(i).Name.ToUpper) Then
                            dgv.Columns(i).Visible = True
                        Else
                            dgv.Columns(i).Visible = False
                            dgv.Columns(i).DisplayIndex = UnvisibleDisplayIndex
                            UnvisibleDisplayIndex += 1
                        End If
                    End If
                Next
            Else
                For i = dgv.Columns.Count - 1 To 0 Step -1
                    dgv.Columns(i).Frozen = False
                    dgv.Columns(i).DisplayIndex = dgv.Columns.Count - 1
                Next

                For i = 0 To lsFreezeColumn.Count - 1
                    If Not dgv.Columns(lsFreezeColumn(i)) Is Nothing Then
                        dgv.Columns(lsFreezeColumn(i)).DisplayIndex = vDisplayIndex
                        dgv.Columns(lsFreezeColumn(i)).Frozen = True
                        vDisplayIndex = vDisplayIndex + 1
                    End If
                Next

                For i = 0 To lsColumn.Count - 1
                    If Not dgv.Columns(lsColumn(i)) Is Nothing Then
                        dgv.Columns(lsColumn(i)).DisplayIndex = vDisplayIndex
                        vDisplayIndex = vDisplayIndex + 1
                    End If
                Next

                For i = 0 To dgv.Columns.Count - 1
                    UnvisibleDisplayIndex = vDisplayIndex

                    If lsColumn.Contains(dgv.Columns(i).Name.ToUpper) OrElse lsFreezeColumn.Contains(dgv.Columns(i).Name.ToUpper) Then
                        dgv.Columns(i).Visible = True
                    Else
                        dgv.Columns(i).Visible = False
                        dgv.Columns(i).DisplayIndex = UnvisibleDisplayIndex
                        UnvisibleDisplayIndex += 1
                    End If
                Next
            End If

            ds.Dispose()

        Catch ex As Exception
            MsgBox("<z00Common.ShowDataGridViewColumns> " & ex.Message)
        End Try
    End Sub

    Public Sub ShowLVColumns(ByRef olv As ObjectListView, ByVal pScreen As String)
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m03DataGridColumns where  Screen='" & cls00Regional.String_Filter(pScreen) & "'")
            If RowCount(ds) <= 0 Then
                ds.Dispose()
                Exit Sub
            End If
            If GetDsValue(ds, "ShowColumns").Trim = "" Then
                ds.Dispose()
                Exit Sub
            End If

            Dim cols(olv.Columns.Count) As OLVColumn
            For i = 0 To olv.Columns.Count - 1
                cols(i) = olv.Columns(i)
            Next
            olv.Columns.Clear()
            Dim colStr() As String = GetDsValue(ds, "ShowColumns").Split(",")
            Dim col As OLVColumn
            For i = 0 To colStr.Length - 1
                For j = 0 To cols.Length - 1
                    If cols(j) Is Nothing Then Continue For

                    If cols(j).Text.Equals(colStr(i), StringComparison.OrdinalIgnoreCase) Then

                        col = New OLVColumn
                        col.Name = cols(j).Name
                        col.Text = cols(j).Text
                        col.AspectName = cols(j).AspectName
                        col.LvIsNumber = cols(j).LvIsNumber
                        col.LvIsDate = cols(j).LvIsDate
                        col.IsButton = cols(j).IsButton
                        col.ButtonSize = cols(j).ButtonSize
                        col.ButtonSizing = cols(j).ButtonSizing
                        col.Groupable = cols(j).Groupable
                        col.Width = cols(j).Width
                        col.TextAlign = cols(j).TextAlign
                        col.HeaderTextAlign = cols(j).HeaderTextAlign
                        olv.Columns.Add(col)
                        Exit For
                    End If
                Next
            Next

            If pScreen = "14StockPickListGroupByStockID" Or pScreen = "14StockPickListGroupBySONumber" Then

            Else
                col = New OLVColumn
                col.Name = "Code"
                col.Text = "SQL CODE"
                col.AspectName = "Code"
                col.Width = 100
                col.TextAlign = HorizontalAlignment.Right
                olv.Columns.Add(col)
            End If

            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.ShowDataGridViewColumns> " & ex.Message)
        End Try
    End Sub

    Public Function GetFormName(ByRef pMethod As System.Reflection.MethodBase, Optional ByVal pReturnType As Integer = 0) As String
        GetFormName = ""
        Try
            Dim mb As System.Reflection.MethodBase = pMethod
            Dim Type As Type = mb.DeclaringType
            Select Case pReturnType
                Case 0 'FormName
                    GetFormName = Type.Name
                Case 1 'Project.FormName
                    GetFormName = Type.FullName
                Case 2 'Project.FormName.ModuleName
                    GetFormName = Type.FullName & "." & mb.Name
                Case 3 'ModuleName
                    GetFormName = mb.Name
                Case 4 '<Project.FormName.ModuleName> 
                    GetFormName = "<" & Type.FullName & "." & mb.Name & "> "
                Case 5 'Exe Location
                    GetFormName = Type.Assembly.Location
            End Select
        Catch ex As Exception
            MsgBox(GetFormName(System.Reflection.MethodBase.GetCurrentMethod, 4) & ex.Message)
        End Try
    End Function

    Public Sub pProcessNullFields(ByVal pTableName As String, ByVal pConnstr As String, ByVal pCondition As String)
        'update null value to "" (nvarchar) , 0 (decimla) ,'01/01/1900'  (datetime) 
        ' example :     Call pProcessNullFields("m01City", vpConnStr, " and code>10")
        Try
            If pConnstr.Trim = "" Then Exit Sub
            Dim dsDataType As New DataSet
            Dim SqlDatatypeStr As String = "", strDatatype As String = "", strColumnName As String = ""
            Dim index As Integer = 0, indexNumeric = 0
            SqlDatatypeStr = "SELECT COLUMN_NAME,DATA_TYPE from INFORMATION_SCHEMA.COLUMNS where COLUMNPROPERTY(object_id(TABLE_NAME), COLUMN_NAME, 'IsIdentity') = 0 and TABLE_NAME = '" & cls00Regional.String_Filter(pTableName) & "'"
            dsDataType = cls00Connection.getDataSet(SqlDatatypeStr, pConnstr)

            If RowCount(dsDataType) > 0 Then
                Dim sqlStr As String = ""
                For i = 0 To RowCount(dsDataType) - 1
                    strDatatype = GetDsValue(dsDataType, "DATA_TYPE", i)
                    strColumnName = "[" & GetDsValue(dsDataType, "COLUMN_NAME", i) & "]"
                    Select Case strDatatype.ToLower
                        Case "decimal", "float", "real", "int", "bigint", "smallint", "money", "smallmoney", "tinyint", "bit"
                            sqlStr = sqlStr & strColumnName & "=isnull(" & strColumnName & ",0),"
                        Case "nvarchar", "varchar", "text", "ntext", "char", "nchar"
                            sqlStr = sqlStr & strColumnName & "=isnull(" & strColumnName & ",''),"

                    End Select
                Next
                If sqlStr <> "" Then
                    sqlStr = sqlStr.Substring(0, Len(sqlStr) - 1)
                    sqlStr = "update " & pTableName & " set " & sqlStr & " where " & pCondition

                    Dim intSuccess As Integer = 0
                    intSuccess = cls00Connection.UpdateData(sqlStr, pConnstr)
                End If
            End If

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function pExcelInstalled() As Boolean
        pExcelInstalled = False
        Const stXL_SUBKEY As String = "\Excel.Application\CurVer"
        Dim rkVersionKey As RegistryKey = Nothing
        rkVersionKey = Registry.ClassesRoot.OpenSubKey(name:=stXL_SUBKEY, writable:=False)

        If rkVersionKey Is Nothing Then
            'not installed
            pExcelInstalled = False
        Else
            pExcelInstalled = True
        End If
    End Function

    Public Function pOutlookInstalled() As Boolean
        pOutlookInstalled = False
        Const stXL_SUBKEY As String = "\Outlook.Application\CurVer"
        Dim rkVersionKey As RegistryKey = Nothing
        rkVersionKey = Registry.ClassesRoot.OpenSubKey(name:=stXL_SUBKEY, writable:=False)

        If rkVersionKey Is Nothing Then
            'not installed
            pOutlookInstalled = False
        Else
            pOutlookInstalled = True
        End If
    End Function

    Public Function pGetAddressBlkNoByPostal(ByVal url As String, ByVal postal As String, ByRef block As String, ByRef Nos As String, ByRef building As String, ByRef street As String) As Boolean
        pGetAddressBlkNoByPostal = False
        If url = "" Then Exit Function
        Dim browser As New System.Windows.Forms.WebBrowser
        browser.Navigate(url)
        browser.Visible = False

        While browser.Document Is Nothing
            Application.DoEvents()
        End While

        While browser.Document.GetElementById("npd") Is Nothing
            Application.DoEvents()
        End While

        Dim doc As HtmlDocument
        doc = browser.Document
        doc.GetElementById("npd").InnerText = postal

        Dim DocElements As HtmlElementCollection
        DocElements = doc.GetElementsByTagName("input")
        For Each i As HtmlElement In DocElements
            Select Case i.Name
                Case "searchtype"
                    If i.OuterHtml.IndexOf("Search by Postal Code") <> -1 Then
                        i.InvokeMember("click")
                    End If

                    Exit Select
                Case Else
                    Exit Select
            End Select
        Next

        Dim count As Integer = 0
BufferLoad:
        Dim vStartTime As Date = Now
        Dim intFindText As Integer = -1
        Dim strWebDocument As String = ""
        Dim intTEST As Integer = 0
        While Not intFindText > 0
            Application.DoEvents()

            strWebDocument = browser.DocumentText
            intFindText = strWebDocument.IndexOf("Postal Code Address")
            If DateDiff(DateInterval.Second, vStartTime, Now) > 5 Then Exit Function
        End While

        'Proceed to Parse
        Dim strArray As String() = parseHTML(strWebDocument)
        Dim strArray2 As String() = StripHTML(strArray)

        If strArray2.Count >= 3 Then
            block = strArray2(0)
            building = strArray2(2)
            street = strArray2(1)
        End If

        Dim chkPostal As String = Strings.Right(postal, 3)
        If chkPostal = Format(Val(block), "000") Then
            Nos = ""
        Else
            Nos = block
            block = ""
        End If

        browser.Dispose()

        pGetAddressBlkNoByPostal = True
    End Function

    Public Function pGetAddressByPostal(ByVal url As String, ByVal postal As String, ByRef block As String, ByRef building As String, ByRef street As String) As Boolean
        pGetAddressByPostal = False
        If url = "" Then Exit Function
        Dim browser As New System.Windows.Forms.WebBrowser
        browser.Navigate(url)
        browser.Visible = False

        While browser.Document Is Nothing
            Application.DoEvents()
        End While

        While browser.Document.GetElementById("npd") Is Nothing
            Application.DoEvents()
        End While

        Dim doc As HtmlDocument
        doc = browser.Document
        doc.GetElementById("npd").InnerText = postal

        Dim DocElements As HtmlElementCollection
        DocElements = doc.GetElementsByTagName("input")
        For Each i As HtmlElement In DocElements
            Select Case i.Name
                Case "searchtype"
                    If i.OuterHtml.IndexOf("Search by Postal Code") <> -1 Then
                        i.InvokeMember("click")
                    End If

                    Exit Select
                Case Else
                    Exit Select
            End Select
        Next

        Dim pageReady As Boolean = False
BufferLoad:
        Dim intTEST As Integer = 0
        While Not pageReady
            Application.DoEvents()
            Thread.Sleep(10)
            If intTEST < 3 Then
                intTEST = intTEST + 1
            Else
                pageReady = True
            End If
        End While

        Dim strWebDocument As String = browser.DocumentText
        Dim intFindText As Integer = strWebDocument.IndexOf("Postal Code Address")
        pageReady = False
        If intFindText = -1 Then GoTo BufferLoad

        'Proceed to Parse
        Dim strArray As String() = parseHTML(strWebDocument)
        Dim strArray2 As String() = StripHTML(strArray)

        If strArray2.Count >= 3 Then
            block = strArray2(0)
            building = strArray2(2)
            street = strArray2(1)
        End If

        browser.Dispose()

        pGetAddressByPostal = True
    End Function

    Public Function pGetLocateGroupByPostal(ByVal postal As String) As String
        Dim intpostallength As Integer = postal.Length

        For intcounter As Integer = intpostallength To 1 Step -1

            Dim strpostaldigits As String = postal.Substring(0, intcounter)
            Dim strlocategrp As String = "SELECT LocateGrp FROM m01PostalToLocation WHERE PostalBeginWith = '" & strpostaldigits & "' "
            Dim dstemp As DataSet = cls00Connection.getDataSet(strlocategrp, vpConnStr)

            If GetDsValue(dstemp, "LocateGrp") <> "" Then
                pGetLocateGroupByPostal = GetDsValue(dstemp, "LocateGrp")
                Exit For
            End If

        Next

    End Function

    Private Function parseHTML(ByVal pInput As String) As String()
        Dim parts As String() = pInput.Split(New String() {Environment.NewLine}, StringSplitOptions.None)

        Dim strList As List(Of String) = parts.ToList()
        Dim intCount As Integer = strList.Count
        For i As Integer = 0 To intCount
            If i = strList.Count Then 'Double check dynamic range
                Exit For
            Else
                If strList(i).Trim = "" Then
                    strList.RemoveAt(i)
                    i = i - 1
                End If
            End If
        Next
        parts = strList.ToArray()

        Return parts
    End Function

    Private Function StripHTML(ByVal pInput As String()) As String()
        StripHTML = Nothing

        Dim strList As List(Of String) = pInput.ToList()
        Dim intCount As Integer = strList.Count
        For i As Integer = 0 To intCount
            If i = strList.Count Then
                Exit For
            Else
                Dim intFind1 As Integer = strList(i).IndexOf("<td><font face=""Verdana"">")
                If intFind1 = -1 Then
                    strList.RemoveAt(i)
                    i = i - 1
                End If

            End If
        Next


        For i As Integer = 0 To intCount
            If i = strList.Count Then
                Exit For
            Else
                strList(i) = StripTag(strList(i))
                strList(i) = Replace(strList(i), "&nbsp;", " ")
                strList(i) = Trim(Replace(strList(i), vbTab, " "))

            End If
        Next
        StripHTML = strList.ToArray()

        Return StripHTML
    End Function

    Private Function StripTag(ByVal pInput As String) As String
        StripTag = pInput
        While StripTag.IndexOf("<") <> -1 And StripTag.IndexOf(">") <> -1 'Keep processing as long as something is found
            If StripTag.IndexOf("<") < StripTag.IndexOf(">") Then
                StripTag = Strings.Left(StripTag, StripTag.IndexOf("<")) & Strings.Mid(StripTag, StripTag.IndexOf(">") + 2)
            Else
                Exit While
            End If

            'StripTag = Strings.Mid(StripTag, pInput.IndexOf("<"))
        End While
        Return StripTag



    End Function

    Public Function pGetConnstrByCompanyNo(ByVal pCompanyNo As String, Optional pConnstr As String = "") As String
        If pConnstr = "" Then
            pConnstr = vpConnStrZMain
        End If

        pGetConnstrByCompanyNo = ""

        Dim dsZsoft As DataSet = cls00Connection.getDataSet("select * from ZSoft where CompanyNo='" & pCompanyNo & "'", pConnstr)
        If RowCount(dsZsoft) > 0 Then
            pGetConnstrByCompanyNo = "Persist Security Info=true;" &
                           "Data Source=" & GetDsValue(dsZsoft, "ServerName") & ";" &
                           "Initial Catalog=" & GetDsValue(dsZsoft, "ZADataBase") & ";" &
                           "User ID=" & GetDsValue(dsZsoft, "SQLLoginID") & ";" &
                           "Password=" & GetDsValue(dsZsoft, "SQLLoginPWD")
        End If

        dsZsoft.Clear()
        dsZsoft.Dispose()
    End Function

    Public Function pGetCompanyNameByCompanyNo(ByVal pCompanyNo As String, Optional pConnstr As String = "") As String
        If pConnstr = "" Then
            pConnstr = vpConnStrZMain
        End If

        pGetCompanyNameByCompanyNo = ""

        Dim dsZsoft As DataSet = cls00Connection.getDataSet("select * from ZSoft where CompanyNo='" & pCompanyNo & "'", pConnstr)
        If RowCount(dsZsoft) > 0 Then
            pGetCompanyNameByCompanyNo = GetDsValue(dsZsoft, "CompanyName")
        End If

        dsZsoft.Clear()
        dsZsoft.Dispose()
    End Function

    Public Function pGetSubCompanyNo(ByVal pCompanyNo As String, Optional pConnstr As String = "") As IList(Of String)
        If pConnstr = "" Then
            pConnstr = vpConnStrZMain
        End If

        Dim lsSubCompanyNo As New List(Of String)
        pGetSubCompanyNo = lsSubCompanyNo

        Dim dsZsoft As DataSet = cls00Connection.getDataSet("select * from ZSoft where CompanyType='SUB' And MainCompNo='" & pCompanyNo & "'", pConnstr)
        For i = 0 To RowCount(dsZsoft) - 1
            lsSubCompanyNo.Add(GetDsValue(dsZsoft, "CompanyNo", i))
        Next

        dsZsoft.Clear()
        dsZsoft.Dispose()

        pGetSubCompanyNo = lsSubCompanyNo
    End Function

    Public Function pIsImageType(ByVal pType As String) As Boolean
        pIsImageType = False

        pType = pType.ToLower
        If pType = ".png" Or pType = ".jpg" Or pType = ".jpeg" Or pType = ".bmp" Then
            pIsImageType = True
        End If
    End Function

    Public Function pContainsInvalidWords(ByVal pCheckTarget As String) As Boolean
        pContainsInvalidWords = True
        Dim arrInvalidWords() As String = {"&", "%"}
        For Each invalidWord As String In arrInvalidWords
            If pCheckTarget.Contains(invalidWord) Then
                pContainsInvalidWords = True
                Exit Function
            End If
        Next
        pContainsInvalidWords = False
    End Function

    Public Function pGetSqlCode(ByVal pTable As String, ByVal pKeyFiled As String, ByVal pKeyValue As String, ByVal pConnstr As String) As Decimal
        Try
            pGetSqlCode = 0
            If Not pIsValidConnection(pConnstr) Then Exit Function

            Dim strSql As String = "SELECT Code FROM " & pTable & " WHERE " & pKeyFiled & "='" & cls00Regional.String_Filter(pKeyValue) & "'"

            Dim dsTmp As DataSet = cls00Connection.getDataSet(strSql, pConnstr)
            If RowCount(dsTmp) > 0 Then
                pGetSqlCode = Val(GetDsValue(dsTmp, "Code"))
            End If

            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pGetFiledValue(ByVal pTable As String, ByVal pTargetFiled As String, ByVal pKeyFiled As String, ByVal pKeyValue As String, ByVal pConnstr As String) As String
        pGetFiledValue = ""
        Try
            If Not pIsValidConnection(pConnstr) Then Exit Function

            Dim strSql As String = "SELECT [" & pTargetFiled & "] FROM " & pTable & " WHERE " & pKeyFiled & "='" & cls00Regional.String_Filter(pKeyValue) & "'"

            Dim dsTmp As DataSet = cls00Connection.getDataSet(strSql, pConnstr)
            If RowCount(dsTmp) > 0 Then
                pGetFiledValue = GetDsValue(dsTmp, pTargetFiled)
            End If

            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pGetFiledValueBool(ByVal pTable As String, ByVal pTargetFiled As String, ByVal pKeyFiled As String, ByVal pKeyValue As String, ByVal pConnstr As String) As Boolean
        pGetFiledValueBool = False
        If Not pIsValidConnection(pConnstr) Then Exit Function

        Dim strSql As String = "SELECT [" & pTargetFiled & "] FROM " & pTable & " WHERE " & pKeyFiled & "='" & cls00Regional.String_Filter(pKeyValue) & "'"

        Dim dsTmp As DataSet = cls00Connection.getDataSet(strSql, pConnstr)
        If RowCount(dsTmp) > 0 Then
            pGetFiledValueBool = IIf(GetDsValue(dsTmp, pTargetFiled) = "", False, GetDsValue(dsTmp, pTargetFiled))
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function pIsValidConnection(ByVal pConnstr As String) As Boolean

        If LS_VALID_CONNECTION.Contains(pConnstr) Then Return True
        If LS_INVALID_CONNECTION.Contains(pConnstr) Then Return False

        Try
            Dim conn As New SqlConnection(pConnstr)
            conn.Open()

            conn.Close()
            conn.Dispose()

            LS_VALID_CONNECTION.Add(pConnstr)
            Return True
        Catch ex As Exception
            LS_INVALID_CONNECTION.Add(pConnstr)
            Return False
        End Try
    End Function

    Public Function pDateComparison(ByVal pEndDate As Date, ByVal pStartDate As Date) As Integer
        '< 0 "is earlier than"
        '= 0 "is the same time as"
        '> 0 "is later than"
        pDateComparison = DateTime.Compare(pEndDate, pStartDate)
    End Function

    Public Function pGetValueBySQL(ByVal pQuery As String, ByVal pTargetFiled As String, ByVal pConnstr As String) As String
        pGetValueBySQL = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSet(pQuery, pConnstr)
        If RowCount(dsTmp) > 0 Then
            pGetValueBySQL = GetDsValue(dsTmp, pTargetFiled)
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function RoudToInteger(ByVal pValue As Decimal, ByVal pIsRoundUp As Boolean, ByVal pRoudToValue As Integer) As Decimal
        Return IIf(pIsRoundUp, Math.Ceiling(pValue / pRoudToValue) * pRoudToValue, Math.Floor(pValue / pRoudToValue) * pRoudToValue)
    End Function

    Public Function SendSMSByBURSTSMS(ByVal pMessageInfo As String, ByVal pSendBy As String, ByVal pSendTo() As String) As Boolean
        SendSMSByBURSTSMS = False

        If vppSMSAPIKey = "" OrElse vppSMSSecret = "" Then Exit Function
        Dim manager As New TransmitSms.TransmitSmsWrapper(vppSMSAPIKey, vppSMSSecret)
        For i = 0 To pSendTo.Count - 1
            If Not pSendTo(i).StartsWith("+65") Then pSendTo(i) = "+65" & pSendTo(i)
        Next
        Dim response As TransmitSms.Models.Sms.SendSmsResponse = manager.SendSms(pMessageInfo, pSendTo, pSendBy, Nothing, Nothing, "", "", 0)
        If response.Error.Description = "OK" Then
            SendSMSByBURSTSMS = True
        End If
        'If vppSMSAPIKey = "" OrElse vppSMSSecret = "" Then Exit Function
        'Dim url1 = "https://api.transmitsms.com/send-sms.json"
        'Using client As New WebClient
        '    Try
        '        client.UseDefaultCredentials = False
        '        client.Headers.Add(HttpRequestHeader.ContentType, "application/json")
        '        client.Encoding = System.Text.Encoding.UTF8
        '        client.UseDefaultCredentials = True
        '        'client.Credentials = New NetworkCredential(vppSMSAPIKey, vppSMSSecret)
        '        Dim credentials = vppSMSAPIKey + ":" + vppSMSSecret 'Convert.ToBase64String(Encoding.ASCII.GetBytes(vppSMSAPIKey + ":" + vppSMSSecret))
        '        client.Headers(HttpRequestHeader.Authorization) = "" + credentials
        '        'Dim cc As CredentialCache = New CredentialCache
        '        'cc.Add(New Uri(url1), "Basic", New System.Net.NetworkCredential(vppSMSAPIKey, vppSMSSecret, "https://api.transmitsms.com"))
        '        'client.Credentials = cc
        '        Dim dic As New Dictionary(Of String, String)()
        '        dic.Add("message", pMessageInfo)
        '        Dim manager As New TransmitSms.TransmitSmsWrapper(vppSMSAPIKey, vppSMSSecret)

        '        For i = 0 To pSendTo.Count - 1
        '            If Not pSendTo(i).StartsWith("+65") Then pSendTo(i) = "+65" & pSendTo(i)
        '        Next
        '        Dim sentto = String.Join(",", pSendTo)

        '        dic.Add("to", sentto)
        '        dic.Add("from", pSendBy)

        '        Dim response As String = ""
        '        Dim setting As JsonSerializerSettings = New JsonSerializerSettings()
        '        setting.ContractResolver = New CamelCasePropertyNamesContractResolver()
        '        response = client.UploadString(url1, "POST", JsonConvert.SerializeObject(dic, setting))
        '        Return IIf(response Is Nothing, False, response.Contains("SUCCESS"))
        '    Catch ex As Exception
        '        MsgBox(ex.Message)
        '        Return False
        '    End Try
        'End Using
    End Function

    Public Sub pRefreshSelectedRowDataGridView(ByVal pDataGridView As DataGridView, ByVal pTable As String, ByVal pCode As Decimal)
        If pCode = 0 Then Exit Sub
        For i = 0 To pDataGridView.ColumnCount - 1
            If pDataGridView.Columns(i).CellType.Name = "DataGridViewTextBoxCell" And (pDataGridView.Columns(i).ValueType.Name = "String" Or pDataGridView.Columns(i).ValueType.Name = "DateTime" Or pDataGridView.Columns(i).ValueType.Name = "Decimal") Then
                pDataGridView.Item(pDataGridView.Columns(i).Name, pDataGridView.CurrentRow.Index).Value = cls00Common.pGetFiledValue(pTable, pDataGridView.Columns(i).DataPropertyName, "Code", pCode, vpConnStr)
            End If
        Next
    End Sub

    Public Function pHTGetValue(ByVal pHT As Dictionary(Of String, Object), ByVal pKey As String) As Object
        pHTGetValue = Nothing
        Try
            If pHT.ContainsKey(pKey) Then
                pHTGetValue = pHT(pKey)
            Else
                Tasks.Parallel.ForEach(pHT, Sub(ele, loopState)
                                                Dim key As String = ele.Key.ToString.ToLower
                                                If key.Equals(pKey.ToLower) Then
                                                    SyncLock pHTGetValue
                                                        pHTGetValue = ele.Value
                                                        loopState.Break()
                                                    End SyncLock
                                                End If
                                            End Sub)
            End If
        Catch ex As Exception
            Throw New Exception("<z00Common.pHTGetValue> " & ex.Message)
        End Try
    End Function

    Public Function pHTSetValue(ByVal pHT As Dictionary(Of String, Object), ByVal pKey As String, ByVal pValue As Object) As Dictionary(Of String, Object)
        pHTSetValue = pHT
        Try
            If pHT.ContainsKey(pKey) Then
                pHT(pKey) = pValue
                pHTSetValue = pHT
            Else
                Tasks.Parallel.ForEach(pHT, Sub(ele, loopState)
                                                Dim key As String = ele.Key.ToString.ToLower
                                                If key.Equals(pKey.ToLower) Then
                                                    SyncLock pHTSetValue
                                                        pHT(ele.Key) = pValue
                                                        pHTSetValue = pHT
                                                        loopState.Break()
                                                    End SyncLock
                                                End If
                                            End Sub)
            End If
        Catch ex As Exception
            Throw New Exception("<z00Common.pHTGetValue> " & ex.Message)
        End Try
    End Function
    Public Function pWebRequest(URL As String, method As String, POSTdata As String, Optional ByVal customHeaders As Hashtable = Nothing,
                                Optional ByVal contentType As String = "application/x-www-form-urlencoded", Optional ByVal encodingType As String = "ASCII") As String
        Dim responseData As String = ""
        Try
            Dim cookieJar As New Net.CookieContainer()
            Dim hwrequest As Net.HttpWebRequest = Net.WebRequest.Create(URL)
            hwrequest.CookieContainer = cookieJar
            hwrequest.Accept = "*/*"
            hwrequest.AllowAutoRedirect = True
            hwrequest.UserAgent = "http_requester/0.1"
            hwrequest.Timeout = 60000
            hwrequest.Method = method

            If customHeaders IsNot Nothing Then
                If customHeaders.Count > 0 Then
                    For Each ele As DictionaryEntry In customHeaders
                        hwrequest.Headers.Add(ele.Key, ele.Value)
                    Next
                End If
            End If

            If hwrequest.Method = "POST" Then
                hwrequest.ContentType = contentType
                'hwrequest.ContentType = "text/xml; charset=utf-8"
                If encodingType.Equals("ASCII") Then
                    Dim encoding As New ASCIIEncoding() 'Use UTF8Encoding for XML requests
                    Dim postByteArray() As Byte = encoding.GetBytes(POSTdata)
                    hwrequest.ContentLength = postByteArray.Length
                    Dim postStream As IO.Stream = hwrequest.GetRequestStream()
                    postStream.Write(postByteArray, 0, postByteArray.Length)
                    postStream.Close()
                ElseIf encodingType.Equals("UTF-8") Then
                    Dim encoding As New UTF8Encoding() 'Use UTF8Encoding for XML requests
                    Dim postByteArray() As Byte = encoding.GetBytes(POSTdata)
                    hwrequest.ContentLength = postByteArray.Length
                    Dim postStream As IO.Stream = hwrequest.GetRequestStream()
                    postStream.Write(postByteArray, 0, postByteArray.Length)
                    postStream.Close()
                End If
            End If
            Dim hwresponse As Net.HttpWebResponse = hwrequest.GetResponse()
            If hwresponse.StatusCode = Net.HttpStatusCode.OK Then
                Dim responseStream As IO.StreamReader = New IO.StreamReader(hwresponse.GetResponseStream())
                responseData = responseStream.ReadToEnd()
            End If
            hwresponse.Close()
        Catch e As Exception
            responseData = "An error occurred: " & e.Message
        End Try
        Return responseData
    End Function

    Public Sub pGenTableCol(ByRef pTable As DataTable, pDataType As String, pColName As String)
        Select Case pDataType.ToUpper
            Case "STRING"
                Using column As New DataColumn
                    column.DataType = System.Type.GetType("System.String")
                    column.ColumnName = pColName
                    pTable.Columns.Add(column)
                End Using
            Case "DECIMAL"
                Using column As New DataColumn
                    column.DataType = System.Type.GetType("System.Decimal")
                    column.ColumnName = pColName
                    pTable.Columns.Add(column)
                End Using
            Case "DATETIME"
                Using column As New DataColumn
                    column.DataType = System.Type.GetType("System.DateTime")
                    column.ColumnName = pColName
                    pTable.Columns.Add(column)
                End Using
            Case "BOOLEAN"
                Using column As New DataColumn
                    column.DataType = System.Type.GetType("System.Boolean")
                    column.ColumnName = pColName
                    pTable.Columns.Add(column)
                End Using
        End Select
    End Sub

    Public Function pZSoftRunProcess(ByVal pVariable As String, ByVal pModuleCaseNo As Integer, ByVal pProcess As String) As Long
        pZSoftRunProcess = -1
        Try
            pZSoftRunProcess = Shell("""" & pProcess & """" & " " & vpSqlServer & ",999," & pModuleCaseNo & "," & vpStaffId & "," & vpStaffName & "," & vpGroupAuthority & "," & vpCompanyNo & ", , , ," & pVariable & ",", AppWinStyle.NormalFocus)
        Catch ex As Exception
            Throw New Exception("<cls00Common.pZSoftRunProcess> " & ex.Message)
        End Try
    End Function

    Public Function pGetLedgerCodeFromSeparator(ByVal pVppLedgerCode As String) As String
        Try
            pGetLedgerCodeFromSeparator = pVppLedgerCode.Split(";")(0)
        Catch ex As Exception
            Throw New Exception("<cls00Common.pGetLedgerCodeFromSeparator> " & ex.Message)
        End Try
    End Function

    Public Function pGetSubLedgerCodeFromSeparator(ByVal pVppLedgerCode As String) As String
        pGetSubLedgerCodeFromSeparator = ""
        Try
            If pVppLedgerCode.Contains(";") Then
                pGetSubLedgerCodeFromSeparator = pVppLedgerCode.Split(";")(1)
            End If
        Catch ex As Exception
            Throw New Exception("<cls00Common.pGetSubLedgerCodeFromSeparator> " & ex.Message)
        End Try
    End Function

    Public Function GetExcelColumnName(colNum As Integer) As String
        Dim d As Integer
        Dim m As Integer
        Dim name As String
        d = colNum
        name = ""
        Do While (d > 0)
            m = (d - 1) Mod 26
            name = Chr(65 + m) + name
            d = Int((d - m) / 26)
        Loop
        GetExcelColumnName = name
    End Function

    Public Function CheckErrorRecord(pKey As String) As Boolean
        CheckErrorRecord = False
        Try
            Using ds = cls00Connection.getDataSet("Select * from m01Error where KeyField='" & pKey & "'")
                If RowCount(ds) > 0 Then
                    CheckErrorRecord = True
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function FindControlRecursive(ByVal list As List(Of Control), ByVal parent As Control, ByVal ctrlType As System.Type, ByVal excludeName As String) As List(Of Control)
        If parent Is Nothing Then Return list
        If parent.GetType Is ctrlType And Not (parent.Name.ToUpper Like excludeName & "*") Then
            list.Add(parent)
        End If
        For Each child As Control In parent.Controls
            FindControlRecursive(list, child, ctrlType, excludeName)
        Next
        Return list
    End Function
    Public Sub pHighlightCompulsoryFields(pcontrol As Control, lsCompulsory As List(Of String))
        If TypeOf pcontrol Is TextBox OrElse TypeOf pcontrol Is RichTextEx OrElse TypeOf pcontrol Is MaskedTextBox Then
            If TypeOf pcontrol Is MaskedTextBox Then
                Dim seperator = "/"
                If DirectCast(pcontrol, MaskedTextBox).Text.Contains(":") Then
                    seperator = ":"
                End If
                Dim reg As New RegularExpressions.Regex("[^" & seperator & "]")
                If reg.Replace(DirectCast(pcontrol, MaskedTextBox).Mask, " ").Trim <> pcontrol.Text.Trim Then
                    Exit Sub
                End If
            Else
                If pcontrol.Text.Trim <> "" Then
                    Exit Sub
                End If
            End If
            If lsCompulsory.Contains(pcontrol.Name) Then
                pcontrol.BackColor = ColorTranslator.FromHtml(vppSysColCompulsoryFields)
            End If
        ElseIf TypeOf pcontrol Is TabControl Then
            Dim tab As TabControl = CType(pcontrol, TabControl)
            For i = 0 To tab.TabPages.Count - 1
                For j = 0 To tab.TabPages(i).Controls.Count - 1
                    Call pHighlightCompulsoryFields(tab.TabPages(i).Controls(j), lsCompulsory)
                Next
            Next
        ElseIf TypeOf pcontrol Is GroupBox Then
            Dim grp As GroupBox = CType(pcontrol, GroupBox)
            For i = 0 To grp.Controls.Count - 1
                Call pHighlightCompulsoryFields(grp.Controls(i), lsCompulsory)
            Next
        ElseIf TypeOf pcontrol Is Panel Then
            Dim pnl As Panel = CType(pcontrol, Panel)
            For i = 0 To pnl.Controls.Count - 1
                Call pHighlightCompulsoryFields(pnl.Controls(i), lsCompulsory)
            Next
        ElseIf TypeOf pcontrol Is Form Then
            For Each ctrl As Control In pcontrol.Controls
                Call pHighlightCompulsoryFields(ctrl, lsCompulsory)
            Next
        ElseIf TypeOf pcontrol Is ScrollAblePanelControl Then
            Dim pnl As ScrollAblePanelControl = CType(pcontrol, ScrollAblePanelControl)
            For Each ctrl As Control In pnl.EditablePanel.Controls
                Call pHighlightCompulsoryFields(ctrl, lsCompulsory)
            Next
        End If
    End Sub
    Public Function pCheckAllCompulsoryFieldsFilled(pControl As Control, pFormID As String) As Boolean
        Dim lsCompulsory As New List(Of String)
        Using ds = cls00Connection.getDataSet("Select * from m07FormSetup Where FormId='" & pFormID & "' And IsCompulsory=1")
            If RowCount(ds) > 0 Then
                lsCompulsory = (From r In ds.Tables(0).AsEnumerable() Select r.Field(Of String)("TextBoxID")).ToList
            End If
        End Using
        If lsCompulsory.Count <= 0 Then Return True
        If pCheckCompulsoryFields(pControl, lsCompulsory) = False Then
            pHighlightCompulsoryFields(pControl, lsCompulsory)
            Return False
        End If
        Return True
    End Function

    Private Function pCheckCompulsoryFields(pControl As Control, lsCompulsory As List(Of String)) As Boolean
        If TypeOf pControl Is TextBox OrElse TypeOf pControl Is RichTextEx Then
            If pControl.Text.Trim = "" AndAlso lsCompulsory.Contains(pControl.Name) Then Return False
        ElseIf TypeOf pControl Is MaskedTextBox Then
            If (pControl.Text = vpMaskDate Or pControl.Text = "  :") AndAlso lsCompulsory.Contains(pControl.Name) Then Return False
        ElseIf TypeOf pControl Is TabControl Then
            Dim tab As TabControl = CType(pControl, TabControl)
            For i = 0 To tab.TabPages.Count - 1
                For j = 0 To tab.TabPages(i).Controls.Count - 1
                    If Not pCheckCompulsoryFields(tab.TabPages(i).Controls(j), lsCompulsory) Then Return False
                Next
            Next
        ElseIf TypeOf pControl Is GroupBox Then
            Dim grp As GroupBox = CType(pControl, GroupBox)
            For i = 0 To grp.Controls.Count - 1
                If Not pCheckCompulsoryFields(grp.Controls(i), lsCompulsory) Then Return False
            Next
        ElseIf TypeOf pControl Is Panel Then
            Dim pnl As Panel = CType(pControl, Panel)
            For i = 0 To pnl.Controls.Count - 1
                If Not pCheckCompulsoryFields(pnl.Controls(i), lsCompulsory) Then Return False
            Next
        ElseIf TypeOf pControl Is Form Then
            For Each ctrl As Control In pControl.Controls
                If Not pCheckCompulsoryFields(ctrl, lsCompulsory) Then Return False
            Next
        ElseIf TypeOf pControl Is ScrollAblePanelControl Then
            Dim pnl As ScrollAblePanelControl = CType(pControl, ScrollAblePanelControl)
            For Each ctrl As Control In pnl.EditablePanel.Controls
                If Not pCheckCompulsoryFields(ctrl, lsCompulsory) Then Return False
            Next
        End If
        Return True
    End Function

    ''' <summary>
    ''' Duplicate records and enter replace values for columns.
    ''' Will duplicate multiple records if pCondition matches multiple records.
    ''' </summary>
    ''' <param name="pTableName">Record table name</param>
    ''' <param name="pCondition">Condition to duplicate</param>
    ''' <param name="pReplaceValue">Column Value pair to be replaced for new records</param>
    ''' <returns>True on successful duplicate</returns>
    Public Function pDuplicateRecord(pTableName As String, pCondition As String, pReplaceValue As Dictionary(Of String, String)) As Boolean
        pDuplicateRecord = False
        Try
            If pCondition.Length > 0 Then pCondition = " And " & pCondition
            Using ds = cls00Connection.getDataSet("Select * from " & pTableName & " where 1=1 " & pCondition)
                If RowCount(ds) > 0 Then
                    Dim excludeCol = (From item In pReplaceValue
                                      Select item.Key)
                    Dim excludeValues = (From itemVal In pReplaceValue
                                         Select cls00Regional.String_Filter(itemVal.Value))
                    Dim strExclude = "", strExcludeVal = ""
                    If pReplaceValue.Count > 0 Then
                        strExclude = ",'" & String.Join("','", excludeCol) & "'"
                    End If
                    For i = 0 To excludeValues.Count - 1
                        If IsNumeric(excludeValues.ElementAt(i)) Or excludeValues.ElementAt(i).Trim.ToUpper.Equals("GETDATE()") Then
                            strExcludeVal = strExcludeVal & "," & excludeValues.ElementAt(i)
                        Else
                            strExcludeVal = strExcludeVal & ",'" & excludeValues.ElementAt(i) & "'"
                        End If
                    Next
                    'If(excludeValues.Count > 0, "," & String.Join(",", excludeValues), "")
                    Dim str = "select stuff((Select ',' + Column_name from Information_SChema.Columns where Table_name='" & pTableName & "' 
                                and Column_name not in ('Code'" & strExclude & ") for xml PATH('')),1,1,'') AllCols"
                    Dim strAllCols = GetDsValue(cls00Connection.getDataSet(str), "AllCols")
                    str = "Insert Into " & pTableName & "(" & strAllCols & " " & If(excludeCol.Count > 0, "," & String.Join(",", excludeCol), "") & ")
                                                select " & strAllCols & " " & strExcludeVal & " From " & pTableName & " Where 1=1 " & pCondition
                    Return cls00Connection.UpdateData(str)
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub LoadControlValues(pcontrol As Control, pFormName As String)
        Try
            If TypeOf pcontrol Is TextBox OrElse TypeOf pcontrol Is ComboBox OrElse TypeOf pcontrol Is RichTextEx OrElse TypeOf pcontrol Is CheckBox Then
                Using ds = cls00Connection.getDataSet("Select isnull(ControlValue,'') ControlValue from m03StaffFormSetup where FormID='" & pFormName & "' 
                                                        And ControlID ='" & pcontrol.Name & "' And StaffID='" & cls00Regional.String_Filter(vpStaffId) & "'")
                    If RowCount(ds) > 0 Then
                        If TypeOf pcontrol Is CheckBox Then
                            DirectCast(pcontrol, CheckBox).Checked = Format2Value(GetDsValue(ds, "ControlValue"))
                        Else
                            pcontrol.Text = GetDsValue(ds, "ControlValue")
                        End If
                    End If
                End Using
            ElseIf TypeOf pcontrol Is TabControl Then
                Dim tab As TabControl = CType(pcontrol, TabControl)
                For i = 0 To tab.TabPages.Count - 1
                    For j = 0 To tab.TabPages(i).Controls.Count - 1
                        Call LoadControlValues(tab.TabPages(i).Controls(j), pFormName)
                    Next
                Next
            ElseIf TypeOf pcontrol Is GroupBox Then
                Dim grp As GroupBox = CType(pcontrol, GroupBox)
                For i = 0 To grp.Controls.Count - 1
                    Call LoadControlValues(grp.Controls(i), pFormName)
                Next
            ElseIf TypeOf pcontrol Is Panel Then
                Dim pnl As Panel = CType(pcontrol, Panel)
                For i = 0 To pnl.Controls.Count - 1
                    Call LoadControlValues(pnl.Controls(i), pFormName)
                Next
            ElseIf TypeOf pcontrol Is Form Then
                For Each ctrl As Control In pcontrol.Controls
                    Call LoadControlValues(ctrl, pFormName)
                Next
            ElseIf TypeOf pcontrol Is ScrollAblePanelControl Then
                Dim pnl As ScrollAblePanelControl = CType(pcontrol, ScrollAblePanelControl)
                For Each ctrl As Control In pnl.EditablePanel.Controls
                    Call LoadControlValues(ctrl, pFormName)
                Next
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub SaveControlValues(pcontrol As Control, pFormName As String, pExcludeControls As IEnumerable(Of String))
        Try
            If TypeOf pcontrol Is TextBox OrElse TypeOf pcontrol Is ComboBox OrElse TypeOf pcontrol Is RichTextEx OrElse TypeOf pcontrol Is CheckBox Then
                If Not pExcludeControls.Contains(pcontrol.Name) Then
                    Dim strSql = "Select * from m03StaffFormSetup where StaffID ='" & cls00Regional.String_Filter(vpStaffId) & "' 
                                    And FormID='" & pFormName & "' and ControlID='" & pcontrol.Name & "'"
                    Using dsTmp = cls00Connection.getDataSet(strSql)
                        Dim controlValue = pcontrol.Text
                        If TypeOf pcontrol Is CheckBox Then
                            controlValue = If(DirectCast(pcontrol, CheckBox).Checked, "1", "0")
                        End If
                        If RowCount(dsTmp) > 0 Then
                            strSql = "Update m03StaffFormSetup set ControlValue='" & cls00Regional.String_Filter(controlValue) & "' where Code=" & GetDsValue(dsTmp, "Code")
                        Else
                            strSql = "Insert into m03StaffFormSetup(StaffID,FormID,ControlID,ControlValue)
                                    Values('" & cls00Regional.String_Filter(vpStaffId) & "','" & pFormName & "','" & pcontrol.Name & "','" & cls00Regional.String_Filter(controlValue) & "')"
                        End If
                        cls00Connection.UpdateData(strSql)
                    End Using
                End If
            ElseIf TypeOf pcontrol Is TabControl Then
                Dim tab As TabControl = CType(pcontrol, TabControl)
                For i = 0 To tab.TabPages.Count - 1
                    For j = 0 To tab.TabPages(i).Controls.Count - 1
                        Call SaveControlValues(tab.TabPages(i).Controls(j), pFormName, pExcludeControls)
                    Next
                Next
            ElseIf TypeOf pcontrol Is GroupBox Then
                Dim grp As GroupBox = CType(pcontrol, GroupBox)
                For i = 0 To grp.Controls.Count - 1
                    Call SaveControlValues(grp.Controls(i), pFormName, pExcludeControls)
                Next
            ElseIf TypeOf pcontrol Is Panel Then
                Dim pnl As Panel = CType(pcontrol, Panel)
                For i = 0 To pnl.Controls.Count - 1
                    Call SaveControlValues(pnl.Controls(i), pFormName, pExcludeControls)
                Next
            ElseIf TypeOf pcontrol Is Form Then
                For Each ctrl As Control In pcontrol.Controls
                    Call SaveControlValues(ctrl, pFormName, pExcludeControls)
                Next
            ElseIf TypeOf pcontrol Is ScrollAblePanelControl Then
                Dim pnl As ScrollAblePanelControl = CType(pcontrol, ScrollAblePanelControl)
                For Each ctrl As Control In pnl.EditablePanel.Controls
                    Call SaveControlValues(ctrl, pFormName, pExcludeControls)
                Next
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function pGetSequence(ByVal pTable As String, ByVal pField As String, ByVal pVoucherNumber As String, ByVal pSeqJump As String) As String
        pGetSequence = "000-000"
        Try
            Using vRsTemp = cls00Connection.getDataSet("SELECT MAX(CAST(REPLACE(Sequence,'-','') AS DECIMAL(18,0))) as M " &
                "FROM " & pTable & " WHERE " & pField & " = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

                If RowCount(vRsTemp) > 0 Then
                    If Format2Value(GetDsValue(vRsTemp, "M")) + Format2Value(pSeqJump) <= 999999 Then
                        pGetSequence = Format(Format2Value(GetDsValue(vRsTemp, "M")) + Format2Value(pSeqJump), "000-000")
                    End If
                End If
            End Using

        Catch ex As Exception
            MsgBox("<z00Common.pMaxSequence> " & ex.Message)
        End Try
    End Function

    Public Function GetObject(ByRef obj As Object, ByVal tableName As String, ByVal code As Decimal, ByVal connstr As String) As Boolean
        Dim isExists As Boolean = False
        Dim propertyInfo() As Reflection.PropertyInfo = obj.GetType().GetProperties()

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM " & tableName & " WHERE CODE=" & code, connstr)
        If RowCount(dsTmp) > 0 Then
            For Each prop As Reflection.PropertyInfo In propertyInfo
                Dim propName As String = prop.Name
                Dim dbName As String = propName.Replace("_KeywordAvoid", "")
                Select Case prop.PropertyType
                    Case GetType(DateTime?)
                        If IsDate(GetDsValue(dsTmp, dbName)) Then
                            prop.SetValue(obj, CDate(GetDsValue(dsTmp, dbName)), Nothing)
                        Else
                            prop.SetValue(obj, Nothing, Nothing)
                        End If

                    Case GetType(Decimal)
                        prop.SetValue(obj, Decimal.Parse(Val(GetDsValue(dsTmp, dbName))), Nothing)
                    Case GetType(Long)
                        prop.SetValue(obj, Long.Parse(Val(GetDsValue(dsTmp, dbName))), Nothing)
                    Case GetType(Integer)
                        prop.SetValue(obj, Integer.Parse(Val(GetDsValue(dsTmp, dbName))), Nothing)
                    Case GetType(Boolean)
                        If GetDsValue(dsTmp, dbName) <> "" Then
                            prop.SetValue(obj, Boolean.Parse(GetDsValue(dsTmp, dbName)), Nothing)
                        End If
                    Case GetType(Byte())
                        If GetDsValue(dsTmp, dbName).Equals("") Then
                            prop.SetValue(obj, Nothing, Nothing)
                        Else
                            prop.SetValue(obj, CType(dsTmp.Tables(0).Rows(0).Item(dbName), Byte()), Nothing)
                        End If
                    Case Else
                        prop.SetValue(obj, GetDsValue(dsTmp, dbName), Nothing)
                End Select
            Next
            isExists = True
        Else
            isExists = False
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        Return isExists
    End Function

    Public Sub SaveObj(ByVal obj As Object, ByVal tableName As String, ByVal code As Decimal, ByVal connstr As String)

        ' Establish Connection 
        Dim conn As New SqlConnection(connstr)
        conn.Open()

        ' Create Command  
        Dim cmdSql As SqlCommand = conn.CreateCommand()

        Dim strSqlBuilder As New System.Text.StringBuilder("UPDATE ")
        strSqlBuilder.Append(tableName)
        strSqlBuilder.Append(" SET ")

        Dim dsLength As New DataSet
        dsLength = pGetTableFields(tableName, vpConnStr)

        Dim propertyInfo() As Reflection.PropertyInfo = obj.GetType().GetProperties()
        For Each prop As Reflection.PropertyInfo In propertyInfo
            Dim dbName As String = prop.Name.Replace("_KeywordAvoid", "")
            If prop.Name.ToUpper.Equals("CODE") Then
                Continue For
            Else
                strSqlBuilder.Append(vbCrLf)

                strSqlBuilder.Append(dbName)
                strSqlBuilder.Append("=@")
                strSqlBuilder.Append(prop.Name)
                strSqlBuilder.Append(",")
            End If

            Select Case prop.PropertyType
                Case GetType(DateTime?)
                    Dim dt As DateTime? = prop.GetValue(obj, Nothing)
                    If dt.HasValue() Then
                        cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.DateTime)).Value = dt.Value
                    Else
                        cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.DateTime)).Value = DBNull.Value
                    End If
                Case GetType(Decimal)
                    cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.Decimal)).Value = prop.GetValue(obj, Nothing)
                Case GetType(Long)
                    cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.BigInt)).Value = prop.GetValue(obj, Nothing)
                Case GetType(Integer)
                    cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.Int)).Value = prop.GetValue(obj, Nothing)
                Case GetType(Boolean)
                    cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.Bit)).Value = prop.GetValue(obj, Nothing)
                Case GetType(String)
                    cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.NVarChar)).Value = Strings.Left(prop.GetValue(obj, Nothing), pGetFieldLength(dsLength, dbName))
                Case GetType(Byte())
                    Dim fs As Byte() = prop.GetValue(obj, Nothing)
                    cmdSql.Parameters.Add(New SqlParameter("@" & prop.Name, SqlDbType.Image)).Value = IIf(fs Is Nothing, DBNull.Value, fs)
                Case Else
                    MsgBox("Unknown Type")
                    Exit Sub
            End Select
        Next

        strSqlBuilder.Remove(strSqlBuilder.Length - 1, 1)
        strSqlBuilder.Append(" WHERE CODE=")
        strSqlBuilder.Append(code)

        cmdSql.CommandText = strSqlBuilder.ToString()
        cmdSql.ExecuteNonQuery()

        ' Close Connection
        If (conn.State = ConnectionState.Open) Then
            conn.Close()
        End If

        dsLength.Clear()
        dsLength.Dispose()
    End Sub

    ''' <summary>
    ''' Insert Row Number on Row Header based on X and Y location
    ''' </summary>
    ''' <param name="dgv"></param>
    ''' <param name="e"></param>
    ''' <param name="x"></param>
    ''' <param name="y"></param>
    Public Sub DatagridRowNo(dgv As DataGridView, e As DataGridViewRowPostPaintEventArgs, x As Integer, y As Integer)
        Using b As SolidBrush = New SolidBrush(dgv.RowHeadersDefaultCellStyle.ForeColor)
            e.Graphics.DrawString(e.RowIndex + 1.ToString(System.Globalization.CultureInfo.CurrentUICulture),
                                  dgv.DefaultCellStyle.Font, b, e.RowBounds.X + x, e.RowBounds.Location.Y + y)
        End Using
    End Sub
    Public Function B4ReverseCheckDocuType(Action As String, Type As String, VoucherNo As String, AcctDocuType As String, AcctDocuID As String,
                                           AcctSubDocuType As String) As Boolean
        B4ReverseCheckDocuType = False

        If Action.StartsWith("R") Then
            Action = "REVERSE"
        Else
            Action = "UPDATE"
        End If
        If AcctDocuType = "" Then
            Exit Function
        End If
        MsgBox("YOU CANNOT " & Action & " " & Type & " Number " & VoucherNo & Chr(13) & "Please refer to source " & z00ACCT_DOCUTYPE_BLOCK.z00ACCT_DOCUTYPE_BLOCK(AcctDocuType) & ": " & AcctDocuID, vbCritical)
        B4ReverseCheckDocuType = True
    End Function
End Class
