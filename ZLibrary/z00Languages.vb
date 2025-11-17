Public Class z00Languages

    ''' <summary>
    ''' FormName, (EnglishChar, TranslateChar)
    ''' </summary>
    Dim mpLanguage As Dictionary(Of String, Dictionary(Of String, String)) = New Dictionary(Of String, Dictionary(Of String, String))
    Dim lock_mpLanguage As New Object
    Function ZLanguageExist() As Boolean    ' if there exist ZLanguage, return true
        ZLanguageExist = False
        Dim vRsLanguage As New DataSet
        vRsLanguage = cls00Connection.getDataSet("SELECT 1 FROM ZLanguage.dbo.Language")
        ZLanguageExist = True
    End Function

    Function Staff_InterfaceLanguage(vId As String) As String ' return the exact InterfaceLanguage for
        Dim vRecordset As New DataSet
        vRecordset = cls00Connection.getDataSet("SELECT InterfaceLanguage FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(vId) & "'")

        If RowCount(vRecordset) > 0 Then
            Staff_InterfaceLanguage = GetDsValue(vRecordset, "InterfaceLanguage")
            If Staff_InterfaceLanguage = "" Then Staff_InterfaceLanguage = "English"
            Dim LanguageArray As String() = {"BAHASA INDONESIA", "CUSTOM", "CHINESE", "ENGLISH", "GERMAN", "JAPANESE", "MALAY", "PHILIPPINE", "TAMIL", "THAI", "VIETNAMESE"}
            If Not LanguageArray.Contains(Staff_InterfaceLanguage.ToUpper()) Then
                Staff_InterfaceLanguage = "English"
            End If
        Else
            Staff_InterfaceLanguage = "English"
        End If
        vRecordset.Clear()
        vRecordset.Dispose()
    End Function

    Sub ToLanguage_old(ByRef f As Windows.Forms.Form, lang As String) ' lang = a particular Language defined in ZLanguage or
        '      = English
        If lang = "" Then Exit Sub
        If UCase(lang) = "ENGLISH" Then Exit Sub

        Dim Control As Windows.Forms.Control

        f.Text = translateTo(f.Text, lang, f.Name)
        For Each Control In f.Controls
            If TypeName(Control) = "TextBox" Then
                'Control.Text = translateTo(Control.Text, lang, f.Name)
            ElseIf TypeName(Control) = "TabControl" Then
                Dim i As Integer
                For i = 0 To TryCast(Control, Windows.Forms.TabControl).TabCount - 1
                    TryCast(Control, Windows.Forms.TabControl).TabPages(i).Text = translateTo(TryCast(Control, Windows.Forms.TabControl).TabPages(i).Text, lang, f.Name)
                Next i
            ElseIf TypeName(Control) = "CheckBox" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)
            ElseIf TypeName(Control) = "Panel" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)
                For Each OBJC In Control.Controls
                    If TypeName(OBJC) = "Button" Then
                        TryCast(OBJC, System.Windows.Forms.Button).Text = translateTo(TryCast(OBJC, System.Windows.Forms.Button).Text, lang, f.Name)
                    End If
                Next OBJC
            ElseIf TypeName(Control) = "GroupBox" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)

                For Each OBJG In Control.Controls
                    If TypeName(OBJG) = "Label" Then
                        TryCast(OBJG, System.Windows.Forms.Label).Text = translateTo(TryCast(OBJG, System.Windows.Forms.Label).Text, lang, f.Name)
                    End If
                    If TypeName(OBJG) = "Button" Then
                        TryCast(OBJG, System.Windows.Forms.Button).Text = translateTo(TryCast(OBJG, System.Windows.Forms.Button).Text, lang, f.Name)
                    End If
                    If TypeName(OBJG) = "CheckBox" Then
                        TryCast(OBJG, System.Windows.Forms.CheckBox).Text = translateTo(TryCast(OBJG, System.Windows.Forms.CheckBox).Text, lang, f.Name)
                    End If
                Next OBJG

            ElseIf TypeName(Control) = "RadioButton" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)
            ElseIf TypeName(Control) = "Label" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)
            ElseIf TypeName(Control) = "Button" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)
            ElseIf TypeName(Control) = "DataGridView" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)

                Dim Column As Windows.Forms.DataGridViewColumn
                For Each Column In TryCast(Control, Windows.Forms.DataGridView).Columns
                    Column.HeaderText = UCase(translateTo(Column.HeaderText, lang, f.Name))
                Next Column

            ElseIf TypeName(Control) = "MenuStrip" Then
                Control.Text = translateTo(Control.Text, lang, f.Name)

                Dim MenuStrip As System.Windows.Forms.MenuStrip
                MenuStrip = TryCast(Control, System.Windows.Forms.MenuStrip)

                Dim ToolStripMenuItem As System.Windows.Forms.ToolStripMenuItem
                For Each ToolStripMenuItem In MenuStrip.Items
                    ToolStripMenuItem.Text = translateTo(ToolStripMenuItem.Text, lang, f.Name)

                    For Each obj In ToolStripMenuItem.DropDownItems
                        If TypeName(obj) = "ToolStripMenuItem" Then
                            obj.Text = translateTo(obj.Text, lang, f.Name)
                            Dim ToolStripMenuItem_in As System.Windows.Forms.ToolStripMenuItem
                            ToolStripMenuItem_in = obj
                            For Each obj_in In ToolStripMenuItem_in.DropDownItems
                                If TypeName(obj_in) = "ToolStripMenuItem" Then
                                    obj_in.Text = translateTo(obj_in.Text, lang, f.Name)
                                End If
                            Next obj_in
                        End If
                    Next obj
                Next ToolStripMenuItem

            ElseIf TypeName(Control) = "ToolbarStrip" Then
                'Dim Button As MSComctlLib.Button
                'For Each Button In Control.Buttons
                '    Button.ToolTipText = translateTo(Button.ToolTipText, lang, f.Name)
                'Next Button
            End If
        Next Control
    End Sub

    Function translateTo(ByVal translatefrom As String, ByVal fieldName As String, Optional ByVal FormName As String = "") As String

        translatefrom = translatefrom.Trim

        If mpLanguage.ContainsKey(FormName) AndAlso mpLanguage(FormName).ContainsKey(translatefrom) Then
            Return mpLanguage(FormName)(translatefrom)
        ElseIf mpLanguage.ContainsKey("") AndAlso mpLanguage("").ContainsKey(translatefrom) Then
            Return mpLanguage("")(translatefrom)
        Else
            Dim form As String = ""
                Dim res As String = ""

                Dim strSql As String = "SELECT " & fieldName & ", FormName FROM ZLanguage.dbo.Language WHERE (EnglishChar = '" & cls00Regional.String_Filter(translatefrom.Replace(".", "")) & "' OR EnglishChar='" & cls00Regional.String_Filter(translatefrom) & "')
                                AND ISNULL(FormName, '') IN ('" & cls00Regional.String_Filter(FormName) & "', '') ORDER BY FormName DESC"

                Using dsTmp As DataSet = cls00Connection.getDataSet(strSql)
                    If RowCount(dsTmp) > 0 Then
                        form = GetDsValue(dsTmp, "FormName")
                        res = GetDsValue(dsTmp, fieldName)
                    End If

                    If res.Trim.Equals(String.Empty) Then res = translatefrom

                SyncLock lock_mpLanguage
                    If Not mpLanguage.ContainsKey(form) Then
                        mpLanguage.Add(form, New Dictionary(Of String, String))
                    End If
                    If Not mpLanguage(form).ContainsKey(translatefrom) Then
                        mpLanguage(form).Add(translatefrom, res)
                    End If
                End SyncLock
                Return res
            End Using
            End If

    End Function

    Function ReportName4Languages(ByVal vReportName As String)
        ReportName4Languages = vReportName
        Dim vRecordset As New DataSet
        vRecordset = cls00Connection.getDataSet("SELECT InterfaceLanguage FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(vpStaffId) & "'")
        If RowCount(vRecordset) > 0 Then
            Select Case UCase(GetDsValue(vRecordset, "InterfaceLanguage"))
                Case "ENGLISH"
                    ReportName4Languages = vReportName
                Case "CHINESE"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_CHINESE.rpt"
                Case "GERMAN"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_GERMAN.rpt"
                Case "JAPANESE"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_JAPANESE.rpt"
                Case "MALAY"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_MALAY.rpt"
                Case "PHILIPPINE"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_PHILIPPINE.rpt"
                Case "TAMIL"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_TAMIL.rpt"
                Case "THAI"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_THAI.rpt"
                Case "VIETNAMESE"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_VIETNAMESE.rpt"
                Case "CUSTOM"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_CUSTOM.rpt"
                Case "BAHASA INDONESIA"
                    ReportName4Languages = Replace(UCase(vReportName), UCase(".rpt"), "") & "_BAHASAINDONESIA.rpt"
            End Select
        End If
        vRecordset.Clear()
        vRecordset.Dispose()
    End Function


#Region "NEW DESIGN TRANSLATE"
    'Entry
    Sub ToLanguage(ByRef f As Windows.Forms.Form, lang As String) ' lang = a particular Language defined in ZLanguage or
        If lang = "" Then Exit Sub
        If UCase(lang) = "ENGLISH" Then Exit Sub

        Dim filedName As String = langToField(lang)

        Dim Control As Windows.Forms.Control
        f.Text = translateTo(f.Text, filedName, f.Name)

        For Each Control In f.Controls
            If Control.Tag = "ENGLISH" Then Continue For
            ToLanguage_Base(f, Control, filedName)
        Next Control
    End Sub

    Sub ToLanguage_Base(ByRef f As Windows.Forms.Form, ByRef Control As Windows.Forms.Control, lang As String)
        If lang = "" Then Exit Sub
        If UCase(lang) = "ENGLISH" Then Exit Sub

        Select Case True
            Case TypeName(Control) = "TextBox"
                'Control.Text = translateTo(Control.Text, lang, f.Name)
            Case TypeName(Control) = "TabControl"
                Dim i As Integer
                For i = 0 To TryCast(Control, Windows.Forms.TabControl).TabCount - 1
                    TryCast(Control, Windows.Forms.TabControl).TabPages(i).Text = translateTo(TryCast(Control, Windows.Forms.TabControl).TabPages(i).Text, lang, f.Name)
                Next i
                For Each OBJC In Control.Controls
                    ' If OBJC.visible = False Then Continue For
                    ToLanguage_Base(f, OBJC, lang)
                Next OBJC
            Case TypeName(Control) = "TabPage"
                For Each OBJC In Control.Controls
                    '  If OBJC.visible = False Then Continue For
                    ToLanguage_Base(f, OBJC, lang)
                Next OBJC
            Case TypeName(Control) = "CheckBox"
                Control.Text = translateTo(Control.Text, lang, f.Name)
            Case TypeName(Control) = "Panel"
                Control.Text = translateTo(Control.Text, lang, f.Name)
                For Each OBJC In Control.Controls
                    ' If OBJC.visible = False Then Continue For
                    ToLanguage_Base(f, OBJC, lang)
                Next OBJC
            Case TypeName(Control) = "FlowLayoutPanel"
                Control.Text = translateTo(Control.Text, lang, f.Name)
                For Each OBJC In Control.Controls
                    ' If OBJC.visible = False Then Continue For
                    ToLanguage_Base(f, OBJC, lang)
                Next OBJC
            Case TypeName(Control) = "GroupBox"
                Control.Text = translateTo(Control.Text, lang, f.Name)
                For Each OBJG In Control.Controls
                    '  If OBJG.visible = False Then Continue For
                    ToLanguage_Base(f, OBJG, lang)
                Next OBJG
            Case TypeName(Control) = "RadioButton"
                Control.Text = translateTo(Control.Text, lang, f.Name)
            Case TypeName(Control) = "Label"
                Control.Text = translateTo(Control.Text, lang, f.Name)
            Case TypeName(Control) = "Button", TypeName(Control) = "MBGlassButton" '[jiancheng]  20131021   
                Control.Text = translateTo(Control.Text, lang, f.Name)
            Case TypeName(Control) = "DataGridView"
                Control.Text = translateTo(Control.Text, lang, f.Name)
                Dim Column As Windows.Forms.DataGridViewColumn
                For Each Column In TryCast(Control, Windows.Forms.DataGridView).Columns
                    '     If Column.Visible = False Then Continue For
                    Column.HeaderText = UCase(translateTo(Column.HeaderText, lang, f.Name))
                Next Column
            Case TypeName(Control) = "FastObjectListView", TypeName(Control) = "ObjectListView"
                For Each Column As BrightIdeasSoftware.OLVColumn In TryCast(Control, BrightIdeasSoftware.ObjectListView).Columns
                    '   If Column.IsVisible = False Then Continue For
                    Column.Text = UCase(translateTo(Column.Text, lang, f.Name))
                Next Column
            Case TypeName(Control) = "MenuStrip"
                Control.Text = translateTo(Control.Text, lang, f.Name)

                Dim MenuStrip As System.Windows.Forms.MenuStrip
                MenuStrip = TryCast(Control, System.Windows.Forms.MenuStrip)

                Dim ToolStripMenuItem As System.Windows.Forms.ToolStripMenuItem
                For Each ToolStripMenuItem In MenuStrip.Items
                    If ToolStripMenuItem.Available = False Then Continue For
                    ToolStripMenuItem.Text = translateTo(ToolStripMenuItem.Text, lang, f.Name)
                    For Each obj In ToolStripMenuItem.DropDownItems
                        If obj.Available = False Then Continue For
                        If TypeName(obj) = "ToolStripMenuItem" Then
                            obj.Text = translateTo(obj.Text, lang, f.Name)
                            Dim ToolStripMenuItem_in As System.Windows.Forms.ToolStripMenuItem
                            ToolStripMenuItem_in = obj
                            For Each obj_in In ToolStripMenuItem_in.DropDownItems
                                If obj_in.Available = False Then Continue For
                                If TypeName(obj_in) = "ToolStripMenuItem" Then
                                    obj_in.Text = translateTo(obj_in.Text, lang, f.Name)
                                End If
                            Next obj_in
                        End If
                    Next obj
                Next ToolStripMenuItem
            Case TypeName(Control) = "ToolbarStrip"
                'Dim Button As MSComctlLib.Button
                'For Each Button In Control.Buttons
                '    Button.ToolTipText = translateTo(Button.ToolTipText, lang, f.Name)
                'Next Button
        End Select

    End Sub

    Public Function langToField(ByVal lang As String) As String
        Select Case LCase(lang)
            Case "english"
                Return "EnglishChar"
            Case "chinese"
                Return "chineseChar"
            Case "tamil"
                Return "tamilChar"
            Case "malay"
                Return "malayChar"
            Case "philippine"
                Return "philippineChar"
            Case "japanese"
                Return "japaneseChar"
            Case "german"
                Return "germanChar"
            Case "language3"
                Return "language3Char"
            Case "vietnamese"
                Return "vietnameseChar"
            Case "thai"
                Return "thaiChar"
            Case "custom"
                Return "CustomChar"
            Case "bahasa indonesia"
                Return "BahasaIndonesiaChar"
            Case Else
                Return "EnglishChar"
        End Select
    End Function

#End Region
End Class
