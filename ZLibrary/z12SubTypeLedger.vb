Public Class z12SubTypeLedger
    Public Function SubTypeLedger_Exist(ByVal vSubCode, ByVal vSubType) As String
        SubTypeLedger_Exist = ""
        Try
            ' COG
            If vSubCode = "COG" Then
                Select Case vSubType
                    Case "LB"
                        SubTypeLedger_Exist = vppLedgerCogLabour
                    Case "MAT"
                        SubTypeLedger_Exist = vppLedgerCogMaterial
                    Case "MC"
                        SubTypeLedger_Exist = vppLedgerCogMachinery
                    Case "OT"
                        SubTypeLedger_Exist = vppLedgerCogOther
                    Case "SC"
                        SubTypeLedger_Exist = vppLedgerCogSubCon
                End Select
            Else
                ' WIP
                Select Case vSubType
                    Case "LB"
                        SubTypeLedger_Exist = vppLedgerWipLabour
                    Case "MAT"
                        SubTypeLedger_Exist = vppLedgerWipMaterial
                    Case "MC"
                        SubTypeLedger_Exist = vppLedgerWipMachinery
                    Case "OT"
                        SubTypeLedger_Exist = vppLedgerWipOther
                    Case "SC"
                        SubTypeLedger_Exist = vppLedgerWipSubCon
                End Select
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.SubTypeLedger_Exist> " & ex.Message)
        End Try
    End Function
End Class
