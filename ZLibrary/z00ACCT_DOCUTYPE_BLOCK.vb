Public Module z00ACCT_DOCUTYPE_BLOCK
    Public ReadOnly Property z00ACCT_DOCUTYPE_BLOCK As Dictionary(Of String, String)
        Get
            z00ACCT_DOCUTYPE_BLOCK = New Dictionary(Of String, String)
            z00ACCT_DOCUTYPE_BLOCK.Add("FLOT", "Floor Out Disbursement/Redemption")
            '  z00ACCT_DOCUTYPE_BLOCK.Add("FLOR", "Floor Out Redemption")
            z00ACCT_DOCUTYPE_BLOCK.Add("FLIN", "Floor In Disbursement/Redemption")
            '  z00ACCT_DOCUTYPE_BLOCK.Add("FLIR", "Floor IN Redemption")

            z00ACCT_DOCUTYPE_BLOCK.Add("HPAP", "HP Application")
            z00ACCT_DOCUTYPE_BLOCK.Add("HPMS", "HP Master")
            z00ACCT_DOCUTYPE_BLOCK.Add("HPAG", "HP Agency")

            z00ACCT_DOCUTYPE_BLOCK.Add("LUMS", "Letter of Undertaking")

            z00ACCT_DOCUTYPE_BLOCK.Add("TKOR", "Tingkat Order Contract")
            z00ACCT_DOCUTYPE_BLOCK.Add("DEL-SUBMIT", "Delivery Submission")
            z00ACCT_DOCUTYPE_BLOCK.Add("EATS-CR", "EATS - Contra Receipt")
            'z00ACCT_DOCUTYPE_BLOCK.Add("EATS-DR", "EATS - Deposit Receipt")
            z00ACCT_DOCUTYPE_BLOCK.Add("PAYV", "Payment Voucher")
            z00ACCT_DOCUTYPE_BLOCK.Add("RECV", "Receipt Voucher")
        End Get
    End Property
    Public ReadOnly Property AccountsBlockList As Dictionary(Of String, List(Of String))
        Get
            AccountsBlockList = New Dictionary(Of String, List(Of String))

            Dim FLOTLIST As List(Of String) = New List(Of String)
            FLOTLIST.Add("FLOD")
            FLOTLIST.Add("FLOR")

            AccountsBlockList.Add("FLOT", FLOTLIST)

            Dim FLINLIST As List(Of String) = New List(Of String)
            FLINLIST.Add("FLID")
            FLINLIST.Add("FLIR")
            AccountsBlockList.Add("FLIN", FLINLIST)

            AccountsBlockList.Add("HPAP", New List(Of String))
            AccountsBlockList.Add("HPMS", New List(Of String))
            AccountsBlockList.Add("HPAG", New List(Of String))

            AccountsBlockList.Add("LUMS", New List(Of String))

            AccountsBlockList.Add("TKOR", New List(Of String))
            AccountsBlockList.Add("DEL-SUBMIT", New List(Of String))
            AccountsBlockList.Add("EATS-CR", New List(Of String))
            'AccountsBlockList.Add("EATS-DR", New List(Of String))
            Dim PAYVLIST As List(Of String) = New List(Of String)
            PAYVLIST.Add("ARCN")
            PAYVLIST.Add("PVFT")
            AccountsBlockList.Add("PAYV", PAYVLIST)

            Dim RECVLIST As List(Of String) = New List(Of String)
            RECVLIST.Add("APCN")
            RECVLIST.Add("BDAV")
            AccountsBlockList.Add("RECV", RECVLIST)

        End Get
    End Property
    Class Z00ACCT_DOCUTYPE

        Private Key As String

        Public Shared ReadOnly FLOD As Z00ACCT_DOCUTYPE = New Z00ACCT_DOCUTYPE("FLOD") 'Floor Out Disbursement
        Public Shared ReadOnly FLOR As Z00ACCT_DOCUTYPE = New Z00ACCT_DOCUTYPE("FLOR") 'Floor Out Redemption
        Public Shared ReadOnly FLID As Z00ACCT_DOCUTYPE = New Z00ACCT_DOCUTYPE("FLID") 'Floor In Disbursement
        Public Shared ReadOnly FLIR As Z00ACCT_DOCUTYPE = New Z00ACCT_DOCUTYPE("FLIR") 'Floor IN Redemption
        Public Shared ReadOnly HPAP As Z00ACCT_DOCUTYPE = New Z00ACCT_DOCUTYPE("HPAP") 'HP Application
        Public Shared ReadOnly HPMS As Z00ACCT_DOCUTYPE = New Z00ACCT_DOCUTYPE("HPMS") 'HP Master
        Public Shared ReadOnly HPAG As Z00ACCT_DOCUTYPE = New Z00ACCT_DOCUTYPE("HPAG") 'HP Agency

        Private Sub New(key As String)
            Me.Key = key
        End Sub

        Public Overrides Function ToString() As String
            Return Me.Key
        End Function
    End Class
End Module