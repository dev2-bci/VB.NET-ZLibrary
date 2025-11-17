Option Explicit On

Imports System.Data.SqlClient
Imports ZSelection
Imports System.Drawing

Public Class z03Contact

    Public Function ContactType_Exist(ByVal pContactType) As Boolean
        ContactType_Exist = False
        Try
            Dim retval As Object
            Dim obj As Object

            Select Case pContactType
                Case "CO"
                    pContactType = "COMPANY"
                Case "PE"
                    pContactType = "PERSON"
                Case "ST"
                    pContactType = "STAFF"
            End Select

            retval = ContactType_Array(vpSearchItem1)

            For Each obj In retval
                If pContactType = obj Then
                    vpSearchItem1 = pContactType
                    ContactType_Exist = True
                    Exit Function
                End If
            Next
        Catch ex As Exception
            MsgBox("Error occurred in ContactType_Exist " & Err.Description)
        End Try
    End Function

    Public Function ContactType_Array(ByVal pContactType) As Object
        Try
            ContactType_Array = Nothing
            Select Case pContactType
                Case "2", ""
                    Dim x(2) As String
                    x(0) = "COMPANY"
                    x(1) = "PERSON"
                    ContactType_Array = x

                Case "3"
                    Dim y(3) As String
                    y(0) = "COMPANY"
                    y(1) = "PERSON"
                    y(2) = "STAFF"
                    ContactType_Array = y

                Case "4"
                    Dim z(3) As String
                    z(0) = "O" '"OPENED"
                    z(1) = "R" '"RETURNED"
                    z(2) = "C" '"COMPLETED"
                    ContactType_Array = z
                Case "5"
                    Dim w(3) As String
                    w(0) = "SALESINV"
                    w(1) = "PO"
                    w(2) = "GRNT"
                    ContactType_Array = w
                Case "6" '[CHENGWENKAI]ST201302-6 1220 13022013
                    Dim v(6) As String
                    Dim strContact As String = ""
                    If IIf(vpMod0302 = True, vpSec0302, False) Then
                        strContact = strContact & "COMPANY"
                    End If
                    If IIf(vpMod0303 = True, vpSec0303, False) Then
                        If strContact <> "" Then strContact = strContact & ","
                        strContact = strContact & "PERSON"
                    End If
                   
                    If IIf(vpMod0506, vpSec0506, False) Then
                        If strContact <> "" Then strContact = strContact & ","
                        strContact = strContact & "CLIENT INFORMATION"
                    End If

                    If IIf(vpMod0507, vpSec0507, False) Then
                        If strContact <> "" Then strContact = strContact & ","
                        strContact = strContact & "FINANCE / BANK"
                    End If
                     
                    If IIf(vpMod0508, vpSec0508, False) Then
                        If strContact <> "" Then strContact = strContact & ","
                        strContact = strContact & "INSURANCE COMPANY"
                    End If

                    If IIf(vpMod0509, vpSec0509, False) Then
                        If strContact <> "" Then strContact = strContact & ","
                        strContact = strContact & "DEALER / SUPPLIER / SALESMAN / BROKER"
                    End If
                    If strContact <> "" Then ContactType_Array = strContact.Split(",")

                Case "7"
                    Dim y(3) As String
                    y(0) = "COMPANY"
                    y(1) = "PERSON"
                    y(2) = "MEMBER"
                    ContactType_Array = y

            End Select
        Catch ex As Exception
            MsgBox("<z03Contact.ContactType_Array> " & ex.Message)
            ContactType_Array = Nothing
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                                          ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                                          ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                                          ContInCharge, ContTel, ContFax, ContHP,
                                          ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                                          ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                                          ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                                          ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                                          ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                                          ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                                          ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                                          LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                                          WebLevel, DiscountPct, LoginID, Password, PriceGroup, "", "", "", "", "", "", "", "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, "", "", "", "", "", "", "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, "", "", "", "", "", "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, "", "", "", "", "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, LocateGRP, "", "", "", "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, LocateGRP, Telephone2, "", "", "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, LocateGRP, Telephone2, BillTelephone2, "", "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, LocateGRP, Telephone2, BillTelephone2, Mobile, "", "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, "", "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, "", False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP, LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, Industry, False, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String, ByVal IsCustomer As Boolean) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP,
                              LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, Industry, IsCustomer, False, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String, ByVal IsCustomer As Boolean, ByVal IsSupplier As Boolean) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP,
                              LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, Industry, IsCustomer, IsSupplier, False, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String, ByVal IsCustomer As Boolean, ByVal IsSupplier As Boolean, ByVal IsPrivate As Boolean) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP,
                              LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, Industry, IsCustomer, IsSupplier, IsPrivate, "", "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String, ByVal IsCustomer As Boolean, ByVal IsSupplier As Boolean, ByVal IsPrivate As Boolean, ByVal ContArCurrency As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP,
                              LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, Industry, IsCustomer, IsSupplier, IsPrivate, ContArCurrency, "", "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String, ByVal IsCustomer As Boolean, ByVal IsSupplier As Boolean, ByVal IsPrivate As Boolean, ByVal ContArCurrency As String, BillContactPerson As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP,
                              LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, Industry, IsCustomer, IsSupplier, IsPrivate, ContArCurrency, BillContactPerson, "", "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                          ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String, ByVal IsCustomer As Boolean, ByVal IsSupplier As Boolean, ByVal IsPrivate As Boolean, ByVal ContArCurrency As String, BillContactPerson As String,
                                           ByVal ContAPTerm As String) As Boolean
        Try
            pInsert2ContactMaster = pInsert2ContactMaster(ContType, ContID, ContName, Name2, ContRegID,
                              ContRegDate, ContGSTYN, ContGSTNO, ContPerson,
                              ContLocationGroup, ContSalesGroup, ContGroup, ContSales,
                              ContInCharge, ContTel, ContFax, ContHP,
                              ContEmail, ContAddBlock, ContAddNos, ContAddFloor,
                              ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding,
                              ContAddPostal, ContAddState, ContAddCity, ContAddCountry,
                              ContBillTel, ContBILLFax, ContBILLHP, ContBILLEmail,
                              ContBILLBlock, ContBILLNos, ContBILLFloor, ContBILLUnit,
                              ContBILLAddress1, ContBILLStreet, ContBILLBuilding, ContBILLPostal,
                              ContBILLState, ContBILLCity, ContBILLCountry, EntryStaff, EntryDate,
                              LastAddEditStaff, LastAddEditDate, Dealer, WebLoginID, WebLoginPassWord, WebAccessLevel, WebOneTimePassWord,
                              WebLevel, DiscountPct, LoginID, Password, PriceGroup, vLConnstr, SubCompanyNo, SalesGRP,
                              LocateGRP, Telephone2, BillTelephone2, Mobile, BillMobile, AccountNo, Industry, IsCustomer, IsSupplier, IsPrivate, ContArCurrency, BillContactPerson, ContAPTerm, "")
        Catch ex As Exception
            Throw New Exception("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pInsert2ContactMaster(ByVal ContType As String, ByVal ContID As String, ByVal ContName As String, ByVal Name2 As String, ByVal ContRegID As String,
                                          ByVal ContRegDate As String, ByVal ContGSTYN As Integer, ByVal ContGSTNO As String, ByVal ContPerson As String,
                                          ByVal ContLocationGroup As String, ByVal ContSalesGroup As String, ByVal ContGroup As String, ByVal ContSales As String,
                                          ByVal ContInCharge As String, ByVal ContTel As String, ByVal ContFax As String, ByVal ContHP As String,
                                          ByVal ContEmail As String, ByVal ContAddBlock As String, ByVal ContAddNos As String, ByVal ContAddFloor As String,
                                          ByVal ContAddUnit As String, ByVal ContAddress1 As String, ByVal ContAddStreet As String, ByVal ContAddBuilding As String,
                                          ByVal ContAddPostal As String, ByVal ContAddState As String, ByVal ContAddCity As String, ByVal ContAddCountry As String,
                                          ByVal ContBillTel As String, ByVal ContBILLFax As String, ByVal ContBILLHP As String, ByVal ContBILLEmail As String,
                                          ByVal ContBILLBlock As String, ByVal ContBILLNos As String, ByVal ContBILLFloor As String, ByVal ContBILLUnit As String,
                                          ByVal ContBILLAddress1 As String, ByVal ContBILLStreet As String, ByVal ContBILLBuilding As String, ByVal ContBILLPostal As String,
                                          ByVal ContBILLState As String, ByVal ContBILLCity As String, ByVal ContBILLCountry As String, ByVal EntryStaff As String, ByVal EntryDate As String,
                                          ByVal LastAddEditStaff As String, ByVal LastAddEditDate As String, ByVal Dealer As String, ByVal WebLoginID As String, ByVal WebLoginPassWord As String, ByVal WebAccessLevel As Integer, ByVal WebOneTimePassWord As String,
                                          ByVal WebLevel As String, ByVal DiscountPct As Double, ByVal LoginID As String, ByVal Password As String, ByVal PriceGroup As String, ByVal vLConnstr As String, ByVal SubCompanyNo As String, ByVal SalesGRP As String,
                                           ByVal LocateGRP As String, ByVal Telephone2 As String, ByVal BillTelephone2 As String, ByVal Mobile As String, ByVal BillMobile As String, ByVal AccountNo As String,
                                           ByVal Industry As String, ByVal IsCustomer As Boolean, ByVal IsSupplier As Boolean, ByVal IsPrivate As Boolean, ByVal ContArCurrency As String, BillContactPerson As String,
                                           ByVal ContAPTerm As String, ByVal ContARTerm As String) As Boolean
        pInsert2ContactMaster = False
        If Not (ContType = "COMPANY" Or ContType = "PERSON") Then Exit Function
        If vLConnstr = "" Then vLConnstr = vpConnStr

        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("SELECT * FROM m03ContactMaster WHERE ContType='" & cls00Regional.String_Filter(ContType) & "' AND ContID='" & cls00Regional.String_Filter(ContID) & "' ", vLConnstr)
        If ds.Tables(0).Rows.Count > 0 Then
            If cls00Connection.UpdateData("DELETE FROM m03ContactMaster WHERE Code=" & ds.Tables(0).Rows(0)!CODE, vLConnstr) = False Then MsgBox("DELETE EXIST RECORDS ERROR!")
        End If
        ds.Clear()
        ds.Dispose()
        Dim strSql As String = "INSERT INTO m03ContactMaster (ContType,ContID,ContName,Name2,ContRegID,ContRegDate,ContGSTYN,ContGSTNO," &
                                                            "ContPerson,ContLocationGroup,ContSalesGroup,ContGroup,ContSales,ContInCharge," &
                                                            "ContTel,ContFax,ContHP,ContEmail,ContAddBlock,ContAddNos,ContAddFloor," &
                                                            "ContAddUnit,ContAddress1,ContAddStreet,ContAddBuilding,ContAddPostal," &
                                                            "ContAddState,ContAddCity,ContAddCountry,ContBillTel,ContBILLFax,ContBILLHP," &
                                                            "ContBILLEmail,ContBILLBlock,ContBILLNos,ContBILLFloor,ContBILLUnit,ContBILLAddress1," &
                                                            "ContBILLStreet,ContBILLBuilding,ContBILLPostal,ContBILLState,ContBILLCity,ContBILLCountry,SalesGRP,LocateGRP," &
                                                            "EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate,Dealer,WebLoginID,WebLoginPassWord,WebAccessLevel,WebOneTimePassWord,WebLevel,DiscountPct,LoginID,Password,PriceGroup,SubCompanyNo," &
                                                            "Telephone2,BillTelephone2,Mobile,BillMobile,AccountNo,Industry,AutoEmailServ," &
                                                            "ReportFormatServ,IsCustomer,IsSupplier,IsPrivate,ContArCurrency,BillContactPerson,ContARTerm,ContAPTerm) values(" &
                                                            "@ContType,@ContID,@ContName,@Name2,@ContRegID,@ContRegDate,@ContGSTYN,@ContGSTNO," &
                                                            "@ContPerson,@ContLocationGroup,@ContSalesGroup,@ContGroup,@ContSales,@ContInCharge," &
                                                            "@ContTel,@ContFax,@ContHP,@ContEmail,@ContAddBlock,@ContAddNos,@ContAddFloor," &
                                                            "@ContAddUnit,@ContAddress1,@ContAddStreet,@ContAddBuilding,@ContAddPostal," &
                                                            "@ContAddState,@ContAddCity,@ContAddCountry,@ContBillTel,@ContBILLFax,@ContBILLHP," &
                                                            "@ContBILLEmail,@ContBILLBlock,@ContBILLNos,@ContBILLFloor,@ContBILLUnit,@ContBILLAddress1," &
                                                            "@ContBILLStreet,@ContBILLBuilding,@ContBILLPostal,@ContBILLState,@ContBILLCity,@ContBILLCountry,@SalesGRP,@LocateGRP," &
                                                            "@EntryStaff,@EntryDate,@LastAddEditStaff,@LastAddEditDate,@Dealer,@WebLoginID,@WebLoginPassWord,@WebAccessLevel,@WebOneTimePassWord," &
                                                            "@WebLevel,@DiscountPct,@LoginID,@Password,@PriceGroup,@SubCompanyNo,@Telephone2,@BillTelephone2,@Mobile,@BillMobile,@AccountNo," &
                                                            "@Industry,@AutoEmailServ,@ReportFormatServ,@IsCustomer,@IsSupplier,@IsPrivate,@ContArCurrency,@BillContactPerson,@ContARTerm,@ContAPTerm)"
        Try
            ' Establish Connection
            Dim conn As New SqlConnection(vLConnstr)
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql
            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m03ContactMaster", vpConnStr)
            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@ContType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContID", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Name2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContRegID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContGSTNO", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContPerson", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContLocationGroup", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContSalesGroup", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContGroup", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContSales", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContInCharge", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContTel", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContFax", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContHP", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContEmail", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddBlock", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddNos", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddFloor", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddUnit", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddress1", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddStreet", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddBuilding", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddPostal", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddState", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddCity", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAddCountry", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBillTel", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLFax", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLHP", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLEmail", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLBlock", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLNos", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLFloor", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLUnit", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLAddress1", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLStreet", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLBuilding", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLPostal", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLState", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLCity", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContBILLCountry", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContArCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@BillContactPerson", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContARTerm", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ContAPTerm", SqlDbType.NVarChar))

            Dim AutoEmailServ As Boolean = False, ReportFormatServ As String = ""
            Dim dsTemp As New DataSet
            Select Case ContType.ToUpper
                Case "COMPANY"
                    dsTemp = cls00Connection.getDataSet("select * from m03Company where ID=N'" & cls00Regional.String_Filter(ContID) & "'")
                Case "PERSON"
                    dsTemp = cls00Connection.getDataSet("select * from m03Person where ID=N'" & cls00Regional.String_Filter(ContID) & "'")
            End Select
            If RowCount(dsTemp) > 0 Then
                ReportFormatServ = GetDsValue(dsTemp, "ReportFormatServ")
                If GetDsValue(dsTemp, "AutoEmailServ") <> "" Then AutoEmailServ = GetDsValue(dsTemp, "AutoEmailServ")
            End If
            cmdSql.Parameters.Add(New SqlParameter("@ReportFormatServ", SqlDbType.NVarChar)).Value = Strings.Left(ReportFormatServ, pGetFieldLength(dsFieldLength, "ReportFormatServ"))
            cmdSql.Parameters.Add(New SqlParameter("@AutoEmailServ", SqlDbType.Bit)).Value = IIf(AutoEmailServ, 1, 0)

            cmdSql.Parameters.Add(New SqlParameter("@SalesGRP", SqlDbType.NVarChar)).Value = Strings.Left(SalesGRP, pGetFieldLength(dsFieldLength, "SalesGRP"))
            cmdSql.Parameters.Add(New SqlParameter("@LocateGRP", SqlDbType.NVarChar)).Value = Strings.Left(LocateGRP, pGetFieldLength(dsFieldLength, "LocateGRP"))
            cmdSql.Parameters.Add(New SqlParameter("@AccountNo", SqlDbType.NVarChar)).Value = Strings.Left(AccountNo, pGetFieldLength(dsFieldLength, "AccountNo"))
            cmdSql.Parameters.Add(New SqlParameter("@Industry", SqlDbType.NVarChar)).Value = Strings.Left(Industry, pGetFieldLength(dsFieldLength, "Industry"))
            cmdSql.Parameters.Add(New SqlParameter("@Dealer", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@WebLoginID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@WebLoginPassWord", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@WebOneTimePassWord", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@WebLevel", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@LoginID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Password", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@PriceGroup", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@EntryStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@LastAddEditStaff", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@DiscountPct", SqlDbType.Decimal)).Value = Val((DiscountPct))
            cmdSql.Parameters.Add(New SqlParameter("@WebAccessLevel", SqlDbType.Decimal)).Value = Val(WebAccessLevel)
            cmdSql.Parameters.Add(New SqlParameter("@EntryDate", SqlDbType.DateTime)).Value = IIf(IsDate(EntryDate), EntryDate, DBNull.Value)
            cmdSql.Parameters.Add(New SqlParameter("@LastAddEditDate", SqlDbType.DateTime)).Value = IIf(IsDate(LastAddEditDate), LastAddEditDate, DBNull.Value)
            cmdSql.Parameters.Add(New SqlParameter("@ContRegDate", SqlDbType.DateTime)).Value = IIf(IsDate(ContRegDate), ContRegDate, DBNull.Value)
            cmdSql.Parameters.Add(New SqlParameter("@ContGSTYN", SqlDbType.Bit)).Value = Val(ContGSTYN)
            cmdSql.Parameters.Add(New SqlParameter("@SubCompanyNo", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@Telephone2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@BillTelephone2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Mobile", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@BillMobile", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@IsCustomer", SqlDbType.Bit)).Value = IIf(IsCustomer, 1, 0)
            cmdSql.Parameters.Add(New SqlParameter("@IsSupplier", SqlDbType.Bit)).Value = IIf(IsSupplier, 1, 0)
            cmdSql.Parameters.Add(New SqlParameter("@IsPrivate", SqlDbType.Bit)).Value = IIf(IsPrivate, 1, 0)
            ' Set Parameter Values
            cmdSql.Parameters("@ContType").Value = Strings.Left(ContType, pGetFieldLength(dsFieldLength, "ContType"))
            cmdSql.Parameters("@ContID").Value = Strings.Left(ContID, pGetFieldLength(dsFieldLength, "ContID"))
            cmdSql.Parameters("@ContName").Value = Strings.Left(ContName, pGetFieldLength(dsFieldLength, "ContName"))
            cmdSql.Parameters("@Name2").Value = Strings.Left(Name2, pGetFieldLength(dsFieldLength, "Name2"))
            cmdSql.Parameters("@ContRegID").Value = Strings.Left(ContRegID, pGetFieldLength(dsFieldLength, "ContRegID"))

            cmdSql.Parameters("@ContGSTNO").Value = Strings.Left(ContGSTNO, pGetFieldLength(dsFieldLength, "ContGSTNO"))
            cmdSql.Parameters("@ContPerson").Value = Strings.Left(ContPerson, pGetFieldLength(dsFieldLength, "ContPerson"))
            cmdSql.Parameters("@ContLocationGroup").Value = Strings.Left(ContLocationGroup, pGetFieldLength(dsFieldLength, "ContLocationGroup"))
            cmdSql.Parameters("@ContSalesGroup").Value = Strings.Left(ContSalesGroup, pGetFieldLength(dsFieldLength, "ContSalesGroup"))

            cmdSql.Parameters("@ContGroup").Value = Strings.Left(ContGroup, pGetFieldLength(dsFieldLength, "ContGroup"))
            cmdSql.Parameters("@ContSales").Value = Strings.Left(ContSales, pGetFieldLength(dsFieldLength, "ContSales"))
            cmdSql.Parameters("@ContInCharge").Value = Strings.Left(ContInCharge, pGetFieldLength(dsFieldLength, "ContInCharge"))
            cmdSql.Parameters("@ContTel").Value = Strings.Left(ContTel, pGetFieldLength(dsFieldLength, "ContTel"))
            cmdSql.Parameters("@ContFax").Value = Strings.Left(ContFax, pGetFieldLength(dsFieldLength, "ContFax"))
            cmdSql.Parameters("@ContHP").Value = Strings.Left(ContHP, pGetFieldLength(dsFieldLength, "ContHP"))
            cmdSql.Parameters("@ContEmail").Value = Strings.Left(ContEmail, pGetFieldLength(dsFieldLength, "ContEmail"))
            cmdSql.Parameters("@ContAddBlock").Value = Strings.Left(ContAddBlock, pGetFieldLength(dsFieldLength, "ContAddBlock"))
            cmdSql.Parameters("@ContAddNos").Value = Strings.Left(ContAddNos, pGetFieldLength(dsFieldLength, "ContAddNos"))
            cmdSql.Parameters("@ContAddFloor").Value = Strings.Left(ContAddFloor, pGetFieldLength(dsFieldLength, "ContAddFloor"))

            cmdSql.Parameters("@ContAddUnit").Value = Strings.Left(ContAddUnit, pGetFieldLength(dsFieldLength, "ContAddUnit"))
            cmdSql.Parameters("@ContAddress1").Value = Strings.Left(ContAddress1, pGetFieldLength(dsFieldLength, "ContAddress1"))
            cmdSql.Parameters("@ContAddStreet").Value = Strings.Left(ContAddStreet, pGetFieldLength(dsFieldLength, "ContAddStreet"))
            cmdSql.Parameters("@ContAddBuilding").Value = Strings.Left(ContAddBuilding, pGetFieldLength(dsFieldLength, "ContAddBuilding"))
            cmdSql.Parameters("@ContAddPostal").Value = Strings.Left(ContAddPostal, pGetFieldLength(dsFieldLength, "ContAddPostal"))
            cmdSql.Parameters("@ContAddState").Value = Strings.Left(ContAddState, pGetFieldLength(dsFieldLength, "ContAddState"))
            cmdSql.Parameters("@ContAddCity").Value = Strings.Left(ContAddCity, pGetFieldLength(dsFieldLength, "ContAddCity"))
            cmdSql.Parameters("@ContAddCountry").Value = Strings.Left(ContAddCountry, pGetFieldLength(dsFieldLength, "ContAddCountry"))
            cmdSql.Parameters("@ContBillTel").Value = Strings.Left(ContBillTel, pGetFieldLength(dsFieldLength, "ContBillTel"))
            cmdSql.Parameters("@ContBILLFax").Value = Strings.Left(ContBILLFax, pGetFieldLength(dsFieldLength, "ContBILLFax"))

            cmdSql.Parameters("@ContBILLHP").Value = Strings.Left(ContBILLHP, pGetFieldLength(dsFieldLength, "ContBILLHP"))
            cmdSql.Parameters("@ContBILLEmail").Value = Strings.Left(ContBILLEmail, pGetFieldLength(dsFieldLength, "ContBILLEmail"))
            cmdSql.Parameters("@ContBILLBlock").Value = Strings.Left(ContBILLBlock, pGetFieldLength(dsFieldLength, "ContBILLBlock"))
            cmdSql.Parameters("@ContBILLNos").Value = Strings.Left(ContBILLNos, pGetFieldLength(dsFieldLength, "ContBILLNos"))
            cmdSql.Parameters("@ContBILLFloor").Value = Strings.Left(ContBILLFloor, pGetFieldLength(dsFieldLength, "ContBILLFloor"))
            cmdSql.Parameters("@ContBILLUnit").Value = Strings.Left(ContBILLUnit, pGetFieldLength(dsFieldLength, "ContBILLUnit"))
            cmdSql.Parameters("@ContBILLAddress1").Value = Strings.Left(ContBILLAddress1, pGetFieldLength(dsFieldLength, "ContBILLAddress1"))
            cmdSql.Parameters("@ContBILLStreet").Value = Strings.Left(ContBILLStreet, pGetFieldLength(dsFieldLength, "ContBILLStreet"))
            cmdSql.Parameters("@ContBILLBuilding").Value = Strings.Left(ContBILLBuilding, pGetFieldLength(dsFieldLength, "ContBILLBuilding"))
            cmdSql.Parameters("@ContBILLPostal").Value = Strings.Left(ContBILLPostal, pGetFieldLength(dsFieldLength, "ContBILLPostal"))

            cmdSql.Parameters("@ContBILLState").Value = Strings.Left(ContBILLState, pGetFieldLength(dsFieldLength, "ContBILLState"))
            cmdSql.Parameters("@ContBILLCity").Value = Strings.Left(ContBILLCity, pGetFieldLength(dsFieldLength, "ContBILLCity"))
            cmdSql.Parameters("@ContBILLCountry").Value = Strings.Left(ContBILLCountry, pGetFieldLength(dsFieldLength, "ContBILLCountry"))
            cmdSql.Parameters("@ContArCurrency").Value = Strings.Left(ContArCurrency, pGetFieldLength(dsFieldLength, "ContArCurrency"))
            cmdSql.Parameters("@BillContactPerson").Value = Strings.Left(BillContactPerson, pGetFieldLength(dsFieldLength, "BillContactPerson"))
            cmdSql.Parameters("@ContARTerm").Value = Strings.Left(ContARTerm, pGetFieldLength(dsFieldLength, "ContARTerm"))
            cmdSql.Parameters("@ContAPTerm").Value = Strings.Left(ContAPTerm, pGetFieldLength(dsFieldLength, "ContAPTerm"))
            cmdSql.Parameters("@Dealer").Value = Strings.Left(Dealer, pGetFieldLength(dsFieldLength, "Dealer"))
            cmdSql.Parameters("@WebLoginID").Value = Strings.Left(WebLoginID, pGetFieldLength(dsFieldLength, "WebLoginID"))
            cmdSql.Parameters("@WebLoginPassWord").Value = Strings.Left(WebLoginPassWord, pGetFieldLength(dsFieldLength, "WebLoginPassWord"))

            cmdSql.Parameters("@WebOneTimePassWord").Value = Strings.Left(WebOneTimePassWord, pGetFieldLength(dsFieldLength, "WebOneTimePassWord"))

            cmdSql.Parameters("@WebLevel").Value = Strings.Left(WebLevel, pGetFieldLength(dsFieldLength, "WebLevel"))

            cmdSql.Parameters("@LoginID").Value = Strings.Left(LoginID, pGetFieldLength(dsFieldLength, "LoginID"))
            cmdSql.Parameters("@Password").Value = Strings.Left(Password, pGetFieldLength(dsFieldLength, "Password"))
            cmdSql.Parameters("@PriceGroup").Value = Strings.Left(PriceGroup, pGetFieldLength(dsFieldLength, "PriceGroup"))

            cmdSql.Parameters("@EntryStaff").Value = Strings.Left(EntryStaff, pGetFieldLength(dsFieldLength, "EntryStaff"))

            cmdSql.Parameters("@LastAddEditStaff").Value = Strings.Left(LastAddEditStaff, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
            cmdSql.Parameters("@SubCompanyNo").Value = Strings.Left(SubCompanyNo, pGetFieldLength(dsFieldLength, "SubCompanyNo"))

            cmdSql.Parameters("@Telephone2").Value = Strings.Left(Telephone2, pGetFieldLength(dsFieldLength, "Telephone2"))
            cmdSql.Parameters("@BillTelephone2").Value = Strings.Left(BillTelephone2, pGetFieldLength(dsFieldLength, "BillTelephone2"))
            cmdSql.Parameters("@Mobile").Value = Strings.Left(Mobile, pGetFieldLength(dsFieldLength, "Mobile"))
            cmdSql.Parameters("@BillMobile").Value = Strings.Left(BillMobile, pGetFieldLength(dsFieldLength, "BillMobile"))
            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pInsert2ContactMaster = True

            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<z03Contact.pInsert2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pDelete2ContactMaster(ByVal ContType As String, ByVal ContID As String) As Boolean
        pDelete2ContactMaster = True

        Try
            If Not (ContType = "COMPANY" Or ContType = "PERSON") Then Exit Function
            Dim ds As New DataSet

            ds = cls00Connection.getDataSet("SELECT * from m03ContactMaster WHERE ContType = '" & cls00Regional.String_Filter(ContType) & "' AND ContID = '" & cls00Regional.String_Filter(ContID) & "' ", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then
                If cls00Connection.UpdateData("DELETE FROM m03ContactMaster WHERE Code = " & ds.Tables(0).Rows(0)!Code, vpConnStr) = False Then
                    MsgBox("DELETE EXIST RECORDS ERROR!")

                    pDelete2ContactMaster = False
                End If
            End If

            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            pDelete2ContactMaster = False
            MsgBox("<z03Contact.pDelete2ContactMaster> " & ex.Message)
        End Try
    End Function

    Public Function pCheckContactMasterExists(ByVal contid As String) As Boolean
        pCheckContactMasterExists = False
        Try
            Dim DS As New DataSet
            DS = cls00Connection.getDataSet("SELECT * FROM m03ContactMaster WHERE  CONTID='" & cls00Regional.String_Filter(contid) & "' and CONTID <>''")

            If RowCount(DS) > 0 Then
                pCheckContactMasterExists = True
            End If
            DS.Clear()
            DS.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pGetContactName(ByVal contid As String, ByVal type As String) As String
        pGetContactName = ""

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT ContName FROM m03ContactMaster WHERE ContType='" & cls00Regional.String_Filter(type) & "' AND CONTID='" & cls00Regional.String_Filter(contid) & "' ")
            If RowCount(dsTmp) > 0 Then
                pGetContactName = GetDsValue(dsTmp, "ContName")
            End If
        End Using
    End Function

    Public Sub pGetContactModuleAction(ByRef pDsTemp As DataSet, ByVal pCompanyID As String,
      ByVal pSourceModule As String, ByVal pContactType As String, ByRef pContinue As Boolean,
      ByVal pSrcSqlCode As Integer, ByVal pMessage As String)
        pContinue = True

        Try
            Dim strSql As String = "", strSqlModule As String = ""
            Select Case pSourceModule
                Case "INCIDENT"
                    strSqlModule = "AND Module = 'Z24-INCIDENT' "
                Case "JOBORDER"
                    strSqlModule = "AND Module = 'Z24-JOBORDER' "
                Case "SALESINV"
                    strSqlModule = "AND Module = 'Z02-SALESINV' "
                Case "PAYV"
                    strSqlModule = "AND Module = 'Z02-PAYV' "
                Case "PURCHASEORDER"
                    strSqlModule = "AND Module = 'Z02-PURCHASEORDER' "
                Case "WORKORDER"
                    strSqlModule = "AND Module = 'Z19-WORKORDER' "
                Case "RENTALCONTRACT"
                    strSqlModule = "AND Module = 'Z21-RENTALCONTRACT' "
            End Select

            strSql = "SELECT * FROM m03CompanyModuleAction " _
                   & "WHERE 1=1 AND CompanyID = '" & cls00Regional.String_Filter(pCompanyID) & "' " _
                   & "AND ContactType = '" & pContactType & "' " & strSqlModule
            pDsTemp = cls00Connection.getDataSet(strSql & " AND Action = 'ADD-SUSPEND' ")
            If RowCount(pDsTemp) <= 0 Then
                pDsTemp = cls00Connection.getDataSet(strSql & "AND Action = 'ADD-PROMPT' ")
            End If

            If RowCount(pDsTemp) > 0 Then
                Dim f00PromptWithSMS As New f00PromptWithSMS
                f00PromptWithSMS.lblDesc.Text = GetDsValue(pDsTemp, "PromptNotes")
                f00PromptWithSMS.setSource(pSourceModule)
                f00PromptWithSMS.setSrcSqlCode(pSrcSqlCode)
                f00PromptWithSMS.setCustCode(pCompanyID)
                f00PromptWithSMS.setMessage(pMessage)
                f00PromptWithSMS.lblDesc.ForeColor = Color.Red
                f00PromptWithSMS.lblDesc.Font = New Font(f00PromptWithSMS.lblDesc.Font.FontFamily, 12, FontStyle.Bold)
                f00PromptWithSMS.ShowDialog()

                If GetDsValue(pDsTemp, "Action") = "ADD-SUSPEND" Then
                    pContinue = False
                End If
            End If
        Catch ex As Exception
            MsgBox("<Z03Contact.pGetContactModuleAction> " & ex.Message)
        End Try
    End Sub

    Public Function pGenID_3221N(Name As String, contactType As String) As String
        Try
            pGenID_3221N = pGenID_3221N(Name, contactType, True)
        Catch ex As Exception
            Throw New Exception("<z03Contact.pGenID_3221N> " & ex.Message)
        End Try
    End Function

    Public Function pGenID_3221N(Name As String, ContactType As String, ByVal pPrompt As Boolean) As String
        If Name.Trim = "" Then
            If pPrompt Then
                MsgBox("Name is EMPTY!")
            End If
            pGenID_3221N = ""
            Exit Function
        End If

        Dim dsPerson As New DataSet
        Try
            Dim count As Integer = 1, id As String = "", temp As String, isEnd As Boolean = False
            For n = 0 To Name.Length - 1
                If Not (Mid(Name, n + 1, 1).ToUpper >= "A" And Mid(Name, n + 1, 1).ToUpper <= "Z") And IsNumeric(Mid(Name, n + 1, 1)) = False And Mid(Name, n + 1, 1) <> " " Then
                    Name = Name.Remove(n, 1)
                    Name = Name.Insert(n, "-")
                End If
            Next
            Name = Name.Replace("-", "").Trim
            Dim dv As DataView, dt As DataTable
            If Name.Contains(" ") Then
                If Name.IndexOf(" ") = Name.LastIndexOf(" ") Then
                    id = Name.Substring(0, Name.IndexOf(" ")).Trim
                    id = Strings.Left(id, 3).Trim
                    temp = Name.Substring(Name.IndexOf(" ") + 1).Trim
                    temp = Strings.Left(temp, 2).Trim
                    id = id & temp
                    temp = cls00Regional.String_Filter(id)
                    dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%'")
                    Do Until isEnd = True
                        Select Case temp.Length
                            Case 5
                                id = temp & Format(count, "00000")
                            Case 4
                                id = temp & Format(count, "000000")
                            Case 3
                                id = temp & Format(count, "0000000")
                            Case 2
                                id = temp & Format(count, "00000000")
                        End Select
                        dv = dsPerson.Tables(0).DefaultView
                        dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                        dt = dv.ToTable
                        If dt.Rows.Count <= 0 Then
                            isEnd = True
                        Else
                            count = count + 1
                        End If
                    Loop

                Else
                    temp = Name.Substring(0, Name.IndexOf(" ")).Trim
                    id = Strings.Left(temp, 3).Trim
                    temp = Name.Substring(Name.IndexOf(" ") + 1).Trim
                    id = id & Strings.Left(temp, 2).Trim
                    If temp.Contains(" ") Then
                        temp = temp.Substring(temp.IndexOf(" ") + 1).Trim
                        id = id & Strings.Left(temp, 2).Trim

                        If temp.Contains(" ") Then
                            temp = temp.Substring(temp.IndexOf(" ") + 1).Trim
                            id = id & Strings.Left(temp, 1).Trim
                        End If

                    End If

                    temp = cls00Regional.String_Filter(id)
                    dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%'")
                    Do Until isEnd = True
                        Select Case temp.Length
                            Case 8
                                id = temp & Format(count, "00")
                            Case 7
                                id = temp & Format(count, "000")
                            Case 6
                                id = temp & Format(count, "0000")
                            Case 5
                                id = temp & Format(count, "00000")
                            Case 4
                                id = temp & Format(count, "000000")
                            Case 3
                                id = temp & Format(count, "0000000")
                            Case 2
                                id = temp & Format(count, "00000000")
                        End Select
                        dv = dsPerson.Tables(0).DefaultView
                        dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                        dt = dv.ToTable
                        If dt.Rows.Count <= 0 Then
                            isEnd = True
                        Else
                            count = count + 1
                        End If
                    Loop

                End If
            Else
                temp = Strings.Left(Name, 3)
                temp = cls00Regional.String_Filter(temp)
                dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%'")
                Do Until isEnd = True
                    Select Case temp.Length
                        Case 3
                            id = temp & Format(count, "0000000")
                            'id = temp & Format(count, "00000")
                        Case 2
                            id = temp & Format(count, "00000000")
                            'id = temp & Format(count, "000000")
                        Case 1
                            id = temp & Format(count, "000000000")
                            'id = temp & Format(count, "0000000")
                    End Select
                    dv = dsPerson.Tables(0).DefaultView
                    dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                    dt = dv.ToTable
                    If dt.Rows.Count <= 0 Then
                        isEnd = True
                    Else
                        count = count + 1
                    End If
                Loop

            End If
            dsPerson.Dispose()

            pGenID_3221N = Strings.Left(id.ToUpper, 10)
        Catch ex As Exception
            pGenID_3221N = ""
            Throw New Exception("<f03PersonEdit.pGenID_3221N> " & ex.Message)
        End Try
    End Function

    Public Function pGenID_322N(Name As String, ContactType As String) As String
        Try
            pGenID_322N = pGenID_322N(Name, ContactType, True)
        Catch ex As Exception
            Throw New Exception("<z03Contact.pGenID_322N> " & ex.Message)
        End Try
    End Function

    Public Function pGenID_322N(Name As String, ContactType As String, ByVal pPrompt As Boolean) As String
        If Name.Trim = "" Then
            If pPrompt Then
                MsgBox("Name is EMPTY!")
            End If
            pGenID_322N = ""
            Exit Function
        End If

        Dim dsPerson As New DataSet
        Try
            Dim count As Integer = 1, id As String = "", temp As String, isEnd As Boolean = False
            For n = 0 To Name.Length - 1
                If Not (Mid(Name, n + 1, 1).ToUpper >= "A" And Mid(Name, n + 1, 1).ToUpper <= "Z") And IsNumeric(Mid(Name, n + 1, 1)) = False And Mid(Name, n + 1, 1) <> " " Then
                    Name = Name.Remove(n, 1)
                    Name = Name.Insert(n, "-")
                End If
            Next
            Name = Name.Replace("-", "").Trim
            Dim dv As DataView, dt As DataTable
            If Name.Contains(" ") Then
                If Name.IndexOf(" ") = Name.LastIndexOf(" ") Then
                    id = Name.Substring(0, Name.IndexOf(" ")).Trim
                    id = Strings.Left(id, 3).Trim
                    temp = Name.Substring(Name.IndexOf(" ") + 1).Trim
                    temp = Strings.Left(temp, 2).Trim
                    id = id & temp
                    temp = cls00Regional.String_Filter(id)
                    dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%'")
                    Do Until isEnd = True
                        Select Case temp.Length
                            Case 5
                                id = temp & Format(count, "000")
                            Case 4
                                id = temp & Format(count, "0000")
                            Case 3
                                id = temp & Format(count, "00000")
                            Case 2
                                id = temp & Format(count, "000000")
                        End Select
                        dv = dsPerson.Tables(0).DefaultView
                        dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                        dt = dv.ToTable
                        If dt.Rows.Count <= 0 Then
                            isEnd = True
                        Else
                            count = count + 1
                        End If
                    Loop

                Else
                    temp = Name.Substring(0, Name.IndexOf(" ")).Trim
                    id = Strings.Left(temp, 3).Trim
                    temp = Name.Substring(Name.IndexOf(" ") + 1).Trim
                    id = id & Strings.Left(temp, 2).Trim
                    If temp.Contains(" ") Then
                        temp = temp.Substring(temp.IndexOf(" ") + 1).Trim
                        id = id & Strings.Left(temp, 2).Trim
                    End If

                    temp = cls00Regional.String_Filter(id)
                    dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%'")
                    Do Until isEnd = True
                        Select Case temp.Length
                            Case 7
                                id = temp & Format(count, "0")
                            Case 6
                                id = temp & Format(count, "00")
                            Case 5
                                id = temp & Format(count, "000")
                            Case 4
                                id = temp & Format(count, "0000")
                            Case 3
                                id = temp & Format(count, "00000")
                            Case 2
                                id = temp & Format(count, "000000")
                        End Select
                        dv = dsPerson.Tables(0).DefaultView
                        dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                        dt = dv.ToTable
                        If dt.Rows.Count <= 0 Then
                            isEnd = True
                        Else
                            count = count + 1
                        End If
                    Loop

                End If
            Else
                temp = Strings.Left(Name, 3)
                temp = cls00Regional.String_Filter(temp)
                dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%'")
                Do Until isEnd = True
                    Select Case temp.Length
                        Case 3
                            id = temp & Format(count, "00000")
                            'id = temp & Format(count, "00000")
                        Case 2
                            id = temp & Format(count, "000000")
                            'id = temp & Format(count, "000000")
                        Case 1
                            id = temp & Format(count, "0000000")
                            'id = temp & Format(count, "0000000")
                    End Select
                    dv = dsPerson.Tables(0).DefaultView
                    dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                    dt = dv.ToTable
                    If dt.Rows.Count <= 0 Then
                        isEnd = True
                    Else
                        count = count + 1
                    End If
                Loop

            End If
            dsPerson.Dispose()

            pGenID_322N = Strings.Left(id.ToUpper, 10)
        Catch ex As Exception
            pGenID_322N = ""
            Throw New Exception("<f03PersonEdit.pGenID_322N> " & ex.Message)
        End Try
    End Function

    Public Function pGenID_110SC(Name As String, SubCompany As String, ContactType As String) As String
        Try
            pGenID_110SC = pGenID_110SC(Name, SubCompany, ContactType, True)
        Catch ex As Exception
            Throw New Exception("<z03Contact.pGenID_110SC> " & ex.Message)
        End Try
    End Function

    Public Function pGenID_110SC(Name As String, SubCompany As String, ContactType As String, ByVal pPrompt As Boolean) As String
        Name = Trim(Name)
        If Name = "" Then
            If pPrompt Then
                MsgBox("Name is EMPTY!")
            End If
            pGenID_110SC = ""
            Exit Function
        End If

        If Trim(SubCompany) = "" Then
            SubCompany = "00"
        End If

        Dim dsPerson As New DataSet
        Try
            Dim count As Integer = 1, id As String = "", temp As String, isEnd As Boolean = False
            For n = 0 To Name.Length - 1
                If Not (Mid(Name, n + 1, 1).ToUpper >= "A" And Mid(Name, n + 1, 1).ToUpper <= "Z") And IsNumeric(Mid(Name, n + 1, 1)) = False And Mid(Name, n + 1, 1) <> " " Then
                    Name = Name.Remove(n, 1)
                    Name = Name.Insert(n, "-")
                End If
            Next
            Name = Name.Replace("-", "").Trim
            Dim dv As DataView, dt As DataTable
            If Name.Contains(" ") Then
                'If Name.IndexOf(" ") = Name.LastIndexOf(" ") Then
                id = Name.Substring(0, Name.IndexOf(" ")).Trim
                id = Strings.Left(id, 1).Trim
                temp = Name.Substring(Name.IndexOf(" ") + 1).Trim
                temp = Strings.Left(temp, 1).Trim
                id = id & temp
                temp = cls00Regional.String_Filter(id)
                dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%" & SubCompany & "'")
                Do Until isEnd = True
                    Select Case temp.Length
                        Case 2
                            id = temp & Format(count, "000000") & SubCompany
                        Case 1
                            id = temp & Format(count, "0000000") & SubCompany
                    End Select
                    dv = dsPerson.Tables(0).DefaultView
                    dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                    dt = dv.ToTable
                    If dt.Rows.Count <= 0 Then
                        isEnd = True
                    Else
                        count = count + 1
                    End If
                Loop
            Else
                If Name.Length >= 2 Then
                    id = Name
                Else
                    id = Name & Name
                End If
                id = Strings.Left(id, 2).Trim
                temp = cls00Regional.String_Filter(id)
                dsPerson = cls00Connection.getDataSet("select * from m03ContactMaster where ContID like '" & temp & "%" & SubCompany & "'")
                Do Until isEnd = True
                    Select Case temp.Length
                        Case 2
                            id = temp & Format(count, "000000") & SubCompany
                    End Select
                    dv = dsPerson.Tables(0).DefaultView
                    dv.RowFilter = "ContID='" & cls00Regional.String_Filter(id) & "'"
                    dt = dv.ToTable
                    If dt.Rows.Count <= 0 Then
                        isEnd = True
                    Else
                        count = count + 1
                    End If
                Loop
            End If
            dsPerson.Dispose()

            pGenID_110SC = Strings.Left(id.ToUpper, 10)
        Catch ex As Exception
            pGenID_110SC = ""
            Throw New Exception("<f03PersonEdit.btnIDGenerate_Click> " & ex.Message)
        End Try
    End Function

    Public Function pGenID_NNNN7() As String
        pGenID_NNNN7 = ""
        Try
            Dim pNewID As String = ""
            Dim strSql = "select max(cast(ContID as decimal(18,0))) AS ContID from m03ContactMaster where ISNUMERIC(contid) = 1"
            Dim dsContMast = cls00Connection.getDataSet(strSql)
            If IsDBNull(dsContMast.Tables(0).Rows(0).Item("ContID")) And Format2Value(GetDsValue(dsContMast, "ContID")) < 10007 Then
                pNewID = 10007
            ElseIf IsNumeric(GetDsValue(dsContMast, "ContID")) Then
                pNewID = Format2Value(GetDsValue(dsContMast, "ContID")) + 7
            End If
            pGenID_NNNN7 = pNewID.ToString
        Catch ex As Exception
            pGenID_NNNN7 = ""
            Throw New Exception("<z03Contact.pGenID_NNNN7> " & ex.Message)
        End Try
    End Function

    Public Function pGenID_1NNNNN(ByVal pName As String, ByVal pPrompt As Boolean) As String
        pGenID_1NNNNN = ""
        Try
            pName = pName.Trim.ToUpper
            If pName.Length = 0 Then
                If pPrompt Then
                    MsgBox("Name is EMPTY!")
                End If
                Exit Function
            End If

            Dim id As String = "", temp As String
            If Not (Mid(pName, 1, 1) >= "A" And Mid(pName, 1, 1) <= "Z") And IsNumeric(Mid(pName, 1, 1)) = False And Mid(pName, 1, 1) <> " " Then
                pName = pName.Remove(0, 1)
            End If

            temp = Strings.Left(pName, 1)
            Dim strFormat = "".PadLeft(6, "0")
            Using ds As DataSet = cls00Connection.getDataSet("SELECT top 1 * FROM m03ContactMaster WHERE ContID LIKE '[" & cls00Regional.String_Filter(temp) & "][0-9]%'  ORDER BY ContID Desc")
                If RowCount(ds) > 0 Then
                    Dim newIDNo = CInt(GetDsValue(ds, "ContID").Replace(temp, ""))
                    Do
                        newIDNo += 1
                        id = temp & newIDNo.ToString(strFormat)
                        Using dsExist = cls00Connection.getDataSet("Select ContID from m03ContactMaster where ContId = '" & cls00Regional.String_Filter(id) & "' ")
                            If RowCount(dsExist) <= 0 Then
                                Exit Do
                            End If
                        End Using
                    Loop
                Else
                    id = 1.ToString(strFormat)
                End If
            End Using

            pGenID_1NNNNN = id
        Catch ex As Exception
            Throw New Exception("z03Contact.pGenID_1NNNNN" & ex.Message)
        End Try
    End Function

    Public Sub m03ContactMaster_ProcessAccountSummary(ByVal pContType As String, ByVal pContID As String, ByVal pContName As String)
        Dim v() As Double
        v = cls03Company.Cust_ARBal(pContType, pContID, "DAY")

        Dim ARCurr As Decimal = Val(v(0))
        Dim ARPeriod1 As Decimal = Val(v(1))
        Dim ARPeriod2 As Decimal = Val(v(2))
        Dim ARPeriod3 As Decimal = Val(v(3))
        Dim ARPeriod4 As Decimal = Val(v(4))
        Dim ARPeriod5 As Decimal = Val(v(5))
        Dim ARTotal As Decimal = Val(v(6))

        Dim SalesCurr As Decimal = Val(v(7))
        Dim SalesPeriod1 As Decimal = Val(v(8))
        Dim SalesPeriod2 As Decimal = Val(v(9))
        Dim SalesPeriod3 As Decimal = Val(v(10))
        Dim SalesPeriod4 As Decimal = Val(v(11))
        Dim SalesPeriod5 As Decimal = Val(v(12))
        Dim SalesTotal As Decimal = Val(v(13))

        v = cls03Company.Cust_APBal("COMPANY", pContID, "DAY")

        Dim APCurr As Decimal = Val(v(0))
        Dim APPeriod1 As Decimal = Val(v(1))
        Dim APPeriod2 As Decimal = Val(v(2))
        Dim APPeriod3 As Decimal = Val(v(3))
        Dim APPeriod4 As Decimal = Val(v(4))
        Dim APPeriod5 As Decimal = Val(v(5))
        Dim APTotal As Decimal = Val(v(6))

        Dim PurchaseCurr As Decimal = Val(v(7))
        Dim PurchasePeriod1 As Decimal = Val(v(8))
        Dim PurchasePeriod2 As Decimal = Val(v(9))
        Dim PurchasePeriod3 As Decimal = Val(v(10))
        Dim PurchasePeriod4 As Decimal = Val(v(11))
        Dim PurchasePeriod5 As Decimal = Val(v(12))
        Dim PurchaseTotal As Decimal = Val(v(13))

        cls00Connection.UpdateData("delete from m02AccountSummary where ContType='" & cls00Regional.String_Filter(pContType) & "' And ContID='" & cls00Regional.String_Filter(pContID) & "'")
        Dim strSql As String = "Insert Into m02AccountSummary( " &
                    " [ContType] ," &
                    " [ContID]," &
                    " [ContName] ," &
                    " [ARCurr] ," &
                    " [ARPeriod1] ," &
                    " [ARPeriod2] ," &
                    " [ARPeriod3] ," &
                    " [ARPeriod4] ," &
                    " [ARPeriod5] ," &
                    " [ARTotal] ," &
                    " [APCurr] ," &
                    " [APPeriod1] ," &
                    " [APPeriod2] ," &
                    " [APPeriod3] ," &
                    " [APPeriod4] ," &
                    " [APPeriod5] ," &
                    " [APTotal] ," &
                    " [SalesCurr] ," &
                    " [SalesPeriod1] ," &
                    " [SalesPeriod2] ," &
                    " [SalesPeriod3] ," &
                    " [SalesPeriod4] ," &
                    " [SalesPeriod5] ," &
                    " [SalesTotal] ," &
                    " [PurchaseCurr] ," &
                    " [PurchasePeriod1] ," &
                    " [PurchasePeriod2] ," &
                    " [PurchasePeriod3] ," &
                    " [PurchasePeriod4] ," &
                    " [PurchasePeriod5] ," &
                    " [PurchaseTotal] ) Values(" &
                    "'" & cls00Regional.String_Filter(pContType) & "' ," &
                    "'" & cls00Regional.String_Filter(pContID) & "'," &
                    "'" & cls00Regional.String_Filter(pContName) & "' ," &
                    ARCurr & " ," &
                    ARPeriod1 & " ," &
                    ARPeriod2 & " ," &
                    ARPeriod3 & " ," &
                    ARPeriod4 & " ," &
                    ARPeriod5 & " ," &
                    ARTotal & " ," &
                    APCurr & " ," &
                    APPeriod1 & " ," &
                    APPeriod2 & " ," &
                    APPeriod3 & " ," &
                    APPeriod4 & " ," &
                    APPeriod5 & " ," &
                    APTotal & " ," &
                    SalesCurr & " ," &
                    SalesPeriod1 & " ," &
                    SalesPeriod2 & " ," &
                    SalesPeriod3 & " ," &
                    SalesPeriod4 & " ," &
                    SalesPeriod5 & " ," &
                    SalesTotal & " ," &
                    PurchaseCurr & " ," &
                    PurchasePeriod1 & " ," &
                    PurchasePeriod2 & " ," &
                    PurchasePeriod3 & " ," &
                    PurchasePeriod4 & " ," &
                    PurchasePeriod5 & " ," &
                    PurchaseTotal & ") "
        cls00Connection.UpdateData(strSql)
    End Sub

    Public Sub m03ContactMaster_PrintAccountSummary(ByVal pContType As String, ByVal pContID As String, ByVal pContName As String)
        Try

            Dim strReport As String

            Call m03ContactMaster_ProcessAccountSummary(pContType, pContID, pContName)

            strReport = "\03ContAccountSummary.RPT"
            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vpReportDocument.SetParameterValue("pContType", pContType)
            vpReportDocument.SetParameterValue("pContID", pContID)
            vpReportDocument.SetParameterValue("pContName", pContName)

            Dim f00Report As New F00REPORT
            f00Report.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            f00Report.ShowDialog() ' Print report in Crystal Report Viewer
            f00Report.Text = f00Report.Text
            vpReportDocument.Close()

        Catch ex As Exception
            MsgBox("<z03Contact.m03ContactMaster_PrintAccountSummary> " & ex.Message)
        End Try
    End Sub

    Public Function m03ContactMaster_GetApCurrency(ByVal pContID As String) As String
        m03ContactMaster_GetApCurrency = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from  m03ContactMaster where ContID=N'" & cls00Regional.String_Filter(pContID) & "'")
        If RowCount(dsTmp) > 0 Then
            Dim contType As String = GetDsValue(dsTmp, "ContType")
            Select Case contType.ToUpper
                Case "COMPANY"
                    dsTmp.Clear()
                    dsTmp = cls00Connection.getDataSet("select ApCurrency from m03Company where ID='" & cls00Regional.String_Filter(pContID) & "'")
                    If RowCount(dsTmp) > 0 Then
                        m03ContactMaster_GetApCurrency = GetDsValue(dsTmp, "ApCurrency")
                    End If
                Case "PERSON"
                    dsTmp.Clear()
                    dsTmp = cls00Connection.getDataSet("select ApCurrency from m03Person where ID='" & cls00Regional.String_Filter(pContID) & "'")
                    If RowCount(dsTmp) > 0 Then
                        m03ContactMaster_GetApCurrency = GetDsValue(dsTmp, "ApCurrency")
                    End If
            End Select
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Sub m03ContactMaster_SyncCompany(ByVal pCode As Decimal, ByVal IsForAllCompany As Boolean)

        Dim strSql As String = "DELETE FROM m03ContactMaster WHERE ContType='COMPANY' "
        If Not IsForAllCompany Then
            strSql = strSql & "And ContID='" & cls00Regional.String_Filter(cls00Common.pGetFiledValue("m03Company", "ID", "Code", pCode, vpConnStr)) & "'"
        End If
        cls00Connection.UpdateData(strSql)

        strSql = "INSERT INTO m03ContactMaster(SectorID,ContType, ContID, ContName, ContRegID, ContRegDate, " _
                & "ContGSTYN, ContGSTNo, ContPerson, ContLocationGroup, ContSalesGroup, ContGroup, ContSales, " _
                & "ContInCharge, ContTel, ContFax, ContHP, ContEmail, ContAddBlock, ContAddNos, ContAddFloor, " _
                & "ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding, ContAddPostal, ContAddState, " _
                & "ContAddCity, ContAddCountry, ContBillTel, ContBillFax, ContBillHP, ContBillEmail, " _
                & "ContBillBlock, ContBillNos, ContBillFloor, ContBillUnit, ContBillAddress1, ContBillStreet, " _
                & "ContBillBuilding, ContBillPostal, ContBilLState, ContBilLCity, ContBillCountry, EntryStaff, " _
                & "EntryDate, LastAddEditStaff, LastAddEditDate, Dealer, Name2,WebLoginID,WebLoginPassWord, " _
                & "WebAccessLevel,WebOneTimePassWord,WebLevel,DiscountPct,LoginID,Password,PriceGroup,SubCompanyNo, " _
                & "ContARTerm,ContAPTerm,ContRentalTerm,ContShippingTerm,ContApCurrency,ContArCurrency,telephone2,billTelephone2, " _
                & "mobile,billMobile,AccountNo,Industry,AutoEmailServ,ReportFormatServ, BillContactPerson, LocateGrp, SalesGrp, IsCustomer, " _
                & "IsSupplier,IsPrivate,InActive,ShowInModule) "

        strSql = strSql & "SELECT SectorID,'COMPANY', Id, Name, RocNos, RocRegDate, GstRegistered, GstNos, ContactPerson, " _
                & "LocateGrp, SalesGrp, CompanyGroup, Salesman, InChargeId, Telephone, Fax, '', CONTACTPERSONEMAIL, " _
                & "AddBlock, AddNos, AddFloor, AddUnit, Address1, AddStreet, AddBuilding, AddPostal, AddState, " _
                & "AddCity, AddCountry, BillTelephone, BillFax, '', Email, BillBlock, BillNos, BillFloor, BillUnit, " _
                & "BillAddress1, BillStreet, BillBuilding, BillPostal, BillState, BillCity, BillCountry, " _
                & "'" & vpStaffId & "', GetDate(), '" & vpStaffId & "', " _
                & "GetDate(), Dealer, cast(Name2 as Nvarchar(50))" _
                & " ,WebLoginID,WebLoginPassWord,WebAccessLevel,WebOneTimePassWord,WebLevel,DiscountPct,LoginID,Password,PriceGroup,SubCompanyNo, " _
                & "ARTerm, APTerm, RentalTerm, ShippingTerm, ApCurrency, ArCurrency,telephone2,billTelephone2, " _
                & "mobile,billMobile,AccountNo,Industry,AutoEmailServ,ReportFormatServ, BillContactPerson, LocateGrp, SalesGrp, IsCustomer, IsSupplier,IsPrivate,InActive,ShowInModule FROM m03Company " _
                & "WHERE 1=1 "

        If Not IsForAllCompany Then
            strSql = strSql & "And Code=" & pCode
        End If

        cls00Connection.UpdateData(strSql)
    End Sub

    Public Function m03ContactMaster_SyncPerson() As Boolean
        Try
            m03ContactMaster_SyncPerson = m03ContactMaster_SyncPerson(0)
        Catch ex As Exception
            Throw New Exception("<z03Contact.pSyncContact> " & ex.Message)
        End Try
    End Function

    Public Function m03ContactMaster_SyncPerson(ByVal pCode As Integer) As Boolean
        m03ContactMaster_SyncPerson = False
        Try
            Dim strSql As String = "", strSqlInsertPer As String = ""

            strSql = "DELETE FROM m03ContactMaster WHERE ContType='PERSON' "
            If pCode <> 0 Then
                strSql = strSql & " AND ContID = '" & cls00Regional.String_Filter(cls00Common.pGetFiledValue("m03Person", "ID", "Code", pCode, vpConnStr)) & "' "
            End If
            If cls00Connection.UpdateData(strSql, vpConnStr, "Error Delete Contact Master file") = False Then
                Exit Function
            End If

            strSqlInsertPer = "INSERT INTO m03ContactMaster(SectorID,ContType, ContID, ContName, ContRegID, ContRegDate, " _
             & "ContGSTYN, ContGSTNo, ContPerson, LocateGRP, ContLocationGroup, ContSalesGroup, ContGroup, ContSales, " _
             & "ContInCharge, ContTel, ContFax, ContHP, ContEmail, ContAddBlock, ContAddNos, ContAddFloor, " _
             & "ContAddUnit, ContAddress1, ContAddStreet, ContAddBuilding, ContAddPostal, ContAddState, " _
             & "ContAddCity, ContAddCountry, ContBillTel, ContBillFax, ContBillHP, ContBillEmail, " _
             & "ContBillBlock, ContBillNos, ContBillFloor, ContBillUnit, ContBillAddress1, ContBillStreet, " _
             & "ContBillBuilding, ContBillPostal, ContBilLState, ContBilLCity, ContBillCountry, EntryStaff, " _
             & "EntryDate, LastAddEditStaff, LastAddEditDate, Dealer, Name2,WebLoginID,WebLoginPassWord, " _
             & "WebAccessLevel,WebOneTimePassWord,WebLevel,DiscountPct,LoginID,Password,PriceGroup,SubCompanyNo, " _
             & "mobile ,AutoEmailServ,ReportFormatServ,AccountNo,Industry,BillContactPerson, IsCustomer, " _
             & "IsSupplier,IsPrivate,InActive,ShowInModule) "

            strSql = strSqlInsertPer & "SELECT SectorID,'PERSON', Id, Name, NRIC, DateBirth, 0, '', Name," _
                & "LocateGrp, LocateGrp, SalesGrp, PersonGroup, Salesman, '', " _
                & "TelHome, TelFax, TelMobile,email, AddBlock, AddNos, AddFloor, AddUnit, " _
                & "Address1, AddStreet, AddBuilding, AddPostal, AddState, AddCity, " _
                & "AddCountry, TelHome, TelFax, TelMobile, SUBSTRING(Email,1,50), BillBlock, BillNos, " _
                & "BillFloor, BillUnit, BillAddress1, BillStreet, BillBuilding, BillPostal, " _
                & "BillState, BillCity, BillCountry, " _
                & "'" & vpStaffId & "', CONVERT(DATETIME,'" & Today & "',103), '" & vpStaffId & "', " _
                & "CONVERT(DATETIME,'" & Today & "',103), '' ,cast(Name2 as Nvarchar(50))" _
                & " ,WebLoginID,WebLoginPassWord,WebAccessLevel,WebOneTimePassWord,WebLevel,DiscountPct,LoginID,Password,PriceGroup,SubCompanyNo, " _
                & "TelMobile,AutoEmailServ,ReportFormatServ,AccountNo,Industry,BillContactPerson, IsCustomer, " _
                & "IsSupplier,IsPrivate,InActive,ShowInModule FROM m03Person WHERE 1 = 1 "

            If pCode <> 0 Then
                strSql = strSql & " AND code = " & pCode & " "
            End If

            cls00Connection.UpdateData(strSql, vpConnStr, "Error Insert Per son records into Contact Master file")

            m03ContactMaster_SyncPerson = True
        Catch ex As Exception
            Throw New Exception("<z03Contact.pSyncContact> " & ex.Message)
        End Try
    End Function

End Class
