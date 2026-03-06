Imports SAPbobsCOM

Public Class ClsConsultationFee
#Region "        Declaration        "
    Dim objForm As SAPbouiCOM.Form
    Dim oDBs_Head, oDBs_Details As SAPbouiCOM.DBDataSource
    Dim objmatrix As SAPbouiCOM.Matrix
    Dim oCombo1, oCombo2, oCombo3 As SAPbouiCOM.ComboBox
#End Region

    Sub MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Try
            If pVal.MenuUID = "VSPCFEE" And pVal.BeforeAction = False Then
                Me.CreateForm()
            ElseIf pVal.MenuUID = "1282" And pVal.BeforeAction = False Then
                Me.SetDefault(objForm.UniqueID)
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub



    Sub CreateForm()
        Try
            objMain.objUtilities.LoadForm("ConsultationFee.xml", "VSPCFEE_Form", ResourceType.Embeded)
            objForm = objMain.objApplication.Forms.GetForm("VSPCFEE_Form", objMain.objApplication.Forms.ActiveForm.TypeCount)
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPCFEE")
            objForm.DataBrowser.BrowseBy = "4"
            objForm.Freeze(True)

            objForm.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE

            oCombo1 = objForm.Items.Item("14").Specific
            Dim oRscategory As SAPbobsCOM.Recordset = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            oRscategory.DoQuery("Select ""U_VSPCATGY"", ""U_VSPAMT"" From ""@VSPCATEG""")   'Where ""ObjectCode"" = 'VSPOCFEE'
            oRscategory.MoveFirst()
            For j As Integer = 1 To oRscategory.RecordCount
                Try
                    oCombo1.ValidValues.Add(oRscategory.Fields.Item(0).Value, j) 'oRscategory.Fields.Item(0).Value)
                Catch ex As Exception
                End Try
                oRscategory.MoveNext()
            Next
            'oCombo1.ValidValues.Add("Regular eye test – ₹350", "1")
            'oCombo1.ValidValues.Add("Myopia consultation & counselling – ₹500", "2")
            'oCombo1.ValidValues.Add("RGP – ₹500", "3")
            'oCombo1.ValidValues.Add("Scleral & Rose-K – ₹1000", "4")

            oCombo2 = objForm.Items.Item("8").Specific
            oCombo2.ValidValues.Add("Open", "Open")
            oCombo2.ValidValues.Add("Close", "Close")

            oCombo3 = objForm.Items.Item("17").Specific
            Dim RsetDet As SAPbobsCOM.Recordset = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            RsetDet.DoQuery("Select ""SeriesName"", ""Series"" From ""NNM1"" Where ""ObjectCode"" = 'VSPOCFEE'")
            RsetDet.MoveFirst()
            For j As Integer = 1 To RsetDet.RecordCount
                Try
                    oCombo3.ValidValues.Add(RsetDet.Fields.Item(0).Value, RsetDet.Fields.Item(0).Value)
                Catch ex As Exception
                End Try
                RsetDet.MoveNext()
            Next

            Me.SetDefault(objForm.UniqueID)

            objForm.Freeze(False)
        Catch ex As Exception
            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Public Sub ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Try
            Select Case pVal.EventType
                Case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED
                    objForm = objMain.objApplication.Forms.Item(FormUID)
                    oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPCFEE")
                    If pVal.ItemUID = "1" And pVal.BeforeAction = False And pVal.ActionSuccess = True And pVal.FormMode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Then
                        Me.SetDefault(objForm.UniqueID)
                    End If
                    If pVal.ItemUID = "1" And pVal.BeforeAction = True And (pVal.FormMode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Or pVal.FormMode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
                        If Me.Validation(objForm.UniqueID) = False Then BubbleEvent = False
                    End If


                Case SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST
                    objForm = objMain.objApplication.Forms.Item(FormUID)
                    oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPCFEE")

                    Dim oCFL As SAPbouiCOM.ChooseFromList
                    Dim CFLEvent As SAPbouiCOM.IChooseFromListEvent = pVal
                    Dim CFL_Id As String
                    CFL_Id = CFLEvent.ChooseFromListUID
                    oCFL = objForm.ChooseFromLists.Item(CFL_Id)
                    Dim oDT As SAPbouiCOM.DataTable
                    oDT = CFLEvent.SelectedObjects
                    objForm = objMain.objApplication.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount)

                    If Not oDT Is Nothing AndAlso oDT.Rows.Count > 0 Then

                        If oCFL.UniqueID = "CFL_CRDNM" Then
                            oDBs_Head.SetValue("U_VSPCRDNM", oDBs_Head.Offset, oDT.GetValue("CardName", 0))
                            oDBs_Head.SetValue("U_VSPCRDCD", oDBs_Head.Offset, oDT.GetValue("CardCode", 0))
                        End If
                    End If


                Case SAPbouiCOM.BoEventTypes.et_COMBO_SELECT
                    If pVal.BeforeAction = False Then
                        objForm = objMain.objApplication.Forms.Item(FormUID)
                        oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPCFEE")
                        If pVal.ItemUID = "17" Then
                            Dim oCombo3 As SAPbouiCOM.ComboBox = objForm.Items.Item("17").Specific
                            Dim SelectedSeries As String = oCombo3.Selected.Value
                            Dim NextDocNum As String = GetNextDocNumBySeries(SelectedSeries)
                            oDBs_Head.SetValue("DocNum", oDBs_Head.Offset, NextDocNum)
                        End If

                        If pVal.ItemUID = "14" And pVal.BeforeAction = False Then
                            Dim oCombo1 As SAPbouiCOM.ComboBox = objForm.Items.Item("14").Specific
                            Dim SelectedSeries As String = oCombo1.Selected.Value
                            Dim amt As String = ""
                            Dim oRscategory As SAPbobsCOM.Recordset = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                            oRscategory.DoQuery("Select ""U_VSPCATGY"", ""U_VSPAMT"" From ""@VSPCATEG"" Where ""U_VSPCATGY"" = '" & SelectedSeries & "'")
                            oRscategory.MoveFirst()
                            For j As Integer = 1 To oRscategory.RecordCount
                                Try
                                    amt = oRscategory.Fields.Item(1).Value
                                Catch ex As Exception
                                End Try
                                oRscategory.MoveNext()
                            Next
                            If SelectedSeries = "Myopia consultation & counselling" Then
                                oDBs_Head.SetValue("U_VSPAMT", oDBs_Head.Offset, amt)
                            ElseIf SelectedSeries = "Regular eye test" Then
                                oDBs_Head.SetValue("U_VSPAMT", oDBs_Head.Offset, amt)
                            ElseIf SelectedSeries = "RGP" Then
                                oDBs_Head.SetValue("U_VSPAMT", oDBs_Head.Offset, amt)
                            ElseIf SelectedSeries = "Scleral & Rose K" Then
                                oDBs_Head.SetValue("U_VSPAMT", oDBs_Head.Offset, amt)
                            End If
                        End If

                    End If

            End Select

        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Sub SetDefault(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPCFEE")

            oDBs_Head.SetValue("DocNum", oDBs_Head.Offset, objMain.objUtilities.GetNextDocNum(objForm, "VSPOCFEE"))
            oDBs_Head.SetValue("U_VSPDOCDT", oDBs_Head.Offset, DateTime.Now.ToString("yyyyMMdd"))

            objForm.Items.Item("4").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False)
            objForm.Items.Item("4").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

            objForm.Items.Item("6").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False)
            objForm.Items.Item("6").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

            objForm.Items.Item("8").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False)
            objForm.Items.Item("8").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

            objForm.Items.Item("10").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False)
            objForm.Items.Item("10").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

            objForm.Items.Item("16").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False)
            objForm.Items.Item("16").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

            oCombo2 = objForm.Items.Item("8").Specific
            oCombo2.Select("Open", SAPbouiCOM.BoSearchKey.psk_ByValue)

            oCombo3 = objForm.Items.Item("17").Specific
            oCombo3.Select("Primary", SAPbouiCOM.BoSearchKey.psk_ByValue)

            objForm.Freeze(False)
        Catch ex As Exception
            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Private Function GetNextDocNumBySeries(ByVal Series As String) As String

        Dim oRs As SAPbobsCOM.Recordset =
            objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        oRs.DoQuery("Select ""NextNumber"" From ""NNM1"" Where  ""ObjectCode"" = 'VSPOCFEE' And ""SeriesName"" = '" & Series & "'")

        If oRs.RecordCount > 0 Then
            Return oRs.Fields.Item(0).Value.ToString()
        End If

        Return ""
    End Function

    Public Function Validation(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPCFEE")

            If objForm.Items.Item("12").Specific.Value = "" Then
                objMain.objApplication.StatusBar.SetText("Customer Name Cannot Be Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            ElseIf objForm.Items.Item("14").Specific.Value = "" Then
                objMain.objApplication.StatusBar.SetText("Please select Category", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            Return True
        Catch ex As Exception
            Return False
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Function
End Class
