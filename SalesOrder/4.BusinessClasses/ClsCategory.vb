Imports SAPbouiCOM

Public Class ClsCategory
#Region "        Declaration        "
    Dim objForm As SAPbouiCOM.Form
    Dim oDBS_Head As SAPbouiCOM.DBDataSource
    Dim oEditText As SAPbouiCOM.EditText
    Dim oColumn, oColumn1, oColumn2 As SAPbouiCOM.Column
    Dim objMatrix As SAPbouiCOM.Matrix
#End Region
    Sub MenuEvent(pVal As MenuEvent, bubbleEvent As Boolean)
        Try

            If pVal.MenuUID = "VSPCATGY" And pVal.BeforeAction = False Then
                Me.CreateForm()
                'Me.LoadAndBindData()
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try

    End Sub


    Private Sub CreateForm()
        Try
            objMain.objUtilities.LoadForm("Category.xml", "VSPCATEGORY_FORM", ResourceType.Embeded)
            objForm = objMain.objApplication.Forms.GetForm("VSPCATEGORY_FORM", objMain.objApplication.Forms.ActiveForm.TypeCount)
            objForm.Freeze(True)
            objForm.DataSources.UserDataSources.Add("U_VSPCATGY", SAPbouiCOM.BoDataType.dt_SHORT_TEXT)
            objForm.DataSources.UserDataSources.Add("U_VSPAMT", SAPbouiCOM.BoDataType.dt_SHORT_TEXT)
            objMatrix = objForm.Items.Item("3").Specific

            oColumn = objMatrix.Columns.Item("V_0")
            oColumn.DataBind.SetBound(True, "@VSPCATEG", "U_VSPCATGY")
            oColumn.TitleObject.Caption = "Categories"
            oColumn.Editable = True

            oColumn1 = objMatrix.Columns.Item("V_1")
            oColumn1.DataBind.SetBound(True, "@VSPCATEG", "U_VSPAMT")
            oColumn1.TitleObject.Caption = "Amount"
            oColumn1.Editable = True

            objMatrix.AutoResizeColumns()
            Me.SetDefault(objForm.UniqueID)

            objForm.Freeze(False)

        Catch ex As Exception
            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
    Private Sub SetDefault(ByVal FormUID As String)
        objForm = objMain.objApplication.Forms.Item(FormUID)
        Try
            objMatrix = objForm.Items.Item("3").Specific
            objMatrix.Clear()
            Me.SetNewLine(objForm.UniqueID)
        Catch ex As Exception
            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
    Private Sub SetNewLine(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            objMatrix = objForm.Items.Item("3").Specific

            objMatrix.AddRow()
            objMatrix.SetLineData(objMatrix.VisualRowCount)
        Catch ex As Exception
            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
    Sub ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Try
            Select Case pVal.EventType
                Case SAPbouiCOM.BoEventTypes.et_LOST_FOCUS
                    objForm = objMain.objApplication.Forms.Item(FormUID)
                    objMatrix = objForm.Items.Item("3").Specific

                    If pVal.ColUID = "V_2" And pVal.BeforeAction = False Then
                        Me.SetNewLine(objForm.UniqueID)
                    End If

            End Select
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

End Class
