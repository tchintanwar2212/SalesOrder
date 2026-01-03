Imports System.Threading

Public Class ConvertToBase


#Region "        Declaration        "

    Dim objForm As SAPbouiCOM.Form
    Dim oDBs_Head, oDBs_Details As SAPbouiCOM.DBDataSource
    Dim objmatrix As SAPbouiCOM.Matrix
    Dim oBP As SAPbobsCOM.BusinessPartners
    Private oRsGetHeaderDetails As Object
    Dim oc As Integer = 0
    Public Property OrderEntry As String
    Public WithEvents SBO_Application As SAPbouiCOM.Application
    'Dim PreferredVendors As SAPbobsCOM.IDocuments

#End Region
    Sub CreateForm()
        Try

            objMain.objUtilities.LoadForm("Converter.xml", "VSPCONVERT_FORM", ResourceType.Embeded)
            objForm = objMain.objApplication.Forms.GetForm("VSPCONVERT_FORM", objMain.objApplication.Forms.ActiveForm.TypeCount)
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPFILEPATH")
            objForm.Freeze(True)

            objForm.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE

            objForm.Freeze(False)

        Catch ex As Exception
            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Sub MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Try
            If pVal.MenuUID = "VSP_CONVERT" And pVal.BeforeAction = False Then
                Me.CreateForm()
            ElseIf pVal.MenuUID = "1282" And pVal.BeforeAction = False Then
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Public Sub ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Try
            Select Case pVal.EventType
                Case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED
                    objForm = objMain.objApplication.Forms.Item(FormUID)
                    oDBs_Head = objForm.DataSources.DBDataSources.Item("@VSPFILEPATH")

                    If pVal.ItemUID = "7" And pVal.BeforeAction = False And pVal.ActionSuccess = True Then
                        Me.BrowseFileDialog()
                    End If

                    If pVal.ItemUID = "8" And pVal.BeforeAction = False Then
                        Dim fullfilePath As String = oDBs_Head.GetValue("U_VSPFILEP", 0).Trim
                        Dim bytes As Byte() = System.Text.Encoding.UTF8.GetBytes(fullfilePath)
                        Dim base64Path As String = Convert.ToBase64String(bytes)
                        'Dim decodedBytes As Byte() = Convert.FromBase64String(base64Path)
                        'Dim originalPath As String = System.Text.Encoding.UTF8.GetString(decodedBytes)
                        oDBs_Head.SetValue("U_VSPBASE", 0, base64Path)
                    End If

            End Select

        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Sub BrowseFileDialog()
        Dim ShowFolderBrowserThread As Threading.Thread
        Try
            ShowFolderBrowserThread = New Threading.Thread(AddressOf ShowFolderBrowser)
            If ShowFolderBrowserThread.ThreadState = ThreadState.Unstarted Then
                ShowFolderBrowserThread.SetApartmentState(ApartmentState.STA)
                ShowFolderBrowserThread.Start()

            ElseIf ShowFolderBrowserThread.ThreadState = ThreadState.Stopped Then
                ShowFolderBrowserThread.Start()
                ShowFolderBrowserThread.Join()
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message)
            objMain.objApplication.StatusBar.SetText(ex.StackTrace)
        End Try

    End Sub

    Sub ShowFolderBrowser()
        Dim MyTest1 As New OpenFileDialog
        Dim MyProcs() As Process
        MyProcs = Process.GetProcessesByName("SAP Business One")

        If MyProcs.Length <> 0 Then
            For i As Integer = 0 To 0 ' Only the first SAP instance
                Dim MyWindow As New clsWindowWrapper(MyProcs(i).MainWindowHandle)

                MyTest1.Filter = "All Files(*.*)|*.*"
                If MyTest1.ShowDialog(MyWindow) = DialogResult.OK Then
                    Try
                        Dim filePath As String = MyTest1.FileName
                        Dim fileName As String = IO.Path.GetFileName(filePath)

                        Dim oForm As SAPbouiCOM.Form = objMain.objApplication.Forms.ActiveForm
                        oForm.Items.Item("4").Specific.Value = filePath
                        'oForm.Items.Item("6").Specific.Value = filePath

                        MyTest1.Dispose()
                    Catch ex As Exception
                        objMain.objApplication.MessageBox("Error: " & ex.Message)
                        Exit Sub
                    End Try
                Else
                    System.Windows.Forms.Application.ExitThread()
                End If
            Next
        Else
            Console.WriteLine("No SAP Business One instances found.")
        End If
    End Sub


End Class
