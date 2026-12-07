Attribute VB_Name = "Description1"
Option Explicit
Sub main()
Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swCustPropMgr As SldWorks.CustomPropertyManager
Dim PropValue As String
Dim boolstatus As Boolean
Dim intstatus As Integer
Set swApp = Application.SldWorks
Set swModel = swApp.ActiveDoc
Set swCustPropMgr = swModel.Extension.CustomPropertyManager("")
boolstatus = swCustPropMgr.Get4("PART NAME", False, PropValue, Empty)
boolstatus = swCustPropMgr.Delete("Description")
intstatus = swCustPropMgr.Add2("Description", swCustomInfoType_e.swCustomInfoText, "$PRP:""" & PropValue & """")
End Sub
