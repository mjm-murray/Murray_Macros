Attribute VB_Name = "Add_Rev_Table1"
Option Explicit

Dim swApp As SldWorks.SldWorks

Dim swDraw As SldWorks.DrawingDoc

Dim currentsheet As SldWorks.Sheet

Dim swModel As SldWorks.ModelDoc2

Dim revTableAnno As SldWorks.RevisionTableAnnotation

Dim boolstatus As Boolean

Dim longstatus As Long, longwarnings As Long

Sub main()

Set swApp = Application.SldWorks

Set swModel = swApp.ActiveDoc

Set swDraw = swModel

Set currentsheet = swDraw.GetCurrentSheet

swDraw.ActivateSheet (currentsheet.GetName)

' Insert a revision table

Set revTableAnno = currentsheet.InsertRevisionTable2(True, 0, 0, swBOMConfigurationAnchor_BottomLeft, "C:\Nevados Vault\Templates\Tables\Rev_Table_Nevados.sldrevtbt", swRevisionTable_CircleSymbol, True)

boolstatus = swModel.Extension.SetUserPreferenceInteger(swUserPreferenceIntegerValue_e.swRevisionTableSymbolShape, 0, swRevisionTableSymbolShape_e.swRevisionTable_CircleSymbol)

End Sub


