Attribute VB_Name = "Export_Drawing_PDF"
'Batch Save Drawing as PDF.swp ------------- 09/30/13

'Description: Macro to save drawings as PDF in the specified path.

'Pre-Condition: Specify the file path in the macro. The path must contain one drawing.

'Post-Condition: Macro will export drawings as PDF under same location.

'Folder Browse Codes: http://www.cpearson.com/excel/browsefolder.aspx

'Please back up your data before use and USE AT OWN RISK

' This macro is provided as is.  No claims, support, refund, safety net, or
' warranties are expressed or implied.  By using this macro and/or its code in
' any way whatsoever, the user and any entities which the user represents,
' agree to hold the authors free of any and all liability.  Free distribution
' and use of this code in other free works is welcome.  If any portion of
' this code is used in other works, credit to the authors must be placed in
' that work within a user viewable location (e.g., macro header).  All other
' forms of distribution (i.e., not free, fee for delivery, etc.) are prohibited
' without the expressed written consent by the authors.  Use at your own risk!
' ------------------------------------------------------------------------------
' Written by: Deepak Gupta (http://gupta9665.com/)
' -------------------------------------------------------------------------------
Option Explicit
Private Const BIF_RETURNONLYFSDIRS As Long = &H1
Private Const BIF_DONTGOBELOWDOMAIN As Long = &H2
Private Const BIF_RETURNFSANCESTORS As Long = &H8
Private Const BIF_BROWSEFORCOMPUTER As Long = &H1000
Private Const BIF_BROWSEFORPRINTER As Long = &H2000
Private Const BIF_BROWSEINCLUDEFILES As Long = &H4000
Private Const MAX_PATH As Long = 260
Function BrowseFolder(Optional Caption As String, _
    Optional InitialFolder As String) As String

Dim SH As Shell32.Shell
Dim F As Shell32.Folder

Set SH = New Shell32.Shell
Set F = SH.BrowseForFolder(0&, Caption, BIF_RETURNONLYFSDIRS, InitialFolder)
If Not F Is Nothing Then
    BrowseFolder = F.Items.Item.Path
End If

End Function
Sub main()

Dim swApp           As SldWorks.SldWorks
Dim swModel         As SldWorks.ModelDoc2
Dim swExportPDFData As SldWorks.ExportPdfData
Dim longstatus      As Long
Dim longwarnings    As Long
Dim sFileName       As String
Dim Path            As String
Dim sModelName      As String
Dim nErrors         As Long
Dim nWarnings       As Long
Dim Value           As String
   
'***************************************

On Error Resume Next

Set swApp = Application.SldWorks
          
    Path = BrowseFolder()
    If Path = "" Then
    
    MsgBox "Please select the path and try again"
    
    End
    
    Else
    
    Path = Path & "\"
        
    End If
    
        
    sFileName = Dir(Path & "*.slddrw")
    
    Do Until sFileName = ""
   
    Set swModel = swApp.OpenDoc6(Path & sFileName, swDocDRAWING, swOpenDocOptions_Silent, "", longstatus, longwarnings)
    
    Set swModel = swApp.ActiveDoc
    Value = swModel.CustomInfo("Revision")
                  
    sModelName = Mid(swModel.GetPathName, InStrRev(swModel.GetPathName, "\") + 1)
    sModelName = Left(sModelName, InStrRev(sModelName, ".") - 1)
    sModelName = Path & sModelName & "-" & Value & ".PDF"
    
    Set swExportPDFData = swApp.GetExportFileData(1)
    
    swExportPDFData.ViewPdfAfterSaving = False
    
    swModel.ViewZoomtofit2
    swModel.ForceRebuild
    
    swModel.Extension.SaveAs sModelName, 0, 0, swExportPDFData, nErrors, nWarnings
    
    swApp.CloseDoc swModel.GetTitle
   
Set swModel = Nothing
   
sFileName = Dir
   
Loop

End Sub




