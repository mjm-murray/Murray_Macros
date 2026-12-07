Attribute VB_Name = "fm_Face2SVG"
Attribute VB_Base = "0{40C8108E-38B6-4194-A979-259AAB3D3CDF}{857802B5-8CB7-4774-8134-1A928C1A4CBB}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Dim swApp           As SldWorks.SldWorks
Dim swModel         As ModelDoc2
Dim swFace          As Face2
Dim swSelMgr        As SelectionMgr
Dim swSelData       As SelectData

Dim Face_SVG    As FaceSVG
Dim BoolStatus  As Boolean

Private Type BROWSEINFO
    hOwner As LongPtr
    pidlRoot As LongPtr
    pszDisplayName As String
    lpszTitle As String
    ulFlags As LongPtr
    lpfn As LongPtr
    lParam As LongPtr
    iImage As LongPtr
End Type
  
Const BIF_RETURNONLYFSDIRS = &H1
Const BIF_DONTGOBELOWDOMAIN = &H2
Const BIF_STATUSTEXT = &H4
Const BIF_RETURNFSANCESTORS = &H8
Const BIF_BROWSEFORCOMPUTER = &H1000
Const BIF_BROWSEFORPRINTER = &H2000
Const BIF_NEWDIALOGSTYLE = &H40

Private Declare PtrSafe Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" (ByVal pidl As LongPtr, ByVal pszPath As String) As LongPtr
Private Declare PtrSafe Function SHBrowseForFolder Lib "shell32.dll" Alias "SHBrowseForFolderA" (lpBrowseInfo As BROWSEINFO) As LongPtr
Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Public Function GetFolder(ByVal sTitle As String) As String
  
  
    Dim bInf As BROWSEINFO
    Dim retval As LongPtr
    Dim PathID As LongPtr
    Dim RetPath As String
    Dim Offset As Integer
      
    bInf.lpszTitle = sTitle
    bInf.ulFlags = BIF_NEWDIALOGSTYLE
    PathID = SHBrowseForFolder(bInf)
    RetPath = Space$(512)
      
    retval = SHGetPathFromIDList(ByVal PathID, ByVal RetPath)
      
    If retval Then
          
        Offset = InStr(RetPath, Chr$(0))
        GetFolder = Left$(RetPath, Offset - 1)
      
    End If
  
  
End Function

Private Sub GetSVG_Click()
    
    If Not IsNumeric(Val(fm_Face2SVG.Matl_Thickness.Value)) Then
        MsgBox "Material Thickness is not a number"
        Exit Sub
    End If
    If Not IsNumeric(Val(fm_Face2SVG.Matl_Offset.Value)) Then
        MsgBox "Material Offset is not a number"
        Exit Sub
    End If
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    Set swSelMgr = swModel.SelectionManager
    Set swSelData = swSelMgr.CreateSelectData
    
    If swSelMgr.GetSelectedObjectCount2(-1) = 0 Then
        MsgBox "Nothing Selected"
        Exit Sub
    End If
    If Not swSelMgr.GetSelectedObjectType3(1, -1) = swSelectType_e.swSelFACES Then
        MsgBox "Planer Face Not Selected"
        Exit Sub
    End If
    
    Set swFace = swSelMgr.GetSelectedObject6(1, -1)
    
    ' Process face
    Set Face_SVG = New FaceSVG
    Face_SVG.InitiateProperties swApp, swModel, swFace
    
    ' Get SVG
    Face_SVG.ProcessSVG
    
    ' Show SVG
    Me.SVG.Text = Face_SVG.PrintSVG
    
End Sub

Private Sub HyperLink_Click()
    Dim r As Long
    r = ShellExecute(0, "open", "https://www.linkedin.com/in/ethankinney/", "", "", 1)
End Sub

Private Sub Save_Path_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Save_Path.Value = GetFolder("Get Folder")
End Sub

Private Sub SaveSVG_Click()
    Dim fso     As Object
    Dim oFile   As Object
    Dim FPath   As String
    
    If Me.Save_Path.Value = "" Or Me.Save_Name.Value = "" Then
        MsgBox "Please set a save path and save name"
        Exit Sub
    End If
    FPath = Me.Save_Path.Value & "/" & Me.Save_Name.Value & ".svg"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set oFile = fso.CreateTextFile(FPath)
    oFile.WriteLine SVG.Value
    oFile.Close
    Set fso = Nothing
    Set oFile = Nothing
End Sub

Private Sub SVG_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    With SVG
        .SetFocus
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub UserForm_Initialize()
    Set swApp = Application.SldWorks
    'swapp.GetCurrentMacroPathFolder
End Sub
