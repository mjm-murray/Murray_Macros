Attribute VB_Name = "shortcut1"
Option Explicit

' Make sure you have a reference to:
' SolidWorks <version> Type Library

Sub main()

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim filePath As String
    Dim fileName As String
    Dim baseName As String
    Dim desktop As String
    Dim shortcutPath As String
    Dim wsh As Object
    Dim shortcut As Object
    
    Dim desc As String
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    ' Check if a file is open
    If swModel Is Nothing Then
        MsgBox "No active file open.", vbExclamation
        Exit Sub
    End If
    
    ' Get full file path
    filePath = swModel.GetPathName
    If filePath = "" Then
        MsgBox "File has not been saved yet.", vbExclamation
        Exit Sub
    End If
    
    ' Get file name from path
    fileName = Mid$(filePath, InStrRev(filePath, "\") + 1)
    
    ' Strip extension for base name
    If InStrRev(fileName, ".") > 0 Then
        baseName = Left$(fileName, InStrRev(fileName, ".") - 1)
    Else
        baseName = fileName
    End If
    
    ' Get Description property (custom or configuration specific)
    desc = GetDescriptionProperty(swModel)
    
    ' Path to Windows desktop
    desktop = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    
    Dim shortcutFileName As String
    
    If desc <> "" Then
        shortcutFileName = SanitizeFileName(baseName & " - " & desc) & ".lnk"
    Else
        ' Fallback: just use the original file name (no description)
        shortcutFileName = SanitizeFileName(fileName) & ".lnk"
    End If
    
    shortcutPath = desktop & "\" & shortcutFileName
    
    ' Create the shortcut
    Set wsh = CreateObject("WScript.Shell")
    Set shortcut = wsh.CreateShortcut(shortcutPath)
    
    shortcut.TargetPath = filePath                      ' actual file path
    shortcut.WorkingDirectory = Left(filePath, InStrRev(filePath, "\") - 1)
    shortcut.IconLocation = filePath                    ' use file’s icon
    shortcut.Save
    
    MsgBox "Shortcut created on desktop:" & vbCrLf & shortcutPath, vbInformation

End Sub

' ==========================
' Helper: Get Description
' ==========================
Private Function GetDescriptionProperty(swModel As SldWorks.ModelDoc2) As String
    
    Dim swExt As SldWorks.ModelDocExtension
    Dim swCustProp As SldWorks.CustomPropertyManager
    Dim res As Long
    Dim valOut As String
    
    Set swExt = swModel.Extension
    
    ' 1) Try file-level custom property "Description"
    Set swCustProp = swExt.CustomPropertyManager("")
    res = swCustProp.Get2("Description", valOut)
    If res <> 0 And Trim$(valOut) <> "" Then
        GetDescriptionProperty = ResolvePropertyValue(valOut, swModel)
        Exit Function
    End If
    
    ' 2) Try active configuration custom property "Description"
    Dim cfgName As String
    cfgName = swModel.ConfigurationManager.ActiveConfiguration.Name
    Set swCustProp = swExt.CustomPropertyManager(cfgName)
    res = swCustProp.Get2("Description", valOut)
    If res <> 0 And Trim$(valOut) <> "" Then
        GetDescriptionProperty = ResolvePropertyValue(valOut, swModel)
        Exit Function
    End If
    
    ' If not found, return empty string
    GetDescriptionProperty = ""
    
End Function

' ==========================
' Helper: Resolve $PRP links
' ==========================
Private Function ResolvePropertyValue(valIn As String, swModel As SldWorks.ModelDoc2) As String
    ' Handles values like = $PRP:"SomeOtherProp"
    Dim resolved As String
    resolved = swModel.Extension.CustomPropertyManager("").ResolveText(valIn)
    If resolved <> "" Then
        ResolvePropertyValue = resolved
    Else
        ResolvePropertyValue = valIn
    End If
End Function

' ==========================
' Helper: Make valid filename
' ==========================
Private Function SanitizeFileName(strName As String) As String
    Dim invalidChars As Variant
    Dim i As Long
    
    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    
    For i = 0 To UBound(invalidChars)
        strName = Replace(strName, invalidChars(i), "_")
    Next i
    
    ' Trim spaces at ends
    strName = Trim$(strName)
    
    SanitizeFileName = strName
End Function

