Attribute VB_Name = "Module1"
Dim swApp As Object
Dim swModel As Object

Sub main()
    Set swApp = Application.SldWorks
    
    Dim runAll As VbMsgBoxResult
    Dim runSpecific As VbMsgBoxResult
    
    ' Define Macro Paths
    Dim macro1Path As String: macro1Path = "C:\Nevados Vault\Templates\Macros\Update Units.swp"
    Dim macro2Path As String: macro2Path = "C:\Nevados Vault\Templates\Macros\Replace Format.swp"
    Dim macro3Path As String: macro3Path = "C:\Nevados Vault\Templates\Macros\Update Drafting Std.swp"

    ' Ask the user if they want to run everything
    runAll = MsgBox("Run all updates automatically?", vbYesNo + vbQuestion, "Batch Update")

    If runAll = vbYes Then
        ' Execute All
        swApp.RunMacro macro1Path, "Module1", "main"
        swApp.RunMacro macro2Path, "Module1", "main"
        swApp.RunMacro macro3Path, "Module1", "main"
        MsgBox "All updates completed!", vbInformation
    Else
        ' Individual Prompts
        If MsgBox("Update the drawing units?", vbYesNo + vbQuestion) = vbYes Then
            swApp.RunMacro macro1Path, "Module1", "main"
        End If
        
        If MsgBox("Replace drawing format?", vbYesNo + vbQuestion) = vbYes Then
            swApp.RunMacro macro2Path, "Module1", "main"
        End If
        
        If MsgBox("Update drafting standard?", vbYesNo + vbQuestion) = vbYes Then
            swApp.RunMacro macro3Path, "Module1", "main"
        End If
        
        MsgBox "Selected updates completed.", vbInformation
    End If

End Sub
