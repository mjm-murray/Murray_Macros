Attribute VB_Name = "Mate_Origin1"
' MateToOrigin Macro
' Select a component in an assembly, then run this macro.
' It adds three coincident mates: Front-to-Front, Top-to-Top, Right-to-Right.

Dim swApp As Object
Dim swModel As Object
Dim swAssy As Object

Sub main()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active document.", vbExclamation
        Exit Sub
    End If

    If swModel.GetType <> 2 Then  ' swDocASSEMBLY = 2
        MsgBox "Active document must be an assembly.", vbExclamation
        Exit Sub
    End If

    Set swAssy = swModel

    Dim swSelMgr As Object
    Set swSelMgr = swModel.SelectionManager

    If swSelMgr.GetSelectedObjectCount2(-1) = 0 Then
        MsgBox "Please select a component first.", vbExclamation
        Exit Sub
    End If

    Dim swComp As Object
    Set swComp = swSelMgr.GetSelectedObjectsComponent4(1, -1)

    If swComp Is Nothing Then
        MsgBox "Could not get component from selection." & vbCrLf & _
               "Please click on a part in the assembly.", vbExclamation
        Exit Sub
    End If

    Dim compName As String
    compName = swComp.Name2  ' e.g. "Part1-1"

    Dim assyName As String
    assyName = swModel.GetTitle
    ' Strip " *" modified indicator if present
    If Right(assyName, 2) = " *" Then
        assyName = Left(assyName, Len(assyName) - 2)
    End If
    ' Strip file extension if present
    If InStr(assyName, ".") > 0 Then
        assyName = Left(assyName, InStrRev(assyName, ".") - 1)
    End If

    swModel.ClearSelection2 True

    Dim failCount As Long
    failCount = 0

    ' --- Front Plane to Front Plane ---
    If Not AddPlaneMate("Front Plane", compName, assyName) Then
        failCount = failCount + 1
    End If

    ' --- Top Plane to Top Plane ---
    If Not AddPlaneMate("Top Plane", compName, assyName) Then
        failCount = failCount + 1
    End If

    ' --- Right Plane to Right Plane ---
    If Not AddPlaneMate("Right Plane", compName, assyName) Then
        failCount = failCount + 1
    End If

    swModel.EditRebuild3
    swModel.ClearSelection2 True

    If failCount = 0 Then
        MsgBox "All 3 plane mates added successfully!", vbInformation
    Else
        MsgBox failCount & " of 3 mates failed." & vbCrLf & _
               "Check the FeatureManager for details.", vbWarning
    End If
End Sub


Function AddPlaneMate(planeName As String, compName As String, assyName As String) As Boolean
    Dim swExt As Object
    Set swExt = swModel.Extension

    swModel.ClearSelection2 True

    ' Select the assembly's plane
    Dim bRet As Boolean
    bRet = swExt.SelectByID2(planeName, "PLANE", 0, 0, 0, False, 1, Nothing, 0)
    If Not bRet Then
        MsgBox "Failed to select assembly's " & planeName, vbExclamation
        AddPlaneMate = False
        Exit Function
    End If

    ' Select the component's matching plane (append to selection)
    bRet = swExt.SelectByID2( _
        planeName & "@" & compName & "@" & assyName, _
        "PLANE", 0, 0, 0, True, 1, Nothing, 0)
    If Not bRet Then
        MsgBox "Failed to select " & planeName & " on " & compName, vbExclamation
        AddPlaneMate = False
        Exit Function
    End If

    ' Add coincident mate, aligned (normals same direction)
    ' swMateCOINCIDENT = 0, swMateAlignALIGNED = 0
    Dim errorCode As Long
    Dim swMate As Object
    Set swMate = swAssy.AddMate5( _
        0, 0, False, _
        0, 0, 0, _
        0, 0, _
        0, 0, 0, _
        False, False, 0, errorCode)

    swModel.ClearSelection2 True

    If swMate Is Nothing Then
        AddPlaneMate = False
    Else
        AddPlaneMate = True
    End If
End Function


