Attribute VB_Name = "misp1"
'--------------------------------------------
' Toggle Midpoint Selection Filter (VBA)
'--------------------------------------------
Option Explicit

Dim swApp As SldWorks.SldWorks

Sub main()

    On Error GoTo EH

    Set swApp = Application.SldWorks
    If swApp Is Nothing Then Exit Sub

    Dim swModel As SldWorks.ModelDoc2
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open a SOLIDWORKS document first (part/assembly/drawing).", vbExclamation, "Toggle Midpoint Filter"
        Exit Sub
    End If

    Const MIDPOINT_FILTER As Long = swSelectType_e.swSelMIDPOINTS

    Dim applyNow As Boolean
    applyNow = swApp.GetApplySelectionFilter()

    'Active filters (Variant array of longs) - may be Empty
    Dim activeFilters As Variant
    activeFilters = swApp.GetSelectionFilters()

    Dim isMidOnly As Boolean
    isMidOnly = IsOnlyThisFilterActive(applyNow, activeFilters, MIDPOINT_FILTER)

    If isMidOnly Then
        'Already in midpoint-only mode -> turn filtering OFF
        swApp.SetSelectionFilter MIDPOINT_FILTER, False
        swApp.SetApplySelectionFilter False
        Exit Sub
    End If

    'Otherwise: clear all current filters, enable midpoint filter, and turn filtering ON
    If IsArray(activeFilters) Then
        swApp.SetSelectionFilters activeFilters, False
    End If

    swApp.SetSelectionFilter MIDPOINT_FILTER, True
    swApp.SetApplySelectionFilter True

    Exit Sub

EH:
    MsgBox "Macro error: " & Err.Description, vbCritical, "Toggle Midpoint Filter"

End Sub

Private Function IsOnlyThisFilterActive(ByVal applyNow As Boolean, _
                                        ByVal activeFilters As Variant, _
                                        ByVal targetFilter As Long) As Boolean
    IsOnlyThisFilterActive = False

    If Not applyNow Then Exit Function
    If Not IsArray(activeFilters) Then Exit Function

    Dim lb As Long, ub As Long
    lb = LBound(activeFilters)
    ub = UBound(activeFilters)

    If ub <> lb Then Exit Function 'more than 1 filter active

    If CLng(activeFilters(lb)) = targetFilter Then
        IsOnlyThisFilterActive = True
    End If
End Function


