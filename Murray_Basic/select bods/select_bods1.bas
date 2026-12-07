Attribute VB_Name = "select_bods1"
'-------------------------------------------
' Toggle Solid Bodies Selection Filter
'-------------------------------------------
Option Explicit

Dim swApp   As SldWorks.SldWorks

Sub main()

    Dim swModel        As SldWorks.ModelDoc2
    Dim vCurrent       As Variant
    Dim vNew(0)        As Long
    Dim i              As Long
    Dim applyFilter    As Boolean
    Dim hasSolidOnly   As Boolean
    Dim filterCount    As Long
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "No active document.", vbExclamation, "Toggle Solid Body Filter"
        Exit Sub
    End If
    
    ' Is a selection filter currently being applied?
    applyFilter = swApp.GetApplySelectionFilter
    
    ' Get current selection filters (array of swSelectType_e values)
    vCurrent = swApp.GetSelectionFilters
    
    ' Determine how many filters are currently stored
    filterCount = 0
    If Not IsEmpty(vCurrent) Then
        On Error Resume Next
        filterCount = UBound(vCurrent) - LBound(vCurrent) + 1
        On Error GoTo 0
    End If
    
    ' Check if the only active filter is Solid Bodies
    hasSolidOnly = False
    If filterCount > 0 Then
        Dim otherFilterFound As Boolean
        otherFilterFound = False
        
        For i = LBound(vCurrent) To UBound(vCurrent)
            If vCurrent(i) = swSelectType_e.swSelSOLIDBODIES Then
                hasSolidOnly = True
            ElseIf vCurrent(i) <> 0 Then
                otherFilterFound = True
            End If
        Next i
        
        ' Only Solid Bodies is in the list if:
        '  - we found it,
        '  - and no other filters were found,
        '  - and it's currently applied
        If applyFilter And hasSolidOnly And (otherFilterFound = False) Then
            ' Turn selection filter off completely
            swApp.SetApplySelectionFilter False
            Exit Sub
        End If
    End If
    
    ' Otherwise, turn ON selection filter and set it to Solid Bodies only
    
    ' 1) Clear all existing filters
    vCurrent = swApp.GetSelectionFilters
    If Not IsEmpty(vCurrent) Then
        swApp.SetSelectionFilters vCurrent, False
    End If
    
    ' 2) Enable Solid Bodies filter
    vNew(0) = swSelectType_e.swSelSOLIDBODIES
    swApp.SetSelectionFilters vNew, True
    
    ' 3) Make the selection filter active
    swApp.SetApplySelectionFilter True

End Sub

