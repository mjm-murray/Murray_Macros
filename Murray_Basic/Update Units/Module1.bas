Attribute VB_Name = "Module1"
Option Explicit

Sub main()

    Dim swApp   As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swExt   As SldWorks.ModelDocExtension

    Dim ok As Boolean
    Dim allOk As Boolean
    allOk = True

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open a part/assembly/drawing first."
        Exit Sub
    End If

    Set swExt = swModel.Extension

    Debug.Print "---- Setting document units ----"

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitSystem, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            swUnitSystem_e.swUnitSystem_Custom)
    Debug.Print "swUnitSystem Custom:", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsLinear, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            swLengthUnit_e.swMM)
    Debug.Print "swUnitsLinear (mm):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsLinearDecimalPlaces, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            2)
    Debug.Print "swUnitsLinearDecimalPlaces (2):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsDualLinear, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            swLengthUnit_e.swINCHES)
    Debug.Print "swUnitsDualLinear (in):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsDualLinearDecimalPlaces, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            3)
    Debug.Print "swUnitsDualLinearDecimalPlaces (3):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsMassPropLength, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            swLengthUnit_e.swMM)
    Debug.Print "swUnitsMassPropLength (mm):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsMassPropMass, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            swUnitsMassPropMass_e.swUnitsMassPropMass_Kilograms)
    Debug.Print "swUnitsMassPropMass (kg):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsMassPropDecimalPlaces, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            2)
    Debug.Print "swUnitsMassPropDecimalPlaces (3):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsMassPropVolume, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            swUnitsMassPropVolume_e.swUnitsMassPropVolume_Millimeters3)
    Debug.Print "swUnitsMassPropVolume (mm^3):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsForce, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            swUnitsForce_e.swUnitsForce_Newtons)
    Debug.Print "swUnitsForce (N):", ok: allOk = allOk And ok

    ok = swExt.SetUserPreferenceInteger( _
            swUserPreferenceIntegerValue_e.swUnitsForceDecimalPlaces, _
            swUserPreferenceOption_e.swDetailingNoOptionSpecified, _
            2)
    Debug.Print "swUnitsForceDecimalPlaces (2):", ok: allOk = allOk And ok

    swModel.ForceRebuild3 True
    swModel.GraphicsRedraw2

    Debug.Print "---- Forcing existing display dimensions to Use Document Units ----"
    ForceAllDisplayDimsUseDocUnits swModel

    swModel.ForceRebuild3 True
    swModel.GraphicsRedraw2

    If allOk Then
        MsgBox "Document units set to mmkgs" & vbCrLf & _
               "Check Document Properties --> Units for results.", vbInformation
    Else
        MsgBox "Done, but at least one SetUserPreferenceInteger returned False." & vbCrLf & _
               "Check Immediate Window (Ctrl+G) to see which preference failed.", vbExclamation
    End If

End Sub



Private Sub ForceAllDisplayDimsUseDocUnits(ByVal swModel As SldWorks.ModelDoc2)

    Dim swAnn As SldWorks.Annotation
    Dim swDispDimObj As Object   ' late-bound: avoids compile-time signature mismatches
    Dim cntTotal As Long, cntOk As Long, cntFail As Long

    Set swAnn = swModel.GetFirstAnnotation2

    Do While Not swAnn Is Nothing

        If swAnn.GetType = swAnnotationType_e.swDisplayDimension Then

            Set swDispDimObj = swAnn.GetSpecificAnnotation
            cntTotal = cntTotal + 1

            If Not swDispDimObj Is Nothing Then
                If TrySetUnits2UseDoc(swDispDimObj) Then
                    cntOk = cntOk + 1
                Else
                    cntFail = cntFail + 1
                End If
            Else
                cntFail = cntFail + 1
            End If

        End If

        Set swAnn = swAnn.GetNext3
    Loop

    Debug.Print "Display dims found:", cntTotal, "UseDoc set OK:", cntOk, "Failed:", cntFail

End Sub


Private Function TrySetUnits2UseDoc(ByVal dispDim As Object) As Boolean
    ' Tries common SetUnits2 signatures across SOLIDWORKS versions.
    ' Returns True if any call succeeds.

    On Error GoTo FailHard

    ' Try 5-arg signature (common in many VBA tlbs)
    On Error Resume Next
    Err.Clear
    CallByName dispDim, "SetUnits2", VbMethod, True, 0, 0, 0, 0
    If Err.Number = 0 Then
        TrySetUnits2UseDoc = True
        Exit Function
    End If

    ' Try 9-arg signature (seen in some interops)
    Err.Clear
    CallByName dispDim, "SetUnits2", VbMethod, True, 0, 0, 0, 0, 0, False, 0, 0
    If Err.Number = 0 Then
        TrySetUnits2UseDoc = True
        Exit Function
    End If

    ' If neither worked
    TrySetUnits2UseDoc = False
    Exit Function

FailHard:
    TrySetUnits2UseDoc = False
End Function


