Attribute VB_Name = "hide_guide1"
Option Explicit

Sub main()

    Dim swApp      As SldWorks.SldWorks
    Dim swModel    As SldWorks.ModelDoc2
    Dim swLayerMgr As SldWorks.LayerMgr
    Dim swLayer    As SldWorks.Layer
    Dim targetLayers As Variant
    Dim i As Integer

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active document.", vbExclamation
        Exit Sub
    End If

    If swModel.GetType <> swDocDRAWING Then
        MsgBox "This macro must be run on a drawing.", vbExclamation
        Exit Sub
    End If

    Set swLayerMgr = swModel.GetLayerManager

    ' Layers to toggle
    targetLayers = Array("guide", "checklist")

    For i = LBound(targetLayers) To UBound(targetLayers)

        ' Get layer by name
        Set swLayer = swLayerMgr.GetLayer(targetLayers(i))

        If Not swLayer Is Nothing Then
            ' TOGGLE visibility: if visible -> hide, if hidden -> show
            swLayer.Visible = Not swLayer.Visible
        End If

        Set swLayer = Nothing

    Next i

    swModel.GraphicsRedraw2

End Sub

