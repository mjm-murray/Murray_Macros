Attribute VB_Name = "Tog_Construct1"
Option Explicit

Sub main()

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    Dim swLayerMgr As SldWorks.LayerMgr
    Dim swLayer As SldWorks.Layer
    Dim swAnnoLayer As SldWorks.Layer
    Dim newState As Boolean
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    ' Ensure a drawing is active
    If swModel Is Nothing Or swModel.GetType <> swDocDRAWING Then Exit Sub
    
    Set swDraw = swModel
    Set swLayerMgr = swDraw.GetLayerManager
    If swLayerMgr Is Nothing Then Exit Sub
    
    ' Get the CONSTRUCTION layer
    Set swLayer = swLayerMgr.GetLayer("CONSTRUCTION")
    If swLayer Is Nothing Then Exit Sub
    
    ' Get the ANNOTATION layer (optional)
    Set swAnnoLayer = swLayerMgr.GetLayer("ANNOTATION")
    
    ' Toggle visibility
    newState = Not CBool(swLayer.Visible)
    swLayer.Visible = newState
    
    ' Switch active layer using ModelDoc2 method
    If newState = True Then
        swModel.SetCurrentLayer "CONSTRUCTION"
    Else
        If Not swAnnoLayer Is Nothing Then
            swModel.SetCurrentLayer "ANNOTATION"
        End If
    End If
    
    ' Refresh
    swModel.GraphicsRedraw2
    swModel.ForceRebuild3 False

End Sub

