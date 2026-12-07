Attribute VB_Name = "dynamic_highliight1"
Option Explicit

Sub main()

    Dim swApp As SldWorks.SldWorks
    Dim curState As Boolean
    Dim newState As Boolean

    Set swApp = Application.SldWorks

    ' Read current state of Dynamic highlight from graphics view
    curState = swApp.GetUserPreferenceToggle( _
                    swUserPreferenceToggle_e.swEdgesDynamicHighlight)

    ' Toggle
    newState = Not curState

    ' Dynamic highlight from graphics view
    swApp.SetUserPreferenceToggle _
        swUserPreferenceToggle_e.swEdgesDynamicHighlight, newState

    ' Dynamic highlight in FeatureManager tree
    swApp.SetUserPreferenceToggle _
        swUserPreferenceToggle_e.swFeatureManagerDynamicHighlight, newState

    ' Feedback
    If newState Then
        swApp.SendMsgToUser2 "Dynamic Highlight: ON", swMbInformation, swMbOk
    Else
        swApp.SendMsgToUser2 "Dynamic Highlight: OFF", swMbInformation, swMbOk
    End If

End Sub


