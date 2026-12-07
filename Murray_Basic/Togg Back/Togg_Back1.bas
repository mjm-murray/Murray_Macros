Attribute VB_Name = "Togg_Back1"
' ******************************************************************************
' Toggle viewport background: Gradient -> White -> Pink -> Gradient
'
' Notes:
' - Plain uses the "Viewport Background" color (System Options > Colors).
' - If a Scene/Image background is active, the appearance may not change.
' - Pink = RGB(255, 227, 254)
' ******************************************************************************
Option Explicit

Dim swApp   As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2

Sub main()

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active document."
        Exit Sub
    End If

    Const WHITE_COLOR As Long = 16777215    ' RGB(255, 255, 255)
    Const PINK_COLOR  As Long = 16704511    ' RGB(255, 227, 254)

    Dim bgState As Long
    bgState = swApp.GetUserPreferenceIntegerValue( _
              swUserPreferenceIntegerValue_e.swColorsBackgroundAppearance)

    Dim currentColor As Long

    If bgState = swColorsBackgroundAppearance_e.swColorsBackgroundAppearance_Gradient Then
        ' Gradient -> Plain White
        swApp.SetUserPreferenceIntegerValue _
            swUserPreferenceIntegerValue_e.swSystemColorsViewportBackground, WHITE_COLOR
        swApp.SetUserPreferenceIntegerValue _
            swUserPreferenceIntegerValue_e.swColorsBackgroundAppearance, _
            swColorsBackgroundAppearance_e.swColorsBackgroundAppearance_Plain

    ElseIf bgState = swColorsBackgroundAppearance_e.swColorsBackgroundAppearance_Plain Then
        currentColor = swApp.GetUserPreferenceIntegerValue( _
                       swUserPreferenceIntegerValue_e.swSystemColorsViewportBackground)

        If currentColor = PINK_COLOR Then
            ' Pink -> Gradient (and restore white for next cycle)
            swApp.SetUserPreferenceIntegerValue _
                swUserPreferenceIntegerValue_e.swSystemColorsViewportBackground, WHITE_COLOR
            swApp.SetUserPreferenceIntegerValue _
                swUserPreferenceIntegerValue_e.swColorsBackgroundAppearance, _
                swColorsBackgroundAppearance_e.swColorsBackgroundAppearance_Gradient
        Else
            ' White (or any other color) -> Pink
            swApp.SetUserPreferenceIntegerValue _
                swUserPreferenceIntegerValue_e.swSystemColorsViewportBackground, PINK_COLOR
        End If

    Else
        ' Unexpected state (e.g., image/scene background) — do nothing
        Exit Sub
    End If

    ' Refresh
    swModel.ForceRebuild3 True

End Sub

