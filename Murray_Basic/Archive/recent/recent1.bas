Attribute VB_Name = "recent1"
' ******************************************************************************
' C:\Users\MikeMurray\AppData\Local\Temp\swx52004\Macro1.swb - macro recorded on 11/06/25 by MikeMurray
' ******************************************************************************
Dim swApp As Object

Dim Part As Object
Dim boolstatus As Boolean
Dim longstatus As Long, longwarnings As Long

Sub main()

Set swApp = Application.SldWorks

Set Part = swApp.ActiveDoc
Dim myModelView As Object
Set myModelView = Part.ActiveView
myModelView.FrameState = swWindowState_e.swWindowMaximized
End Sub
