Attribute VB_Name = "add_wm_block1"
' ******************************************************************************
' C:\Users\MikeMurray\AppData\Local\Temp\swx38668\Macro1.swb - macro recorded on 12/08/25 by MikeMurray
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
Dim myBlockDefinition As Object
Set myBlockDefinition = Part.SketchManager.MakeSketchBlockFromFile(Nothing, "C:\Nevados Vault\Templates\Design Library\Blocks\prototype watermark note.SLDBLK", False, 1, 0)
End Sub
