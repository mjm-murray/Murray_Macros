Attribute VB_Name = "Cut_w_Surface1"
' ******************************************************************************
' C:\Users\MikeMurray\AppData\Local\Temp\swx66896\Macro1.swb - macro recorded on 01/30/26 by MikeMurray
' ******************************************************************************
Dim swApp As Object

Dim Part As Object
Dim boolstatus As Boolean
Dim longstatus As Long, longwarnings As Long

Sub main()

Set swApp = Application.SldWorks

Set Part = swApp.ActiveDoc
Dim COSMOSWORKSObj As Object
Dim CWAddinCallBackObj As Object
Dim StudyManagerObj As Object
Dim ActiveDocObj As Object
Set CWAddinCallBackObj = swApp.GetAddInObject("CosmosWorks.CosmosWorks")
Set COSMOSWORKSObj = CWAddinCallBackObj.COSMOSWORKS
Dim myModelView As Object
Set myModelView = Part.ActiveView
myModelView.FrameState = swWindowState_e.swWindowMaximized
boolstatus = Part.Extension.SelectByID2("", "FACE", 1.8713492607958E-03, 0.194181003628181, 6.50000000000048E-02, True, 0, Nothing, 0)
Dim myRefPlane As Object
Set myRefPlane = Part.FeatureManager.InsertRefPlane(4, 0, 0, 0, 0, 0)
Part.ClearSelection2 True
boolstatus = Part.Extension.SelectByID2("", "FACE", 1.8713492607958E-03, 0.194181003628181, 6.50000000000048E-02, False, 0, Nothing, 0)
Part.ClearSelection2 True

' Zoom In/Out (MouseWheel)
Dim swModelView As Object
Set swModelView = Part.ActiveView
swModelView.Scale2 = 0.62705952676667
Dim swTranslation() As Double
ReDim swTranslation(0 To 2) As Double
swTranslation(0) = 7.93000548629507E-03
swTranslation(1) = -8.65852590317054E-02
swTranslation(2) = -3.29413836402803E-02
Dim swTranslationVar As Variant
swTranslationVar = swTranslation
Dim swMathUtils As Object
Set swMathUtils = swApp.GetMathUtility()
Dim swTranslationVector As MathVector
Set swTranslationVector = swMathUtils.CreateVector((swTranslationVar))
swModelView.Translation3 = swTranslationVector

' Zoom In/Out (MouseWheel)
Set swModelView = Part.ActiveView
swModelView.Scale2 = 0.522549605638892
ReDim swTranslation(0 To 2) As Double
swTranslation(0) = 1.35617369662788E-02
swTranslation(1) = -7.21543825264211E-02
swTranslation(2) = -2.74511530335669E-02
swTranslationVar = swTranslation
Set swMathUtils = swApp.GetMathUtility()
Set swTranslationVector = swMathUtils.CreateVector((swTranslationVar))
swModelView.Translation3 = swTranslationVector

' Zoom In/Out (MouseWheel)
Set swModelView = Part.ActiveView
swModelView.Scale2 = 0.435458004699076
ReDim swTranslation(0 To 2) As Double
swTranslation(0) = 1.82548465329318E-02
swTranslation(1) = -0.060128652105351
swTranslation(2) = -2.28759608613057E-02
swTranslationVar = swTranslation
Set swMathUtils = swApp.GetMathUtility()
Set swTranslationVector = swMathUtils.CreateVector((swTranslationVar))
swModelView.Translation3 = swTranslationVector

' Zoom In/Out (MouseWheel)
Set swModelView = Part.ActiveView
swModelView.Scale2 = 0.362881670582564
ReDim swTranslation(0 To 2) As Double
swTranslation(0) = 2.21657711718094E-02
swTranslation(1) = -5.01072100877925E-02
swTranslation(2) = -1.90633007177548E-02
swTranslationVar = swTranslation
Set swMathUtils = swApp.GetMathUtility()
Set swTranslationVector = swMathUtils.CreateVector((swTranslationVar))
swModelView.Translation3 = swTranslationVector
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0.010623743273009, -0.178407064496818
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -2.97345107494697E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -2.60176969057859E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, -2.23008830621022E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -2.97345107494697E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -1.85840692184185E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -1.85840692184185E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -1.85840692184185E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -1.85840692184185E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, -1.85840692184185E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -3.34513245931534E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -1.48672553747348E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, -3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -5.31187163650449E-03, -3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -5.31187163650449E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -0.021247486546018, 3.71681384368371E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -8.85311939417416E-03, 1.48672553747348E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -0.010623743273009, 2.23008830621022E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -5.31187163650449E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -0.010623743273009, 2.23008830621022E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -0.010623743273009, 1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -8.85311939417416E-03, 1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -5.31187163650449E-03, 1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 1.48672553747348E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 1.48672553747348E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, 1.48672553747348E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-02, 3.71681384368371E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 7.08249551533932E-03, 1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0.010623743273009, 2.23008830621022E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, 1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 8.85311939417416E-03, 2.97345107494697E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 7.08249551533932E-03, 2.23008830621022E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, 0

' Roll View
Set swModelView = Part.ActiveView
swModelView.RollBy 0
Part.InsertCutSurface True, 0
Part.ClearSelection2 True
boolstatus = Part.Extension.SketchBoxSelect("0.000000", "0.000000", "0.000000", "0.000000", "0.000000", "0.000000")
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0.031871229819027, -0.215575202933655
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 2.65593581825225E-02, -0.185840692184185
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 2.30181104248528E-02, -0.156106181434716
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0.031871229819027, -0.215575202933655
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.59356149095135E-02, -0.159822995278399
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -5.94690214989393E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, -1.85840692184185E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, -1.11504415310511E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -7.08249551533932E-03, -3.34513245931534E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -7.08249551533932E-03, -4.46017661242045E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -0.010623743273009, -6.69026491863067E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -5.31187163650449E-03, -2.60176969057859E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -3.54124775766966E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 0
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -8.85311939417416E-03, 3.71681384368371E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 7.43362768736742E-03
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter -1.77062387883483E-03, 1.48672553747348E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 2.60176969057859E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, 4.08849522805208E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.59356149095135E-02, 4.46017661242045E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0.010623743273009, 3.71681384368371E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 7.08249551533932E-03, 4.08849522805208E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 3.54124775766966E-03, 2.23008830621022E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, 1.85840692184185E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, 0.063185835342623
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 4.08849522805208E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 1.77062387883483E-03, 8.54867184047253E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 4.83185799678882E-02
Set myModelView = Part.ActiveView
myModelView.RotateAboutCenter 0, 1.48672553747348E-02

' Roll View
Set swModelView = Part.ActiveView
swModelView.RollBy 0
Set StudyManagerObj = Nothing
Set ActiveDocObj = Nothing
Set CWAddinCallBackObj = Nothing
Set COSMOSWORKSObj = Nothing
End Sub
