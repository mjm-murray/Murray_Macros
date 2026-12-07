Attribute VB_Name = "FaceVectors"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Dim swApp               As SldWorks.SldWorks
Dim swModel             As ModelDoc2
Dim swFace              As Face2

Dim MathUtility         As MathUtility
Dim NormalVector        As MathVector
Dim UpVector            As MathVector
Dim RightVector         As MathVector

Dim NormalVectorPt      As MathPoint
Dim vFaceNorm           As Variant
Dim i                   As Long
Dim j                   As Long
Dim BoolStatus          As Boolean

Public Sub InitiateProperties(App As SldWorks.SldWorks, Model As ModelDoc2, Face As Face2)
    Set swApp = App
    Set swModel = Model
    Set swFace = Face
    Set MathUtility = swApp.GetMathUtility
    
    vFaceNorm = swFace.Normal

    Set NormalVector = MathUtility.CreateVector(vFaceNorm)
    Set NormalVectorPt = NormalVector.ConvertToPoint
    PrintPoint "Normal", NormalVectorPt.ArrayData
    
    GetOtherVectors NormalVector, UpVector, RightVector
End Sub

Public Function GetNormal() As Variant
    GetNormal = NormalVector.ArrayData
End Function


Public Function ComputeNormalComponent(VectorPoints As Variant) As Double
    Dim TmpVector As MathVector
    Set TmpVector = MathUtility.CreateVector(VectorPoints)
    
    Dim ProjectionLength As Double
    ProjectionLength = TmpVector.Dot(NormalVector)
    
    ComputeNormalComponent = ProjectionLength
    
End Function

Public Function CalcArcSweepFlag(CenterPt As Variant, StartParams As Variant) As Integer
    Dim Vector_Tangent  As MathVector
    Dim Vector_Center   As MathVector
    Dim Vector_Normal   As MathVector
    Dim Vector_Cross    As MathVector
    Dim DotProduct      As Double
    Dim TmpV            As Variant
    Dim TmpArray(2)     As Double
    
    TmpArray(0) = StartParams(3)
    TmpArray(1) = StartParams(4)
    TmpArray(2) = StartParams(5)
    Set Vector_Tangent = MathUtility.CreateVector(TmpArray)
    Set Vector_Tangent = Vector_Tangent.Normalise

    TmpArray(0) = CenterPt(0) - StartParams(0)
    TmpArray(1) = CenterPt(1) - StartParams(1)
    TmpArray(2) = CenterPt(2) - StartParams(2)
    Set Vector_Center = MathUtility.CreateVector(TmpArray)
    Set Vector_Center = Vector_Center.Normalise

    Set Vector_Cross = Vector_Tangent.Cross(Vector_Center)
    Set Vector_Cross = Vector_Cross.Normalise

    DotProduct = Vector_Cross.Dot(NormalVector)
    
    CalcArcSweepFlag = IIf(DotProduct < 0, 0, 1)

End Function

Public Function ToLocalCoords(P1 As Variant) As Variant
    Dim OriginPt(2) As Double ' Origin
    Dim PrOrigin As MathPoint
    Dim PrOriginPt As Variant
    Dim TmpPt(2) As Double
    Dim TmpVector As MathVector
    Dim Point2D(1) As Double
    
    'OriginPt(0) = 0: OriginPt(1) = 0: OriginPt(2) = 0
    'PrOriginPt = swFace.GetClosestPointOn(0, 0, 0)

    Dim swSurface As Surface
    Set swSurface = swFace.GetSurface
    PrOriginPt = swSurface.GetClosestPointOn(0, 0, 0)

    
'    Set PrOrigin = swFace.GetProjectedPointOn(MathUtility.CreatePoint(OriginPt), NormalVector)
'    If PrOrigin Is Nothing Then
'        Dim RevNormal As Variant
'        RevNormal = NormalVector.ArrayData
'        RevNormal(0) = RevNormal(0) * -1
'        RevNormal(1) = RevNormal(1) * -1
'        RevNormal(2) = RevNormal(2) * -1
'        Dim RevNormalVector As MathVector
'        Set RevNormalVector = MathUtility.CreateVector(RevNormal)
'        Set PrOrigin = swFace.GetProjectedPointOn(MathUtility.CreatePoint(OriginPt), RevNormalVector)
'
'    End If
'    PrOriginPt = PrOrigin.ArrayData
    
    TmpPt(0) = P1(0) - PrOriginPt(0)
    TmpPt(1) = P1(1) - PrOriginPt(1)
    TmpPt(2) = P1(2) - PrOriginPt(2)
    Set TmpVector = MathUtility.CreateVector(TmpPt)
    
    Point2D(0) = RightVector.Dot(TmpVector)
    Point2D(1) = UpVector.Dot(TmpVector)
    
    ToLocalCoords = Point2D
End Function

Private Sub GetOtherVectors(NormalVector As MathVector, ByRef UpVector As MathVector, ByRef RightVector As MathVector)
    
    Dim TmpPtArr(2)     As Double
    Dim TmpVector       As MathVector
    Dim UpVectorPtData  As Variant
    Dim RightVectorPtData  As Variant
    
    ' Test Against Right Plane First
    TmpPtArr(0) = 0: TmpPtArr(1) = 0: TmpPtArr(2) = 1
    Set TmpVector = MathUtility.CreateVector(TmpPtArr)
    DoVectorStuff NormalVector, TmpVector, UpVector, UpVectorPtData
    
    If Round(Abs(UpVectorPtData(0)), 8) <= Round(Abs(UpVectorPtData(1)), 8) And Not (Round(Abs(UpVectorPtData(0)), 8) = 0 And Round(Abs(UpVectorPtData(1)), 8) = 0) Then
        If UpVectorPtData(1) < 0 Then
            TmpPtArr(0) = 0: TmpPtArr(1) = 0: TmpPtArr(2) = -1
            Set TmpVector = MathUtility.CreateVector(TmpPtArr)
            DoVectorStuff NormalVector, TmpVector, UpVector, UpVectorPtData
        End If
        
    Else
        TmpPtArr(0) = 1: TmpPtArr(1) = 0: TmpPtArr(2) = 0
        Set TmpVector = MathUtility.CreateVector(TmpPtArr)
        DoVectorStuff NormalVector, TmpVector, UpVector, UpVectorPtData
        If UpVectorPtData(1) < 0 And Abs(UpVectorPtData(1)) > Abs(UpVectorPtData(2)) Then
            TmpPtArr(0) = -1: TmpPtArr(1) = 0: TmpPtArr(2) = 0
            Set TmpVector = MathUtility.CreateVector(TmpPtArr)
            DoVectorStuff NormalVector, TmpVector, UpVector, UpVectorPtData
        End If
    End If
    
    DoVectorStuff UpVector, NormalVector, RightVector, RightVectorPtData
    
    PrintPoint "Up Vector", UpVectorPtData
    PrintPoint "Right Vector", RightVectorPtData
    
End Sub

Private Sub DoVectorStuff(Vector1 As MathVector, vector2 As MathVector, ByRef OutVector As MathVector, ByRef OutPtData As Variant)
    Dim OutVectorPt As MathPoint
    
    Set OutVector = Vector1.Cross(vector2)
    Set OutVector = OutVector.Normalise
    Set OutVectorPt = OutVector.ConvertToPoint
    OutPtData = OutVectorPt.ArrayData
End Sub

Private Sub PrintPoint(Name As String, Point As Variant, Optional NewLine As Boolean = False)
    'Debug.Print Name, Round(Point(0), 5), Round(Point(1), 5), Round(Point(2), 5)
    'If NewLine Then Debug.Print ""
End Sub
