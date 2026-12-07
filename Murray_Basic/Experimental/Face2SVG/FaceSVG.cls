Attribute VB_Name = "FaceSVG"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Dim SVG                 As SVGImage
Dim SVGShape            As SVGShape

Dim swApp               As SldWorks.SldWorks
Dim swModel             As ModelDoc2
Dim swSelMgr            As SelectionMgr
Dim swSelData           As SelectData
Dim swPart              As PartDoc
Dim swBody              As Body2
Dim swMainFace          As Face2
Dim swMainFaceEnt       As Entity
Dim swFace              As Face2
Dim swLoop              As Loop2
Dim swEdge              As Edge
Dim swCurve             As Curve
Dim swCurveParaData     As CurveParamData
Dim EdgeSense           As Boolean
Dim CurveSense          As Boolean
Dim swOrigin            As Feature
Dim swOriginEnt         As Entity
Dim swSketchMgr         As SketchManager
Dim swEntity            As Entity

Dim FaceDepth           As Double
Dim swEdge_StartPt      As Variant
Dim swEdge_EndPt        As Variant
Dim swEdge_PrevEndPt    As Variant
Dim CurveLength         As Double

Dim vBody               As Variant
Dim vBodies             As Variant
Dim vFaces              As Variant
Dim vFace               As Variant
Dim tFace               As Face2

Dim vMainFaceNorm       As Variant
Dim vFaceNorm           As Variant

Dim vEdge               As Variant
Dim vEdges              As Variant
Dim i                   As Long
Dim j                   As Long

Dim VectorObj           As FaceVectors

Dim NewShape            As String
Dim SVGString           As String
Dim DocBounds(3)        As Double

Dim BoolStatus As Boolean

Dim LargeArcFlag        As Long
Dim SweepFlag           As Long

Dim TessPoints          As Collection

Dim retval      As Long
Dim dist        As Double
Dim varParam    As Variant
Dim varPos1     As Variant
Dim varPos2     As Variant
    
Public Sub InitiateProperties(App As SldWorks.SldWorks, Model As ModelDoc2, Face As Face2)
    Set swApp = App
    Set swModel = Model
    Set swPart = swModel
    Set swMainFace = Face
    vMainFaceNorm = swMainFace.Normal
    Set swMainFaceEnt = swMainFace
    Set swFace = Face
    Set swSketchMgr = swModel.SketchManager
    
    Set swSelMgr = swModel.SelectionManager
    Set swSelData = swSelMgr.CreateSelectData
    
    Set VectorObj = New FaceVectors
    VectorObj.InitiateProperties swApp, swModel, swFace
    
    Dim swFeatMgr  As FeatureManager
    Dim swNode    As TreeControlItem
    Set swFeatMgr = swModel.FeatureManager
    Set swNode = swFeatMgr.GetFeatureTreeRootItem()
    
    Set swNode = swNode.GetFirstChild
    While Not swNode Is Nothing
        If swNode.ObjectType = swTreeControlItemType_e.swFeatureManagerItem_Feature Then
            Dim swFeat As Feature
            Set swFeat = swNode.Object
            If swFeat.GetTypeName2 = "OriginProfileFeature" Then
                Set swOrigin = swFeat
                Set swOriginEnt = swOrigin
            End If
        End If
        Set swNode = swNode.GetNext
    Wend
    
End Sub

Public Sub ProcessSVG()
    
                
    Set SVG = New SVGImage
    
    swModel.ClearSelection2 True
    
    GetOutline
    
    vBodies = swPart.GetBodies2(swAllBodies, True)
    For Each vBody In vBodies
        Set swBody = vBody
        
        vFaces = swBody.GetFaces
        For Each vFace In vFaces
            Set swFace = vFace
            vFaceNorm = swFace.Normal
            
            If Round(vMainFaceNorm(0), 8) = Round(vFaceNorm(0), 8) And _
                Round(vMainFaceNorm(1), 8) = Round(vFaceNorm(1), 8) And _
                Round(vMainFaceNorm(2), 8) = Round(vFaceNorm(2), 8) Then
                Dim FaceEnt As Entity
                Set FaceEnt = swFace
                
                retval = swMainFaceEnt.GetDistance(FaceEnt, True, Nothing, varPos1, varPos2, dist)
                If retval <> 0 Then Stop
                Dim VectorParams(2) As Double
                VectorParams(0) = varPos2(0) - varPos1(0)
                VectorParams(1) = varPos2(1) - varPos1(1)
                VectorParams(2) = varPos2(2) - varPos1(2)
                
                FaceDepth = VectorObj.ComputeNormalComponent(VectorParams)
                ExtractFace
            End If
        Next
    Next
    
    
    Set swBody = swFace.GetBody
    
    swModel.ClearSelection2 True
End Sub

Private Sub GetOutline()
    Dim swRefPlane      As RefPlane
    Dim tangentVec(2)   As Double
    Dim vEvalData       As Variant
    Dim skRegion        As SketchRegion
    Dim swFeatureMgr    As FeatureManager
    Dim vSkRegions      As Variant
    Dim X As Double, Y As Double, z As Double
    Dim swFeat          As Feature
    Dim swSketch        As Sketch
    Dim TmpEnt          As Entity
    
    swModel.ClearSelection2 True
    swOriginEnt.Select2 False, 0
    swMainFaceEnt.Select2 True, 1
    
    
    Set swRefPlane = swModel.FeatureManager.InsertRefPlane(1, 0, 4, 0, 0, 0)
    swModel.ClearSelection2 True
    If swRefPlane Is Nothing Then Exit Sub
    
    Set TmpEnt = swRefPlane: BoolStatus = TmpEnt.Select2(False, 0)
    swSketchMgr.InsertSketch False
    
    Set swSketch = swSketchMgr.ActiveSketch
    swPart.ClearSelection2 True
    
    Dim vNorm As Variant
    vNorm = VectorObj.GetNormal
    
    'Get Bodies
    vBodies = swPart.GetBodies(0)
    For Each vBody In vBodies
        Set swBody = vBody
        
        vEdges = swBody.GetEdges
        For Each vEdge In vEdges
            Set swEdge = vEdge
            
            'Get Edge Vector
            Set swCurve = swEdge.GetCurve
            vEvalData = swCurve.Evaluate2(0, 2)
            tangentVec(0) = vEvalData(3)
            tangentVec(1) = vEvalData(4)
            tangentVec(2) = vEvalData(5)
            X = Round(Abs(tangentVec(0)) - Abs(vNorm(0)), 6)
            Y = Round(Abs(tangentVec(1)) - Abs(vNorm(1)), 6)
            z = Round(Abs(tangentVec(2)) - Abs(vNorm(2)), 6)
              
            If Not (X = 0 And Y = 0 And z = 0) Then
                'Select Edge
                Set swEntity = swEdge
                swEntity.Select4 True, Nothing
            End If
        Next
    Next
    
    swSketchMgr.AddToDB = True
    swSketchMgr.SketchUseEdge False
    swSketchMgr.AddToDB = False
    swSketchMgr.InsertSketch True
    
    swModel.ClearSelection2 True
    
    'Select all regions in the sketch
    If Not swSketch Is Nothing Then
        vSkRegions = swSketch.GetSketchRegions()
        For i = 0 To UBound(vSkRegions)
            Set skRegion = vSkRegions(i)
            skRegion.Select2 True, Nothing
        Next i
    End If
    
    'Extrude Feature a very small amount and select face. Do not merge bodies.
    'Set swFeat = swModel.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.0001, 0.0001, False, False, False, False, 1.74532925199433E-02, 1.74532925199433E-02, False, False, False, False, False, True, True, 0, 0, False)
    Set swFeat = swModel.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0001, 0.0001, False, False, False, False, 0.017453, 0.017453, False, False, False, False, False, True, True, 0, 0, False)
    
    
    vFaces = swFeat.GetFaces
    For Each vFace In vFaces
        Set swFace = vFace
        vFaceNorm = swFace.Normal
        
        If Round(vMainFaceNorm(0), 8) = Round(vFaceNorm(0), 8) And Round(vMainFaceNorm(1), 8) = Round(vFaceNorm(1), 8) And Round(vMainFaceNorm(2), 8) = Round(vFaceNorm(2), 8) Then
            Dim FaceEnt As Entity
            Set FaceEnt = swFace
            
            retval = swMainFaceEnt.GetDistance(FaceEnt, True, Nothing, varPos1, varPos2, dist)
            
            Dim VectorParams(2) As Double
            VectorParams(0) = varPos2(0) - varPos1(0)
            VectorParams(1) = varPos2(1) - varPos1(1)
            VectorParams(2) = varPos2(2) - varPos1(2)
            
            Dim Bounds As Variant
            Dim BoundMin(2) As Double
            Dim BoundMax(2) As Double
            Bounds = swFace.GetBox
            
            BoundMin(0) = Bounds(0)
            BoundMin(1) = Bounds(1)
            BoundMin(2) = Bounds(2)
            BoundMax(0) = Bounds(3)
            BoundMax(1) = Bounds(4)
            BoundMax(2) = Bounds(5)
            
            Dim Bound1 As Variant
            Dim bound2 As Variant
            Bound1 = VectorObj.ToLocalCoords(BoundMin)
            bound2 = VectorObj.ToLocalCoords(BoundMax)
            
            'Debug.Print Bound1(0), Bound1(1)
            'Debug.Print bound2(0), bound2(1)
            
            FaceDepth = -99999999
            ExtractFace
            ExtractFace True
        End If
    Next
    
    BoolStatus = swFeat.Select2(False, -1)
    Set TmpEnt = swSketch: BoolStatus = TmpEnt.Select2(True, -1)
    Set TmpEnt = swRefPlane: BoolStatus = TmpEnt.Select2(True, -1)
    swModel.EditDelete
    
End Sub

Public Function PrintSVG() As String
    PrintSVG = (SVG.GenerateSVG)
End Function

Private Sub ExtractFace(Optional GetOutline As Boolean = False)
    
    'Process Outer Loop First
    Set swLoop = swFace.GetFirstLoop
    While Not swLoop Is Nothing
        If (swLoop.isOuter) Then
            ProcessLoop True, GetOutline
        End If
        Set swLoop = swLoop.GetNext
    Wend
    
    If swFace.GetLoopCount > 1 And Not GetOutline Then
        Set swLoop = swFace.GetFirstLoop
        While Not swLoop Is Nothing
            If (swLoop.isOuter) = False Then
                ProcessLoop False
            End If
            Set swLoop = swLoop.GetNext
        Wend
    End If
    
End Sub

Private Sub ProcessLoop(isOuter As Boolean, Optional GetOutline As Boolean = False)
    Set TessPoints = New Collection
    Set SVGShape = New SVGShape
    
    If isOuter Then
        SVGShape.Depth = FaceDepth
    Else
        SVGShape.Depth = -999999
    End If
    If GetOutline Then
        SVGShape.ShapeType = eShapeType.SOutline
    End If
    
    
    Dim ReverseCurve        As Boolean
    
    Dim vTessPoints         As Variant
    Dim vTessPoint          As Variant
    Dim swStartParam        As Double
    Dim swEndParam          As Double
    Dim swIsClosed          As Boolean
    Dim swIsPeriodic        As Boolean
    
    Dim vEdges              As Variant
    Dim vEdge               As Variant
    
    Dim vStart              As Variant
    
    Dim FirstPoint          As Boolean
    
    FirstPoint = True
    
    vEdges = swLoop.GetEdges
    For Each vEdge In vEdges
        Set swEdge = vEdge
        
        Set swCurve = swEdge.GetCurve
        Set swCurveParaData = swEdge.GetCurveParams3
        EdgeSense = swEdge.EdgeInFaceSense(swFace)
        'EdgeSense = swCurveParaData.Sense
        
        Dim Sense_E As Boolean
        Dim Sense_C As Boolean
        Dim Sense_R As Boolean
        Sense_E = False
        Sense_C = False
        Sense_R = False
        
        If swEdge.EdgeInFaceSense(swFace) Then Sense_E = True
        If swCurveParaData.Sense Then Sense_C = True
        
        Sense_R = Sense_E <> Sense_C
        
        If Not Sense_E Then
            Set swCurve = swCurve.ReverseCurve
        End If
        
        If Sense_E = Sense_C Then
            swEdge_StartPt = VectorObj.ToLocalCoords(swCurveParaData.StartPoint)
            swEdge_EndPt = VectorObj.ToLocalCoords(swCurveParaData.EndPoint)
        Else
            swEdge_StartPt = VectorObj.ToLocalCoords(swCurveParaData.EndPoint)
            swEdge_EndPt = VectorObj.ToLocalCoords(swCurveParaData.StartPoint)
        End If
        
        
        
        swCurve.GetEndParams swStartParam, swEndParam, swIsClosed, swIsPeriodic
        vStart = swCurve.Evaluate2(swStartParam, 1)
        CurveLength = swCurve.GetLength3(swCurveParaData.UMinValue, swCurveParaData.UMaxValue)
        
        TessPoints.Add swEdge_StartPt
        If (swCurve.Identity = swCurveTypes_e.CIRCLE_TYPE Or swCurve.Identity = swCurveTypes_e.ELLIPSE_TYPE) Then
            vTessPoints = swCurve.GetTessPts(0.000001, 0.00000001, (swCurve.Evaluate2(swStartParam, 2)), (swCurve.Evaluate2(swEndParam, 2)))
            For i = 0 To Int(UBound(vTessPoints) / 3)
                Dim TmpPoint(2) As Double
                TmpPoint(0) = vTessPoints(i * 3 + 0)
                TmpPoint(1) = vTessPoints(i * 3 + 1)
                TmpPoint(2) = vTessPoints(i * 3 + 2)
                TessPoints.Add (VectorObj.ToLocalCoords(TmpPoint))
            Next i
        End If
        'TessPoints.Add swEdge_EndPt
        
        'Process_OtherCurve swStartParam, swEndParam
        Select Case swCurve.Identity
            Case swCurveTypes_e.CIRCLE_TYPE:    Process_Circle (swLoop.GetEdgeCount = 1), vStart
            Case swCurveTypes_e.ELLIPSE_TYPE:   Process_Ellipse (swLoop.GetEdgeCount = 1), vStart
            Case swCurveTypes_e.LINE_TYPE:      Process_Line
            Case swCurveTypes_e.BCURVE_TYPE:    Process_OtherCurve swStartParam, swEndParam
            Case swCurveTypes_e.CONSTPARAM_TYPE
            Case swCurveTypes_e.INTERSECTION_TYPE
            Case swCurveTypes_e.SPCURVE_TYPE
            Case swCurveTypes_e.TRIMMED_TYPE
        End Select
        
        swEdge_PrevEndPt = swEdge_EndPt
        FirstPoint = False
    Next
    
    If True Then
        Dim FirstSeg As Boolean
        Dim LoopArea As Double
        Dim TArea   As Double
        Dim FPoint  As Variant
        Dim PPoint  As Variant
        Dim TPoint  As Variant
        
        FirstSeg = True
        LoopArea = 0
        
        For Each TPoint In TessPoints
            If FirstSeg Then
                FirstSeg = False
                FPoint = TPoint
            Else
                TArea = (PPoint(0) * TPoint(1) - PPoint(1) * TPoint(0)) / 2
                'TArea = (TPoint(0) - PPoint(0)) * (TPoint(1) + PPoint(1)) / 2
                LoopArea = LoopArea + TArea
            End If
            
            PPoint = TPoint
        Next
        
        TPoint = FPoint
        TArea = (PPoint(0) * TPoint(1) - PPoint(1) * TPoint(0)) / 2
        LoopArea = LoopArea + TArea
        
        SVGShape.Area = Round(Abs(LoopArea), 5)
    End If
    
    
    SVG.SVGShapes.Add SVGShape
    
End Sub

Private Sub Process_Line()
    Dim LineParams      As Variant
    LineParams = swCurve.LineParams
    
    SVGShape.SetPathSegment eSegmentType.sline, swEdge_StartPt, swEdge_EndPt
    
End Sub

Private Sub Process_OtherCurve(StartParam As Double, EndParam As Double)
    Dim CurveTessPoints     As New Collection
    Dim vCurveTessPoints    As Variant
    Dim TmpPoint(2)         As Double
    
    vCurveTessPoints = swCurve.GetTessPts(0.000001, 0.00000001, (swCurve.Evaluate2(StartParam, 2)), (swCurve.Evaluate2(EndParam, 2)))
    For i = 0 To Int(UBound(vCurveTessPoints) / 3)
        TmpPoint(0) = vCurveTessPoints(i * 3 + 0)
        TmpPoint(1) = vCurveTessPoints(i * 3 + 1)
        TmpPoint(2) = vCurveTessPoints(i * 3 + 2)
        CurveTessPoints.Add (VectorObj.ToLocalCoords(TmpPoint))
    Next i
    
    
    Dim isFirstTessPoint    As Boolean
    Dim vCurveTessPointP    As Variant
    Dim vCurveTessPointC    As Variant
    isFirstTessPoint = True
    
    For Each vCurveTessPointC In CurveTessPoints
        If Not isFirstTessPoint Then
            SVGShape.SetPathSegment eSegmentType.sline, vCurveTessPointP, vCurveTessPointC
        End If
        vCurveTessPointP = vCurveTessPointC
        isFirstTessPoint = False
    Next
    
End Sub

Private Sub Process_Circle(SingleEdge As Boolean, StartParams As Variant)
    Dim CircleParams    As Variant
    Dim TmpPoint(2)     As Double
    Dim CenterPt_2D     As Variant
    Dim CirclePerimeter As Double
    
    CircleParams = swCurve.CircleParams
    TmpPoint(0) = CircleParams(0)
    TmpPoint(1) = CircleParams(1)
    TmpPoint(2) = CircleParams(2)
    CenterPt_2D = VectorObj.ToLocalCoords(TmpPoint)
    
    LargeArcFlag = CalcLargeArcFlag((CircleParams(6)), (CircleParams(6)))
    TmpPoint(0) = CircleParams(0)
    TmpPoint(1) = CircleParams(1)
    TmpPoint(2) = CircleParams(2)
    SweepFlag = VectorObj.CalcArcSweepFlag(TmpPoint, StartParams)
    
    If SingleEdge Then
        SVGShape.SetShape eElemType.sCircle, CenterPt_2D, (CircleParams(6))
    Else
        SVGShape.SetPathSegment eSegmentType.sArc, swEdge_StartPt, swEdge_EndPt, R1:=(CircleParams(6)), R2:=(CircleParams(6)), LargeArcFlag:=(LargeArcFlag), SweepFlag:=(SweepFlag)
    End If
    
End Sub

Private Sub Process_Ellipse(SingleEdge As Boolean, StartParams As Variant)
    Dim EllipseParams   As Variant
    Dim Rotation        As Double
    Dim TmpPoint(2)     As Double
    Dim CenterPt_2D     As Variant
    Dim MinorPt_2D      As Variant
    Dim MajorPt_2D      As Variant
    Dim MajorRad        As Double
    Dim MinorRad        As Double
    
    EllipseParams = swCurve.GetEllipseParams
    TmpPoint(0) = EllipseParams(0)
    TmpPoint(1) = EllipseParams(1)
    TmpPoint(2) = EllipseParams(2)
    CenterPt_2D = VectorObj.ToLocalCoords(TmpPoint)
    TmpPoint(0) = EllipseParams(4)
    TmpPoint(1) = EllipseParams(5)
    TmpPoint(2) = EllipseParams(6)
    MajorPt_2D = VectorObj.ToLocalCoords(TmpPoint)
    TmpPoint(0) = EllipseParams(8)
    TmpPoint(1) = EllipseParams(9)
    TmpPoint(2) = EllipseParams(10)
    MinorPt_2D = VectorObj.ToLocalCoords(TmpPoint)
    MajorRad = EllipseParams(3)
    MinorRad = EllipseParams(7)
    
    Rotation = 90
    If MajorPt_2D(0) <> CenterPt_2D(0) Then
        Rotation = Math.Atn((MajorPt_2D(1) - CenterPt_2D(1)) / (MajorPt_2D(0) - CenterPt_2D(0))) * 180 / 3.1415926
    End If
    
    LargeArcFlag = CalcLargeArcFlag(MajorRad, MinorRad)
    TmpPoint(0) = EllipseParams(0)
    TmpPoint(1) = EllipseParams(1)
    TmpPoint(2) = EllipseParams(2)
    SweepFlag = VectorObj.CalcArcSweepFlag(TmpPoint, StartParams)
    
    If SingleEdge Then
        SVGShape.SetShape eElemType.sEllipse, CenterPt_2D, MajorRad, MinorRad, Rotation
    Else
        SVGShape.SetPathSegment eSegmentType.sArc, swEdge_StartPt, swEdge_EndPt, R1:=MajorRad, R2:=MinorRad, Rotate:=Rotation, LargeArcFlag:=LargeArcFlag, SweepFlag:=SweepFlag
    End If
End Sub

Private Function CalcLargeArcFlag(Radius1 As Double, Radius2 As Double) As Integer
    Dim P As Double
    Dim H As Double
    H = (Radius1 - Radius2) ^ 2 / (Radius1 + Radius2) ^ 2
    P = (3.14159265359) * (Radius1 + Radius2) * (1 + (1 / 4) * (H) + (1 / 64) * (H) ^ 2 + (1 / 256) * (H) ^ 3 + (25 / 16384) * (H) ^ 4 + (49 / 65536) * (H) ^ 5)
    
    CalcLargeArcFlag = IIf(CurveLength >= P / 2, 1, 0)
End Function

