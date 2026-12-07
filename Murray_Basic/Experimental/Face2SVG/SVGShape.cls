Attribute VB_Name = "SVGShape"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Public ElemType             As Long
Public ShapeType            As Long
Public Area                 As Double
Public Depth                As Double
Public DepthPercent         As Double

' **** Path Variables ****
Private Path_FirstPointSet  As Boolean
Private Path_Start          As Variant
Private Path_Segments       As New Collection

' **** Circle Variables ****
Private Circle_Center       As Variant
Private Circle_Radius       As Variant

' **** Ellipse Variables ****
Private Ellipse_Center      As Variant
Private Ellipse_MajorRad    As Double
Private Ellipse_MinorRad    As Double
Private Ellipse_Rotation    As Double

Private Const RoundFactor As Double = 5

Enum eElemType
    sPath = 0
    sCircle = 1
    sEllipse = 2
    sRectangle = 3
    sPolygon = 4
End Enum
Enum eShapeType
    sFill = 0
    SOutline = 1
End Enum
Enum eSegmentType
    sline = 0
    sArc = 1
End Enum


Public Function GenerateSVG() As String
    
    Dim TmpString As String
    
    Dim DepthColor As String
    If ShapeType = eShapeType.sFill Then
        DepthColor = "fill=`rgb(%,%,%)`"
    Else
        DepthColor = "stroke=`rgb(%,%,%)` fill=`none`"
    End If
    'DepthColor = Replace(DepthColor, "%", Round(DepthPercent, 3) & "%") 'will use when precision is supported
    DepthColor = Replace(DepthColor, "%", Round(DepthPercent * 255 / 100, 0))
    DepthColor = Replace(DepthColor, "`", """")
    
    Select Case ElemType
        Case eElemType.sPath
        
            Dim SegmentString As String
            SegmentString = ""
            
            Dim SVGSegment As SVGPathSegment
            Dim vSegment As Variant
            For Each vSegment In Path_Segments
                Set SVGSegment = vSegment
                SegmentString = SegmentString & SVGSegment.GetSegment & " "
            Next
            If SegmentString <> "" Then
                TmpString = "<path d=`M MX,MY SEGMENTS z` GEOMETRY area=`FACEAREA` />"
                TmpString = Replace(TmpString, "MX", Round(Path_Start(0), RoundFactor))
                TmpString = Replace(TmpString, "MY", Round(Path_Start(1), RoundFactor))
                TmpString = Replace(TmpString, "SEGMENTS", SegmentString)
                TmpString = Replace(TmpString, "GEOMETRY", DepthColor)
                TmpString = Replace(TmpString, "FACEAREA", Round(Area * 1000000, RoundFactor))
                TmpString = Replace(TmpString, "`", """")
            End If
        Case eElemType.sCircle
            TmpString = "<circle transform=`translate(CENTER_X,CENTER_Y)` r=`RADIUS` GEOMETRY area=`FACEAREA` />"
            TmpString = Replace(TmpString, "CENTER_X", Round(Circle_Center(0), RoundFactor))
            TmpString = Replace(TmpString, "CENTER_Y", Round(Circle_Center(1), RoundFactor))
            TmpString = Replace(TmpString, "RADIUS", Round(Circle_Radius, RoundFactor))
            TmpString = Replace(TmpString, "GEOMETRY", DepthColor)
            TmpString = Replace(TmpString, "FACEAREA", Round(Area * 1000000, RoundFactor))
            TmpString = Replace(TmpString, "`", """")
        Case eElemType.sEllipse
            TmpString = "<ellipse transform=`translate(CENTER_X,CENTER_Y) rotate(ROTATION)` rx=`MAJORRADIUS` ry=`MINORRADIUS` GEOMETRY area=`FACEAREA` />"
            TmpString = Replace(TmpString, "CENTER_X", Round(Ellipse_Center(0), RoundFactor))
            TmpString = Replace(TmpString, "CENTER_Y", Round(Ellipse_Center(1), RoundFactor))
            TmpString = Replace(TmpString, "ROTATION", Round(Ellipse_Rotation, RoundFactor))
            TmpString = Replace(TmpString, "MAJORRADIUS", Round(Ellipse_MajorRad, RoundFactor))
            TmpString = Replace(TmpString, "MINORRADIUS", Round(Ellipse_MinorRad, RoundFactor))
            TmpString = Replace(TmpString, "GEOMETRY", DepthColor)
            TmpString = Replace(TmpString, "FACEAREA", Round(Area * 1000000, RoundFactor))
            TmpString = Replace(TmpString, "`", """")
    End Select
    
    GenerateSVG = TmpString
End Function

Public Sub SetShape(inElemType As Long, CenterPt As Variant, R1 As Double, Optional R2 As Double = 0, Optional Rotation As Double = 0)
    
    Select Case inElemType
        Case eElemType.sCircle
            ElemType = eElemType.sCircle
            Circle_Center = CenterPt
            Circle_Radius = R1
        Case eElemType.sEllipse
            ElemType = eElemType.sEllipse
            Ellipse_Center = CenterPt
            Ellipse_MajorRad = R1
            Ellipse_MinorRad = R2
            Ellipse_Rotation = Rotation
    End Select
End Sub

Public Sub SetPathSegment(SegmentType As Long, StartPt As Variant, EndPt As Variant, Optional R1 As Double = 0, Optional R2 As Double = 0, Optional Rotate As Double = 0, Optional LargeArcFlag As Long = 0, Optional SweepFlag As Long = 0)
    ElemType = eElemType.sPath
    If Not (Path_FirstPointSet) Then
        Path_FirstPointSet = True
        Path_Start = StartPt
    End If
    
    Dim SVGSegment As New SVGPathSegment
    SVGSegment.SetSegment SegmentType, StartPt, EndPt, R1, R2, Rotate, LargeArcFlag, SweepFlag
    
    Path_Segments.Add SVGSegment
    
End Sub


