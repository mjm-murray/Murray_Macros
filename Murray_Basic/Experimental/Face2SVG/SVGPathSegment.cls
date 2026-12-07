Attribute VB_Name = "SVGPathSegment"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private SegmentType         As Long
Private StartPoint          As Variant
Private EndPoint            As Variant
Private Arc_R1              As Double
Private Arc_R2              As Double
Private Arc_Rotate          As Double
Private Arc_LargeArcFlag    As Long
Private Arc_SweepFlag       As Long

Private Const RoundFactor As Double = 5

Public Sub SetSegment(sSegmentType As Long, P1 As Variant, P2 As Variant, Optional R1 As Double = 0, Optional R2 As Double = 0, Optional Rotation As Double = 0, Optional LargeArcFlag As Long = 0, Optional SweepFlag As Long = 0)
    SegmentType = sSegmentType
    StartPoint = P1
    EndPoint = P2
    Arc_R1 = R1
    Arc_R2 = R2
    Arc_Rotate = Rotation
    Arc_LargeArcFlag = LargeArcFlag
    Arc_SweepFlag = SweepFlag
End Sub

Public Function GetSegment() As String
    Dim TmpString As String
    
    Select Case SegmentType
        Case eSegmentType.sline
            TmpString = "L X,Y"
            TmpString = Replace(TmpString, "X", Round(EndPoint(0), RoundFactor))
            TmpString = Replace(TmpString, "Y", Round(EndPoint(1), RoundFactor))
            
        Case eSegmentType.sArc
            TmpString = "A RX,RY ROTATE LARGEARCFLAG,SWEEPFLAG X,Y"
            TmpString = Replace(TmpString, "RX", Round(Arc_R1, RoundFactor))
            TmpString = Replace(TmpString, "RY", Round(Arc_R2, RoundFactor))
            
            TmpString = Replace(TmpString, "ROTATE", Round(Arc_Rotate, RoundFactor))
            
            TmpString = Replace(TmpString, "LARGEARCFLAG", Arc_LargeArcFlag)
            TmpString = Replace(TmpString, "SWEEPFLAG", Arc_SweepFlag)
            
            TmpString = Replace(TmpString, "X", Round(EndPoint(0), RoundFactor))
            TmpString = Replace(TmpString, "Y", Round(EndPoint(1), RoundFactor))
    End Select
    GetSegment = TmpString
End Function
