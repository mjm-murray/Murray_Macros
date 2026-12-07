Attribute VB_Name = "SVGImage"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Public SVGShapes As New Collection

Public Function GenerateSVG() As String
    SetDepths
    SortShapes
    
    Dim TmpString As String
    
    TmpString = "<svg xmlns=""http://www.w3.org/2000/svg"" xmlns:xlink=""http://www.w3.org/1999/xlink"" width=""1000mm"" height=""1000mm"" viewBox=""0 0 1 1"">"
    TmpString = TmpString & "<g transform=""scale(1,-1)"">"
    
    Dim vSVGShape As Variant
    Dim SVGShape As SVGShape
    
    For Each vSVGShape In SVGShapes
        Set SVGShape = vSVGShape
        TmpString = TmpString & SVGShape.GenerateSVG
    Next
    
    TmpString = TmpString & "</g>"
    TmpString = TmpString & "</svg>"
    
    GenerateSVG = TmpString
End Function

Private Sub SetDepths()
    Dim oShape      As SVGShape
    Dim MinDepth    As Double
    MinDepth = 0
    
    For Each oShape In SVGShapes
        If FM.Option_UseSelectedFace.Value Then
            If oShape.Depth > 0 Then
                oShape.Depth = 0
            End If
        Else
            If oShape.Depth > MinDepth Then
                MinDepth = oShape.Depth
            End If
        End If
    Next
    
    
    Dim ConvFactor As Double
    ConvFactor = IIf(FM.UnitSystem_in.Value, 25.4 / 1000, 1 / 1000)
    MinDepth = MinDepth + Val(FM.Matl_Offset.Value) * ConvFactor
    For Each oShape In SVGShapes
        oShape.Depth = Abs(MinDepth - oShape.Depth)
        oShape.DepthPercent = IIf(oShape.Depth > FM.Matl_Thickness.Value * ConvFactor, 0, 100 - (oShape.Depth / (FM.Matl_Thickness.Value * ConvFactor) * 100))
    Next
End Sub

Private Sub SortShapes()
    Dim vItm As Variant
    Dim i As Long, j As Long
    Dim vTemp As Variant
    
    For i = SVGShapes.Count To 2 Step -1
        For j = 1 To i - 1
            If SVGShapes(j).Area < SVGShapes(j + 1).Area Then
                SVGShapes.Add SVGShapes(j), after:=j + 1
                SVGShapes.Remove j
            End If
            If (SVGShapes(j).Area = SVGShapes(j + 1).Area) And (SVGShapes(j).Depth < SVGShapes(j + 1).Depth) Then
                SVGShapes.Add SVGShapes(j), after:=j + 1
                SVGShapes.Remove j
            End If
        Next j
    Next i
    
    ' Move all outlines to end
    For i = SVGShapes.Count To 1 Step -1
        If SVGShapes(i).ShapeType = eShapeType.SOutline Then
            SVGShapes.Add SVGShapes(i)
            SVGShapes.Remove i
        End If
    Next i
    
    ' Make one copy of each outline and move it to front
    Dim CopyCount As Long
    CopyCount = 0
    For i = SVGShapes.Count To 1 Step -1
        If SVGShapes(i + CopyCount).ShapeType = eShapeType.SOutline Then
            Set vTemp = SVGShapes(i + CopyCount)
            SVGShapes.Add vTemp, , 1
            CopyCount = CopyCount + 1
        Else
            Exit For
        End If
    Next i
    
End Sub

Private Function CompareKeys(Key1 As Double, Key2 As Double) As Boolean
    If Key1 < Key2 Then
        CompareKeys = True
    Else
        CompareKeys = False
    End If
End Function
