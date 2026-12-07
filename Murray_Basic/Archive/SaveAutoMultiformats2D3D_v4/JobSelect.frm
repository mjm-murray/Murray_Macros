Attribute VB_Name = "JobSelect"
Attribute VB_Base = "0{B017B6CF-365D-4C4A-9414-13A89E743DB2}{C531D989-7312-4308-9446-CDBF679A8447}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False



Private Sub Cancel_Click()

Me.Hide

End Sub

Private Sub CommandButton1_Click()

MsgBox ("Library : save into the predefined directory, Current : save into the same folder that the opened part")
MsgBox ("Please pay attention that the path should NOT finish with a ' \ ' ")

End Sub

Private Sub DWG_Click()

End Sub

Public Sub Ok_Click()

Dim swApp As Object
Dim Model As Object
Dim Ok As Boolean
Dim i As Integer
Dim TopName, TopNameLaenge, VglString, ObjName, TxtName As String
Dim FullName, Source, Destination As String
Dim Action As String


Const swDocPART = 1
Const swDocASSEMBLY = 2
Const swDocDRAWING = 3
Const swTiffScreenOrPrintCapture = 6
Const swTiffImageType = 7
Const swTiffCompressionScheme = 8
Const swTiffPrintDPI = 9
Const swTiffPrintPaperSize = 10
Const swTiffPrintScaleFactor = 11

Set swApp = CreateObject("SldWorks.Application")
Set Model = swApp.ActiveDoc
Path = JobSelect.Path
Action = ""
    
    If Path = "" Then
    
        MsgBox ("Please enter a destination path")
    
        GoTo err1
        
    Else
    
        If Dir(Path, vbDirectory) = "" Then
            
            MkDir Path
        
        End If
        
    End If
    
    If Model3D Then
    
        If JobSelect.STEP = False And JobSelect.Para = False Then
        
            MsgBox ("Please select an ouput type")
        
            GoTo err1
        
        End If
        
        ' Get the document title
        Let TopName = Model.Extension.CustomPropertyManager(confName).Get("PartNo")
        
        TopNameLaenge = Len(TopName)
        
                         
        ' Get the filename without extension (ObjName)
        
        If InStr(1, ".", TopName, vbTextCompare) Then
        
            ObjName = Left(TopName, TopNameLaenge - 7)
        
        Else
        
            ObjName = Part.Extension.SelectByID2("DetailItem1783@Sheet1", "NOTE", 0.398742635681943, -9.97109139438263E-03, 0, False, 0, Nothing, 0)
            
        End If
        
        
    Else
          

        ' Get the document title
        Let TopName = Model.GetTitle
        TopNameLaenge = Len(TopName)
    
        ' Get the filename without extension (ObjName)
        i = TopNameLaenge
        For i = TopNameLaenge To 0 Step -1
            VglString = Mid(TopName, i, 1)
            If StrComp("-", VglString) = 0 Then Exit For
        Next
        ObjName = Left(TopName, i - 2)
    
         
        If JobSelect.PDF = False And JobSelect.DXF = False And JobSelect.DWG = False Then
        
            MsgBox ("Please select an ouput type")
        
            GoTo err1
        
        End If
    
    End If
      
    If Model3D Then
    
    
    If JobSelect.STEP Then
        
        ' Model in step Format
        
        
        If JobSelect.Sort Then
        
            If Dir(Path & "\STEP\", vbDirectory) = "" Then
            
                MkDir (Path & "\STEP\")
                
            End If
            
            FullName = Path & "\STEP\" & ObjName & ".step"
        
        Else
        
            FullName = Path & "\" & ObjName & ".step"
            
        End If
        
                
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        
        Action = Action & "STEP "
                
    
    End If
    
       
    
    If JobSelect.Para Then
    
     If JobSelect.Sort Then
        
            If Dir(Path & "\X_t\", vbDirectory) = "" Then
            
                MkDir (Path & "\X_t\")
                
            End If
            
            FullName = Path & "\X_t\" & ObjName & ".X_t"
        
     Else
        
            FullName = Path & "\" & ObjName & ".X_t"
            
     End If
        
                
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        
        Action = Action & "X_t "
                
    End If
        
    Else
        
    If JobSelect.DXF Then
        
        ' Model in dxf-Format
        
        If JobSelect.Sort Then
        
            If Dir(Path & "\DXF\", vbDirectory) = "" Then
            
                MkDir (Path & "\DXF\")
                
            End If
            
            FullName = Path & "\DXF\" & ObjName & ".dxf"
        
        Else
        
            FullName = Path & "\" & ObjName & ".dxf"
            
        End If
        
        Set Sheet = Model.GetCurrentSheet()
        PaperSize = Sheet.GetProperties()(0)
    
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        
        Action = Action & "DXF "
                
    
    End If
    
    If JobSelect.PDF Then
     
        ' Model in pdf-Format
        
         If JobSelect.Sort Then
        
            If Dir(Path & "\PDF\", vbDirectory) = "" Then
            
                MkDir (Path & "\PDF\")
                
            End If
            FullName = Path & "\PDF\" & ObjName & ".pdf"
        
        Else
        
            FullName = Path & "\" & ObjName & ".pdf"
            
        End If
        
        
        Set Sheet = Model.GetCurrentSheet()
        PaperSize = Sheet.GetProperties()(0)
        
        
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        
        
        Action = Action & "PDF "
    
    
    End If

    If JobSelect.DWG Then
    
        ' Model in dwg-Format
        
        If JobSelect.Sort Then
        
            If Dir(Path & "\DWG\", vbDirectory) = "" Then
            
                MkDir (Path & "\DWG\")
                
            End If
            
            FullName = Path & "\DWG\" & ObjName & ".dwg"
        
        Else
        
            FullName = Path & "\" & ObjName & ".dwg"
            
        End If
        
        Set Sheet = Model.GetCurrentSheet()
        PaperSize = Sheet.GetProperties()(0)
        
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        Action = Action & "DWG "
    
    
    End If

    End If
    
       

MsgBox (Action & "created")

JobSelect.Hide

Exit Sub

err2:
MsgBox ("An error occurred in the creation, please check manually")



err1:


End Sub



Private Sub Path_Change()

End Sub

Private Sub PDF_Click()

End Sub

Public Sub ToggleDir_Click()

Dim swApp As Object
Dim Model As Object
Set swApp = CreateObject("SldWorks.Application")
Set Model = swApp.ActiveDoc

Dim Fullpath As String
Dim Fullpathlgth As Integer
Dim DocName As String
Dim DocNamelgth As Integer
Dim Charkeep As Integer



If ToggleDir Then

    ToggleDir.Caption = "Current"
    
    Fullpath = Model.GetPathName
    DocNamelgth = Len(Model.GetTitle)
    Fullpathlgth = Len(Fullpath)
    
    If Fullpath = "" Then
    
        MsgBox ("Active folder not found ! Is the model saved?")
    
        GoTo err3
    
    End If
    
    
    If Model3D Then
        
        Charkeep = Fullpathlgth - DocNamelgth - 7 - 1
    Else
    
        Charkeep = Fullpathlgth - DocNamelgth + 3
    End If
        
    
    Path = Left(Fullpath, Charkeep)
         

Else

err3:

    ToggleDir.Caption = "Library"
    ToggleDir.Value = False
    
    Me.Path = "C:\Users\mmurray\Desktop\Exports"
    
End If


End Sub

Private Sub UserForm_Click()

End Sub
