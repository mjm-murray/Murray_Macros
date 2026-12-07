Attribute VB_Name = "JobSelect"
Attribute VB_Base = "0{40CDB047-1A8D-4EC4-BC11-3EC1D840375D}{5F0B0C0F-7C98-45EB-8A23-15798128C648}"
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

Public Sub Ok_Click()

Dim swApp As Object
Dim Model As Object
Dim Ok As Boolean
Dim i As Integer
Dim TopName, TopNamee, TopNameee, TopNameLaenge, VglString, ObjName, TxtName As String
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
    
        If JobSelect.STEP = False And JobSelect.Para = False And JobSelect.STL = False Then
        
            MsgBox ("Please select an ouput type")
        
            GoTo err1
        
        End If
        
        ' Get the document title
        Let TopName = Model.GetTitle
        
        Let TopNamee = Model.Extension.CustomPropertyManager(confName).Get("Revision")
        
        Let TopNameee = Model.Extension.CustomPropertyManager(confName).Get("Description")
        
        TopNameLaenge = Len(TopName)
        
                         
        ' Get the filename without extension (ObjName)
        
        If InStr(1, ".", TopName, vbTextCompare) Then
        
            ObjName = Left(TopName, TopNameLaenge - 7)
        
        Else
        
            
            ObjName = TopName
            
        End If
        
        
    Else
          

        ' Get the document title - PDF
        
        Let TopName = Model.Extension.CustomPropertyManager(confName).Get("PartNo")
        
        Let TopNamee = Model.Extension.CustomPropertyManager(confName).Get("Revision")
        
        Let TopNameee = Model.Extension.CustomPropertyManager(confName).Get("Description")
        
        TopNameLaenge = Len(TopName)
        
                         
        ' Get the filename without extension (ObjName)
        
        If InStr(1, ".", TopName, vbTextCompare) Then
        
            ObjName = Left(TopName, TopNameLaenge - 7)
        
        Else
        
            
            ObjName = TopName
            
        End If
    
         
        If JobSelect.PDF = False And JobSelect.DXF = False And JobSelect.DWG = False Then
        
            MsgBox ("Please select an ouput type")
        
            GoTo err1
        
        End If
    
    End If
      
    If Model3D Then
    
    
    If JobSelect.STEP Then
        
        ' Model in step Format abspeichern
        
        
        If JobSelect.Sort Then
        
            If Dir(Path & "\STEP\", vbDirectory) = "" Then
            
                MkDir (Path & "\STEP\")
                
            End If
            
            FullName = Path & "\STEP\" & ObjName & "-R" & TopNamee & "-" & TopNameee & ".step"
        
        Else
        
            FullName = Path & "\" & ObjName & "-R" & TopNamee & "-" & TopNameee & ".step"
            
        End If
        
                
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        
        Action = Action & "STEP "
                
    
    End If
    
        If JobSelect.STL Then
        
        ' Model in STL Format abspeichern
        
        
        If JobSelect.Sort Then
        
            If Dir(Path & "\STL\", vbDirectory) = "" Then
            
                MkDir (Path & "\STL\")
                
            End If
            
            FullName = Path & "\STL\" & ObjName & "-R" & TopNamee & "-" & TopNameee & ".stl"
        
        Else
        
            FullName = Path & "\" & ObjName & "-R" & TopNamee & "-" & TopNameee & ".stl"
            
        End If
        MsgBox ("Please add .STL to the exported filename")
        
                
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        
        Action = Action & "STL "
                
    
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
     
        ' Model in pdf-Format abspeichern
        
         If JobSelect.Sort Then
        
            If Dir(Path & "\PDF\", vbDirectory) = "" Then
            
                MkDir (Path & "\PDF\")
                
            End If
            FullName = Path & "\PDF\" & ObjName & "-R" & TopNamee & "-" & TopNameee & ".pdf"
        
        Else
        
            FullName = Path & "\" & ObjName & "-R" & TopNamee & "-" & TopNameee & ".pdf"
            
        End If
        
        
        Set Sheet = Model.GetCurrentSheet()
        PaperSize = Sheet.GetProperties()(0)
        
        
        On Error GoTo err2
        
        Model.SaveAs2 FullName, 0, True, True
        
        
        Action = Action & "PDF "
    
    
    End If

    If JobSelect.DWG Then
    
        ' Model in dwg-Format abspeichern
        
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
        
        Charkeep = Fullpathlgth - DocNamelgth - 7
    Else
    
        Charkeep = Fullpathlgth - DocNamelgth + 2
    End If
        
    
    Path = Left(Fullpath, Charkeep)
Else

err3:

    ToggleDir.Caption = "Library"
    ToggleDir.Value = False
    
    Me.Path = "C:\Standard\SDS Internal\SDS Templates\2022 Templates and Macros\macros\Export_Library"
    
End If


End Sub

