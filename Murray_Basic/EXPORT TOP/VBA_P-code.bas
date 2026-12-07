' Processing file: C:\Users\mmurray\Documents\GitHub\Murray_Macros\EXPORT TOP.swp
' ===============================================================================
' Module streams:
' apc/The VBA Project/_VBA_Project/VBA/ThisLibrary - 1199 bytes
' apc/The VBA Project/_VBA_Project/VBA/Macro11 - 5810 bytes
' Line #0:
' Line #1:
' Line #2:
' 	QuoteRem 0x0000 0x004F " ******************************************************************************"
' Line #3:
' 	QuoteRem 0x0000 0x000D " Murray macro"
' Line #4:
' 	QuoteRem 0x0000 0x004F " ******************************************************************************"
' Line #5:
' 	Dim (Global) 
' 	VarDefn Model3D (As Boolean)
' Line #6:
' 	Dim 
' 	VarDefn swApp (As Object)
' Line #7:
' 	Dim 
' 	VarDefn Model (As Object)
' Line #8:
' 	Dim 
' 	VarDefn Ok (As Boolean)
' Line #9:
' 	Dim 
' 	VarDefn i (As Integer)
' Line #10:
' 	Dim 
' 	VarDefn TopName
' 	VarDefn TopNameExt
' 	VarDefn TopNameLaenge
' 	VarDefn VglString
' 	VarDefn objName
' 	VarDefn TxtName (As String)
' Line #11:
' 	Dim 
' 	VarDefn FullName
' 	VarDefn Source
' 	VarDefn Destination (As String)
' Line #12:
' 	Dim 
' 	VarDefn Action (As String)
' Line #13:
' 	Dim 
' 	VarDefn ModType (As Integer)
' Line #14:
' Line #15:
' 	Dim (Const) 
' 	LitDI2 0x0001 
' 	VarDefn swDocPART
' Line #16:
' 	Dim (Const) 
' 	LitDI2 0x0002 
' 	VarDefn swDocASSEMBLY
' Line #17:
' 	Dim (Const) 
' 	LitDI2 0x0003 
' 	VarDefn swDocDRAWING
' Line #18:
' 	Dim (Const) 
' 	LitDI2 0x0006 
' 	VarDefn swTiffScreenOrPrintCapture
' Line #19:
' 	Dim (Const) 
' 	LitDI2 0x0007 
' 	VarDefn swTiffImageType
' Line #20:
' 	Dim (Const) 
' 	LitDI2 0x0008 
' 	VarDefn swTiffCompressionScheme
' Line #21:
' 	Dim (Const) 
' 	LitDI2 0x0009 
' 	VarDefn swTiffPrintDPI
' Line #22:
' 	Dim (Const) 
' 	LitDI2 0x000A 
' 	VarDefn swTiffPrintPaperSize
' Line #23:
' 	Dim (Const) 
' 	LitDI2 0x000B 
' 	VarDefn swTiffPrintScaleFactor
' Line #24:
' Line #25:
' Line #26:
' 	FuncDefn (Sub main())
' Line #27:
' 	SetStmt 
' 	LitStr 0x0014 "SldWorks.Application"
' 	ArgsLd CreateObject 0x0001 
' 	Set swApp 
' Line #28:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set Model 
' Line #29:
' 	Ld Model 
' 	LitNothing 
' 	Is 
' 	Paren 
' 	Not 
' 	IfBlock 
' Line #30:
' 	Ld Model 
' 	MemLd GetType 
' 	St ModType 
' Line #31:
' 	ElseBlock 
' Line #32:
' 	LitStr 0x0045 "You must open a Part, Drawing or Assembly prior to running this macro"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #33:
' 	ExitSub 
' Line #34:
' 	EndIfBlock 
' Line #35:
' Line #36:
' 	Ld ModType 
' 	Ld swDocDRAWING 
' 	Ne 
' 	Paren 
' 	IfBlock 
' Line #37:
' 	LitVarSpecial (True)
' 	St Model3D 
' Line #38:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd Output2D 
' 	MemSt Enabled 
' Line #39:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd PDF 
' 	MemSt Enabled 
' Line #40:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd DXF 
' 	MemSt Enabled 
' Line #41:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd DWG 
' 	MemSt Enabled 
' Line #42:
' Line #43:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd Output3D 
' 	MemSt Enabled 
' Line #44:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd Step 
' 	MemSt Enabled 
' Line #45:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd Para 
' 	MemSt Enabled 
' Line #46:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd STL 
' 	MemSt Enabled 
' Line #47:
' 	ElseBlock 
' Line #48:
' 	LitVarSpecial (True)
' 	St Model3D 
' Line #49:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd Output2D 
' 	MemSt Enabled 
' Line #50:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd PDF 
' 	MemSt Enabled 
' Line #51:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd DXF 
' 	MemSt Enabled 
' Line #52:
' 	LitVarSpecial (True)
' 	Ld JobSelect 
' 	MemLd DWG 
' 	MemSt Enabled 
' Line #53:
' Line #54:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd Output3D 
' 	MemSt Enabled 
' Line #55:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd Step 
' 	MemSt Enabled 
' Line #56:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd Para 
' 	MemSt Enabled 
' Line #57:
' 	LitVarSpecial (False)
' 	Ld JobSelect 
' 	MemLd STL 
' 	MemSt Enabled 
' Line #58:
' 	EndIfBlock 
' Line #59:
' Line #60:
' 	Ld JobSelect 
' 	ArgsMemCall Show 0x0000 
' Line #61:
' Line #62:
' 	EndSub 
' Line #63:
' Line #64:
' apc/The VBA Project/_VBA_Project/VBA/JobSelect - 33415 bytes
' Line #0:
' 	Dim (Const) 
' 	LitDI2 0x0001 
' 	VarDefn swDocPART
' Line #1:
' 	Dim (Const) 
' 	LitDI2 0x0002 
' 	VarDefn swDocASSEMBLY
' Line #2:
' 	Dim (Const) 
' 	LitDI2 0x0003 
' 	VarDefn swDocDRAWING
' Line #3:
' Line #4:
' 	Dim 
' 	VarDefn swApp (As Object)
' Line #5:
' 	Dim 
' 	VarDefn lightweightPartNames
' Line #6:
' 	Dim 
' 	VarDefn suppressedPartNames
' Line #7:
' 	Dim 
' 	VarDefn exportedPartNames
' Line #8:
' 	Dim 
' 	VarDefn ModelType
' Line #9:
' Line #10:
' 	FuncDefn (Sub Cancel_Click())
' Line #11:
' Line #12:
' 	Ld id_FFFF 
' 	ArgsMemCall Hide 0x0000 
' Line #13:
' Line #14:
' 	EndSub 
' Line #15:
' Line #16:
' 	FuncDefn (Sub CommandButton1_Click())
' Line #17:
' Line #18:
' 	LitStr 0x002E "Library : save into the predefined directory, "
' 	Ld vbCrLf 
' 	Concat 
' 	LitStr 0x0038 "Current : save into the same folder that the opened part"
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	LitStr 0x0042 "Please pay attention that the path should NOT finish with a ' \ ' "
' 	Concat 
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #19:
' 	QuoteRem 0x0000 0x004D "MsgBox ("Please pay attention that the path should NOT finish with a ' \ ' ")"
' Line #20:
' Line #21:
' 	EndSub 
' Line #22:
' Line #23:
' 	FuncDefn (Sub compName_Click())
' Line #24:
' Line #25:
' 	EndSub 
' Line #26:
' Line #27:
' 	FuncDefn (Public Sub Ok_Click())
' Line #28:
' 	Dim 
' 	VarDefn Model
' Line #29:
' 	Dim 
' 	VarDefn Ok (As Boolean)
' Line #30:
' 	Dim 
' 	VarDefn i (As Integer)
' Line #31:
' 	Dim 
' 	VarDefn TopName
' 	VarDefn TopNamee
' 	VarDefn TopNameee
' 	VarDefn TopNameLaenge
' 	VarDefn VglString (As String)
' Line #32:
' 	Dim 
' 	VarDefn FullName
' 	VarDefn Source
' 	VarDefn Destination (As String)
' Line #33:
' 	Dim 
' 	VarDefn Action (As String)
' Line #34:
' 	Dim 
' 	VarDefn messages (As String)
' Line #35:
' Line #36:
' 	Dim (Const) 
' 	LitDI2 0x0006 
' 	VarDefn swTiffScreenOrPrintCapture
' Line #37:
' 	Dim (Const) 
' 	LitDI2 0x0007 
' 	VarDefn swTiffImageType
' Line #38:
' 	Dim (Const) 
' 	LitDI2 0x0008 
' 	VarDefn swTiffCompressionScheme
' Line #39:
' 	Dim (Const) 
' 	LitDI2 0x0009 
' 	VarDefn swTiffPrintDPI
' Line #40:
' 	Dim (Const) 
' 	LitDI2 0x000A 
' 	VarDefn swTiffPrintPaperSize
' Line #41:
' 	Dim (Const) 
' 	LitDI2 0x000B 
' 	VarDefn swTiffPrintScaleFactor
' Line #42:
' Line #43:
' 	SetStmt 
' 	LitStr 0x0014 "SldWorks.Application"
' 	ArgsLd CreateObject 0x0001 
' 	Set swApp 
' Line #44:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set Model 
' Line #45:
' 	Ld Model 
' 	MemLd GetType 
' 	St ModelType 
' Line #46:
' 	Ld JobSelect 
' 	MemLd Path 
' 	St Path 
' Line #47:
' 	LitStr 0x0000 ""
' 	St Action 
' Line #48:
' Line #49:
' 	Ld Path 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #50:
' 	LitStr 0x001F "Please enter a destination path"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #51:
' 	GoTo err1 
' Line #52:
' 	ElseBlock 
' Line #53:
' 	Ld Path 
' 	Ld vbDirectory 
' 	ArgsLd Dir 0x0002 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #54:
' 	Ld Path 
' 	ArgsCall MkDir 0x0001 
' Line #55:
' 	EndIfBlock 
' Line #56:
' 	EndIfBlock 
' Line #57:
' Line #58:
' 	Ld ModelType 
' 	Ld swDocASSEMBLY 
' 	Eq 
' 	IfBlock 
' Line #59:
' 	QuoteRem 0x0004 0x0035 " Top-level only: export ONLY the assembly file itself"
' Line #60:
' 	Ld Model 
' 	LitVarSpecial (False)
' 	ArgsCall (Call) handle3D 0x0002 
' Line #61:
' Line #62:
' 	Ld ModelType 
' 	Ld swDocPART 
' 	Eq 
' 	ElseIfBlock 
' Line #63:
' 	Ld Model 
' 	LitVarSpecial (False)
' 	ArgsCall (Call) handle3D 0x0002 
' Line #64:
' 	ElseBlock 
' Line #65:
' 	Ld Model 
' 	ArgsCall (Call) handle2D 0x0001 
' Line #66:
' 	EndIfBlock 
' Line #67:
' Line #68:
' 	Ld messages 
' 	ArgsCall (Call) cleanup 0x0001 
' Line #69:
' Line #70:
' 	ExitSub 
' Line #71:
' Line #72:
' 	Label err1 
' Line #73:
' Line #74:
' 	EndSub 
' Line #75:
' Line #76:
' 	QuoteRem 0x0000 0x0033 "Sub traverseAssembly(swComp As SldWorks.Component2)"
' Line #77:
' 	FuncDefn (Sub traverseAssembly(Model As ))
' Line #78:
' 	QuoteRem 0x0004 0x003F "this recursively traverses all of the components in an assembly"
' Line #79:
' 	Dim 
' 	VarDefn vChildComp (As Variant) 0x0024
' Line #80:
' 	Dim 
' 	VarDefn swChildComp 0x0024
' Line #81:
' 	Dim 
' 	VarDefn i (As Long) 0x0024
' Line #82:
' 	Dim 
' 	VarDefn childlevel (As Long) 0x0024
' Line #83:
' 	Dim 
' 	VarDefn childlevel_temp (As Long) 0x0024
' Line #84:
' 	Dim 
' 	VarDefn ModName (As String) 0x0024
' Line #85:
' 	Dim 
' 	VarDefn ModType (As Integer)
' Line #86:
' 	Dim 
' 	VarDefn childDoc
' Line #87:
' 	Dim 
' 	VarDefn swRootComp
' Line #88:
' 	Dim 
' 	VarDefn swConf
' Line #89:
' 	Dim 
' 	VarDefn confirmResponse (As Integer)
' Line #90:
' 	Dim 
' 	VarDefn suppressionState (As Integer)
' Line #91:
' Line #92:
' 	SetStmt 
' 	Ld Model 
' 	MemLd GetActiveConfiguration 
' 	Set swConf 
' Line #93:
' 	SetStmt 
' 	Ld swConf 
' 	MemLd GetRootComponent 
' 	Set swRootComp 
' Line #94:
' 	Ld swRootComp 
' 	MemLd GetChildren 
' 	St vChildComp 
' Line #95:
' Line #96:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	LitDI2 0x0000 
' 	Ld vChildComp 
' 	FnUBound 0x0000 
' 	For 
' Line #97:
' 	LitDI2 0x0000 
' 	St ModType 
' Line #98:
' 	SetStmt 
' 	Ld i 
' 	ArgsLd vChildComp 0x0001 
' 	Set swChildComp 
' Line #99:
' 	Ld swChildComp 
' 	ArgsMemLd GetSuppression2 0x0000 
' 	St suppressionState 
' Line #100:
' 	Ld suppressionState 
' 	Ld swComponentFullyResolved 
' 	Ne 
' 	IfBlock 
' Line #101:
' 	Ld swChildComp 
' 	ArgsCall handleNonResolvedComp 0x0001 
' Line #102:
' 	ElseBlock 
' Line #103:
' 	SetStmt 
' 	Ld swChildComp 
' 	MemLd GetModelDoc2 
' 	Set childDoc 
' Line #104:
' 	Ld childDoc 
' 	MemLd GetTitle 
' 	St ModName 
' Line #105:
' 	Ld childDoc 
' 	LitNothing 
' 	Is 
' 	Paren 
' 	Not 
' 	IfBlock 
' Line #106:
' 	Ld childDoc 
' 	ArgsMemLd GetType 0x0000 
' 	St ModType 
' Line #107:
' 	EndIfBlock 
' Line #108:
' 	Ld ModType 
' 	Ld swDocASSEMBLY 
' 	Eq 
' 	IfBlock 
' Line #109:
' 	QuoteRem 0x0010 0x0009 "recursive"
' Line #110:
' 	Ld childDoc 
' 	ArgsCall (Call) traverseAssembly 0x0001 
' Line #111:
' 	Ld ModType 
' 	Ld swDocPART 
' 	Eq 
' 	ElseIfBlock 
' Line #112:
' 	Ld ModName 
' 	Ld exportedPartNames 
' 	ArgsLd IsInArray 0x0002 
' 	IfBlock 
' Line #113:
' 	LitStr 0x0020 "skipping additional instance of "
' 	Ld ModName 
' 	Concat 
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #114:
' 	ElseBlock 
' Line #115:
' 	Ld ModName 
' 	Ld exportedPartNames 
' 	FnUBound 0x0000 
' 	ArgsSt exportedPartNames 0x0001 
' Line #116:
' 	OptionBase 
' 	Ld exportedPartNames 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	Add 
' 	Redim (Preserve) exportedPartNames 0x0001 (As Variant)
' Line #117:
' 	LitStr 0x0007 "Export "
' 	Ld ModName 
' 	Add 
' 	LitStr 0x0001 "?"
' 	Add 
' 	Ld vbYesNo 
' 	ArgsLd MsgBox 0x0002 
' 	St confirmResponse 
' Line #118:
' 	Ld confirmResponse 
' 	Ld vbYes 
' 	Eq 
' 	IfBlock 
' Line #119:
' 	Ld childDoc 
' 	LitVarSpecial (True)
' 	ArgsCall (Call) handle3D 0x0002 
' Line #120:
' 	EndIfBlock 
' Line #121:
' 	EndIfBlock 
' Line #122:
' 	ElseBlock 
' Line #123:
' 	LitStr 0x0023 "unexpected document type - aborting"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #124:
' 	ExitSub 
' Line #125:
' 	EndIfBlock 
' Line #126:
' 	EndIfBlock 
' Line #127:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	NextVar 
' Line #128:
' 	EndSub 
' Line #129:
' Line #130:
' Line #131:
' 	FuncDefn (Sub handle3D(Model As ))
' Line #132:
' 	Dim 
' 	VarDefn objName (As String)
' Line #133:
' Line #134:
' 	QuoteRem 0x0000 0x0017 " Get the document title"
' Line #135:
' 	Let 
' 	Ld Model 
' 	MemLd GetTitle 
' 	St TopName 
' Line #136:
' 	Let 
' 	LitStr 0x0008 "Revision"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNamee 
' Line #137:
' 	Let 
' 	LitStr 0x000B "Description"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNameee 
' Line #138:
' 	Let 
' 	LitDI2 0x0000 
' 	St extensionIdx 
' Line #139:
' 	Ld TopName 
' 	FnLen 
' 	St TopNameLaenge 
' Line #140:
' 	QuoteRem 0x0000 0x002D " Get the filename without extension (ObjName)"
' Line #141:
' 	LitDI2 0x0001 
' 	Ld TopName 
' 	LitStr 0x0001 "."
' 	Ld vbTextCompare 
' 	FnInStr4 
' 	St extensionIdx 
' Line #142:
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #143:
' 	QuoteRem 0x0004 0x002A "objName = Left(TopName, TopNameLaenge - 7)"
' Line #144:
' 	Ld TopName 
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St objName 
' Line #145:
' 	ElseBlock 
' Line #146:
' 	Ld TopName 
' 	St objName 
' Line #147:
' 	EndIfBlock 
' Line #148:
' 	Ld JobSelect 
' 	MemLd Step 
' 	IfBlock 
' Line #149:
' 	QuoteRem 0x0004 0x0021 " Model in step Format abspeichern"
' Line #150:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0004 "step"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #151:
' 	OnError err2 
' Line #152:
' 	QuoteRem 0x0004 0x0025 "Model.SaveAs2 FullName, 0, True, True"
' Line #153:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #154:
' 	Ld Action 
' 	LitStr 0x0005 "STEP "
' 	Concat 
' 	St Action 
' Line #155:
' 	EndIfBlock 
' Line #156:
' 	Ld JobSelect 
' 	MemLd STL 
' 	IfBlock 
' Line #157:
' 	Dim 
' 	VarDefn tempPart
' Line #158:
' 	QuoteRem 0x0004 0x0020 " Model in STL Format abspeichern"
' Line #159:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "stl"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #160:
' 	OnError err2 
' Line #161:
' 	QuoteRem 0x0004 0x0025 "Model.SaveAs2 FullName, 0, True, True"
' Line #162:
' Line #163:
' 	Rem 0x0053 " for whatever reason, STLs require special handling when the part is in an assembly"
' Line #164:
' 	Ld isPartOfAssembly 
' 	LitVarSpecial (True)
' 	Eq 
' 	IfBlock 
' Line #165:
' 	Ld Model 
' 	ArgsCall (Call) openPart 0x0001 
' Line #166:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set tempPart 
' Line #167:
' 	Ld tempPart 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #168:
' 	Ld Action 
' 	LitStr 0x0004 "STL "
' 	Concat 
' 	St Action 
' Line #169:
' 	Ld Model 
' 	MemLd GetTitle 
' 	ArgsCall (Call) closePart 0x0001 
' Line #170:
' 	ElseBlock 
' Line #171:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #172:
' 	EndIfBlock 
' Line #173:
' 	EndIfBlock 
' Line #174:
' Line #175:
' 	Ld JobSelect 
' 	MemLd Para 
' 	IfBlock 
' Line #176:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "x_t"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #177:
' 	OnError err2 
' Line #178:
' 	QuoteRem 0x0004 0x0025 "Model.SaveAs2 FullName, 0, True, True"
' Line #179:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #180:
' 	Ld Action 
' 	LitStr 0x0004 "X_t "
' 	Concat 
' 	St Action 
' Line #181:
' 	EndIfBlock 
' Line #182:
' Line #183:
' 	ExitSub 
' Line #184:
' Line #185:
' 	Label err2 
' Line #186:
' 	LitStr 0x0038 "An error occurred in the creation, please check manually"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #187:
' Line #188:
' 	EndSub 
' Line #189:
' Line #190:
' 	FuncDefn (Sub handle2D(Model As ))
' Line #191:
' 	Dim 
' 	VarDefn objName (As String)
' Line #192:
' 	QuoteRem 0x0000 0x0013 "get part properties"
' Line #193:
' 	Ld PDF_PROP1 
' 	ArgsMemCall (Call) main 0x0000 
' Line #194:
' 	QuoteRem 0x0000 0x001D " Get the document title - PDF"
' Line #195:
' 	Let 
' 	LitStr 0x0006 "PartNo"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopName 
' Line #196:
' 	Let 
' 	LitStr 0x0008 "Revision"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNamee 
' Line #197:
' 	Let 
' 	LitStr 0x000B "Description"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNameee 
' Line #198:
' 	Let 
' 	LitDI2 0x0000 
' 	St extensionIdx 
' Line #199:
' 	Ld TopName 
' 	FnLen 
' 	St TopNameLaenge 
' Line #200:
' 	QuoteRem 0x0000 0x002D " Get the filename without extension (ObjName)"
' Line #201:
' 	QuoteRem 0x0000 0x002E " If InStr(1, ".", TopName, vbTextCompare) Then"
' Line #202:
' 	LitDI2 0x0001 
' 	Ld TopName 
' 	LitStr 0x0001 "."
' 	Ld vbTextCompare 
' 	FnInStr4 
' 	St extensionIdx 
' Line #203:
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #204:
' 	QuoteRem 0x0004 0x002A "objName = Left(TopName, TopNameLaenge - 7)"
' Line #205:
' 	Ld TopName 
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St objName 
' Line #206:
' 	ElseBlock 
' Line #207:
' 	Ld TopName 
' 	St objName 
' Line #208:
' 	EndIfBlock 
' Line #209:
' 	Ld JobSelect 
' 	MemLd DXF 
' 	IfBlock 
' Line #210:
' 	QuoteRem 0x0004 0x0014 " Model in dxf-Format"
' Line #211:
' 	QuoteRem 0x0004 0x0010 "set up full name"
' Line #212:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "dxf"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #213:
' 	SetStmt 
' 	Ld Model 
' 	ArgsMemLd GetCurrentSheet 0x0000 
' 	Set Sheet 
' Line #214:
' 	LitDI2 0x0000 
' 	Ld Sheet 
' 	ArgsMemLd GetProperties 0x0000 
' 	IndexLd 0x0001 
' 	St PaperSize 
' Line #215:
' 	OnError err2 
' Line #216:
' 	QuoteRem 0x0004 0x0025 "Model.SaveAs2 FullName, 0, True, True"
' Line #217:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #218:
' Line #219:
' 	Ld Action 
' 	LitStr 0x0004 "DXF "
' 	Concat 
' 	St Action 
' Line #220:
' 	EndIfBlock 
' Line #221:
' Line #222:
' 	Ld JobSelect 
' 	MemLd PDF 
' 	IfBlock 
' Line #223:
' 	QuoteRem 0x0004 0x0020 " Model in pdf-Format abspeichern"
' Line #224:
' 	QuoteRem 0x0004 0x0010 "set up full name"
' Line #225:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "pdf"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #226:
' 	SetStmt 
' 	Ld Model 
' 	ArgsMemLd GetCurrentSheet 0x0000 
' 	Set Sheet 
' Line #227:
' 	LitDI2 0x0000 
' 	Ld Sheet 
' 	ArgsMemLd GetProperties 0x0000 
' 	IndexLd 0x0001 
' 	St PaperSize 
' Line #228:
' 	OnError err2 
' Line #229:
' 	QuoteRem 0x0004 0x0025 "Model.SaveAs2 FullName, 0, True, True"
' Line #230:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #231:
' 	Ld Action 
' 	LitStr 0x0004 "PDF "
' 	Concat 
' 	St Action 
' Line #232:
' 	EndIfBlock 
' Line #233:
' Line #234:
' 	Ld JobSelect 
' 	MemLd DWG 
' 	IfBlock 
' Line #235:
' 	QuoteRem 0x0004 0x0020 " Model in dwg-Format abspeichern"
' Line #236:
' 	QuoteRem 0x0004 0x0010 "set up full name"
' Line #237:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "dwg"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #238:
' 	SetStmt 
' 	Ld Model 
' 	ArgsMemLd GetCurrentSheet 0x0000 
' 	Set Sheet 
' Line #239:
' 	LitDI2 0x0000 
' 	Ld Sheet 
' 	ArgsMemLd GetProperties 0x0000 
' 	IndexLd 0x0001 
' 	St PaperSize 
' Line #240:
' 	OnError err2 
' Line #241:
' 	QuoteRem 0x0004 0x0025 "Model.SaveAs2 FullName, 0, True, True"
' Line #242:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #243:
' 	Ld Action 
' 	LitStr 0x0004 "DWG "
' 	Concat 
' 	St Action 
' Line #244:
' 	EndIfBlock 
' Line #245:
' Line #246:
' 	ExitSub 
' Line #247:
' Line #248:
' 	Label err2 
' Line #249:
' 	LitStr 0x0038 "An error occurred in the creation, please check manually"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #250:
' Line #251:
' 	EndSub 
' Line #252:
' Line #253:
' 	FuncDefn (Function IsInArray(stringToBeFound As String) As Boolean)
' Line #254:
' 	Ld arr 
' 	Ld stringToBeFound 
' 	ArgsLd Filter 0x0002 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	UMi 
' 	Gt 
' 	Paren 
' 	St IsInArray 
' Line #255:
' 	EndFunc 
' Line #256:
' Line #257:
' 	FuncDefn (Function handleNonResolvedComp(comp As ))
' Line #258:
' 	Dim 
' 	VarDefn status (As Integer)
' Line #259:
' 	Ld comp 
' 	MemLd GetSuppression2 
' 	St status 
' Line #260:
' 	Ld status 
' 	Ld swComponentLightweight 
' 	Eq 
' 	Ld status 
' 	Ld swComponentFullyLightweight 
' 	Eq 
' 	Or 
' 	IfBlock 
' Line #261:
' 	Ld comp 
' 	MemLd Name2 
' 	Ld lightweightPartNames 
' 	FnUBound 0x0000 
' 	ArgsSt lightweightPartNames 0x0001 
' Line #262:
' 	OptionBase 
' 	Ld lightweightPartNames 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	Add 
' 	Redim (Preserve) lightweightPartNames 0x0001 (As Variant)
' Line #263:
' 	Ld status 
' 	Ld swComponentFullyResolved 
' 	Ne 
' 	ElseIfBlock 
' Line #264:
' 	Ld comp 
' 	MemLd Name2 
' 	Ld suppressedPartNames 
' 	FnUBound 0x0000 
' 	ArgsSt suppressedPartNames 0x0001 
' Line #265:
' 	OptionBase 
' 	Ld suppressedPartNames 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	Add 
' 	Redim (Preserve) suppressedPartNames 0x0001 (As Variant)
' Line #266:
' 	EndIfBlock 
' Line #267:
' 	EndFunc 
' Line #268:
' Line #269:
' 	FuncDefn (Function openPart(Model As ))
' Line #270:
' 	Dim 
' 	VarDefn pathName (As String)
' Line #271:
' 	Dim 
' 	VarDefn nRetval (As Long)
' Line #272:
' Line #273:
' 	Ld Model 
' 	MemLd GetPathName 
' 	St pathName 
' Line #274:
' 	QuoteRem 0x0000 0x0016 "Debug.Print (pathName)"
' Line #275:
' 	SetStmt 
' 	Ld pathName 
' 	LitVarSpecial (False)
' 	Ld nRetval 
' 	Ld swApp 
' 	ArgsMemLd ActivateDoc2 0x0003 
' 	Set swCompModel 
' Line #276:
' 	EndFunc 
' Line #277:
' Line #278:
' 	FuncDefn (Function closePart(partName As String))
' Line #279:
' 	QuoteRem 0x0004 0x0023 "Debug.Print ("closing " & partName)"
' Line #280:
' 	Ld partName 
' 	Paren 
' 	Ld swApp 
' 	ArgsMemCall CloseDoc 0x0001 
' Line #281:
' 	EndFunc 
' Line #282:
' Line #283:
' 	FuncDefn (Function saveAs(Model))
' Line #284:
' 	Ld FullName 
' 	LitDI2 0x0000 
' 	LitVarSpecial (True)
' 	LitVarSpecial (False)
' 	Ld Model 
' 	ArgsMemCall SaveAs2 0x0004 
' Line #285:
' 	EndFunc 
' Line #286:
' Line #287:
' 	FuncDefn (Function setupFullName(ByVal objName As Variant) As String)
' Line #288:
' 	Dim 
' 	VarDefn theFullName (As String)
' Line #289:
' 	Dim 
' 	VarDefn fileName (As String)
' Line #290:
' Line #291:
' 	QuoteRem 0x0004 0x0034 " Build filename: [PartNo]-Rev [Revision].[extension]"
' Line #292:
' 	Ld objName 
' 	LitStr 0x0005 "-Rev "
' 	Concat 
' 	Ld TopNamee 
' 	Concat 
' 	LitStr 0x0001 "."
' 	Concat 
' 	Ld extension 
' 	Concat 
' 	St fileName 
' Line #293:
' Line #294:
' 	Ld JobSelect 
' 	MemLd Sort 
' 	IfBlock 
' Line #295:
' 	Ld Path 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Ld extension 
' 	ArgsLd UCase 0x0001 
' 	Concat 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Ld vbDirectory 
' 	ArgsLd Dir 0x0002 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #296:
' 	Ld Path 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Ld extension 
' 	ArgsLd UCase 0x0001 
' 	Concat 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Paren 
' 	ArgsCall MkDir 0x0001 
' Line #297:
' 	EndIfBlock 
' Line #298:
' 	Ld Path 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Ld extension 
' 	ArgsLd UCase 0x0001 
' 	Concat 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Ld fileName 
' 	Concat 
' 	St theFullName 
' Line #299:
' 	ElseBlock 
' Line #300:
' 	Ld Path 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Ld fileName 
' 	Concat 
' 	St theFullName 
' Line #301:
' 	EndIfBlock 
' Line #302:
' Line #303:
' 	Ld theFullName 
' 	St setupFullName 
' Line #304:
' 	EndFunc 
' Line #305:
' Line #306:
' 	FuncDefn (Function cleanup(messages As String))
' Line #307:
' 	Ld JobSelect 
' 	ArgsMemCall Hide 0x0000 
' Line #308:
' Line #309:
' 	Ld ModelType 
' 	Ld swDocASSEMBLY 
' 	Eq 
' 	IfBlock 
' Line #310:
' Line #311:
' 	Dim 
' 	VarDefn _B_var_k (As Long)
' Line #312:
' Line #313:
' 	QuoteRem 0x0008 0x0022 "--- Guard lightweightPartNames ---"
' Line #314:
' 	OnError (Resume Next) 
' Line #315:
' 	Ld lightweightPartNames 
' 	FnUBound 0x0000 
' 	St _B_var_k 
' Line #316:
' 	Ld Err 
' 	MemLd ub 
' 	LitDI2 0x0000 
' 	Eq 
' 	IfBlock 
' Line #317:
' 	Ld _B_var_k 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #318:
' 	LitStr 0x002D "The following lightweight parts were skipped:"
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #319:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	LitDI2 0x0001 
' 	Ld _B_var_k 
' 	For 
' Line #320:
' 	Ld messages 
' 	Ld i 
' 	ArgsLd lightweightPartNames 0x0001 
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #321:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	NextVar 
' Line #322:
' 	EndIfBlock 
' Line #323:
' 	EndIfBlock 
' Line #324:
' 	Ld Err 
' 	ArgsMemCall Number 0x0000 
' Line #325:
' 	OnError (GoTo 0) 
' Line #326:
' Line #327:
' 	QuoteRem 0x0008 0x0021 "--- Guard suppressedPartNames ---"
' Line #328:
' 	OnError (Resume Next) 
' Line #329:
' 	Ld suppressedPartNames 
' 	FnUBound 0x0000 
' 	St _B_var_k 
' Line #330:
' 	Ld Err 
' 	MemLd ub 
' 	LitDI2 0x0000 
' 	Eq 
' 	IfBlock 
' Line #331:
' 	Ld _B_var_k 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #332:
' 	Ld messages 
' 	FnLen 
' 	LitDI2 0x0000 
' 	Gt 
' 	IfBlock 
' Line #333:
' 	Ld messages 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #334:
' 	EndIfBlock 
' Line #335:
' 	Ld messages 
' 	LitStr 0x002C "The following suppressed parts were skipped:"
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #336:
' 	StartForVariable 
' 	Ld k 
' 	EndForVariable 
' 	LitDI2 0x0001 
' 	Ld _B_var_k 
' 	For 
' Line #337:
' 	Ld messages 
' 	Ld k 
' 	ArgsLd suppressedPartNames 0x0001 
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #338:
' 	StartForVariable 
' 	Ld k 
' 	EndForVariable 
' 	NextVar 
' Line #339:
' 	EndIfBlock 
' Line #340:
' 	EndIfBlock 
' Line #341:
' 	Ld Err 
' 	ArgsMemCall Number 0x0000 
' Line #342:
' 	OnError (GoTo 0) 
' Line #343:
' Line #344:
' 	EndIfBlock 
' Line #345:
' Line #346:
' 	LitStr 0x0009 "Completed"
' 	Ld vbCrLf 
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	Ld messages 
' 	Concat 
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #347:
' 	EndFunc 
' Line #348:
' Line #349:
' 	Rem 0x0041 " no longer used.  replaced by Library_Click() and Current_Click()"
' Line #350:
' 	FuncDefn (Public Sub ToggleDir_Click())
' Line #351:
' Line #352:
' 	Dim 
' 	VarDefn swApp (As Object)
' Line #353:
' 	Dim 
' 	VarDefn Model (As Object)
' Line #354:
' 	SetStmt 
' 	LitStr 0x0014 "SldWorks.Application"
' 	ArgsLd CreateObject 0x0001 
' 	Set swApp 
' Line #355:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set Model 
' Line #356:
' Line #357:
' 	Dim 
' 	VarDefn Fullpath (As String)
' Line #358:
' 	QuoteRem 0x0000 0x001B "Dim Fullpathlgth As Integer"
' Line #359:
' 	QuoteRem 0x0000 0x0015 "Dim DocName As String"
' Line #360:
' 	QuoteRem 0x0000 0x001A "Dim DocNamelgth As Integer"
' Line #361:
' 	QuoteRem 0x0000 0x0017 "Dim Charkeep As Integer"
' Line #362:
' 	Dim 
' 	VarDefn lastPathSepIdx (As Integer)
' Line #363:
' Line #364:
' 	Ld ToggleDir 
' 	IfBlock 
' Line #365:
' 	LitStr 0x0007 "Current"
' 	Ld ToggleDir 
' 	MemSt Caption 
' Line #366:
' 	Ld Model 
' 	MemLd GetPathName 
' 	St Fullpath 
' Line #367:
' 	QuoteRem 0x0004 0x0016 "Debug.Print (Fullpath)"
' Line #368:
' 	Ld Fullpath 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #369:
' 	LitStr 0x002D "Active folder not found ! Is the model saved?"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #370:
' 	GoTo err3 
' Line #371:
' 	EndIfBlock 
' Line #372:
' 	Ld Fullpath 
' 	LitStr 0x0001 "\"
' 	ArgsLd InStrRev 0x0002 
' 	St lastPathSepIdx 
' Line #373:
' 	Ld Fullpath 
' 	Ld lastPathSepIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St Path 
' Line #374:
' 	QuoteRem 0x0000 0x0025 "    DocNamelgth = Len(Model.GetTitle)"
' Line #375:
' 	QuoteRem 0x0000 0x0020 "    Fullpathlgth = Len(Fullpath)"
' Line #376:
' 	QuoteRem 0x0000 0x0019 "    If Fullpath = "" Then"
' Line #377:
' 	QuoteRem 0x0000 0x0040 "        MsgBox ("Active folder not found ! Is the model saved?")"
' Line #378:
' 	QuoteRem 0x0000 0x0011 "        GoTo err3"
' Line #379:
' 	QuoteRem 0x0000 0x000A "    End If"
' Line #380:
' 	QuoteRem 0x0000 0x001A "    Debug.Print (Fullpath)"
' Line #381:
' 	QuoteRem 0x0000 0x0013 "    If Model3D Then"
' Line #382:
' 	QuoteRem 0x0000 0x0032 "        'Charkeep = Fullpathlgth - DocNamelgth - 7"
' Line #383:
' 	QuoteRem 0x0000 0x002D "        Charkeep = Fullpathlgth - DocNamelgth"
' Line #384:
' 	QuoteRem 0x0000 0x0008 "    Else"
' Line #385:
' 	QuoteRem 0x0000 0x0031 "        Charkeep = Fullpathlgth - DocNamelgth + 2"
' Line #386:
' 	QuoteRem 0x0000 0x000A "    End If"
' Line #387:
' 	QuoteRem 0x0000 0x0023 "    Path = Left(Fullpath, Charkeep)"
' Line #388:
' Line #389:
' 	QuoteRem 0x0004 0x0012 "Debug.Print (Path)"
' Line #390:
' 	ElseBlock 
' Line #391:
' Line #392:
' 	Label err3 
' Line #393:
' Line #394:
' 	LitStr 0x0007 "Library"
' 	Ld ToggleDir 
' 	MemSt Caption 
' Line #395:
' 	LitVarSpecial (False)
' 	Ld ToggleDir 
' 	MemSt Value 
' Line #396:
' 	LitStr 0x0025 "C:\Users\MikeMurray\Desktop\MJ-Export"
' 	Ld id_FFFF 
' 	MemSt Path 
' Line #397:
' Line #398:
' 	EndIfBlock 
' Line #399:
' Line #400:
' 	EndSub 
' Line #401:
' 	Rem 0x0013 " end no longer used"
' Line #402:
' Line #403:
' 	FuncDefn (Sub Library_Click())
' Line #404:
' 	LitStr 0x0025 "C:\Users\MikeMurray\Desktop\MJ-Export"
' 	Ld id_FFFF 
' 	MemSt Path 
' Line #405:
' 	EndSub 
' Line #406:
' Line #407:
' 	FuncDefn (Sub Current_Click())
' Line #408:
' 	Dim 
' 	VarDefn swApp (As Object)
' Line #409:
' 	Dim 
' 	VarDefn Model (As Object)
' Line #410:
' 	Dim 
' 	VarDefn Fullpath (As String)
' Line #411:
' 	Dim 
' 	VarDefn lastPathSepIdx (As Integer)
' Line #412:
' Line #413:
' 	SetStmt 
' 	LitStr 0x0014 "SldWorks.Application"
' 	ArgsLd CreateObject 0x0001 
' 	Set swApp 
' Line #414:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set Model 
' Line #415:
' 	Ld Model 
' 	MemLd GetPathName 
' 	St Fullpath 
' Line #416:
' 	QuoteRem 0x0000 0x0016 "Debug.Print (Fullpath)"
' Line #417:
' 	Ld Fullpath 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #418:
' 	LitStr 0x002D "Active folder not found ! Is the model saved?"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #419:
' 	GoTo err3 
' Line #420:
' 	EndIfBlock 
' Line #421:
' 	Ld Fullpath 
' 	LitStr 0x0001 "\"
' 	ArgsLd InStrRev 0x0002 
' 	St lastPathSepIdx 
' Line #422:
' 	Ld Fullpath 
' 	Ld lastPathSepIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St Path 
' Line #423:
' 	QuoteRem 0x0000 0x002C "Me.Path = Left(Fullpath, lastPathSepIdx - 1)"
' Line #424:
' 	ExitSub 
' Line #425:
' Line #426:
' 	Label err3 
' Line #427:
' 	LitStr 0x0025 "C:\Users\MikeMurray\Desktop\MJ-Export"
' 	Ld id_FFFF 
' 	MemSt Path 
' Line #428:
' 	EndSub 
' Line #429:
' apc/The VBA Project/_VBA_Project/VBA/PDF_PROP1 - 11254 bytes
' Line #0:
' 	Dim (Const) 
' 	LitStr 0x001B "PartNo,Description,Revision"
' 	VarDefn PRP_NAMES (As String)
' Line #1:
' Line #2:
' Line #3:
' 	Dim 
' 	VarDefn swApp
' Line #4:
' Line #5:
' 	FuncDefn (Sub main())
' Line #6:
' Line #7:
' 	SetStmt 
' 	Ld Application 
' 	MemLd SldWorks 
' 	Set swApp 
' Line #8:
' Line #9:
' 	OnError catch 
' Line #10:
' Line #11:
' 	Label try 
' Line #12:
' Line #13:
' 	Dim 
' 	VarDefn swDraw
' Line #14:
' Line #15:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set swDraw 
' Line #16:
' Line #17:
' 	Ld swDraw 
' 	LitNothing 
' 	Is 
' 	IfBlock 
' Line #18:
' 	Ld vbError 
' 	ParamOmitted 
' 	LitStr 0x0017 "Please open the drawing"
' 	Ld Err 
' 	ArgsMemCall Raise 0x0003 
' Line #19:
' 	EndIfBlock 
' Line #20:
' Line #21:
' 	Dim 
' 	VarDefn vPrpNames (As Variant)
' Line #22:
' 	ArgsLd GetPropertyNames 0x0000 
' 	St vPrpNames 
' Line #23:
' Line #24:
' 	Dim 
' 	VarDefn swPrpsView
' Line #25:
' 	SetStmt 
' 	Ld swDraw 
' 	ArgsLd GetPropertiesView 0x0001 
' 	Set swPrpsView 
' Line #26:
' Line #27:
' 	Ld swPrpsView 
' 	LitNothing 
' 	Is 
' 	IfBlock 
' Line #28:
' 	Ld vbError 
' 	ParamOmitted 
' 	LitStr 0x002F "Failed to find the drawing view with properties"
' 	Ld Err 
' 	ArgsMemCall Raise 0x0003 
' Line #29:
' 	EndIfBlock 
' Line #30:
' Line #31:
' 	Dim 
' 	VarDefn i (As Integer)
' Line #32:
' Line #33:
' 	Dim 
' 	VarDefn swDrwPrpMgr
' Line #34:
' 	SetStmt 
' 	LitStr 0x0000 ""
' 	Ld swDraw 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	Set swDrwPrpMgr 
' Line #35:
' Line #36:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	LitDI2 0x0000 
' 	Ld vPrpNames 
' 	FnUBound 0x0000 
' 	For 
' Line #37:
' Line #38:
' 	Dim 
' 	VarDefn prpName (As String)
' Line #39:
' 	Dim 
' 	VarDefn prpVal (As String)
' Line #40:
' Line #41:
' 	Ld i 
' 	ArgsLd vPrpNames 0x0001 
' 	St prpName 
' Line #42:
' 	Ld swPrpsView 
' 	Ld prpName 
' 	ArgsLd GetPropertyValue 0x0002 
' 	St prpVal 
' Line #43:
' Line #44:
' 	Ld prpName 
' 	Ld swCustomInfoType_e 
' 	MemLd swCustomInfoText 
' 	Ld prpVal 
' 	Ld swDrwPrpMgr 
' 	ArgsMemCall Add2 0x0003 
' Line #45:
' 	Ld prpName 
' 	Ld prpVal 
' 	Ld swDrwPrpMgr 
' 	ArgsMemCall Set 0x0002 
' Line #46:
' Line #47:
' 	StartForVariable 
' 	Next 
' Line #48:
' Line #49:
' 	GoTo finally 
' Line #50:
' Line #51:
' 	Label catch 
' Line #52:
' 	Ld Err 
' 	MemLd Description 
' 	Ld swMessageBoxIcon_e 
' 	MemLd swMbStop 
' 	Ld swMessageBoxBtn_e 
' 	MemLd swMbOk 
' 	Ld swApp 
' 	ArgsMemCall SendMsgToUser2 0x0003 
' Line #53:
' 	Label finally 
' Line #54:
' Line #55:
' 	EndSub 
' Line #56:
' Line #57:
' 	FuncDefn (Function GetPropertyValue(view As ))
' Line #58:
' Line #59:
' 	Dim 
' 	VarDefn swViewDoc
' Line #60:
' 	SetStmt 
' 	Ld view 
' 	MemLd ReferencedDocument 
' 	Set swViewDoc 
' Line #61:
' Line #62:
' 	Ld swViewDoc 
' 	LitNothing 
' 	Is 
' 	IfBlock 
' Line #63:
' 	Ld vbError 
' 	ParamOmitted 
' 	LitStr 0x005D "Cannot get document from the view. Make sure view is not empty and document is not lightweigh"
' 	Ld Err 
' 	ArgsMemCall Raise 0x0003 
' Line #64:
' 	EndIfBlock 
' Line #65:
' Line #66:
' 	Dim 
' 	VarDefn prpVal (As String)
' Line #67:
' Line #68:
' 	Dim 
' 	VarDefn swCustPrpMgr
' Line #69:
' 	SetStmt 
' 	Ld view 
' 	MemLd ReferencedConfiguration 
' 	Ld swViewDoc 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	Set swCustPrpMgr 
' Line #70:
' Line #71:
' 	Ld prpName 
' 	LitVarSpecial (False)
' 	LitStr 0x0000 ""
' 	Ld prpVal 
' 	Ld swCustPrpMgr 
' 	ArgsMemCall Get3 0x0004 
' Line #72:
' Line #73:
' 	Ld prpVal 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #74:
' 	SetStmt 
' 	LitStr 0x0000 ""
' 	Ld swViewDoc 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	Set swCustPrpMgr 
' Line #75:
' Line #76:
' 	Ld prpName 
' 	LitVarSpecial (False)
' 	LitStr 0x0000 ""
' 	Ld prpVal 
' 	Ld swCustPrpMgr 
' 	ArgsMemCall Get3 0x0004 
' Line #77:
' 	EndIfBlock 
' Line #78:
' Line #79:
' 	Ld prpVal 
' 	St GetPropertyValue 
' Line #80:
' Line #81:
' 	EndFunc 
' Line #82:
' Line #83:
' 	FuncDefn (Function GetPropertyNames() As Variant)
' Line #84:
' Line #85:
' 	Dim 
' 	VarDefn prpNames (As String)
' Line #86:
' 	Ld PRP_NAMES 
' 	St prpNames 
' Line #87:
' Line #88:
' 	Ld prpNames 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #89:
' 	LitStr 0x004B "Please specify comma separated custom property names to transfer to drawing"
' 	ArgsLd InputBox 0x0001 
' 	St prpNames 
' Line #90:
' 	EndIfBlock 
' Line #91:
' Line #92:
' 	Ld prpNames 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #93:
' 	End 
' Line #94:
' 	EndIfBlock 
' Line #95:
' Line #96:
' 	Dim 
' 	VarDefn vPrpNames (As Variant)
' Line #97:
' 	Ld prpNames 
' 	LitStr 0x0001 ","
' 	ArgsLd Split 0x0002 
' 	St vPrpNames 
' Line #98:
' Line #99:
' 	Dim 
' 	VarDefn i (As Integer)
' Line #100:
' Line #101:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	LitDI2 0x0000 
' 	Ld vPrpNames 
' 	FnUBound 0x0000 
' 	For 
' Line #102:
' 	Ld i 
' 	ArgsLd vPrpNames 0x0001 
' 	Coerce (Str) 
' 	ArgsLd Trim 0x0001 
' 	Ld i 
' 	ArgsSt vPrpNames 0x0001 
' Line #103:
' 	StartForVariable 
' 	Next 
' Line #104:
' Line #105:
' 	Ld vPrpNames 
' 	St GetPropertyNames 
' Line #106:
' Line #107:
' 	EndFunc 
' Line #108:
' Line #109:
' 	FuncDefn (Function GetPropertiesView(draw As ) As <crash>)
' Line #110:
' Line #111:
' 	Dim 
' 	VarDefn swSelMgr
' Line #112:
' 	SetStmt 
' 	Ld draw 
' 	MemLd SelectionManager 
' 	Set swSelMgr 
' Line #113:
' Line #114:
' 	Dim 
' 	VarDefn SelectionManager
' Line #115:
' 	SetStmt 
' 	LitDI2 0x0001 
' 	LitDI2 0x0001 
' 	UMi 
' 	Ld swSelMgr 
' 	ArgsMemLd swCustPrpView 0x0002 
' 	Set SelectionManager 
' Line #116:
' Line #117:
' 	Ld SelectionManager 
' 	LitNothing 
' 	Is 
' 	Not 
' 	IfBlock 
' Line #118:
' 	SetStmt 
' 	Ld SelectionManager 
' 	Set GetPropertiesView 
' Line #119:
' 	ExitFunc 
' Line #120:
' 	EndIfBlock 
' Line #121:
' Line #122:
' 	Dim 
' 	VarDefn GetSelectedObjectsDrawingView2 (As Variant)
' Line #123:
' 	Ld draw 
' 	MemLd vSheetNames 
' 	St GetSelectedObjectsDrawingView2 
' Line #124:
' Line #125:
' 	Dim 
' 	VarDefn i (As Integer)
' Line #126:
' Line #127:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	LitDI2 0x0000 
' 	Ld GetSelectedObjectsDrawingView2 
' 	FnUBound 0x0000 
' 	For 
' Line #128:
' Line #129:
' 	Dim 
' 	VarDefn GetSheetNames
' Line #130:
' 	SetStmt 
' 	Ld i 
' 	ArgsLd GetSelectedObjectsDrawingView2 0x0001 
' 	Ld draw 
' 	ArgsMemLd Sheet 0x0001 
' 	Set GetSheetNames 
' Line #131:
' Line #132:
' 	Dim 
' 	VarDefn swSheet (As String)
' Line #133:
' 	Ld GetSheetNames 
' 	MemLd custPrpViewName 
' 	St swSheet 
' Line #134:
' Line #135:
' 	Dim 
' 	VarDefn CustomPropertyView (As Variant)
' Line #136:
' 	Ld GetSheetNames 
' 	ArgsMemLd vViews 0x0000 
' 	St CustomPropertyView 
' Line #137:
' Line #138:
' 	Dim 
' 	VarDefn GetViews (As Integer)
' Line #139:
' Line #140:
' 	StartForVariable 
' 	Ld GetViews 
' 	EndForVariable 
' 	LitDI2 0x0000 
' 	Ld CustomPropertyView 
' 	FnUBound 0x0000 
' 	For 
' Line #141:
' Line #142:
' 	Dim 
' 	VarDefn j
' Line #143:
' 	SetStmt 
' 	Ld GetViews 
' 	ArgsLd CustomPropertyView 0x0001 
' 	Set j 
' Line #144:
' Line #145:
' 	Ld j 
' 	MemLd Name 
' 	ArgsLd swView 0x0001 
' 	Ld swSheet 
' 	ArgsLd swView 0x0001 
' 	Eq 
' 	IfBlock 
' Line #146:
' 	SetStmt 
' 	Ld j 
' 	Set SelectionManager 
' Line #147:
' 	ExitFor 
' Line #148:
' 	EndIfBlock 
' Line #149:
' Line #150:
' 	StartForVariable 
' 	Next 
' Line #151:
' Line #152:
' 	Ld SelectionManager 
' 	LitNothing 
' 	Is 
' 	IfBlock 
' Line #153:
' 	SetStmt 
' 	LitDI2 0x0000 
' 	ArgsLd CustomPropertyView 0x0001 
' 	Set SelectionManager 
' Line #154:
' 	EndIfBlock 
' Line #155:
' Line #156:
' 	StartForVariable 
' 	Next 
' Line #157:
' Line #158:
' 	SetStmt 
' 	Ld SelectionManager 
' 	Set GetPropertiesView 
' Line #159:
' Line #160:
' 	LitStr 0x0026 "MODEL PROPERTIES IMPORTED SUCCESSFULLY"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #161:
' Line #162:
' 	EndFunc 
' Line #163:
