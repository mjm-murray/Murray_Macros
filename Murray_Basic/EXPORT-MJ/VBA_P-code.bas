' Processing file: C:\Users\mmurray\Documents\GitHub\Murray_Macros\EXPORT-MJ.swp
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
' apc/The VBA Project/_VBA_Project/VBA/JobSelect - 32991 bytes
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
' 	Ld id_FFFF 
' 	ArgsMemCall Hide 0x0000 
' Line #12:
' 	EndSub 
' Line #13:
' Line #14:
' 	FuncDefn (Sub CommandButton1_Click())
' Line #15:
' 	LineCont 0x0008 06 00 0C 00 0A 00 0C 00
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
' Line #16:
' 	EndSub 
' Line #17:
' Line #18:
' 	FuncDefn (Sub compName_Click())
' Line #19:
' 	EndSub 
' Line #20:
' Line #21:
' 	FuncDefn (Public Sub Ok_Click())
' Line #22:
' 	Dim 
' 	VarDefn Model
' Line #23:
' 	Dim 
' 	VarDefn Ok (As Boolean)
' Line #24:
' 	Dim 
' 	VarDefn i (As Integer)
' Line #25:
' 	Dim 
' 	VarDefn TopName
' 	VarDefn TopNamee
' 	VarDefn TopNameee
' 	VarDefn TopNameLaenge
' 	VarDefn VglString (As String)
' Line #26:
' 	Dim 
' 	VarDefn FullName
' 	VarDefn Source
' 	VarDefn Destination (As String)
' Line #27:
' 	Dim 
' 	VarDefn Action (As String)
' Line #28:
' 	Dim 
' 	VarDefn messages (As String)
' Line #29:
' Line #30:
' 	Dim (Const) 
' 	LitDI2 0x0006 
' 	VarDefn swTiffScreenOrPrintCapture
' Line #31:
' 	Dim (Const) 
' 	LitDI2 0x0007 
' 	VarDefn swTiffImageType
' Line #32:
' 	Dim (Const) 
' 	LitDI2 0x0008 
' 	VarDefn swTiffCompressionScheme
' Line #33:
' 	Dim (Const) 
' 	LitDI2 0x0009 
' 	VarDefn swTiffPrintDPI
' Line #34:
' 	Dim (Const) 
' 	LitDI2 0x000A 
' 	VarDefn swTiffPrintPaperSize
' Line #35:
' 	Dim (Const) 
' 	LitDI2 0x000B 
' 	VarDefn swTiffPrintScaleFactor
' Line #36:
' Line #37:
' 	SetStmt 
' 	LitStr 0x0014 "SldWorks.Application"
' 	ArgsLd CreateObject 0x0001 
' 	Set swApp 
' Line #38:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set Model 
' Line #39:
' 	Ld Model 
' 	MemLd GetType 
' 	St ModelType 
' Line #40:
' 	Ld JobSelect 
' 	MemLd Path 
' 	St Path 
' Line #41:
' 	LitStr 0x0000 ""
' 	St Action 
' Line #42:
' Line #43:
' 	Ld Path 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #44:
' 	LitStr 0x001F "Please enter a destination path"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #45:
' 	GoTo err1 
' Line #46:
' 	ElseBlock 
' Line #47:
' 	Ld Path 
' 	Ld vbDirectory 
' 	ArgsLd Dir 0x0002 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #48:
' 	Ld Path 
' 	ArgsCall MkDir 0x0001 
' Line #49:
' 	EndIfBlock 
' Line #50:
' 	EndIfBlock 
' Line #51:
' Line #52:
' 	Ld ModelType 
' 	Ld swDocASSEMBLY 
' 	Eq 
' 	Ld ModelType 
' 	Ld swDocPART 
' 	Eq 
' 	Or 
' 	IfBlock 
' Line #53:
' 	Ld JobSelect 
' 	MemLd Step 
' 	LitVarSpecial (False)
' 	Eq 
' 	Ld JobSelect 
' 	MemLd Para 
' 	LitVarSpecial (False)
' 	Eq 
' 	And 
' 	Ld JobSelect 
' 	MemLd STL 
' 	LitVarSpecial (False)
' 	Eq 
' 	And 
' 	IfBlock 
' Line #54:
' 	LitStr 0x001B "Please select an ouput type"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #55:
' 	GoTo err1 
' Line #56:
' 	EndIfBlock 
' Line #57:
' 	ElseBlock 
' Line #58:
' 	QuoteRem 0x0008 0x000C "2D component"
' Line #59:
' 	Ld JobSelect 
' 	MemLd PDF 
' 	LitVarSpecial (False)
' 	Eq 
' 	Ld JobSelect 
' 	MemLd DXF 
' 	LitVarSpecial (False)
' 	Eq 
' 	And 
' 	Ld JobSelect 
' 	MemLd DWG 
' 	LitVarSpecial (False)
' 	Eq 
' 	And 
' 	IfBlock 
' Line #60:
' 	LitStr 0x001B "Please select an ouput type"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #61:
' 	GoTo err1 
' Line #62:
' 	EndIfBlock 
' Line #63:
' 	EndIfBlock 
' Line #64:
' Line #65:
' 	Ld ModelType 
' 	Ld swDocASSEMBLY 
' 	Eq 
' 	IfBlock 
' Line #66:
' Line #67:
' 	QuoteRem 0x0008 0x0039 "Initialize arrays so traverseAssembly/cleanup never crash"
' Line #68:
' 	OptionBase 
' 	LitDI2 0x0001 
' 	Redim exportedPartNames 0x0001 (As Variant)
' Line #69:
' 	OptionBase 
' 	LitDI2 0x0001 
' 	Redim lightweightPartNames 0x0001 (As Variant)
' Line #70:
' 	OptionBase 
' 	LitDI2 0x0001 
' 	Redim suppressedPartNames 0x0001 (As Variant)
' Line #71:
' Line #72:
' 	QuoteRem 0x0008 0x0032 "Prompt ONLY when some 3D export option is selected"
' Line #73:
' 	Ld JobSelect 
' 	MemLd Step 
' 	Ld JobSelect 
' 	MemLd STL 
' 	Or 
' 	Ld JobSelect 
' 	MemLd Para 
' 	Or 
' 	IfBlock 
' Line #74:
' 	Dim 
' 	VarDefn exportSubs
' Line #75:
' 	LineCont 0x0014 04 00 10 00 0A 00 10 00 0E 00 10 00 12 00 10 00 14 00 10 00
' 	LitStr 0x002B "How would you like to export this assembly?"
' 	Ld vbCrLf 
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	LitStr 0x0045 "Yes    = Export top-level + ALL subcomponents (no individual prompts)"
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	LitStr 0x0027 "No     = Export top-level assembly only"
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	LitStr 0x0044 "Cancel = Export top-level + ask about each subcomponent individually"
' 	Concat 
' 	Ld Click 
' 	Ld vbQuestion 
' 	Add 
' 	LitStr 0x0017 "Assembly Export Options"
' 	ArgsLd MsgBox 0x0003 
' 	St exportSubs 
' Line #76:
' Line #77:
' 	QuoteRem 0x000C 0x002B "Always export the top-level assembly itself"
' Line #78:
' 	Ld Model 
' 	LitVarSpecial (False)
' 	ArgsCall (Call) handle3D 0x0002 
' Line #79:
' Line #80:
' 	Ld exportSubs 
' 	Ld vbYes 
' 	Eq 
' 	IfBlock 
' Line #81:
' 	Ld Model 
' 	LitVarSpecial (True)
' 	ArgsCall (Call) traverseAssembly 0x0002 
' 	QuoteRem 0x0035 0x0020 " export all, no per-part prompts"
' Line #82:
' 	Ld exportSubs 
' 	Ld vbYesNoCancel 
' 	Eq 
' 	ElseIfBlock 
' Line #83:
' 	Ld Model 
' 	LitVarSpecial (False)
' 	ArgsCall (Call) traverseAssembly 0x0002 
' 	QuoteRem 0x0035 0x001C " ask about each subcomponent"
' Line #84:
' 	EndIfBlock 
' Line #85:
' 	QuoteRem 0x000C 0x002A "vbNo = top-level only, no traversal needed"
' Line #86:
' 	ElseBlock 
' Line #87:
' 	QuoteRem 0x000C 0x0037 "No 3D chosen (shouldn't happen due to validation above)"
' Line #88:
' 	Ld Model 
' 	LitVarSpecial (False)
' 	ArgsCall (Call) handle3D 0x0002 
' Line #89:
' 	EndIfBlock 
' Line #90:
' Line #91:
' 	Ld ModelType 
' 	Ld swDocPART 
' 	Eq 
' 	ElseIfBlock 
' Line #92:
' 	Ld Model 
' 	LitVarSpecial (False)
' 	ArgsCall (Call) handle3D 0x0002 
' Line #93:
' 	ElseBlock 
' Line #94:
' 	Ld Model 
' 	ArgsCall (Call) handle2D 0x0001 
' Line #95:
' 	EndIfBlock 
' Line #96:
' Line #97:
' 	Ld messages 
' 	ArgsCall (Call) cleanup 0x0001 
' Line #98:
' 	ExitSub 
' Line #99:
' Line #100:
' 	Label err1 
' Line #101:
' 	EndSub 
' Line #102:
' Line #103:
' 	FuncDefn (Sub traverseAssembly(Model As ))
' Line #104:
' 	Dim 
' 	VarDefn vChildComp (As Variant) 0x0024
' Line #105:
' 	Dim 
' 	VarDefn swChildComp 0x0024
' Line #106:
' 	Dim 
' 	VarDefn i (As Long) 0x0024
' Line #107:
' 	Dim 
' 	VarDefn ModName (As String) 0x0024
' Line #108:
' 	Dim 
' 	VarDefn ModType (As Integer)
' Line #109:
' 	Dim 
' 	VarDefn childDoc
' Line #110:
' 	Dim 
' 	VarDefn swRootComp
' Line #111:
' 	Dim 
' 	VarDefn swConf
' Line #112:
' 	Dim 
' 	VarDefn confirmResponse (As Integer)
' Line #113:
' 	Dim 
' 	VarDefn suppressionState (As Integer)
' Line #114:
' Line #115:
' 	SetStmt 
' 	Ld Model 
' 	MemLd GetActiveConfiguration 
' 	Set swConf 
' Line #116:
' 	SetStmt 
' 	Ld swConf 
' 	MemLd GetRootComponent 
' 	Set swRootComp 
' Line #117:
' 	Ld swRootComp 
' 	MemLd GetChildren 
' 	St vChildComp 
' Line #118:
' Line #119:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	LitDI2 0x0000 
' 	Ld vChildComp 
' 	FnUBound 0x0000 
' 	For 
' Line #120:
' 	LitDI2 0x0000 
' 	St ModType 
' Line #121:
' 	SetStmt 
' 	Ld i 
' 	ArgsLd vChildComp 0x0001 
' 	Set swChildComp 
' Line #122:
' 	Ld swChildComp 
' 	ArgsMemLd GetSuppression2 0x0000 
' 	St suppressionState 
' Line #123:
' 	Ld suppressionState 
' 	Ld swComponentFullyResolved 
' 	Ne 
' 	IfBlock 
' Line #124:
' 	Ld swChildComp 
' 	ArgsCall handleNonResolvedComp 0x0001 
' Line #125:
' 	ElseBlock 
' Line #126:
' 	SetStmt 
' 	Ld swChildComp 
' 	MemLd GetModelDoc2 
' 	Set childDoc 
' Line #127:
' 	Ld childDoc 
' 	MemLd GetTitle 
' 	St ModName 
' Line #128:
' 	Ld childDoc 
' 	LitNothing 
' 	Is 
' 	Paren 
' 	Not 
' 	IfBlock 
' Line #129:
' 	Ld childDoc 
' 	ArgsMemLd GetType 0x0000 
' 	St ModType 
' Line #130:
' 	EndIfBlock 
' Line #131:
' 	Ld ModType 
' 	Ld swDocASSEMBLY 
' 	Eq 
' 	IfBlock 
' Line #132:
' 	Ld childDoc 
' 	Ld TypeName 
' 	ArgsCall (Call) traverseAssembly 0x0002 
' 	QuoteRem 0x003C 0x001B " pass flag down recursively"
' Line #133:
' 	Ld ModType 
' 	Ld swDocPART 
' 	Eq 
' 	ElseIfBlock 
' Line #134:
' 	Ld ModName 
' 	Ld exportedPartNames 
' 	ArgsLd IsInArray 0x0002 
' 	IfBlock 
' Line #135:
' 	LitStr 0x0020 "skipping additional instance of "
' 	Ld ModName 
' 	Concat 
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #136:
' 	ElseBlock 
' Line #137:
' 	Ld ModName 
' 	Ld exportedPartNames 
' 	FnUBound 0x0000 
' 	ArgsSt exportedPartNames 0x0001 
' Line #138:
' 	OptionBase 
' 	Ld exportedPartNames 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	Add 
' 	Redim (Preserve) exportedPartNames 0x0001 (As Variant)
' Line #139:
' 	Ld TypeName 
' 	IfBlock 
' Line #140:
' 	Ld childDoc 
' 	LitVarSpecial (True)
' 	ArgsCall (Call) handle3D 0x0002 
' 	QuoteRem 0x0037 0x001D " no prompt, export everything"
' Line #141:
' 	ElseBlock 
' Line #142:
' 	LitStr 0x0007 "Export "
' 	Ld ModName 
' 	Add 
' 	LitStr 0x0001 "?"
' 	Add 
' 	Ld vbYesNo 
' 	ArgsLd MsgBox 0x0002 
' 	St confirmResponse 
' Line #143:
' 	Ld confirmResponse 
' 	Ld vbYes 
' 	Eq 
' 	IfBlock 
' Line #144:
' 	Ld childDoc 
' 	LitVarSpecial (True)
' 	ArgsCall (Call) handle3D 0x0002 
' Line #145:
' 	EndIfBlock 
' Line #146:
' 	EndIfBlock 
' Line #147:
' 	EndIfBlock 
' Line #148:
' 	ElseBlock 
' Line #149:
' 	LitStr 0x0023 "unexpected document type - aborting"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #150:
' 	ExitSub 
' Line #151:
' 	EndIfBlock 
' Line #152:
' 	EndIfBlock 
' Line #153:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	NextVar 
' Line #154:
' 	EndSub 
' Line #155:
' Line #156:
' 	FuncDefn (Sub handle3D(Model As ))
' Line #157:
' 	Dim 
' 	VarDefn objName (As String)
' Line #158:
' Line #159:
' 	Let 
' 	Ld Model 
' 	MemLd GetTitle 
' 	St TopName 
' Line #160:
' 	Let 
' 	LitStr 0x0008 "Revision"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNamee 
' Line #161:
' 	Let 
' 	LitStr 0x000B "Description"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNameee 
' Line #162:
' 	Let 
' 	LitDI2 0x0000 
' 	St extensionIdx 
' Line #163:
' 	Ld TopName 
' 	FnLen 
' 	St TopNameLaenge 
' Line #164:
' Line #165:
' 	LitDI2 0x0001 
' 	Ld TopName 
' 	LitStr 0x0001 "."
' 	Ld vbTextCompare 
' 	FnInStr4 
' 	St extensionIdx 
' Line #166:
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #167:
' 	Ld TopName 
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St objName 
' Line #168:
' 	ElseBlock 
' Line #169:
' 	Ld TopName 
' 	St objName 
' Line #170:
' 	EndIfBlock 
' Line #171:
' Line #172:
' 	Ld JobSelect 
' 	MemLd Step 
' 	IfBlock 
' Line #173:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0004 "step"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #174:
' 	OnError err2 
' Line #175:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #176:
' 	Ld Action 
' 	LitStr 0x0005 "STEP "
' 	Concat 
' 	St Action 
' Line #177:
' 	EndIfBlock 
' Line #178:
' Line #179:
' 	Ld JobSelect 
' 	MemLd STL 
' 	IfBlock 
' Line #180:
' 	Dim 
' 	VarDefn tempPart
' Line #181:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "stl"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #182:
' 	OnError err2 
' Line #183:
' Line #184:
' 	Ld isPartOfAssembly 
' 	LitVarSpecial (True)
' 	Eq 
' 	IfBlock 
' Line #185:
' 	Ld Model 
' 	ArgsCall (Call) openPart 0x0001 
' Line #186:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set tempPart 
' Line #187:
' 	Ld tempPart 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #188:
' 	Ld Action 
' 	LitStr 0x0004 "STL "
' 	Concat 
' 	St Action 
' Line #189:
' 	Ld Model 
' 	MemLd GetTitle 
' 	ArgsCall (Call) closePart 0x0001 
' Line #190:
' 	ElseBlock 
' Line #191:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #192:
' 	EndIfBlock 
' Line #193:
' 	EndIfBlock 
' Line #194:
' Line #195:
' 	Ld JobSelect 
' 	MemLd Para 
' 	IfBlock 
' Line #196:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "x_t"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #197:
' 	OnError err2 
' Line #198:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #199:
' 	Ld Action 
' 	LitStr 0x0004 "X_t "
' 	Concat 
' 	St Action 
' Line #200:
' 	EndIfBlock 
' Line #201:
' Line #202:
' 	ExitSub 
' Line #203:
' Line #204:
' 	Label err2 
' Line #205:
' 	LitStr 0x0038 "An error occurred in the creation, please check manually"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #206:
' 	EndSub 
' Line #207:
' Line #208:
' 	FuncDefn (Sub handle2D(Model As ))
' Line #209:
' 	Dim 
' 	VarDefn objName (As String)
' Line #210:
' 	Ld PDF_PROP1 
' 	ArgsMemCall (Call) main 0x0000 
' Line #211:
' 	Let 
' 	LitStr 0x0006 "PartNo"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopName 
' Line #212:
' 	Let 
' 	LitStr 0x0008 "Revision"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNamee 
' Line #213:
' 	Let 
' 	LitStr 0x000B "Description"
' 	Ld confName 
' 	Ld Model 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	ArgsMemLd Get 0x0001 
' 	St TopNameee 
' Line #214:
' 	Let 
' 	LitDI2 0x0000 
' 	St extensionIdx 
' Line #215:
' 	Ld TopName 
' 	FnLen 
' 	St TopNameLaenge 
' Line #216:
' Line #217:
' 	LitDI2 0x0001 
' 	Ld TopName 
' 	LitStr 0x0001 "."
' 	Ld vbTextCompare 
' 	FnInStr4 
' 	St extensionIdx 
' Line #218:
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #219:
' 	Ld TopName 
' 	Ld extensionIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St objName 
' Line #220:
' 	ElseBlock 
' Line #221:
' 	Ld TopName 
' 	St objName 
' Line #222:
' 	EndIfBlock 
' Line #223:
' Line #224:
' 	Ld JobSelect 
' 	MemLd DXF 
' 	IfBlock 
' Line #225:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "dxf"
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
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #230:
' 	Ld Action 
' 	LitStr 0x0004 "DXF "
' 	Concat 
' 	St Action 
' Line #231:
' 	EndIfBlock 
' Line #232:
' Line #233:
' 	Ld JobSelect 
' 	MemLd PDF 
' 	IfBlock 
' Line #234:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "pdf"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #235:
' 	SetStmt 
' 	Ld Model 
' 	ArgsMemLd GetCurrentSheet 0x0000 
' 	Set Sheet 
' Line #236:
' 	LitDI2 0x0000 
' 	Ld Sheet 
' 	ArgsMemLd GetProperties 0x0000 
' 	IndexLd 0x0001 
' 	St PaperSize 
' Line #237:
' 	OnError err2 
' Line #238:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #239:
' 	Ld Action 
' 	LitStr 0x0004 "PDF "
' 	Concat 
' 	St Action 
' Line #240:
' 	EndIfBlock 
' Line #241:
' Line #242:
' 	Ld JobSelect 
' 	MemLd DWG 
' 	IfBlock 
' Line #243:
' 	Ld objName 
' 	Ld TopNamee 
' 	Ld TopNameee 
' 	LitStr 0x0003 "dwg"
' 	ArgsLd setupFullName 0x0004 
' 	St FullName 
' Line #244:
' 	SetStmt 
' 	Ld Model 
' 	ArgsMemLd GetCurrentSheet 0x0000 
' 	Set Sheet 
' Line #245:
' 	LitDI2 0x0000 
' 	Ld Sheet 
' 	ArgsMemLd GetProperties 0x0000 
' 	IndexLd 0x0001 
' 	St PaperSize 
' Line #246:
' 	OnError err2 
' Line #247:
' 	Ld Model 
' 	Ld FullName 
' 	ArgsCall saveAs 0x0002 
' Line #248:
' 	Ld Action 
' 	LitStr 0x0004 "DWG "
' 	Concat 
' 	St Action 
' Line #249:
' 	EndIfBlock 
' Line #250:
' Line #251:
' 	ExitSub 
' Line #252:
' Line #253:
' 	Label err2 
' Line #254:
' 	LitStr 0x0038 "An error occurred in the creation, please check manually"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #255:
' 	EndSub 
' Line #256:
' Line #257:
' 	FuncDefn (Function IsInArray(stringToBeFound As String) As Boolean)
' Line #258:
' 	Ld arr 
' 	Ld stringToBeFound 
' 	ArgsLd Filter 0x0002 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	UMi 
' 	Gt 
' 	Paren 
' 	St IsInArray 
' Line #259:
' 	EndFunc 
' Line #260:
' Line #261:
' 	FuncDefn (Function handleNonResolvedComp(comp As ))
' Line #262:
' 	Dim 
' 	VarDefn status (As Integer)
' Line #263:
' 	Ld comp 
' 	MemLd GetSuppression2 
' 	St status 
' Line #264:
' 	Ld status 
' 	Ld swComponentLightweight 
' 	Eq 
' 	Ld status 
' 	Ld swComponentFullyLightweight 
' 	Eq 
' 	Or 
' 	IfBlock 
' Line #265:
' 	Ld comp 
' 	MemLd Name2 
' 	Ld lightweightPartNames 
' 	FnUBound 0x0000 
' 	ArgsSt lightweightPartNames 0x0001 
' Line #266:
' 	OptionBase 
' 	Ld lightweightPartNames 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	Add 
' 	Redim (Preserve) lightweightPartNames 0x0001 (As Variant)
' Line #267:
' 	Ld status 
' 	Ld swComponentFullyResolved 
' 	Ne 
' 	ElseIfBlock 
' Line #268:
' 	Ld comp 
' 	MemLd Name2 
' 	Ld suppressedPartNames 
' 	FnUBound 0x0000 
' 	ArgsSt suppressedPartNames 0x0001 
' Line #269:
' 	OptionBase 
' 	Ld suppressedPartNames 
' 	FnUBound 0x0000 
' 	LitDI2 0x0001 
' 	Add 
' 	Redim (Preserve) suppressedPartNames 0x0001 (As Variant)
' Line #270:
' 	EndIfBlock 
' Line #271:
' 	EndFunc 
' Line #272:
' Line #273:
' 	FuncDefn (Function openPart(Model As ))
' Line #274:
' 	Dim 
' 	VarDefn pathName (As String)
' Line #275:
' 	Dim 
' 	VarDefn nRetval (As Long)
' Line #276:
' Line #277:
' 	Ld Model 
' 	MemLd GetPathName 
' 	St pathName 
' Line #278:
' 	SetStmt 
' 	Ld pathName 
' 	LitVarSpecial (False)
' 	Ld nRetval 
' 	Ld swApp 
' 	ArgsMemLd ActivateDoc2 0x0003 
' 	Set swCompModel 
' Line #279:
' 	EndFunc 
' Line #280:
' Line #281:
' 	FuncDefn (Function closePart(partName As String))
' Line #282:
' 	Ld partName 
' 	Paren 
' 	Ld swApp 
' 	ArgsMemCall CloseDoc 0x0001 
' Line #283:
' 	EndFunc 
' Line #284:
' Line #285:
' 	FuncDefn (Function saveAs(Model))
' Line #286:
' 	Ld FullName 
' 	LitDI2 0x0000 
' 	LitVarSpecial (True)
' 	LitVarSpecial (False)
' 	Ld Model 
' 	ArgsMemCall SaveAs2 0x0004 
' Line #287:
' 	EndFunc 
' Line #288:
' Line #289:
' 	FuncDefn (Function setupFullName(ByVal objName As Variant) As String)
' Line #290:
' 	Dim 
' 	VarDefn theFullName (As String)
' Line #291:
' 	Dim 
' 	VarDefn fileName (As String)
' Line #292:
' Line #293:
' 	Ld objName 
' 	LitStr 0x0005 " Rev "
' 	Concat 
' 	Ld TopNamee 
' 	Concat 
' 	LitStr 0x0003 " - "
' 	Concat 
' 	Ld TopNameee 
' 	Concat 
' 	LitStr 0x0001 "."
' 	Concat 
' 	Ld extension 
' 	Concat 
' 	St fileName 
' Line #294:
' Line #295:
' 	Ld JobSelect 
' 	MemLd Sort 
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
' 	Ld vbDirectory 
' 	ArgsLd Dir 0x0002 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #297:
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
' Line #298:
' 	EndIfBlock 
' Line #299:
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
' Line #300:
' 	ElseBlock 
' Line #301:
' 	Ld Path 
' 	LitStr 0x0001 "\"
' 	Concat 
' 	Ld fileName 
' 	Concat 
' 	St theFullName 
' Line #302:
' 	EndIfBlock 
' Line #303:
' Line #304:
' 	Ld theFullName 
' 	St setupFullName 
' Line #305:
' 	EndFunc 
' Line #306:
' Line #307:
' 	FuncDefn (Function cleanup(messages As String))
' Line #308:
' 	Ld JobSelect 
' 	ArgsMemCall Hide 0x0000 
' Line #309:
' Line #310:
' 	Ld ModelType 
' 	Ld swDocASSEMBLY 
' 	Eq 
' 	IfBlock 
' Line #311:
' 	Dim 
' 	VarDefn ub (As Long)
' Line #312:
' Line #313:
' 	OnError (Resume Next) 
' Line #314:
' 	Ld lightweightPartNames 
' 	FnUBound 0x0000 
' 	St ub 
' Line #315:
' 	Ld Err 
' 	MemLd Number 
' 	LitDI2 0x0000 
' 	Eq 
' 	IfBlock 
' Line #316:
' 	Ld ub 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #317:
' 	LitStr 0x002D "The following lightweight parts were skipped:"
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #318:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	LitDI2 0x0001 
' 	Ld ub 
' 	For 
' Line #319:
' 	Ld messages 
' 	Ld i 
' 	ArgsLd lightweightPartNames 0x0001 
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #320:
' 	StartForVariable 
' 	Ld i 
' 	EndForVariable 
' 	NextVar 
' Line #321:
' 	EndIfBlock 
' Line #322:
' 	EndIfBlock 
' Line #323:
' 	Ld Err 
' 	ArgsMemCall Clear 0x0000 
' Line #324:
' 	OnError (GoTo 0) 
' Line #325:
' Line #326:
' 	OnError (Resume Next) 
' Line #327:
' 	Ld suppressedPartNames 
' 	FnUBound 0x0000 
' 	St ub 
' Line #328:
' 	Ld Err 
' 	MemLd Number 
' 	LitDI2 0x0000 
' 	Eq 
' 	IfBlock 
' Line #329:
' 	Ld ub 
' 	LitDI2 0x0001 
' 	Gt 
' 	IfBlock 
' Line #330:
' 	Ld messages 
' 	FnLen 
' 	LitDI2 0x0000 
' 	Gt 
' 	IfBlock 
' Line #331:
' 	Ld messages 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #332:
' 	EndIfBlock 
' Line #333:
' 	Ld messages 
' 	LitStr 0x002C "The following suppressed parts were skipped:"
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #334:
' 	StartForVariable 
' 	Ld k 
' 	EndForVariable 
' 	LitDI2 0x0001 
' 	Ld ub 
' 	For 
' Line #335:
' 	Ld messages 
' 	Ld k 
' 	ArgsLd suppressedPartNames 0x0001 
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	St messages 
' Line #336:
' 	StartForVariable 
' 	Ld k 
' 	EndForVariable 
' 	NextVar 
' Line #337:
' 	EndIfBlock 
' Line #338:
' 	EndIfBlock 
' Line #339:
' 	Ld Err 
' 	ArgsMemCall Clear 0x0000 
' Line #340:
' 	OnError (GoTo 0) 
' Line #341:
' 	EndIfBlock 
' Line #342:
' Line #343:
' 	LitStr 0x0009 "Completed"
' 	Ld vbCrLf 
' 	Concat 
' 	Ld vbCrLf 
' 	Concat 
' 	Ld messages 
' 	Concat 
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #344:
' 	EndFunc 
' Line #345:
' Line #346:
' 	Rem 0x0041 " no longer used.  replaced by Library_Click() and Current_Click()"
' Line #347:
' 	FuncDefn (Public Sub ToggleDir_Click())
' Line #348:
' Line #349:
' 	Dim 
' 	VarDefn swApp (As Object)
' Line #350:
' 	Dim 
' 	VarDefn Model (As Object)
' Line #351:
' 	SetStmt 
' 	LitStr 0x0014 "SldWorks.Application"
' 	ArgsLd CreateObject 0x0001 
' 	Set swApp 
' Line #352:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set Model 
' Line #353:
' Line #354:
' 	Dim 
' 	VarDefn Fullpath (As String)
' Line #355:
' 	Dim 
' 	VarDefn lastPathSepIdx (As Integer)
' Line #356:
' Line #357:
' 	Ld ToggleDir 
' 	IfBlock 
' Line #358:
' 	LitStr 0x0007 "Current"
' 	Ld ToggleDir 
' 	MemSt Caption 
' Line #359:
' 	Ld Model 
' 	MemLd GetPathName 
' 	St Fullpath 
' Line #360:
' 	Ld Fullpath 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #361:
' 	LitStr 0x002D "Active folder not found ! Is the model saved?"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #362:
' 	GoTo err3 
' Line #363:
' 	EndIfBlock 
' Line #364:
' 	Ld Fullpath 
' 	LitStr 0x0001 "\"
' 	ArgsLd InStrRev 0x0002 
' 	St lastPathSepIdx 
' Line #365:
' 	Ld Fullpath 
' 	Ld lastPathSepIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St Path 
' Line #366:
' 	ElseBlock 
' Line #367:
' Line #368:
' 	Label err3 
' Line #369:
' 	LitStr 0x0007 "Library"
' 	Ld ToggleDir 
' 	MemSt Caption 
' Line #370:
' 	LitVarSpecial (False)
' 	Ld ToggleDir 
' 	MemSt Value 
' Line #371:
' 	LitStr 0x0025 "C:\Users\MikeMurray\Desktop\MJ-Export"
' 	Ld id_FFFF 
' 	MemSt Path 
' Line #372:
' 	EndIfBlock 
' Line #373:
' Line #374:
' 	EndSub 
' Line #375:
' Line #376:
' 	FuncDefn (Sub Library_Click())
' Line #377:
' 	LitStr 0x0025 "C:\Users\MikeMurray\Desktop\MJ-Export"
' 	Ld id_FFFF 
' 	MemSt Path 
' Line #378:
' 	EndSub 
' Line #379:
' Line #380:
' 	FuncDefn (Sub Current_Click())
' Line #381:
' 	Dim 
' 	VarDefn swApp (As Object)
' Line #382:
' 	Dim 
' 	VarDefn Model (As Object)
' Line #383:
' 	Dim 
' 	VarDefn Fullpath (As String)
' Line #384:
' 	Dim 
' 	VarDefn lastPathSepIdx (As Integer)
' Line #385:
' Line #386:
' 	SetStmt 
' 	LitStr 0x0014 "SldWorks.Application"
' 	ArgsLd CreateObject 0x0001 
' 	Set swApp 
' Line #387:
' 	SetStmt 
' 	Ld swApp 
' 	MemLd ActiveDoc 
' 	Set Model 
' Line #388:
' 	Ld Model 
' 	MemLd GetPathName 
' 	St Fullpath 
' Line #389:
' 	Ld Fullpath 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #390:
' 	LitStr 0x002D "Active folder not found ! Is the model saved?"
' 	Paren 
' 	ArgsCall MsgBox 0x0001 
' Line #391:
' 	GoTo err3 
' Line #392:
' 	EndIfBlock 
' Line #393:
' 	Ld Fullpath 
' 	LitStr 0x0001 "\"
' 	ArgsLd InStrRev 0x0002 
' 	St lastPathSepIdx 
' Line #394:
' 	Ld Fullpath 
' 	Ld lastPathSepIdx 
' 	LitDI2 0x0001 
' 	Sub 
' 	ArgsLd Left 0x0002 
' 	St Path 
' Line #395:
' 	ExitSub 
' Line #396:
' Line #397:
' 	Label err3 
' Line #398:
' 	LitStr 0x0025 "C:\Users\MikeMurray\Desktop\MJ-Export"
' 	Ld id_FFFF 
' 	MemSt Path 
' Line #399:
' 	EndSub 
' Line #400:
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
' 	VarDefn swMbOk
' Line #60:
' 	SetStmt 
' 	Ld view 
' 	MemLd swViewDoc 
' 	Set swMbOk 
' Line #61:
' Line #62:
' 	Ld swMbOk 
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
' 	VarDefn ReferencedDocument
' Line #69:
' 	SetStmt 
' 	Ld view 
' 	MemLd swCustPrpMgr 
' 	Ld swMbOk 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	Set ReferencedDocument 
' Line #70:
' Line #71:
' 	Ld prpName 
' 	LitVarSpecial (False)
' 	LitStr 0x0000 ""
' 	Ld prpVal 
' 	Ld ReferencedDocument 
' 	ArgsMemCall ReferencedConfiguration 0x0004 
' Line #72:
' Line #73:
' 	Ld prpVal 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #74:
' 	SetStmt 
' 	LitStr 0x0000 ""
' 	Ld swMbOk 
' 	MemLd extension 
' 	ArgsMemLd CustomPropertyManager 0x0001 
' 	Set ReferencedDocument 
' Line #75:
' Line #76:
' 	Ld prpName 
' 	LitVarSpecial (False)
' 	LitStr 0x0000 ""
' 	Ld prpVal 
' 	Ld ReferencedDocument 
' 	ArgsMemCall ReferencedConfiguration 0x0004 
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
' 	VarDefn Get3 (As String)
' Line #86:
' 	Ld PRP_NAMES 
' 	St Get3 
' Line #87:
' Line #88:
' 	Ld Get3 
' 	LitStr 0x0000 ""
' 	Eq 
' 	IfBlock 
' Line #89:
' 	LitStr 0x004B "Please specify comma separated custom property names to transfer to drawing"
' 	ArgsLd prpNames 0x0001 
' 	St Get3 
' Line #90:
' 	EndIfBlock 
' Line #91:
' Line #92:
' 	Ld Get3 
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
' 	Ld Get3 
' 	LitStr 0x0001 ","
' 	ArgsLd InputBox 0x0002 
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
' 	ArgsLd Split 0x0001 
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
' 	FuncDefn (Function GetPropertiesView(Trim As ) As <crash>)
' Line #110:
' Line #111:
' 	Dim 
' 	VarDefn draw
' Line #112:
' 	SetStmt 
' 	Ld Trim 
' 	MemLd SelectionMgr 
' 	Set draw 
' Line #113:
' Line #114:
' 	Dim 
' 	VarDefn SelectionManager
' Line #115:
' 	SetStmt 
' 	LitDI2 0x0001 
' 	LitDI2 0x0001 
' 	UMi 
' 	Ld draw 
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
' 	Ld Trim 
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
' 	Ld Trim 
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
