Attribute VB_Name = "Main"
'Copy Properties.swp ------------- 10/30/18

'Description: Macro to add new properties and copy values from exiting properties to new properties.

' Please back up your data before use and USE AT OWN RISK
'
'------------------------------------------------------------------------------------
' Created by Deepak Gupta (Boxer's SOLIDWORKS Blog, India) http://gupta9665.com/
'------------------------------------------------------------------------------------
' Disclaimer:
' This macro is provided as is.  No claims, support, refund, safety net, or
' warranties are expressed or implied.  By using this macro and/or its code in
' any way whatsoever, the user and any entities which the user represents,
' agree to hold the authors free of any and all liability.
' Free distribution and use of this code in other free works is welcome.
' You may redistribute it and/or modify it on the condition that this header is retained.
' All other forms of distribution (i.e., not free, fee for delivery, etc) are prohibited
' without the expressed written consent by the authors.
' Use at your own risk!
' ------------------------------------------------------------------------------

Option Explicit

Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim cusPropMgr As SldWorks.CustomPropertyManager
Dim bRet As Boolean
Dim ValOut(20) As String
Dim ResolvedValOut As String
Dim wasResolved As Boolean
Dim resolved As Variant

Sub Main()

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    Set cusPropMgr = swModel.Extension.CustomPropertyManager("")
      
    bRet = cusPropMgr.Get5("Description", False, ValOut(0), ResolvedValOut, wasResolved)
    bRet = cusPropMgr.Add3("New Prop 1", 30, ValOut(0), 0)

    bRet = cusPropMgr.Get5("PartNo", False, ValOut(1), ResolvedValOut, wasResolved)
    bRet = cusPropMgr.Add3("New Prop 2", 30, ValOut(1), 0)
    
    
End Sub

