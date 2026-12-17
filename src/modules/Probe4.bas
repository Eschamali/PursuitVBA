Attribute VB_Name = "Probe4"
Option Explicit

Private gLog As String

Public Sub Run()
  Dim wb As Workbook
  Dim ws As Worksheet
  gLog = vbNullString
  Set wb = Workbooks.Add
  Set ws = wb.Worksheets(1)
  GetProp Application, "FormatStaleValues"
  GetProp Application, "MaxSupportedCompatibilityVersion"
  GetProp Application, "ShowConvertToDataType"
  GetProp Application, "SensitivityLabelPolicy"
  GetProp wb, "CompatibilityVersion"
  GetProp wb, "PythonRuntime"
  GetProp wb, "ExternalCodeServiceTimeout"
  GetProp wb, "AutoSaveOn"
  GetProp ws, "NamedSheetViews"

  ws.Range("A1").Value2 = True
  On Error Resume Next
  ws.Range("A1").CellControl.SetCheckbox
  LogLine "SetCheckbox err=" & Err.Number & " " & Err.Description
  Err.Clear
  LogLine "CellControl.Type=" & ws.Range("A1").CellControl.Type & " value=" & CStr(ws.Range("A1").Value2)
  Err.Clear
  ws.Range("A1").ClearContents
  LogLine "ClearContents err=" & Err.Number & " type=" & ws.Range("A1").CellControl.Type & " value=[" & CStr(ws.Range("A1").Value2) & "]"
  Err.Clear
  ws.Range("A2").Value2 = True
  ws.Range("A2").CellControl.SetCheckbox
  ws.Range("A2").ResetContents
  LogLine "ResetContents err=" & Err.Number & " type=" & ws.Range("A2").CellControl.Type & " value=[" & CStr(ws.Range("A2").Value2) & "]"
  Err.Clear
  ws.Range("A3").Value2 = True
  ws.Range("A3").CellControl.SetCheckbox
  ws.Range("A3").RemoveControls
  LogLine "RemoveControls err=" & Err.Number & " type=" & ws.Range("A3").CellControl.Type & " value=[" & CStr(ws.Range("A3").Value2) & "]"
  On Error GoTo 0
  wb.Saved = True
  wb.Close SaveChanges:=False
  SaveUtf8 ThisWorkbook.Path & "\..\newcomer_result.txt", gLog
End Sub

Private Sub GetProp(ByVal o As Object, ByVal PropName As String)
  Dim v As Variant
  Dim n As Long
  Dim d As String
  Dim t As String
  On Error Resume Next
  t = TypeName(CallByName(o, PropName, VbGet))
  n = Err.Number
  d = Err.Description
  If n = 0 Then
    v = CallByName(o, PropName, VbGet)
    If Err.Number = 0 Then t = t & " = " & CStr(v)
  End If
  On Error GoTo 0
  LogLine TypeName(o) & "." & PropName & " : " & IIf(n = 0, "OK " & t, "NG " & n & " " & d)
End Sub

Private Sub LogLine(ByVal s As String)
  gLog = gLog & s & vbLf
End Sub

Private Sub SaveUtf8(ByVal FilePath As String, ByVal Text As String)
  Dim st As Object
  Set st = CreateObject("ADODB.Stream")
  st.Type = 2
  st.Charset = "utf-8"
  st.Open
  st.WriteText Text
  st.SaveToFile FilePath, 2
  st.Close
End Sub
