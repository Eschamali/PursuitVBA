Attribute VB_Name = "Probe2"
Option Explicit

Private gLog As String

Public Sub RunWrite()
  Dim wb As Workbook
  Dim ws As Worksheet
  Dim r As Long
  Dim v As Variant
  Dim q As String
  q = Chr$(34)
  gLog = vbNullString
  Set wb = Workbooks.Add
  Set ws = wb.Worksheets(1)
  r = 1
  For Each v In Array( _
      "[[{'type':'Double','basicValue':5}]]", _
      "[{'type':'Double','basicValue':5}]", _
      "{'type':'Double','basicValue':5}", _
      "[[{'type':'Double','basicType':'Double','basicValue':5}]]", _
      "[[5]]", "[5]", "5", _
      "'abc'", "[['abc']]", _
      "[[{'type':'String','basicValue':'xyz'}]]", _
      "{'type':'String','basicValue':'xyz'}", _
      "[[{'type':'Entity','text':'T','properties':{'a':{'type':'Double','basicValue':1}}}]]", _
      "{'type':'Entity','text':'T','properties':{'a':{'type':'Double','basicValue':1}}}", _
      "{'a':1,'b':'x'}", "[[{'a':1}]]", "[]", "{}", "null", "true", "", "not json")
    WriteJson ws.Cells(r, 1), Replace(CStr(v), "'", q)
    r = r + 1
  Next v
  WriteJson ws.Range("D1:E2"), Replace("[[{'type':'Double','basicValue':1},{'type':'Double','basicValue':2}],[{'type':'Double','basicValue':3},{'type':'Double','basicValue':4}]]", "'", q)
  wb.Close SaveChanges:=False
  SaveUtf8 ThisWorkbook.Path & "\..\write_result.txt", gLog
End Sub

Public Sub RunConditions()
  Dim wb As Workbook
  Dim ws As Worksheet
  Dim o As Object
  Dim s As Variant
  gLog = vbNullString
  Set wb = Workbooks.Add
  Set ws = wb.Worksheets(1)
  ws.Range("A1").Value2 = 1
  On Error Resume Next
  Set o = ws.Range("A1")
  s = o.ValuesAsJson
  LogLine "late bound get: " & Err.Number & " " & Err.Description & " src=" & Err.Source
  Err.Clear
  s = CallByName(o, "ValuesAsJson", VbGet)
  LogLine "CallByName get: " & Err.Number & " " & Err.Description
  Err.Clear
  s = o.NoSuchMember
  LogLine "unknown member control: " & Err.Number & " " & Err.Description
  Err.Clear
  s = ws.Range("A1").Value(11)
  LogLine "Value(11) XML control: " & Err.Number & " len=" & Len(CStr(s))
  Err.Clear
  wb.SaveAs ThisWorkbook.Path & "\..\tmp_saved.xlsx", 51
  LogLine "SaveAs: " & Err.Number
  Err.Clear
  s = ws.Range("A1").ValuesAsJson
  LogLine "after SaveAs get: " & Err.Number & " " & Err.Description
  Err.Clear
  Application.Visible = True
  ws.Activate
  ws.Range("A1").Select
  s = Selection.ValuesAsJson
  LogLine "visible+selected get: " & Err.Number & " " & Err.Description
  Err.Clear
  Application.CalculateFullRebuild
  s = ws.Range("A1").ValuesAsJson
  LogLine "after full calc get: " & Err.Number & " " & Err.Description
  On Error GoTo 0
  Application.Visible = False
  wb.Close SaveChanges:=False
  SaveUtf8 ThisWorkbook.Path & "\..\cond_result.txt", gLog
End Sub

Private Sub WriteJson(ByVal Target As Range, ByVal Json As String)
  Dim n As Long
  Dim d As String
  On Error Resume Next
  Target.ValuesAsJson = Json
  n = Err.Number
  d = Err.Description
  On Error GoTo 0
  LogLine IIf(n = 0, "OK  ", "NG  " & n & " " & d & "  ") & Json & " -> text=[" & Target.Cells(1, 1).Text & "] rich=" & CStr(Target.Cells(1, 1).HasRichDataType)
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
