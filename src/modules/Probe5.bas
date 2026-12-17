Attribute VB_Name = "Probe5"
Option Explicit

' Range.ValuesAsJson with the feature gate turned on:
'   HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel
'   Microsoft.Office.Excel.VbaRangeValuesAsJson = "true"
' Result: unlocked_result.txt (one folder above the workbook)

Private gLog As String

Public Sub Run()
  Dim wb As Workbook
  gLog = vbNullString
  LogLine "Build " & Application.Version & "." & Application.Build
  Set wb = Workbooks.Add
  ReadTests wb.Worksheets(1)
  WriteTests wb.Worksheets.Add
  RoundTripTests wb.Worksheets.Add
  SpeedTests wb.Worksheets.Add
  wb.Close SaveChanges:=False
  SaveUtf8 ThisWorkbook.Path & "\..\unlocked_result.txt", gLog
End Sub

Private Sub FillSamples(ByVal ws As Worksheet)
  ws.Range("A1").Value2 = 123
  ws.Range("A2").Value2 = 1234.5
  ws.Range("A2").NumberFormat = "#,##0.00"
  ws.Range("A3").Value = DateSerial(2026, 12, 17)
  ws.Range("A4").Value2 = "q" & Chr$(34) & "b\" & vbLf & ChrW$(&H58F2)
  ws.Range("A5").Value2 = True
  ws.Range("A7").Formula2 = "=1/0"
  ws.Range("A8").Formula2 = "=NA()"
  ws.Range("A9").Formula2 = "=LAMBDA(x,x+1)"
  ws.Range("A10").Formula2 = Json("=ENTITY('T','a',1,'b',ENTITY('child','x','y'))")
  ws.Range("A11").Formula2 = Json("=ENTITY('T','list',{1,2;3,4})")
  ws.Range("A12").Formula2 = "=1+1"
  ws.Range("A13").Value2 = True
  ws.Range("A13").CellControl.SetCheckbox
  ws.Range("A14").NumberFormat = "@"
  ws.Range("A14").Value2 = "00123"
End Sub

Private Sub ReadTests(ByVal ws As Worksheet)
  Dim v As Variant
  LogLine vbLf & "== READ"
  FillSamples ws
  ws.Range("C1").Formula2 = "=SEQUENCE(2,2)"
  For Each v In Array("A1|number", "A2|number format", "A3|date", "A4|escape", "A5|boolean", "A6|empty", "A7|div0", "A8|n/a", "A9|lambda", "A10|entity", "A11|entity with array", "A12|formula", "A13|checkbox", "A14|text number", "C1|spill anchor", "C1:D2|2x2", "A1,C1|multi area")
    LogLine Split(v, "|")(1) & " " & Split(v, "|")(0) & " : " & ReadJson(ws.Range(Split(v, "|")(0)))
  Next v
End Sub

Private Sub WriteTests(ByVal ws As Worksheet)
  Dim v As Variant
  Dim r As Long
  LogLine vbLf & "== WRITE to 1 cell"
  r = 1
  For Each v In Array( _
      "[[{'type':'Double','basicType':'Double','basicValue':5}]]", _
      "[[{'type':'Double','basicValue':5}]]", _
      "[[{'basicValue':5}]]", _
      "[{'type':'Double','basicValue':5}]", _
      "{'type':'Double','basicValue':5}", _
      "[[5]]", "5", "[['abc']]", _
      "[[{'type':'double','basicValue':5}]]", _
      "[[{'type':'Double','basicValue':5,'numberFormat':'0.00'}]]", _
      "[[{'type':'FormattedNumber','basicValue':5,'numberFormat':'0.00'}]]", _
      "[[{'type':'String','basicValue':'xyz'}]]", _
      "[[{'type':'String','basicValue':'=1+1'}]]", _
      "[[{'type':'String','basicValue':'00123'}]]", _
      "[[{'type':'Boolean','basicValue':true}]]", _
      "[[{'type':'Empty'}]]", _
      "[[{'type':'Error','errorType':'NotAvailable'}]]", _
      "[[{'type':'Entity','text':'T','properties':{'a':{'type':'Double','basicValue':1}}}]]", _
      "[[{'type':'Entity','text':'T','properties':{'a':1,'b':'x'}}]]", _
      "[[{'type':'Entity','text':'T','properties':{'in':{'type':'Entity','text':'C','properties':{'x':{'type':'String','basicValue':'y'}}}}}]]", _
      "[[{'type':'Entity','text':'T','properties':{'l':{'type':'Array','elements':[[{'type':'Double','basicValue':1},{'type':'Double','basicValue':2}]]}}}]]", _
      "[[{'type':'String','basicValue':'s','properties':{'a':{'type':'Double','basicValue':1}}}]]", _
      "[[{'type':'NoSuchType','basicValue':1}]]", _
      "{'a':1,'b':'x'}", "[]", "null", "", "not json")
    WriteJson ws.Cells(r, 1), Json(CStr(v))
    r = r + 1
  Next v
  LogLine vbLf & "== WRITE shapes"
  WriteJson ws.Range("D1:E2"), Json("[[{'type':'Double','basicValue':1},{'type':'Double','basicValue':2}],[{'type':'Double','basicValue':3},{'type':'Double','basicValue':4}]]")
  WriteJson ws.Range("D4:E5"), Json("[[{'type':'Double','basicValue':9}]]")
  WriteJson ws.Range("D7"), Json("[[{'type':'Double','basicValue':1},{'type':'Double','basicValue':2}]]")
End Sub

Private Sub RoundTripTests(ByVal ws As Worksheet)
  Dim i As Long
  Dim src As String
  Dim dst As String
  Dim n As Long
  Dim d As String
  LogLine vbLf & "== ROUND TRIP A -> F"
  FillSamples ws
  For i = 1 To 14
    src = ReadJson(ws.Cells(i, 1))
    On Error Resume Next
    ws.Cells(i, 6).ValuesAsJson = src
    n = Err.Number
    d = Err.Description
    On Error GoTo 0
    dst = ReadJson(ws.Cells(i, 6))
    LogLine "A" & i & " err=" & n & " " & d & " same=" & (src = dst) & " text=[" & ws.Cells(i, 1).Text & "]->[" & ws.Cells(i, 6).Text & "] format=" & ws.Cells(i, 6).NumberFormat & " hasFormula=" & ws.Cells(i, 6).HasFormula
    If src <> dst Then LogLine "   now " & dst
  Next i
  LogLine "FIELDVALUE(F10,a)=" & CStr(ws.Evaluate(Json("FIELDVALUE(F10,'a')"))) & " nested=" & CStr(ws.Evaluate(Json("FIELDVALUE(FIELDVALUE(F10,'b'),'x')")))
End Sub

Private Sub SpeedTests(ByVal ws As Worksheet)
  Dim t As Double
  Dim s As String
  LogLine vbLf & "== SPEED 10000 x 10"
  ws.Range("A1:J10000").Formula2 = "=ROW()*COLUMN()"
  ws.Range("A1:J10000").Value2 = ws.Range("A1:J10000").Value2
  t = Timer
  s = ReadJson(ws.Range("A1:J10000"))
  LogLine "read " & Format$(Timer - t, "0.000") & " s len=" & Len(s) & " head=" & Left$(s, 80)
  t = Timer
  On Error Resume Next
  ws.Range("L1:U10000").ValuesAsJson = s
  LogLine "write " & Format$(Timer - t, "0.000") & " s err=" & Err.Number & " last=" & CStr(ws.Range("U10000").Value2)
  On Error GoTo 0
End Sub

Private Function ReadJson(ByVal Target As Range) As String
  On Error Resume Next
  ReadJson = Target.ValuesAsJson
  If Err.Number <> 0 Then ReadJson = "NG " & Err.Number & " " & Err.Description
  On Error GoTo 0
End Function

Private Sub WriteJson(ByVal Target As Range, ByVal Text As String)
  Dim n As Long
  Dim d As String
  On Error Resume Next
  Target.ValuesAsJson = Text
  n = Err.Number
  d = Err.Description
  On Error GoTo 0
  If n <> 0 Then
    LogLine "NG " & n & " " & d & "  " & Text
  Else
    LogLine "OK  " & Text
    LogLine "    -> text=[" & Target.Cells(1, 1).Text & "] value=" & TypeName(Target.Cells(1, 1).Value2) & " formula=" & Target.Cells(1, 1).HasFormula & " read=" & ReadJson(Target)
  End If
End Sub

Private Function Json(ByVal s As String) As String
  Json = Replace(s, "'", Chr$(34))
End Function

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
