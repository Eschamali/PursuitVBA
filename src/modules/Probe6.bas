Attribute VB_Name = "Probe6"
Option Explicit

' Reads Range.ValuesAsJson with the two JSON parsers in this project.
'   BiDiCDPJConv     : class, zero-based, lazy nodes
'   WebJsonConverter : module, one-based Collection + Scripting.Dictionary
' Needs the feature gate (see Probe5) and Report\Excel\Range\ValuesAsJson\Test.xlsx
' Result: parser_result.txt (one folder above the workbook)

Private gLog As String

Public Sub Run()
  Dim wb As Workbook
  Dim ws As Worksheet
  gLog = vbNullString
  LogLine "Build " & Application.Version & "." & Application.Build
  Set wb = Workbooks.Open(ThisWorkbook.Path & "\..\Report\Excel\Range\ValuesAsJson\Test.xlsx", UpdateLinks:=0, ReadOnly:=True)
  Set ws = wb.Worksheets("Sheet1")
  ReadCells ws
  ReadSlashKey ws.Range("A8")
  ReadReference ws.Range("A11")
  ReadScale ws.Range("J8")
  ReadTable ws.Range("J8:J15847")
  CopyImageToNewBook ws.Range("E2")
  wb.Close SaveChanges:=False
  SaveUtf8 ThisWorkbook.Path & "\..\parser_result.txt", gLog
End Sub

Private Sub ReadCells(ByVal ws As Worksheet)
  Dim v As Variant
  Dim json As String
  Dim cell As BiDiCDPJConv
  Dim r As ParseResult
  LogLine vbLf & "== CELLS: address | BiDiCDPJConv type, text | WebJsonConverter type | Stringify = source"
  For Each v In Array("A2", "A3", "A8", "E2", "E9", "A11", "J8")
    json = ws.Range(v).ValuesAsJson
    Set cell = BiDiCDPJConv.Parse(json).NodeAt(0).NodeAt(0)
    r = WebJsonConverter.Parse(json)
    LogLine v & " | " & cell.StringKey("type") & ", " & cell.StringKey("text") & " | " & r.IsValid & " " & r.value(1)(1)("type") & " | " & (BiDiCDPJConv.Parse(json).Stringify() = json)
  Next v
  LogLine "E2 cachedUid=" & BiDiCDPJConv.Parse(ws.Range("E2").ValuesAsJson).NodeAt(0).NodeAt(0).NodeKey("image").StringKey("cachedUid")
  LogLine "E9 address=" & BiDiCDPJConv.Parse(ws.Range("E9").ValuesAsJson).NodeAt(0).NodeAt(0).StringKey("address")
End Sub

Private Sub ReadSlashKey(ByVal Target As Range)
  Dim json As String
  Dim props As BiDiCDPJConv
  Dim dict As Object
  Dim k As Variant
  LogLine vbLf & "== LINKED ENTITY"
  json = Target.ValuesAsJson
  Set props = BiDiCDPJConv.Parse(json).NodeAt(0).NodeAt(0).NodeKey("properties")
  Set dict = WebJsonConverter.Parse(json).value(1)(1)("properties")
  LogLine "Population: " & props.NodeKey("Population").NumberKey("basicValue") & " / " & dict("Population")("basicValue")
  LogLine "Area: " & props.NodeKey("Area").NumberKey("basicValue") & " " & props.NodeKey("Area").NodeKey("propertyMetadata").StringKey("sublabel")
  For Each k In Array("Country/region", "Country\/region")
    LogLine "key [" & k & "] BiDiCDPJConv=" & props.ExistsKey(CStr(k)) & " WebJsonConverter=" & dict.Exists(k)
  Next k
  LogLine "Country/region: " & dict("Country/region")("text")
  Set props = BiDiCDPJConv.Parse(Replace(json, "\/", "/")).NodeAt(0).NodeAt(0).NodeKey("properties")
  LogLine "after Replace: BiDiCDPJConv=" & props.ExistsKey("Country/region") & " " & props.NodeKey("Country/region").StringKey("text")
End Sub

Private Sub ReadReference(ByVal Target As Range)
  Dim root As BiDiCDPJConv
  Dim n As BiDiCDPJConv
  LogLine vbLf & "== REFERENCE"
  Set root = BiDiCDPJConv.Parse(Target.ValuesAsJson).NodeAt(0).NodeAt(0)
  Set n = root.NodeKey("properties").NodeKey("hooks").NodeKey("properties").NodeKey("PreToolUse")
  Set n = n.NodeKey("elements").NodeAt(0).NodeAt(0).NodeKey("properties")
  LogLine "matcher=" & n.NodeKey("matcher").StringKey("basicValue")
  Set n = n.NodeKey("hooks")
  LogLine "hooks: " & n.StringKey("type") & " #" & n.NumberKey("reference")
  If n.StringKey("type") = "Reference" Then Set n = root.NodeKey("referencedValues").NodeAt(CLng(n.NumberKey("reference")))
  LogLine "resolved: " & n.StringKey("type") & " timeout=" & n.NodeKey("elements").NodeAt(0).NodeAt(0).NodeKey("properties").NodeKey("timeout").NumberKey("basicValue")
End Sub

' How parse time grows with the number of rows.
Private Sub ReadScale(ByVal First As Range)
  Dim n As Variant
  Dim json As String
  Dim t As Double
  Dim doc As BiDiCDPJConv
  Dim r As ParseResult
  Dim s As String
  LogLine vbLf & "== PARSE TIME by rows: BiDiCDPJConv | WebJsonConverter"
  For Each n In Array(100, 1000, 2000, 4000, 8000)
    json = First.Resize(n).ValuesAsJson
    t = Timer
    Set doc = BiDiCDPJConv.Parse(json)
    s = Elapsed(t)
    t = Timer
    r = WebJsonConverter.Parse(json)
    LogLine n & " | " & s & " | " & Elapsed(t)
  Next n
End Sub

Private Sub ReadTable(ByVal Target As Range)
  Dim json As String
  Dim t As Double
  Dim a() As Variant
  Dim b() As Variant
  Dim c() As Variant
  Dim doc As BiDiCDPJConv
  Dim props As BiDiCDPJConv
  Dim r As ParseResult
  Dim item As Variant
  Dim token As Long
  Dim i As Long
  Dim same As Long
  LogLine vbLf & "== TABLE " & Target.Rows.Count & " rows (name, language, version)"
  t = Timer
  json = Target.ValuesAsJson
  LogLine "ValuesAsJson            " & Elapsed(t) & " len=" & Len(json)
  ReDim a(1 To Target.Rows.Count, 1 To 3)
  ReDim b(1 To Target.Rows.Count, 1 To 3)
  ReDim c(1 To Target.Rows.Count, 1 To 3)

  t = Timer
  Set doc = BiDiCDPJConv.Parse(json)
  LogLine "BiDiCDPJConv parse      " & Elapsed(t)
  t = Timer
  token = doc.FirstChildToken
  Do While token > 0
    i = i + 1
    Set props = doc.NodeFromToken(token).NodeAt(0).NodeKey("properties")
    a(i, 1) = props.NodeKey("name").StringKey("basicValue")
    a(i, 2) = props.NodeKey("language").StringKey("basicValue")
    a(i, 3) = props.NodeKey("version").NumberKey("basicValue")
    token = doc.NextToken(token)
  Loop
  LogLine "BiDiCDPJConv extract    " & Elapsed(t) & " rows=" & i

  t = Timer
  r = WebJsonConverter.Parse(json)
  LogLine "WebJsonConverter parse  " & Elapsed(t) & " valid=" & r.IsValid
  t = Timer
  i = 0
  For Each item In r.value
    i = i + 1
    b(i, 1) = item(1)("properties")("name")("basicValue")
    b(i, 2) = item(1)("properties")("language")("basicValue")
    b(i, 3) = item(1)("properties")("version")("basicValue")
  Next item
  LogLine "WebJsonConverter extract " & Elapsed(t) & " rows=" & i

  t = Timer
  For i = 1 To UBound(c, 1)
    c(i, 1) = Target.Cells(i, 1).Text
  Next i
  LogLine "Cell.Text loop          " & Elapsed(t)
  For i = 1 To UBound(a, 1)
    If a(i, 1) = b(i, 1) And a(i, 2) = b(i, 2) And a(i, 3) = b(i, 3) And a(i, 1) = c(i, 1) Then same = same + 1
  Next i
  LogLine "rows where both parsers and the cell text agree: " & same & " / " & UBound(a, 1)
  LogLine "first: " & a(1, 1) & ", " & a(1, 2) & ", " & a(1, 3) & "  last: " & a(UBound(a, 1), 1) & ", " & a(UBound(a, 1), 2) & ", " & a(UBound(a, 1), 3)
End Sub

Private Sub CopyImageToNewBook(ByVal Target As Range)
  Dim wb As Workbook
  Dim n As Long
  Dim d As String
  LogLine vbLf & "== LOCAL IMAGE to another workbook"
  Set wb = Workbooks.Add
  On Error Resume Next
  wb.Worksheets(1).Range("A1").ValuesAsJson = Target.ValuesAsJson
  n = Err.Number
  d = Err.Description
  On Error GoTo 0
  LogLine "err=" & n & " " & d & " -> " & wb.Worksheets(1).Range("A1").ValuesAsJson
  wb.Close SaveChanges:=False
End Sub

Private Function Elapsed(ByVal Since As Double) As String
  Dim t As Double
  t = Timer - Since
  If t < 0 Then t = t + 86400 ' Timer restarts at midnight
  Elapsed = Format$(t, "0.000") & " s"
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
