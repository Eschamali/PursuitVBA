Attribute VB_Name = "Probe3"
Option Explicit

Private gLog As String

Public Sub RunAlt()
  Dim wb As Workbook
  Dim ws As Worksheet
  Dim v As Variant
  Dim q As String
  q = Chr$(34)
  gLog = vbNullString
  Set wb = Workbooks.Open(ThisWorkbook.Path & "\..\Book1_copy.xlsx", UpdateLinks:=0, ReadOnly:=True)
  Set ws = wb.Worksheets(1)
  ws.Range("Z1").Value2 = 1
  LogLine "2000 gets number Z1: " & TimeGets(ws.Range("Z1")) & " s"
  LogLine "2000 gets order  A4: " & TimeGets(ws.Range("A4")) & " s"
  LogLine "2000 gets big    D4: " & TimeGets(ws.Range("D4")) & " s"
  LogLine "2000 gets 917 cells: " & TimeGets(ws.Range("A4:A920")) & " s"

  LogLine "Text A4=" & ws.Range("A4").Text & " D4=" & ws.Range("D4").Text & " J5=" & ws.Range("J5").Text
  LogLine "Value2 A4=" & Describe(ws.Range("A4").Value2) & " / Formula J5=" & ws.Range("J5").Formula2
  LogLine "Evaluate FIELDVALUE(A4,uriage)=" & Describe(ws.Evaluate("FIELDVALUE(A4,B3_)"))
  Dim f As String
  f = ChrW$(&H58F2) & ChrW$(&H4E0A)
  LogLine "Evaluate FIELDVALUE(A4)=" & Describe(ws.Evaluate("FIELDVALUE(A4," & q & f & q & ")"))
  LogLine "Evaluate FIELDVALUE(J5,permissions)=" & Describe(ws.Evaluate("FIELDVALUE(J5," & q & "permissions" & q & ")"))
  LogLine "Evaluate nested=" & Describe(ws.Evaluate("FIELDVALUE(FIELDVALUE(J5," & q & "permissions" & q & ")," & q & "disableBypassPermissionsMode" & q & ")"))
  LogLine "Evaluate INDEX(deny,1)=" & Describe(ws.Evaluate("INDEX(FIELDVALUE(FIELDVALUE(J5," & q & "permissions" & q & ")," & q & "deny" & q & "),1)"))
  LogLine "Evaluate ROWS(deny)=" & Describe(ws.Evaluate("ROWS(FIELDVALUE(FIELDVALUE(J5," & q & "permissions" & q & ")," & q & "deny" & q & "))"))

  On Error Resume Next
  ws.Range("Z3").Formula2 = "=ENTITY(" & q & "T" & q & "," & q & "a" & q & ",1," & q & "b" & q & ",ENTITY(" & q & "child" & q & "," & q & "x" & q & "," & q & "y" & q & "))"
  LogLine "ENTITY via Formula2: err=" & Err.Number & " text=" & ws.Range("Z3").Text & " rich=" & CStr(ws.Range("Z3").HasRichDataType)
  Err.Clear
  ws.Range("Z3").Copy
  ws.Range("Z4").PasteSpecial xlPasteValues
  Application.CutCopyMode = False
  LogLine "PasteValues: err=" & Err.Number & " text=" & ws.Range("Z4").Text & " rich=" & CStr(ws.Range("Z4").HasRichDataType) & " hasFormula=" & CStr(ws.Range("Z4").HasFormula)
  Err.Clear
  ws.Range("Z5").Value = ws.Range("Z3").Value
  LogLine "Value=Value: err=" & Err.Number & " text=" & ws.Range("Z5").Text & " rich=" & CStr(ws.Range("Z5").HasRichDataType)
  On Error GoTo 0
  v = ws.Evaluate("FIELDVALUE(FIELDVALUE(Z4," & q & "b" & q & ")," & q & "x" & q & ")")
  LogLine "read back frozen entity Z4.b.x=" & Describe(v)
  wb.Close SaveChanges:=False
  SaveUtf8 ThisWorkbook.Path & "\..\alt_result.txt", gLog
End Sub

Private Function TimeGets(ByVal Target As Range) As String
  Dim i As Long
  Dim t As Double
  Dim s As String
  t = Timer
  On Error Resume Next
  For i = 1 To 2000
    s = Target.ValuesAsJson
  Next i
  On Error GoTo 0
  TimeGets = Format$(Timer - t, "0.000")
End Function

Private Function Describe(ByVal v As Variant) As String
  If IsError(v) Then
    Describe = TypeName(v) & ":" & CStr(v)
  ElseIf IsArray(v) Then
    Describe = "array " & TypeName(v)
  Else
    Describe = TypeName(v) & ":" & CStr(v)
  End If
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
