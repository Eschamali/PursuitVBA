Attribute VB_Name = "Main"
Option Explicit

Private gLog As String

Public Sub Run()
  Dim wb As Workbook
  Dim ws As Worksheet
  gLog = vbNullString
  LogLine "Build " & Application.Version & "." & Application.Build & " calc=" & Application.CalculationVersion

  ' --- fresh workbook ---
  Set wb = Workbooks.Add
  Set ws = wb.Worksheets(1)
  ws.Range("A1").Value2 = 123
  ws.Range("A2").Value2 = "abc"
  ws.Range("A3").Formula2 = "=1/0"
  ws.Range("B1").Value2 = True
  ws.Range("B2").Formula2 = "=SEQUENCE(2)"
  ws.Range("C1").Value2 = 1234.5
  ws.Range("C1").NumberFormat = "#,##0.00"
  ReadJson ws.Range("A1"), "number"
  ReadJson ws.Range("A2"), "string"
  ReadJson ws.Range("A3"), "error"
  ReadJson ws.Range("B1"), "bool"
  ReadJson ws.Range("B2"), "spill"
  ReadJson ws.Range("C1"), "formatted"
  ReadJson ws.Range("H1"), "empty"
  ReadJson ws.Range("A1:B3"), "multi"
  wb.Close SaveChanges:=False

  ' --- user book copy ---
  Set wb = Workbooks.Open(ThisWorkbook.Path & "\..\Book1_copy.xlsx", UpdateLinks:=0, ReadOnly:=True)
  Set ws = wb.Worksheets(1)
  LogLine "HasRichDataType A4=" & CStr(ws.Range("A4").HasRichDataType) & " J5=" & CStr(ws.Range("J5").HasRichDataType)
  ReadJson ws.Range("A1"), "book text"
  ReadJson ws.Range("A4"), "ENTITIESFROMTABLE spill anchor"
  ReadJson ws.Range("A5"), "ENTITIESFROMTABLE spill child"
  ReadJson ws.Range("A4:A5"), "2 entities"
  ReadJson ws.Range("B4"), "formatted number"
  ReadJson ws.Range("D4"), "ENTITY"
  ReadJson ws.Range("E7"), "field value"
  ReadJson ws.Range("J4"), "J4"
  ReadJson ws.Range("J5"), "JSON file entity"
  wb.Close SaveChanges:=False
  SaveUtf8 ThisWorkbook.Path & "\..\read_result.txt", gLog
End Sub

Private Sub ReadJson(ByVal Target As Range, ByVal Caption As String)
  Dim s As String
  Dim n As Long
  Dim d As String
  On Error Resume Next
  s = Target.ValuesAsJson
  n = Err.Number
  d = Err.Description
  On Error GoTo 0
  If n = 0 Then
    LogLine "OK  " & Caption & " " & Target.Address(False, False) & " len=" & Len(s) & " : " & Left$(s, 2500)
  Else
    LogLine "NG  " & Caption & " " & Target.Address(False, False) & " : " & n & " " & d
  End If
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
