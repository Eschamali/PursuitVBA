Attribute VB_Name = "TypeDump"
Option Explicit

Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByRef prgvt As Integer, ByRef prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

Private gLines() As String
Private gCount As Long

Public Sub Run()
  Dim pInfo As LongPtr
  Dim pLib As LongPtr
  Dim pType As LongPtr
  Dim idx As Long
  Dim n As Long
  Dim i As Long
  ReDim gLines(0 To 60000)
  gCount = 0
#If Win64 Then
  AddLine "#build" & vbTab & Application.Version & "." & Application.Build & vbTab & "x64"
  VCall ObjPtr(Application), 4, 0&, 0&, VarPtr(pInfo)
  VCall pInfo, 18, VarPtr(pLib), VarPtr(idx)
  n = VCall(pLib, 3)
  For i = 0 To n - 1
    pType = 0
    VCall pLib, 4, i, VarPtr(pType)
    If pType <> 0 Then
      DumpType pType
      VCall pType, 2
    End If
  Next i
  VCall pLib, 2
  VCall pInfo, 2
#Else
  AddLine "#x86 not supported by this probe"
#End If
  ReDim Preserve gLines(0 To gCount - 1)
  SaveUtf8 ThisWorkbook.Path & "\..\typedump.tsv", Join(gLines, vbLf)
End Sub

Private Sub DumpType(ByVal pType As LongPtr)
  Dim pAttr As LongPtr
  Dim kind As Long
  Dim cFuncs As Integer
  Dim cVars As Integer
  Dim tName As String
  Dim i As Long
  Dim pDesc As LongPtr
  Dim memid As Long
  Dim inv As Long
  Dim flags As Integer
  VCall pType, 3, VarPtr(pAttr)
  CopyMemory VarPtr(kind), pAttr + 44, 4
  CopyMemory VarPtr(cFuncs), pAttr + 48, 2
  CopyMemory VarPtr(cVars), pAttr + 50, 2
  VCall pType, 19, pAttr
  tName = DocName(pType, -1)
  AddLine "T" & vbTab & tName & vbTab & kind & vbTab & cFuncs & vbTab & cVars
  If kind = 4 Then
    For i = 0 To cFuncs - 1
      pDesc = 0
      VCall pType, 5, i, VarPtr(pDesc)
      If pDesc <> 0 Then
        CopyMemory VarPtr(memid), pDesc, 4
        CopyMemory VarPtr(inv), pDesc + 28, 4
        CopyMemory VarPtr(flags), pDesc + 80, 2
        VCall pType, 20, pDesc
        AddLine "F" & vbTab & tName & vbTab & i & vbTab & DocName(pType, memid) & vbTab & inv & vbTab & memid & vbTab & flags
      End If
    Next i
  ElseIf kind = 0 Then
    For i = 0 To cVars - 1
      pDesc = 0
      VCall pType, 6, i, VarPtr(pDesc)
      If pDesc <> 0 Then
        CopyMemory VarPtr(memid), pDesc, 4
        VCall pType, 21, pDesc
        AddLine "E" & vbTab & tName & vbTab & i & vbTab & DocName(pType, memid)
      End If
    Next i
  End If
End Sub

Private Function DocName(ByVal pType As LongPtr, ByVal memid As Long) As String
  Dim s As String
  VCall pType, 12, memid, VarPtr(s), CLngPtr(0), CLngPtr(0), CLngPtr(0)
  DocName = s
End Function

Private Function VCall(ByVal pObj As LongPtr, ByVal Slot As Long, ParamArray Args() As Variant) As Long
  Dim v(0 To 7) As Variant
  Dim vt(0 To 7) As Integer
  Dim p(0 To 7) As LongPtr
  Dim r As Variant
  Dim i As Long
  Dim n As Long
  Dim hr As Long
  n = UBound(Args) + 1
  For i = 0 To n - 1
    v(i) = Args(i)
    vt(i) = VarType(v(i))
    p(i) = VarPtr(v(i))
  Next i
  hr = DispCallFunc(pObj, CLngPtr(Slot) * 8, 4, vbLong, n, vt(0), p(0), r)
  If hr <> 0 Then Err.Raise vbObjectError + 1, "VCall", "DispCallFunc " & Hex$(hr)
  VCall = CLng(r)
End Function

Private Sub AddLine(ByVal s As String)
  If gCount > UBound(gLines) Then ReDim Preserve gLines(0 To gCount * 2)
  gLines(gCount) = s
  gCount = gCount + 1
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
