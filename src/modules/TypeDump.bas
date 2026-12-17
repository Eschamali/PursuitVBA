Attribute VB_Name = "TypeDump"
Option Explicit

' Dumps COM type libraries to TSV using VBA only (64-bit Excel).
'   typedump.tsv     : Excel object library
'   typedump.vba.tsv : VBA runtime library (VBE7.DLL)
' Rows (new columns are only ever appended on the right):
'   T  type, kind, funcs, vars, typeFlags, guid
'   F  type, index, member, invokeKind, dispid, funcFlags, oVft, params, returnType
'   E  type, index, constant, value, varFlags
' Params: name? = optional, name=value = default, Type* = pointer, Type() = array

Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByRef prgvt As Integer, ByRef prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long
Private Declare PtrSafe Function VariantChangeTypeEx Lib "oleaut32" (ByRef pvargDest As Variant, ByVal pvarSrc As LongPtr, ByVal lcid As Long, ByVal wFlags As Integer, ByVal vt As Integer) As Long
Private Declare PtrSafe Function StringFromGUID2 Lib "ole32" (ByVal rguid As LongPtr, ByVal lpsz As LongPtr, ByVal cchMax As Long) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

Private Const KIND_ENUM As Long = 0
Private Const KIND_MODULE As Long = 2
Private Const KIND_INTERFACE As Long = 3
Private Const KIND_DISPATCH As Long = 4
Private Const ELEMDESC_SIZE As Long = 32
Private Const VT_NAMES As String = "Empty,Null,Integer,Long,Single,Double,Currency,Date,String,Object,Error,Boolean,Variant,Unknown,Decimal,,Int8,Byte,UInt16,UInt32,LongLong,UInt64,Int,UInt,Void,HRESULT,,,,,LPSTR,LPWSTR"

Private gLines() As String
Private gCount As Long

Public Sub Run()
  Dim folder As String
  Dim vbaObject As Collection
  folder = ThisWorkbook.Path & "\..\"
  ' Any object of a library leads to the whole library.
  DumpLibrary ObjPtr(Application), folder & "typedump.tsv"
  Set vbaObject = New Collection
  DumpLibrary ObjPtr(vbaObject), folder & "typedump.vba.tsv"
End Sub

Private Sub DumpLibrary(ByVal pDispatch As LongPtr, ByVal FilePath As String)
  Dim pInfo As LongPtr
  Dim pLib As LongPtr
  Dim pType As LongPtr
  Dim dispatchNames As Object
  Dim idx As Long
  Dim n As Long
  Dim i As Long
  ReDim gLines(0 To 60000)
  gCount = 0
#If Win64 Then
  AddLine "#build" & vbTab & Application.Version & "." & Application.Build & vbTab & "x64" & vbTab & CreateObject("Scripting.FileSystemObject").GetFileVersion(Application.Path & "\EXCEL.EXE")
  VCall pDispatch, 4, 0&, 0&, VarPtr(pInfo)
  If pInfo = 0 Then Err.Raise vbObjectError + 2, "DumpLibrary", "No type information"
  VCall pInfo, 18, VarPtr(pLib), VarPtr(idx)
  If pLib = 0 Then Err.Raise vbObjectError + 3, "DumpLibrary", "No containing type library"
  AddLine LibraryLine(pLib)
  n = VCall(pLib, 3)
  Set dispatchNames = CollectDispatchNames(pLib, n)
  For i = 0 To n - 1
    pType = 0
    VCall pLib, 4, i, VarPtr(pType)
    If pType <> 0 Then
      DumpType pType, dispatchNames
      VCall pType, 2
    End If
  Next i
  VCall pLib, 2
  VCall pInfo, 2
#Else
  AddLine "#x86 not supported by this probe"
#End If
  ReDim Preserve gLines(0 To gCount - 1)
  SaveUtf8 FilePath, Join(gLines, vbLf)
End Sub

Private Function LibraryLine(ByVal pLib As LongPtr) As String
  Dim pAttr As LongPtr
  Dim s As String
  VCall pLib, 9, -1&, VarPtr(s), CLngPtr(0), CLngPtr(0), CLngPtr(0)
  VCall pLib, 7, VarPtr(pAttr)
  LibraryLine = "#lib" & vbTab & s & vbTab & PeekInt(pAttr + 24) & "." & PeekInt(pAttr + 26) & vbTab & GuidText(pAttr)
  VCall pLib, 12, pAttr
End Function

Private Function CollectDispatchNames(ByVal pLib As LongPtr, ByVal n As Long) As Object
  Dim d As Object
  Dim i As Long
  Dim kind As Long
  Dim s As String
  Set d = CreateObject("Scripting.Dictionary")
  For i = 0 To n - 1
    VCall pLib, 5, i, VarPtr(kind)
    If kind = KIND_DISPATCH Then
      s = vbNullString
      VCall pLib, 9, i, VarPtr(s), CLngPtr(0), CLngPtr(0), CLngPtr(0)
      d(s) = True
    End If
  Next i
  Set CollectDispatchNames = d
End Function

Private Sub DumpType(ByVal pType As LongPtr, ByVal dispatchNames As Object)
  Dim pAttr As LongPtr
  Dim kind As Long
  Dim cFuncs As Long
  Dim cVars As Long
  Dim tName As String
  Dim i As Long
  VCall pType, 3, VarPtr(pAttr)
  kind = PeekLong(pAttr + 44)
  cFuncs = PeekInt(pAttr + 48)
  cVars = PeekInt(pAttr + 50)
  tName = DocName(pType, -1)
  AddLine "T" & vbTab & tName & vbTab & kind & vbTab & cFuncs & vbTab & cVars & vbTab & PeekInt(pAttr + 58) & vbTab & GuidText(pAttr)
  VCall pType, 19, pAttr
  If kind = KIND_INTERFACE Then
    ' IRange repeats Range (or _Application) member by member.
    If dispatchNames.Exists(Mid$(tName, 2)) Or dispatchNames.Exists("_" & Mid$(tName, 2)) Then Exit Sub
  End If
  If kind = KIND_DISPATCH Or kind = KIND_INTERFACE Or kind = KIND_MODULE Then
    For i = 0 To cFuncs - 1
      DumpFunc pType, tName, i
    Next i
  End If
  If kind = KIND_ENUM Or kind = KIND_MODULE Then
    For i = 0 To cVars - 1
      DumpConst pType, tName, i
    Next i
  End If
End Sub

Private Sub DumpFunc(ByVal pType As LongPtr, ByVal tName As String, ByVal i As Long)
  Dim pDesc As LongPtr
  Dim memid As Long
  VCall pType, 5, i, VarPtr(pDesc)
  If pDesc = 0 Then Exit Sub
  memid = PeekLong(pDesc)
  AddLine "F" & vbTab & tName & vbTab & i & vbTab & DocName(pType, memid) & vbTab & PeekLong(pDesc + 28) & vbTab & memid & vbTab & PeekInt(pDesc + 80) & vbTab & PeekInt(pDesc + 40) & vbTab & ParamsText(pType, pDesc, memid) & vbTab & TypeText(pType, pDesc + 48)
  VCall pType, 20, pDesc
End Sub

Private Sub DumpConst(ByVal pType As LongPtr, ByVal tName As String, ByVal i As Long)
  Dim pDesc As LongPtr
  Dim s As String
  VCall pType, 6, i, VarPtr(pDesc)
  If pDesc = 0 Then Exit Sub
  s = "?"
  If PeekLong(pDesc + 60) = 2 Then s = ValueText(PeekPtr(pDesc + 16)) ' 2 = VAR_CONST
  AddLine "E" & vbTab & tName & vbTab & i & vbTab & DocName(pType, PeekLong(pDesc)) & vbTab & s & vbTab & PeekInt(pDesc + 56)
  VCall pType, 21, pDesc
End Sub

Private Function ParamsText(ByVal pType As LongPtr, ByVal pDesc As LongPtr, ByVal memid As Long) As String
  Dim names(0 To 255) As String
  Dim parts() As String
  Dim got As Long
  Dim n As Long
  Dim i As Long
  Dim lastArg As Long
  Dim pElem As LongPtr
  Dim flags As Integer
  Dim s As String
  n = PeekInt(pDesc + 36)
  If n = 0 Then Exit Function
  VCall pType, 7, memid, VarPtr(names(0)), 256&, VarPtr(got)
  ReDim parts(0 To n - 1)
  For i = 0 To n - 1
    pElem = PeekPtr(pDesc + 16) + i * ELEMDESC_SIZE
    flags = PeekInt(pElem + 24)
    s = "RHS" ' the value of a property put has no name
    If i + 1 < got Then s = names(i + 1)
    If (flags And &H10) <> 0 Then s = s & "?"
    s = s & ":" & TypeText(pType, pElem)
    If (flags And &H20) <> 0 Then s = s & "=" & ValueText(PeekPtr(pElem + 16) + 8)
    If (flags And &HC) = 0 Then lastArg = i ' not a hidden lcid / return value
    parts(i) = s
  Next i
  ' cParamsOpt = -1 marks a ParamArray
  If PeekInt(pDesc + 38) = -1 Then parts(lastArg) = "ParamArray " & parts(lastArg)
  ParamsText = Join(parts, ", ")
End Function

Private Function TypeText(ByVal pType As LongPtr, ByVal pTypeDesc As LongPtr) As String
  Dim vt As Long
  Dim pRef As LongPtr
  Dim names() As String
  vt = PeekInt(pTypeDesc + 8) And &HFFF
  Select Case vt
    Case 26 ' VT_PTR
      TypeText = TypeText(pType, PeekPtr(pTypeDesc)) & "*"
    Case 27 ' VT_SAFEARRAY
      TypeText = TypeText(pType, PeekPtr(pTypeDesc)) & "()"
    Case 29 ' VT_USERDEFINED
      VCall pType, 14, PeekLong(pTypeDesc), VarPtr(pRef)
      If pRef = 0 Then
        TypeText = "?"
      Else
        TypeText = DocName(pRef, -1)
        VCall pRef, 2
      End If
    Case Else
      names = Split(VT_NAMES, ",")
      If vt <= UBound(names) Then TypeText = names(vt)
      If LenB(TypeText) = 0 Then TypeText = "VT" & vt
  End Select
End Function

' Locale-independent text of the VARIANT at pVar.
Private Function ValueText(ByVal pVar As LongPtr) As String
  Dim r As Variant
  Dim vt As Integer
  vt = PeekInt(pVar)
  If VariantChangeTypeEx(r, pVar, 1033, 2, vbString) <> 0 Then
    ValueText = "?VT" & vt
  ElseIf vt = vbString Then
    ValueText = QuoteText(CStr(r))
  Else
    ValueText = CStr(r)
  End If
End Function

' Keeps one row on one line: control characters and backslashes become \xHH.
Private Function QuoteText(ByVal s As String) As String
  Dim i As Long
  Dim code As Long
  Dim t As String
  For i = 1 To Len(s)
    code = AscW(Mid$(s, i, 1))
    If (code >= 0 And code < 32) Or code = 92 Then
      t = t & "\x" & Right$("0" & Hex$(code), 2)
    Else
      t = t & Mid$(s, i, 1)
    End If
  Next i
  QuoteText = Chr$(34) & t & Chr$(34)
End Function

Private Function DocName(ByVal pType As LongPtr, ByVal memid As Long) As String
  Dim s As String
  VCall pType, 12, memid, VarPtr(s), CLngPtr(0), CLngPtr(0), CLngPtr(0)
  DocName = s
End Function

Private Function GuidText(ByVal pGuid As LongPtr) As String
  Dim s As String
  s = String$(39, vbNullChar)
  StringFromGUID2 pGuid, StrPtr(s), 39
  GuidText = Left$(s, 38)
End Function

Private Function PeekInt(ByVal p As LongPtr) As Integer
  CopyMemory VarPtr(PeekInt), p, 2
End Function

Private Function PeekLong(ByVal p As LongPtr) As Long
  CopyMemory VarPtr(PeekLong), p, 4
End Function

Private Function PeekPtr(ByVal p As LongPtr) As LongPtr
  CopyMemory VarPtr(PeekPtr), p, LenB(p)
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
