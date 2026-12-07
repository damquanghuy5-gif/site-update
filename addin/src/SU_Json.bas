Attribute VB_Name = "SU_Json"
' Đọc / ghi JSON. Object -> Scripting.Dictionary, mảng -> Collection, số -> Double, null -> Null.
Option Explicit

Private js As String
Private jp As Long
Private sbParts() As String
Private sbCount As Long

' ---------- đọc ----------

Public Function JsonParse(ByVal text As String) As Variant
	Dim v As Variant
	js = text
	jp = 1
	ParseValue v
	SkipWs
	If jp <= Len(js) Then Fail "extra characters after the end"
	If IsObject(v) Then Set JsonParse = v Else JsonParse = v
End Function

Private Sub Fail(ByVal what As String)
	Err.Raise vbObjectError + 701, "JSON", "Invalid JSON file (" & what & ", position " & jp & ")"
End Sub

Private Sub SkipWs()
	Dim ch As String
	Do While jp <= Len(js)
		ch = Mid$(js, jp, 1)
		If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then jp = jp + 1 Else Exit Do
	Loop
End Sub

Private Sub ParseValue(ByRef out As Variant)
	Dim ch As String
	SkipWs
	If jp > Len(js) Then Fail "unexpected end of file"
	ch = Mid$(js, jp, 1)
	Select Case ch
		Case "{"
			Set out = ParseObject()
		Case "["
			Set out = ParseArray()
		Case """"
			out = ParseString()
		Case "t"
			Expect "true"
			out = True
		Case "f"
			Expect "false"
			out = False
		Case "n"
			Expect "null"
			out = Null
		Case Else
			out = ParseNumber()
	End Select
End Sub

Private Sub Expect(ByVal word As String)
	If Mid$(js, jp, Len(word)) <> word Then Fail "expected " & word
	jp = jp + Len(word)
End Sub

Private Function ParseObject() As Object
	Dim d As Object, key As String, v As Variant
	Set d = CreateObject("Scripting.Dictionary")
	jp = jp + 1
	SkipWs
	If Mid$(js, jp, 1) = "}" Then
		jp = jp + 1
		Set ParseObject = d
		Exit Function
	End If
	Do
		SkipWs
		If Mid$(js, jp, 1) <> """" Then Fail "expected a key"
		key = ParseString()
		SkipWs
		If Mid$(js, jp, 1) <> ":" Then Fail "expected :"
		jp = jp + 1
		ParseValue v
		If d.Exists(key) Then d.Remove key
		d.Add key, v
		SkipWs
		Select Case Mid$(js, jp, 1)
			Case ","
				jp = jp + 1
			Case "}"
				jp = jp + 1
				Exit Do
			Case Else
				Fail "expected , or }"
		End Select
	Loop
	Set ParseObject = d
End Function

Private Function ParseArray() As Collection
	Dim c As New Collection, v As Variant
	jp = jp + 1
	SkipWs
	If Mid$(js, jp, 1) = "]" Then
		jp = jp + 1
		Set ParseArray = c
		Exit Function
	End If
	Do
		ParseValue v
		c.Add v
		SkipWs
		Select Case Mid$(js, jp, 1)
			Case ","
				jp = jp + 1
			Case "]"
				jp = jp + 1
				Exit Do
			Case Else
				Fail "expected , or ]"
		End Select
	Loop
	Set ParseArray = c
End Function

Private Function ParseString() As String
	Dim out As String, ch As String, q As Long, b As Long
	jp = jp + 1
	Do
		q = InStr(jp, js, """")
		b = InStr(jp, js, "\")
		If q = 0 Then Fail "unterminated string"
		If b = 0 Or q < b Then
			out = out & Mid$(js, jp, q - jp)
			jp = q + 1
			Exit Do
		End If
		out = out & Mid$(js, jp, b - jp)
		ch = Mid$(js, b + 1, 1)
		jp = b + 2
		Select Case ch
			Case """", "\", "/"
				out = out & ch
			Case "n"
				out = out & vbLf
			Case "r"
				out = out & vbCr
			Case "t"
				out = out & vbTab
			Case "b"
				out = out & Chr$(8)
			Case "f"
				out = out & Chr$(12)
			Case "u"
				out = out & ChrW(CLng("&H" & Mid$(js, jp, 4)))
				jp = jp + 4
			Case Else
				Fail "bad escape"
		End Select
	Loop
	ParseString = out
End Function

Private Function ParseNumber() As Double
	Dim start As Long
	start = jp
	Do While jp <= Len(js)
		If InStr("+-0123456789.eE", Mid$(js, jp, 1)) = 0 Then Exit Do
		jp = jp + 1
	Loop
	If jp = start Then Fail "unexpected character"
	ParseNumber = Val(Mid$(js, start, jp - start))
End Function

' Lấy chuỗi từ Dictionary, thiếu khóa / null thì trả "".
Public Function JStr(ByVal d As Object, ByVal key As String) As String
	If d Is Nothing Then Exit Function
	If Not d.Exists(key) Then Exit Function
	If IsObject(d(key)) Then Exit Function
	If IsNull(d(key)) Then Exit Function
	If VarType(d(key)) = vbDouble Then JStr = Trim$(Str$(d(key))) Else JStr = CStr(d(key))
End Function

Public Function JObj(ByVal d As Object, ByVal key As String) As Object
	If d.Exists(key) Then
		If IsObject(d(key)) Then Set JObj = d(key)
	End If
End Function

' ---------- ghi ----------

Public Function JsonStr(ByVal s As String) As String
	Dim i As Long, code As Long, ch As String, out As String
	For i = 1 To Len(s)
		ch = Mid$(s, i, 1)
		code = AscW(ch)
		Select Case code
			Case 34
				out = out & "\"""
			Case 92
				out = out & "\\"
			Case 10
				out = out & "\n"
			Case 13
				out = out & "\r"
			Case 9
				out = out & "\t"
			Case 0 To 31
				out = out & "\u" & Right$("000" & Hex$(code), 4)
			Case Else
				out = out & ch
		End Select
	Next
	JsonStr = """" & out & """"
End Function

Public Function JsonList(ByVal c As Collection) As String
	Dim item As Variant, parts As String
	For Each item In c
		If Len(parts) > 0 Then parts = parts & ","
		parts = parts & JsonStr(CStr(item))
	Next
	JsonList = "[" & parts & "]"
End Function

' Bộ đệm nối chuỗi (nối thẳng bằng & rất chậm với file vài trăm KB).
Public Sub SbReset()
	ReDim sbParts(0 To 1023)
	sbCount = 0
End Sub

Public Sub Sb(ByVal s As String)
	If sbCount > UBound(sbParts) Then ReDim Preserve sbParts(0 To UBound(sbParts) * 2 + 1)
	sbParts(sbCount) = s
	sbCount = sbCount + 1
End Sub

Public Function SbText() As String
	If sbCount = 0 Then Exit Function
	ReDim Preserve sbParts(0 To sbCount - 1)
	SbText = Join(sbParts, "")
End Function
