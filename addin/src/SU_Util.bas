Attribute VB_Name = "SU_Util"
' Hàm dùng chung: hộp thoại tiếng Việt, đọc/ghi file UTF-8, ngày tháng, so khớp chữ không dấu.
' Lưu ý: file nguồn viết có dấu; bước build (build.mjs) đổi chuỗi có dấu thành U("...") và bỏ dấu trong chú thích,
' vì trình soạn VBA không hiển thị được tiếng Việt.
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
	ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, _
	ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

Public Const APP_VERSION As String = "1.0.0"
Public Const MB_INFO As Long = 64
Public Const MB_WARN As Long = 48
Public Const MB_ERROR As Long = 16
Public Const MB_YESNO As Long = 4
Public Const ID_YES As Long = 6

' Giải mã chuỗi build tạo ra: "~XXXX" = ký tự Unicode mã hex XXXX, "~~" = dấu ~.
Public Function U(ByVal s As String) As String
	Dim out As String, i As Long, ch As String
	i = 1
	Do While i <= Len(s)
		ch = Mid$(s, i, 1)
		If ch = "~" Then
			If Mid$(s, i + 1, 1) = "~" Then
				out = out & "~"
				i = i + 2
			Else
				out = out & ChrW(CLng("&H" & Mid$(s, i + 1, 4)))
				i = i + 5
			End If
		Else
			out = out & ch
			i = i + 1
		End If
	Loop
	U = out
End Function

' MsgBox của VBA không hiện được tiếng Việt, dùng thẳng hàm Unicode của Windows.
Public Function Msg(ByVal text As String, Optional ByVal flags As Long = MB_INFO) As Long
	Msg = MessageBoxW(Application.hWnd, StrPtr(text), StrPtr("Site Update"), flags)
End Function

Public Function ReadUtf8(ByVal path As String) As String
	Dim st As Object, s As String
	Set st = CreateObject("ADODB.Stream")
	st.Type = 2
	st.Charset = "utf-8"
	st.Open
	st.LoadFromFile path
	s = st.ReadText(-1)
	st.Close
	If Len(s) > 0 Then
		If AscW(Left$(s, 1)) = -257 Then s = Mid$(s, 2) ' bỏ BOM
	End If
	ReadUtf8 = s
End Function

' Ghi UTF-8 không có BOM.
Public Sub WriteUtf8(ByVal path As String, ByVal text As String)
	Dim st As Object, bin As Object
	Set st = CreateObject("ADODB.Stream")
	st.Type = 2
	st.Charset = "utf-8"
	st.Open
	st.WriteText text
	st.Position = 0
	st.Type = 1
	st.Position = 3
	Set bin = CreateObject("ADODB.Stream")
	bin.Type = 1
	bin.Open
	st.CopyTo bin
	bin.SaveToFile path, 2
	bin.Close
	st.Close
End Sub

' Chữ thường, bỏ dấu tiếng Việt, gộp khoảng trắng / xuống dòng. Dùng để so tên cột, từ khóa trong Cài đặt.
Public Function Fold(ByVal s As String) As String
	Static src As String, dst As String
	Dim i As Long, p As Long, code As Long, ch As String, out As String
	If Len(src) = 0 Then
		src = "àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
		dst = String$(17, "a") & String$(11, "e") & String$(5, "i") & String$(17, "o") & String$(11, "u") & String$(5, "y") & "d"
	End If
	s = LCase$(s)
	For i = 1 To Len(s)
		ch = Mid$(s, i, 1)
		code = AscW(ch)
		If code < 0 Then code = code + 65536
		If code = 9 Or code = 10 Or code = 13 Or code = 160 Then
			ch = " "
		ElseIf code >= 768 And code <= 803 Then
			ch = "" ' dấu tổ hợp (chữ dạng NFD)
		ElseIf code > 127 Then
			p = InStr(1, src, ch, vbBinaryCompare)
			If p > 0 Then ch = Mid$(dst, p, 1)
		End If
		out = out & ch
	Next
	Do While InStr(out, "  ") > 0
		out = Replace(out, "  ", " ")
	Loop
	Fold = Trim$(out)
End Function

Public Function IsoDate(ByVal d As Date) As String
	IsoDate = Format$(d, "yyyy-mm-dd")
End Function

Public Function IsoNow() As String
	IsoNow = Format$(Now, "yyyy-mm-dd") & "T" & Format$(Now, "hh:nn:ss")
End Function

Public Function IsIsoDate(ByVal s As String) As Boolean
	IsIsoDate = (Len(s) = 10 And s Like "####-##-##")
End Function

Public Function ParseIso(ByVal s As String) As Date
	ParseIso = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
End Function

' Chữ đang hiển thị trong ô (kết quả công thức đã định dạng). Ô hẹp hiện "###" thì lấy giá trị gốc.
Public Function CellText(ByVal c As Range) As String
	Dim t As String
	Set c = c.MergeArea.Cells(1, 1)
	t = c.Text
	If Len(t) > 0 And Len(Replace(t, "#", "")) = 0 Then
		If IsError(c.Value) Then t = "" Else t = CStr(c.Value)
	End If
	CellText = Trim$(t)
End Function

Public Function ColLetter(ByVal col As Long) As String
	Dim s As String
	Do While col > 0
		s = Chr$(65 + (col - 1) Mod 26) & s
		col = (col - 1) \ 26
	Loop
	ColLetter = s
End Function

Public Function SafeFileName(ByVal s As String) As String
	Dim ch As Variant
	For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
		s = Replace(s, ch, "_")
	Next
	SafeFileName = Trim$(s)
End Function

Public Function SplitList(ByVal s As String, ByVal sep As String) As Collection
	Dim c As New Collection, part As Variant
	For Each part In Split(s, sep)
		If Len(Trim$(part)) > 0 Then c.Add Trim$(part)
	Next
	Set SplitList = c
End Function
