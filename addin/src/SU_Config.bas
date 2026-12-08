Attribute VB_Name = "SU_Config"
' Đọc sheet "Cài đặt" của file dự án: bảng nào, cột nào được xuất / nhập (xem docs/FORMAT.md).
Option Explicit

Private Const XL_UP As Long = -4162

' Trả về Dictionary:
'   project  : tên dự án
'   tables   : Collection các bảng (Dictionary, xem NewTable)
'   byId     : mã bảng -> bảng
' Lỗi trong Cài đặt được gom hết rồi báo một lần.
Public Function LoadConfig(ByVal wb As Workbook) As Object
	Dim cfg As Object, ws As Worksheet, errs As New Collection
	Dim rTables As Long, rCols As Long, r As Long, t As Object, f As Object
	Set cfg = CreateObject("Scripting.Dictionary")
	Set ws = FindConfigSheet(wb)
	If ws Is Nothing Then
		Err.Raise vbObjectError + 801, "Config", "File """ & wb.Name & """ has no ""Settings"" sheet." & vbLf & _
			"Copy the Settings sheet from the sample file, then adjust it to this file's columns."
	End If
	cfg.Add "project", FindValue(ws, "project name", "ten du an")
	cfg.Add "syncFolder", FindValue(ws, "sync folder", "thu muc dong bo")
	Do While Right$(cfg("syncFolder"), 1) = "\" Or Right$(cfg("syncFolder"), 1) = "/"
		cfg("syncFolder") = Left$(cfg("syncFolder"), Len(cfg("syncFolder")) - 1)
	Loop
	cfg.Add "tables", New Collection
	cfg.Add "byId", CreateObject("Scripting.Dictionary")

	rTables = FindMarker(ws, "tables", "bang")
	rCols = FindMarker(ws, "columns", "cot")
	If rTables = 0 Then errs.Add "No ""TABLES"" cell found in column A of the Settings sheet."
	If rCols = 0 Then errs.Add "No ""COLUMNS"" cell found in column A of the Settings sheet."
	If errs.Count > 0 Then RaiseErrors errs

	' --- khối BẢNG: dòng tiêu đề ngay dưới chữ BẢNG, dữ liệu từ dòng sau ---
	r = rTables + 2
	Do While Len(Trim$(ws.Cells(r, 1).Text)) > 0
		Set t = ReadTable(wb, ws, r, errs)
		If Not t Is Nothing Then
			If cfg("byId").Exists(t("id")) Then
				errs.Add "Table ID """ & t("id") & """ is used twice (Settings row " & r & ")."
			Else
				cfg("tables").Add t
				cfg("byId").Add t("id"), t
			End If
		End If
		r = r + 1
	Loop
	If cfg("tables").Count = 0 Then errs.Add "The TABLES block has no tables."

	' --- khối CỘT ---
	r = rCols + 2
	Do While Len(Trim$(ws.Cells(r, 1).Text)) > 0 Or Len(Trim$(ws.Cells(r, 2).Text)) > 0
		ReadField cfg, ws, r, errs
		r = r + 1
	Loop
	For Each t In cfg("tables")
		For Each f In t("fields")
			If f("type") = "link" Then
				If Not cfg("byId").Exists(f("link")) Then errs.Add "Column """ & f("name") & """: there is no table """ & f("link") & """ to pick rows from."
			End If
		Next
	Next
	If errs.Count > 0 Then RaiseErrors errs
	Set LoadConfig = cfg
End Function

Private Sub RaiseErrors(ByVal errs As Collection)
	Dim s As String, e As Variant, n As Long
	For Each e In errs
		n = n + 1
		If n > 12 Then
			s = s & vbLf & "... and " & (errs.Count - 12) & " more"
			Exit For
		End If
		s = s & vbLf & "• " & e
	Next
	Err.Raise vbObjectError + 802, "Config", "The Settings sheet has errors:" & s
End Sub

Public Function FindConfigSheet(ByVal wb As Workbook) As Worksheet
	Dim ws As Worksheet, n As String
	For Each ws In wb.Worksheets
		n = Fold(ws.Name)
		If n = "cai dat" Or n = "settings" Or n = "caidat" Then
			Set FindConfigSheet = ws
			Exit Function
		End If
	Next
End Function

Private Function FindMarker(ByVal ws As Worksheet, ByVal word As String, ByVal alt As String) As Long
	Dim r As Long, s As String
	For r = 1 To 300
		s = Fold(ws.Cells(r, 1).Text)
		If s = word Or s = alt Then
			FindMarker = r
			Exit Function
		End If
	Next
End Function

Private Function FindValue(ByVal ws As Worksheet, ByVal label As String, ByVal alt As String) As String
	Dim r As Long, s As String
	For r = 1 To 50
		s = Fold(ws.Cells(r, 1).Text)
		If s = label Or s = alt Then
			FindValue = Trim$(ws.Cells(r, 2).Text)
			Exit Function
		End If
	Next
End Function

' Cột trong khối BẢNG: A Mã bảng | B Tên hiển thị | C Sheet | D Dòng tiêu đề | E Dòng dữ liệu đầu | F Kiểu bảng
'                      G Cột ID | H Cột tên | I Cột lọc | J Cột phụ
Private Function ReadTable(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal r As Long, ByVal errs As Collection) As Object
	Dim t As Object, sh As Worksheet, where As String, hdr As Object, item As Variant, col As Long
	where = " (Settings row " & r & ")"
	Set t = CreateObject("Scripting.Dictionary")
	t.Add "id", Trim$(ws.Cells(r, 1).Text)
	t.Add "title", Trim$(ws.Cells(r, 2).Text)
	If Len(t("title")) = 0 Then t("title") = t("id")
	t.Add "sheetName", Trim$(ws.Cells(r, 3).Text)
	On Error Resume Next
	Set sh = wb.Worksheets(t("sheetName"))
	On Error GoTo 0
	If sh Is Nothing Then
		errs.Add "Table """ & t("id") & """: sheet """ & t("sheetName") & """ not found" & where & "."
		Exit Function
	End If
	t.Add "sheet", sh
	If Not IsNumeric(ws.Cells(r, 4).Value) Or Not IsNumeric(ws.Cells(r, 5).Value) Or IsEmpty(ws.Cells(r, 4).Value) Or IsEmpty(ws.Cells(r, 5).Value) Then
		errs.Add "Table """ & t("id") & """: Header row / First data row must be numbers" & where & "."
		Exit Function
	End If
	t.Add "headerRow", CLng(ws.Cells(r, 4).Value)
	t.Add "dataRow", CLng(ws.Cells(r, 5).Value)
	If t("dataRow") <= t("headerRow") Then errs.Add "Table """ & t("id") & """: First data row must be below the Header row" & where & "."
	If InStr(Fold(ws.Cells(r, 6).Text), "them") > 0 Or InStr(Fold(ws.Cells(r, 6).Text), "append") > 0 Then
		t.Add "kind", "append"
	Else
		t.Add "kind", "fixed"
	End If
	t.Add "prefix", UCase$(Left$(t("id"), 1))
	t.Add "idHeader", Trim$(ws.Cells(r, 7).Text)
	If Len(t("idHeader")) = 0 Then t("idHeader") = "ID"
	t.Add "nameHeader", Trim$(ws.Cells(r, 8).Text)

	Set hdr = HeaderMap(sh, t("headerRow"))
	t.Add "headers", hdr
	t.Add "idCol", HeaderCol(hdr, t("idHeader"))
	If t("idCol") < 0 Then errs.Add "Table """ & t("id") & """: two columns are named """ & t("idHeader") & """."
	If Len(t("nameHeader")) = 0 Then
		errs.Add "Table """ & t("id") & """: Name column is empty" & where & "."
		t.Add "nameCol", 0
	Else
		col = HeaderCol(hdr, t("nameHeader"))
		If col <= 0 Then errs.Add "Table """ & t("id") & """: column """ & t("nameHeader") & """ not found in row " & t("headerRow") & " of sheet " & sh.Name & "."
		t.Add "nameCol", col
	End If
	t.Add "filters", InfoColumns(t, ws.Cells(r, 9).Text, errs)
	t.Add "extras", InfoColumns(t, ws.Cells(r, 10).Text, errs)
	t.Add "fields", New Collection
	t.Add "fieldsByName", CreateObject("Scripting.Dictionary")
	Set ReadTable = t
End Function

' Cột lọc / cột phụ: danh sách tên cột cách nhau bởi dấu phẩy -> Collection các {name, col}.
Private Function InfoColumns(ByVal t As Object, ByVal text As String, ByVal errs As Collection) As Collection
	Dim c As New Collection, item As Variant, d As Object, col As Long
	For Each item In SplitList(text, ",")
		col = HeaderCol(t("headers"), CStr(item))
		If col = 0 Then
			errs.Add "Table """ & t("id") & """: column """ & item & """ not found in row " & t("headerRow") & " of sheet " & t("sheetName") & "."
		ElseIf col < 0 Then
			errs.Add "Table """ & t("id") & """: two columns are named """ & item & """ (use another column)."
		Else
			Set d = CreateObject("Scripting.Dictionary")
			d.Add "name", CStr(item)
			d.Add "col", col
			c.Add d
		End If
	Next
	Set InfoColumns = c
End Function

' Cột trong khối CỘT: A Mã bảng | B Tên cột | C Cột Excel | D Nhóm | E Kiểu | F Quyền | G Lựa chọn | H Bắt buộc
Private Sub ReadField(ByVal cfg As Object, ByVal ws As Worksheet, ByVal r As Long, ByVal errs As Collection)
	Dim t As Object, f As Object, tid As String, kind As String, letter As String, col As Long, where As String
	where = " (Settings row " & r & ")"
	tid = Trim$(ws.Cells(r, 1).Text)
	If Not cfg("byId").Exists(tid) Then
		errs.Add "Table ID """ & tid & """ is not in the TABLES block" & where & "."
		Exit Sub
	End If
	Set t = cfg("byId")(tid)
	Set f = CreateObject("Scripting.Dictionary")
	f.Add "name", Trim$(ws.Cells(r, 2).Text)
	If Len(f("name")) = 0 Then
		errs.Add "Column name is missing" & where & "."
		Exit Sub
	End If
	If t("fieldsByName").Exists(f("name")) Then
		errs.Add "Column """ & f("name") & """ is listed twice for table " & tid & where & "."
		Exit Sub
	End If
	letter = UCase$(Trim$(ws.Cells(r, 3).Text))
	If Len(letter) > 0 Then
		If Not letter Like "[A-Z]" And Not letter Like "[A-Z][A-Z]" And Not letter Like "[A-Z][A-Z][A-Z]" Then
			errs.Add "Excel column """ & letter & """ is not valid" & where & "."
			Exit Sub
		End If
		col = t("sheet").Range(letter & "1").Column
	Else
		col = HeaderCol(t("headers"), f("name"))
		If col = 0 Then
			errs.Add "Table """ & tid & """: column """ & f("name") & """ not found in row " & t("headerRow") & " of sheet " & t("sheetName") & where & "."
			Exit Sub
		ElseIf col < 0 Then
			errs.Add "Table """ & tid & """: two columns are named """ & f("name") & """, put the column letter in Excel column" & where & "."
			Exit Sub
		End If
	End If
	f.Add "col", col
	f.Add "group", Trim$(ws.Cells(r, 4).Text)
	kind = Fold(ws.Cells(r, 5).Text)
	f.Add "link", ""
	Select Case kind
		Case "ngay", "date"
			f.Add "type", "date"
		Case "dau", "mark"
			f.Add "type", "mark"
		Case "chu", "text", ""
			f.Add "type", "text"
		Case "so", "number"
			f.Add "type", "number"
		Case "chon", "choice"
			f.Add "type", "choice"
		Case Else
			If kind Like "dong:*" Or kind Like "row:*" Or kind Like "link:*" Then
				f.Add "type", "link"
				f("link") = Trim$(Mid$(Trim$(ws.Cells(r, 5).Text), InStr(ws.Cells(r, 5).Text, ":") + 1))
			Else
				errs.Add "Unknown type """ & ws.Cells(r, 5).Text & """ (Date, Mark, Text, Number, Choice, Row:<table id>)" & where & "."
				Exit Sub
			End If
	End Select
	If InStr(Fold(ws.Cells(r, 6).Text), "xem") > 0 Or InStr(Fold(ws.Cells(r, 6).Text), "view") > 0 Then
		f.Add "access", "view"
	Else
		f.Add "access", "input"
	End If
	f.Add "options", SplitList(ws.Cells(r, 7).Text, ";")
	f.Add "mark", ""
	If f("type") = "mark" Then
		f("mark") = Trim$(ws.Cells(r, 7).Text)
		If Len(f("mark")) = 0 Then f("mark") = "o"
	End If
	If f("type") = "choice" And f("options").Count = 0 Then errs.Add "Column """ & f("name") & """ is type Choice but has no Options (separated by ;)" & where & "."
	f.Add "required", Len(Trim$(ws.Cells(r, 8).Text)) > 0
	t("fields").Add f
	t("fieldsByName").Add f("name"), f
End Sub

' Tên cột (đã Fold) -> số cột; cột trùng tên ghi -1. Ô gộp lấy chữ của ô đầu vùng gộp.
Public Function HeaderMap(ByVal ws As Worksheet, ByVal row As Long) As Object
	Dim d As Object, c As Long, lastCol As Long, key As String
	Set d = CreateObject("Scripting.Dictionary")
	lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
	For c = 1 To lastCol
		key = Fold(ws.Cells(row, c).MergeArea.Cells(1, 1).Text)
		If Len(key) > 0 Then
			If ws.Cells(row, c).MergeArea.Column = c Then
				If d.Exists(key) Then d(key) = -1 Else d.Add key, c
			End If
		End If
	Next
	Set HeaderMap = d
End Function

' 0 = không có, -1 = trùng tên.
Public Function HeaderCol(ByVal hdr As Object, ByVal name As String) As Long
	Dim key As String
	key = Fold(name)
	If hdr.Exists(key) Then HeaderCol = hdr(key)
End Function

' ---------- dòng dữ liệu ----------

' Dòng có dữ liệu: bảng cố định = có tên; bảng thêm dòng = có tên / ID / một cột nhập.
Public Function RowHasData(ByVal t As Object, ByVal r As Long) As Boolean
	Dim ws As Worksheet, f As Object
	Set ws = t("sheet")
	If t("nameCol") > 0 Then
		If Len(CellText(ws.Cells(r, t("nameCol")))) > 0 Then
			RowHasData = True
			Exit Function
		End If
	End If
	If t("kind") = "fixed" Then Exit Function
	If t("idCol") > 0 Then
		If Len(CellText(ws.Cells(r, t("idCol")))) > 0 Then
			RowHasData = True
			Exit Function
		End If
	End If
	For Each f In t("fields")
		If f("access") = "input" Then
			If Len(CellText(ws.Cells(r, f("col")))) > 0 Then
				RowHasData = True
				Exit Function
			End If
		End If
	Next
End Function

Public Function LastDataRow(ByVal t As Object) As Long
	Dim ws As Worksheet, m As Long, r As Long, f As Object
	Set ws = t("sheet")
	m = t("dataRow") - 1
	If t("nameCol") > 0 Then m = MaxRow(ws, t("nameCol"), m)
	If t("idCol") > 0 Then m = MaxRow(ws, t("idCol"), m)
	If t("kind") = "append" Then
		For Each f In t("fields")
			If f("access") = "input" Then m = MaxRow(ws, f("col"), m)
		Next
	End If
	Do While m >= t("dataRow")
		If RowHasData(t, m) Then Exit Do
		m = m - 1
	Loop
	LastDataRow = m
End Function

Private Function MaxRow(ByVal ws As Worksheet, ByVal col As Long, ByVal m As Long) As Long
	Dim r As Long
	r = ws.Cells(ws.Rows.Count, col).End(XL_UP).Row
	If r > m Then MaxRow = r Else MaxRow = m
End Function

' ID -> số dòng của bảng.
Public Function RowIndex(ByVal t As Object) As Object
	Dim d As Object, r As Long, last As Long, id As String, ws As Worksheet
	Set d = CreateObject("Scripting.Dictionary")
	Set ws = t("sheet")
	If t("idCol") > 0 Then
		last = LastDataRow(t)
		For r = t("dataRow") To last
			id = CellText(ws.Cells(r, t("idCol")))
			If Len(id) > 0 Then
				If Not d.Exists(id) Then d.Add id, r
			End If
		Next
	End If
	Set RowIndex = d
End Function

' Giá trị một ô theo cách app hiểu (dùng cả khi xuất lẫn khi so sánh lúc nhập):
' ngày -> yyyy-mm-dd, số -> dạng 12.5, cột chỉ xem -> chữ đang hiển thị.
Public Function EncodeCell(ByVal f As Object, ByVal c As Range) As String
	Dim v As Variant
	Set c = c.MergeArea.Cells(1, 1)
	If f("access") = "view" Then
		EncodeCell = CellText(c)
		Exit Function
	End If
	v = c.Value
	If IsError(v) Then
		EncodeCell = CellText(c)
		Exit Function
	End If
	If IsEmpty(v) Then Exit Function
	Select Case f("type")
		Case "date"
			If VarType(v) = vbDate Then EncodeCell = IsoDate(v) Else EncodeCell = Trim$(CStr(v))
		Case "number"
			If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong Or VarType(v) = vbInteger Then
				EncodeCell = Trim$(Str$(v))
			Else
				EncodeCell = Trim$(CStr(v))
			End If
		Case Else
			If VarType(v) = vbDate Then EncodeCell = CellText(c) Else EncodeCell = Trim$(CStr(v))
	End Select
End Function
