Attribute VB_Name = "SU_Export"
' Xuất dữ liệu cho điện thoại (file JSON, xem docs/FORMAT.md).
Option Explicit

' Trả về câu tóm tắt. Lần đầu xuất sẽ tạo cột ID (ẩn) và điền mã cho các dòng chưa có; khi đó file được lưu luôn
' để mã không bị mất (điện thoại gửi cập nhật về theo mã này).
Public Function ExportWorkbook(ByVal wb As Workbook, ByVal outPath As String) As String
	Dim cfg As Object, t As Object, added As Long, created As String, summary As String
	Dim rows As Long, exportId As String, firstTable As Boolean
	Set cfg = LoadConfig(wb)
	added = EnsureIds(cfg, created)
	If added > 0 Or Len(created) > 0 Then
		If Len(wb.Path) > 0 Then wb.Save
	End If

	Randomize
	exportId = "E" & Format$(Now, "yyyymmdd-hhnnss") & "-" & CStr(Int(Rnd * 9000) + 1000)
	SbReset
	Sb "{""format"":""site-update/1"",""exportId"":" & JsonStr(exportId)
	Sb ",""exportedAt"":" & JsonStr(IsoNow()) & ",""project"":" & JsonStr(cfg("project"))
	Sb ",""workbook"":" & JsonStr(wb.Name) & ",""tables"":["
	firstTable = True
	For Each t In cfg("tables")
		If Not firstTable Then Sb ","
		firstTable = False
		rows = WriteTable(t)
		summary = summary & vbLf & "• " & t("title") & ": " & rows & " rows"
	Next
	' Mã các phiếu đã nhập: điện thoại dựa vào đây để biết thay đổi đã gửi nào Excel đã xử lý, kể cả khi ô
	' sau đó bị sửa / xóa về giá trị cũ.
	Sb "],""imported"":" & JsonList(ImportedBatchIds(wb)) & "}"
	WriteUtf8 outPath, SbText()

	ExportWorkbook = "Exported " & cfg("tables").Count & " table(s):" & summary
	If Len(created) > 0 Then ExportWorkbook = ExportWorkbook & vbLf & vbLf & "Created a hidden ID column in:" & created
	If added > 0 Then ExportWorkbook = ExportWorkbook & vbLf & "Filled IDs for " & added & " rows and saved the file."
End Function

' Mã phiếu (cột 2) trong sheet Import Log, mỗi mã một lần, mới nhất trước, tối đa 1000.
Private Function ImportedBatchIds(ByVal wb As Workbook) As Collection
	Dim c As New Collection, seen As Object, ws As Worksheet, r As Long, id As String
	Set seen = CreateObject("Scripting.Dictionary")
	On Error Resume Next
	Set ws = wb.Worksheets("Import Log")
	If ws Is Nothing Then Set ws = wb.Worksheets("Nhật ký")
	On Error GoTo 0
	If Not ws Is Nothing Then
		For r = ws.Cells(ws.Rows.Count, 2).End(-4162).Row To 2 Step -1
			id = Trim$(CStr(ws.Cells(r, 2).Value))
			If Len(id) > 0 And Not seen.Exists(id) Then
				seen.Add id, True
				c.Add id
				If c.Count >= 1000 Then Exit For
			End If
		Next
	End If
	Set ImportedBatchIds = c
End Function

Private Function WriteTable(ByVal t As Object) As Long
	Dim ws As Worksheet, f As Object, info As Object, r As Long, last As Long, n As Long
	Dim v As String, first As Boolean, firstRow As Boolean
	Set ws = t("sheet")
	Sb "{""id"":" & JsonStr(t("id")) & ",""title"":" & JsonStr(t("title")) & ",""kind"":" & JsonStr(t("kind"))
	Sb ",""nameField"":" & JsonStr(t("nameHeader"))
	Sb ",""filters"":" & JsonList(Names(t("filters"))) & ",""extras"":" & JsonList(Names(t("extras")))
	Sb ",""fields"":["
	first = True
	For Each f In t("fields")
		If Not first Then Sb ","
		first = False
		Sb "{""name"":" & JsonStr(f("name")) & ",""group"":" & JsonStr(f("group")) & ",""type"":" & JsonStr(f("type"))
		Sb ",""access"":" & JsonStr(f("access")) & ",""options"":" & JsonList(f("options")) & ",""mark"":" & JsonStr(f("mark"))
		Sb ",""required"":" & IIf(f("required"), "true", "false") & ",""link"":" & JsonStr(f("link")) & "}"
	Next
	Sb "],""rows"":["
	last = LastDataRow(t)
	firstRow = True
	For r = t("dataRow") To last
		If RowHasData(t, r) Then
			If Not firstRow Then Sb ","
			firstRow = False
			n = n + 1
			Sb "{""id"":" & JsonStr(CellText(ws.Cells(r, t("idCol")))) & ",""v"":{"
			first = True
			v = CellText(ws.Cells(r, t("nameCol")))
			If Len(v) > 0 Then
				Sb JsonStr(t("nameHeader")) & ":" & JsonStr(v)
				first = False
			End If
			For Each info In t("filters")
				first = PutValue(info("name"), CellText(ws.Cells(r, info("col"))), first)
			Next
			For Each info In t("extras")
				first = PutValue(info("name"), CellText(ws.Cells(r, info("col"))), first)
			Next
			For Each f In t("fields")
				first = PutValue(f("name"), EncodeCell(f, ws.Cells(r, f("col"))), first)
			Next
			Sb "}}"
		End If
	Next
	Sb "]}"
	WriteTable = n
End Function

Private Function PutValue(ByVal key As String, ByVal v As String, ByVal first As Boolean) As Boolean
	PutValue = first
	If Len(v) = 0 Then Exit Function
	If Not first Then Sb ","
	Sb JsonStr(key) & ":" & JsonStr(v)
	PutValue = False
End Function

Private Function Names(ByVal infos As Collection) As Collection
	Dim c As New Collection, info As Object
	For Each info In infos
		c.Add info("name")
	Next
	Set Names = c
End Function

' Tạo cột ID nếu chưa có (cột trống đầu tiên bên phải vùng đang dùng, ẩn đi) và điền mã cho dòng chưa có mã.
' Mã = chữ cái đầu của mã bảng + 4 số (P0001), tăng tiếp từ số lớn nhất đang có.
Public Function EnsureIds(ByVal cfg As Object, ByRef created As String) As Long
	Dim t As Object, ws As Worksheet, col As Long, r As Long, last As Long, id As String, maxN As Long, added As Long
	For Each t In cfg("tables")
		Set ws = t("sheet")
		If t("idCol") = 0 Then
			col = ws.UsedRange.Column + ws.UsedRange.Columns.Count
			ws.Cells(t("headerRow"), col).Value = t("idHeader")
			ws.Columns(col).Hidden = True
			t("idCol") = col
			t("headers").Add Fold(t("idHeader")), col
			created = created & vbLf & "• " & ws.Name & " column " & ColLetter(col)
		End If
		last = LastDataRow(t)
		maxN = 0
		For r = t("dataRow") To last
			id = CellText(ws.Cells(r, t("idCol")))
			If Left$(id, 1) = t("prefix") And IsNumeric(Mid$(id, 2)) And Len(id) > 1 Then
				If CLng(Mid$(id, 2)) > maxN Then maxN = CLng(Mid$(id, 2))
			End If
		Next
		For r = t("dataRow") To last
			If RowHasData(t, r) Then
				If Len(CellText(ws.Cells(r, t("idCol")))) = 0 Then
					maxN = maxN + 1
					ws.Cells(r, t("idCol")).Value = t("prefix") & Format$(maxN, "0000")
					added = added + 1
				End If
			End If
		Next
	Next
	EnsureIds = added
End Function
