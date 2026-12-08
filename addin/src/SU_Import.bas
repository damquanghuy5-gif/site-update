Attribute VB_Name = "SU_Import"
' Nhập các file cập nhật từ điện thoại (xem docs/FORMAT.md). Không bao giờ ghi vào ô có công thức;
' ô Excel đã bị sửa khác đi kể từ lúc xuất thì không ghi mà đưa vào sheet "Cần xem lại".
Option Explicit

Private Const XL_DOWN As Long = -4121
Private Const XL_FILL_FORMATS As Long = 3

Private logWs As Worksheet
Private logRow As Long
Private reviewWs As Worksheet
Private reviewRow As Long
Private nWritten As Long, nSame As Long, nConflict As Long, nFormula As Long, nMissing As Long, nNewRows As Long
Private importStamp As String

' Các file có tên dự án khác Cài đặt (để hỏi lại trước khi nhập). Trả về danh sách tên file, rỗng nếu khớp hết.
Public Function ProjectMismatch(ByVal wb As Workbook, ByVal paths As Collection) As String
	Dim cfg As Object, p As Variant, doc As Object, proj As String
	Set cfg = LoadConfig(wb)
	For Each p In paths
		Set doc = LoadBatch(CStr(p))
		proj = JStr(doc, "project")
		If Len(proj) > 0 And Len(cfg("project")) > 0 And Fold(proj) <> Fold(cfg("project")) Then
			ProjectMismatch = ProjectMismatch & vbLf & "• " & Dir$(p) & ": """ & proj & """"
		End If
	Next
End Function

Public Function ImportFiles(ByVal wb As Workbook, ByVal paths As Collection) As String
	Dim cfg As Object, batches As New Collection, p As Variant, doc As Object, sorted As Collection
	Dim skipped As String, summary As String, calc As Long, i As Long
	Set cfg = LoadConfig(wb)
	For Each p In paths
		Set doc = LoadBatch(CStr(p))
		doc.Add "__file", Dir$(p)
		batches.Add doc
	Next
	Set sorted = SortByCreated(batches)

	nWritten = 0: nSame = 0: nConflict = 0: nFormula = 0: nMissing = 0: nNewRows = 0
	importStamp = Format$(Now, "yyyy-mm-dd hh:nn")
	OpenLogSheets wb
	calc = Application.Calculation
	Application.ScreenUpdating = False
	Application.Calculation = -4135 ' thủ công trong lúc ghi, xong trả lại
	On Error GoTo Restore
	For Each doc In sorted
		If AlreadyImported(JStr(doc, "batchId")) Then
			skipped = skipped & vbLf & "• " & doc("__file")
		Else
			ApplyBatch cfg, doc
			i = i + 1
		End If
	Next
Restore:
	Application.Calculation = calc
	Application.ScreenUpdating = True
	If Err.Number <> 0 Then Err.Raise Err.Number, Err.Source, Err.Description

	summary = "Imported " & i & " file(s):" & vbLf & _
		"• " & nWritten & " cell(s) written" & vbLf
	If nNewRows > 0 Then summary = summary & "• " & nNewRows & " new row(s) added" & vbLf
	If nSame > 0 Then summary = summary & "• " & nSame & " cell(s) already had that value, skipped" & vbLf
	If nConflict > 0 Then summary = summary & "• " & nConflict & " CONFLICT(S) (changed in Excel since export), not written: see the ""Needs Review"" sheet" & vbLf
	If nFormula > 0 Then summary = summary & "• " & nFormula & " formula cell(s), skipped" & vbLf
	If nMissing > 0 Then summary = summary & "• " & nMissing & " change(s) with no matching row / column: see the ""Import Log"" sheet" & vbLf
	If Len(skipped) > 0 Then summary = summary & vbLf & "Skipped files that were already imported:" & skipped & vbLf
	ImportFiles = summary
End Function

' File cập nhật chưa nhập trong thư mục đồng bộ (from-phone). nOld = số file đã nhập từ trước,
' bad = tên các file không đọc được. Trùng batchId (vd. Drive tạo bản "(1)") chỉ lấy một.
Public Function PendingFiles(ByVal wb As Workbook, ByVal folder As String, ByRef nOld As Long, ByRef bad As String) As Collection
	Dim out As New Collection, names As New Collection, seen As Object, logs As Worksheet, ext As Variant, f As Variant
	Dim doc As Object, id As String, done As Boolean
	Set seen = CreateObject("Scripting.Dictionary")
	On Error Resume Next
	Set logs = wb.Worksheets("Import Log")
	If logs Is Nothing Then Set logs = wb.Worksheets("Nhật ký")
	On Error GoTo 0
	' lấy danh sách trước: LoadBatch dùng Dir$ khi báo lỗi, làm hỏng vòng Dir$ đang chạy
	For Each ext In Array("*.json", "*.txt")
		f = Dir$(folder & "\" & ext)
		Do While Len(f) > 0
			names.Add CStr(f)
			f = Dir$()
		Loop
	Next
	For Each f In names
		Set doc = Nothing
		On Error Resume Next
		Set doc = LoadBatch(folder & "\" & f)
		On Error GoTo 0
		If doc Is Nothing Then
			bad = bad & vbLf & "• " & f
		Else
			id = JStr(doc, "batchId")
			If Not seen.Exists(id) Then
				seen.Add id, True
				done = False
				If Not logs Is Nothing And Len(id) > 0 Then done = Application.WorksheetFunction.CountIf(logs.Columns(2), id) > 0
				If done Then nOld = nOld + 1 Else out.Add folder & "\" & f
			End If
		End If
	Next
	Set PendingFiles = out
End Function

Private Function LoadBatch(ByVal path As String) As Object
	Dim v As Variant
	v = Empty
	On Error GoTo Bad
	Set LoadBatch = JsonParse(ReadUtf8(path))
	On Error GoTo 0
	If JStr(LoadBatch, "format") <> "site-update-changes/1" Then
		Err.Raise vbObjectError + 901, "Import", Dir$(path) & ": not an update file from the phone app." & vbLf & _
			"(A file exported for the phone cannot be imported back.)"
	End If
	Exit Function
Bad:
	Err.Raise vbObjectError + 902, "Import", Dir$(path) & ": " & Err.Description
End Function

' Nhập theo thứ tự thời gian tạo phiếu (chuỗi ISO so sánh được như chữ).
Private Function SortByCreated(ByVal c As Collection) As Collection
	Dim out As New Collection, doc As Object, i As Long, placed As Boolean
	For Each doc In c
		placed = False
		For i = 1 To out.Count
			If JStr(doc, "createdAt") < JStr(out(i), "createdAt") Then
				out.Add doc, Before:=i
				placed = True
				Exit For
			End If
		Next
		If Not placed Then out.Add doc
	Next
	Set SortByCreated = out
End Function

Private Sub ApplyBatch(ByVal cfg As Object, ByVal doc As Object)
	Dim ch As Object, nr As Object, indexes As Object, t As Variant, n As Long
	Set indexes = CreateObject("Scripting.Dictionary")
	For Each t In cfg("tables")
		indexes.Add t("id"), RowIndex(t)
	Next
	If Not JObj(doc, "newRows") Is Nothing Then
		For Each nr In doc("newRows")
			AddRow cfg, doc, nr, indexes
			n = n + 1
		Next
	End If
	If Not JObj(doc, "changes") Is Nothing Then
		For Each ch In doc("changes")
			ApplyChange cfg, doc, ch, indexes
			n = n + 1
		Next
	End If
	If n = 0 Then
		WriteLog doc, Nothing, 0, "", "", "", "", "Empty update file"
	End If
End Sub

Private Sub ApplyChange(ByVal cfg As Object, ByVal doc As Object, ByVal ch As Object, ByVal indexes As Object)
	Dim t As Object, f As Object, r As Long, c As Range, cur As String, oldV As String, newV As String, tid As String
	tid = JStr(ch, "table")
	oldV = JStr(ch, "old")
	newV = JStr(ch, "new")
	If Not cfg("byId").Exists(tid) Then
		nMissing = nMissing + 1
		WriteLog doc, Nothing, 0, JStr(ch, "row"), JStr(ch, "field"), oldV, newV, "No table """ & tid & """", JStr(ch, "at")
		Exit Sub
	End If
	Set t = cfg("byId")(tid)
	If Not indexes(tid).Exists(JStr(ch, "row")) Then
		nMissing = nMissing + 1
		WriteLog doc, t, 0, JStr(ch, "row"), JStr(ch, "field"), oldV, newV, "Row not found (ID deleted?)", JStr(ch, "at")
		Exit Sub
	End If
	r = indexes(tid)(JStr(ch, "row"))
	If Not t("fieldsByName").Exists(JStr(ch, "field")) Then
		nMissing = nMissing + 1
		WriteLog doc, t, r, JStr(ch, "row"), JStr(ch, "field"), oldV, newV, "Column no longer in Settings", JStr(ch, "at")
		Exit Sub
	End If
	Set f = t("fieldsByName")(JStr(ch, "field"))
	If f("access") <> "input" Then
		nMissing = nMissing + 1
		WriteLog doc, t, r, JStr(ch, "row"), f("name"), oldV, newV, "View-only column, not written", JStr(ch, "at")
		Exit Sub
	End If
	Set c = t("sheet").Cells(r, f("col"))
	If c.MergeArea.Rows.Count > 1 Then
		nFormula = nFormula + 1
		WriteLog doc, t, r, JStr(ch, "row"), f("name"), oldV, newV, "Skipped: cell merged across rows", JStr(ch, "at")
		Exit Sub
	End If
	Set c = c.MergeArea.Cells(1, 1)
	If c.HasFormula Then
		nFormula = nFormula + 1
		WriteLog doc, t, r, JStr(ch, "row"), f("name"), oldV, newV, "Skipped: formula cell", JStr(ch, "at")
		Exit Sub
	End If
	cur = EncodeCell(f, c)
	If cur = newV Then
		nSame = nSame + 1
		WriteLog doc, t, r, JStr(ch, "row"), f("name"), oldV, newV, "Already had that value", JStr(ch, "at")
	ElseIf cur = oldV Then
		WriteValue f, c, newV
		nWritten = nWritten + 1
		WriteLog doc, t, r, JStr(ch, "row"), f("name"), oldV, newV, "Written", JStr(ch, "at")
	Else
		nConflict = nConflict + 1
		WriteLog doc, t, r, JStr(ch, "row"), f("name"), oldV, newV, "CONFLICT: Excel now has """ & cur & """", JStr(ch, "at")
		WriteReview doc, t, r, f, c, oldV, cur, newV
	End If
End Sub

Private Sub AddRow(ByVal cfg As Object, ByVal doc As Object, ByVal nr As Object, ByVal indexes As Object)
	Dim t As Object, ws As Worksheet, r As Long, last As Long, id As String, tid As String, key As Variant
	Dim f As Object, c As Range, vals As Object, col As Long, lastCol As Long
	tid = JStr(nr, "table")
	id = JStr(nr, "id")
	If Not cfg("byId").Exists(tid) Then
		nMissing = nMissing + 1
		WriteLog doc, Nothing, 0, id, "", "", "", "No table """ & tid & """ to add the row to", JStr(nr, "at")
		Exit Sub
	End If
	Set t = cfg("byId")(tid)
	If t("kind") <> "append" Then
		nMissing = nMissing + 1
		WriteLog doc, t, 0, id, "", "", "", "Table does not allow new rows (Table type = Fixed)", JStr(nr, "at")
		Exit Sub
	End If
	If indexes(tid).Exists(id) Then
		nSame = nSame + 1
		WriteLog doc, t, indexes(tid)(id), id, "", "", "", "Row already exists, skipped", JStr(nr, "at")
		Exit Sub
	End If
	If t("idCol") <= 0 Then Err.Raise vbObjectError + 903, "Import", "Table " & t("title") & " has no ID column yet: run Export to Phone once first."
	Set ws = t("sheet")
	last = LastDataRow(t)
	If last < t("dataRow") Then
		r = t("dataRow")
	Else
		' Chèn dòng mới ngay dưới dòng cuối: định dạng kéo từ dòng trên (AutoFill chỉ định dạng), công thức chép
		' bằng FormulaR1C1 để tham chiếu tương đối tự dời theo dòng. Không dùng Copy (cần clipboard, có thể bị
		' chương trình khác chiếm, và làm mất thứ người dùng đang copy).
		r = last + 1
		ws.Rows(r).Insert Shift:=XL_DOWN
		ws.Rows(last).AutoFill Destination:=ws.Rows(last & ":" & r), Type:=XL_FILL_FORMATS
		lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
		For col = 1 To lastCol
			Set c = ws.Cells(last, col)
			If c.HasFormula And Not c.MergeCells Then ws.Cells(r, col).FormulaR1C1 = c.FormulaR1C1
		Next
	End If
	ws.Cells(r, t("idCol")).Value = id
	Set vals = JObj(nr, "v")
	If Not vals Is Nothing Then
		For Each key In vals.Keys
			If t("fieldsByName").Exists(key) Then
				Set f = t("fieldsByName")(key)
				Set c = ws.Cells(r, f("col")).MergeArea.Cells(1, 1)
				If f("access") = "input" And Not c.HasFormula Then WriteValue f, c, JStr(vals, CStr(key))
			End If
		Next
	End If
	indexes(tid).Add id, r
	nNewRows = nNewRows + 1
	WriteLog doc, t, r, id, "", "", "", "New row added", JStr(nr, "at")
End Sub

' Ghi giá trị dạng chữ của app vào ô theo kiểu cột. Chuỗi rỗng = xóa nội dung (giữ định dạng).
Private Sub WriteValue(ByVal f As Object, ByVal c As Range, ByVal s As String)
	If Len(s) = 0 Then
		c.ClearContents
		Exit Sub
	End If
	Select Case f("type")
		Case "date"
			If IsIsoDate(s) Then
				If Not LooksLikeDateFormat(c.NumberFormat) Then c.NumberFormat = DateFormatFor(c)
				c.Value = ParseIso(s)
			Else
				c.Value = "'" & s
			End If
		Case "number"
			If IsNumeric(s) And InStr(s, ",") = 0 Then c.Value = Val(s) Else c.Value = "'" & s
		Case Else
			If IsNumeric(s) Or IsDate(s) Or Left$(s, 1) = "=" Then c.Value = "'" & s Else c.Value = s
	End Select
End Sub

Private Function LooksLikeDateFormat(ByVal nf As Variant) As Boolean
	Dim s As String
	s = LCase$(CStr(nf))
	LooksLikeDateFormat = (InStr(s, "y") > 0 Or InStr(s, "d") > 0) And s <> "general"
End Function

' Định dạng ngày của ô gần nhất phía trên trong cùng cột; không có thì dd/mm/yyyy.
Private Function DateFormatFor(ByVal c As Range) As String
	Dim r As Long, nf As String
	For r = c.Row - 1 To Application.WorksheetFunction.Max(1, c.Row - 200) Step -1
		nf = CStr(c.Worksheet.Cells(r, c.Column).NumberFormat)
		If LooksLikeDateFormat(nf) Then
			DateFormatFor = nf
			Exit Function
		End If
	Next
	DateFormatFor = "dd/mm/yyyy"
End Function

' ---------- Nhật ký / Cần xem lại ----------

Private Sub OpenLogSheets(ByVal wb As Workbook)
	Set logWs = GetOrCreateSheet(wb, "Import Log", "Nhật ký", Array("Imported at", "Update ID", "User", "Table", "ID", "Row name", "Column", _
		"Value at export", "New value", "Edited on phone at", "Result"), Array(16, 30, 14, 10, 10, 22, 24, 16, 16, 20, 40))
	logRow = logWs.Cells(logWs.Rows.Count, 2).End(-4162).Row + 1
	Set reviewWs = GetOrCreateSheet(wb, "Needs Review", "Cần xem lại", Array("Imported at", "User", "Table", "Row name", "Column", "Value at export", _
		"Excel now has", "Phone wants", "Go to cell", "Resolved"), Array(16, 14, 10, 22, 24, 16, 16, 18, 12, 10))
	reviewRow = reviewWs.Cells(reviewWs.Rows.Count, 1).End(-4162).Row + 1
End Sub

' Sheet có sẵn tên cũ (tiếng Việt, từ bản add-in trước) thì dùng tiếp sheet đó.
Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal name As String, ByVal oldName As String, ByVal headers As Variant, ByVal widths As Variant) As Worksheet
	Dim ws As Worksheet, i As Long
	On Error Resume Next
	Set ws = wb.Worksheets(name)
	If ws Is Nothing Then Set ws = wb.Worksheets(oldName)
	On Error GoTo 0
	If ws Is Nothing Then
		Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
		ws.Name = name
		For i = 0 To UBound(headers)
			ws.Cells(1, i + 1).Value = headers(i)
			ws.Columns(i + 1).ColumnWidth = widths(i)
		Next
		With ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(headers) + 1))
			.Font.Bold = True
			.Interior.Color = RGB(217, 234, 211)
		End With
		ws.Rows(1).WrapText = True
		ws.Activate
		ActiveWindow.FreezePanes = False
		ws.Range("A2").Select
		ActiveWindow.FreezePanes = True
	End If
	Set GetOrCreateSheet = ws
End Function

Private Function AlreadyImported(ByVal batchId As String) As Boolean
	If Len(batchId) = 0 Then Exit Function
	AlreadyImported = Application.WorksheetFunction.CountIf(logWs.Columns(2), batchId) > 0
End Function

Private Sub WriteLog(ByVal doc As Object, ByVal t As Object, ByVal r As Long, ByVal rowId As String, ByVal field As String, _
		ByVal oldV As String, ByVal newV As String, ByVal result As String, Optional ByVal at As String = "")
	Dim vals As Variant
	vals = Array(importStamp, JStr(doc, "batchId"), JStr(doc, "user"), "", rowId, "", field, oldV, newV, Replace(at, "T", " "), result)
	If Not t Is Nothing Then
		vals(3) = t("title")
		If r > 0 And t("nameCol") > 0 Then vals(5) = CellText(t("sheet").Cells(r, t("nameCol")))
	End If
	PutRow logWs, logRow, vals
	logRow = logRow + 1
End Sub

Private Sub WriteReview(ByVal doc As Object, ByVal t As Object, ByVal r As Long, ByVal f As Object, ByVal c As Range, _
		ByVal oldV As String, ByVal cur As String, ByVal newV As String)
	Dim vals As Variant
	vals = Array(importStamp, JStr(doc, "user"), t("title"), CellText(t("sheet").Cells(r, t("nameCol"))), f("name"), oldV, cur, newV, "", "")
	PutRow reviewWs, reviewRow, vals
	reviewWs.Hyperlinks.Add Anchor:=reviewWs.Cells(reviewRow, 9), Address:="", _
		SubAddress:="'" & Replace(c.Worksheet.Name, "'", "''") & "'!" & c.Address(False, False), TextToDisplay:=c.Address(False, False)
	reviewRow = reviewRow + 1
End Sub

' Ghi một dòng chữ (ép kiểu chữ để Excel không tự đổi "2026-12-06" hay "0012" thành số).
Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ByVal vals As Variant)
	Dim i As Long
	For i = 0 To UBound(vals)
		ws.Cells(r, i + 1).NumberFormat = "@"
		ws.Cells(r, i + 1).Value = CStr(vals(i))
	Next
End Sub
