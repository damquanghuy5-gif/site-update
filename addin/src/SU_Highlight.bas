Attribute VB_Name = "SU_Highlight"
' Tô tạm các ô của lần nhập gần nhất (đọc từ sheet Import Log) bằng một quy tắc định dạng có điều kiện riêng:
' viền cam + chữ đậm, ưu tiên cao nhất. Không đổi viền / màu nền thật của ô, không đụng các quy tắc sẵn có;
' Clear chỉ xóa đúng quy tắc của add-in (công thức "=SU_HL") và tên SU_HL.
Option Explicit

Private Const HL_NAME As String = "SU_HL"
Private Const XL_EXPRESSION As Long = 2
Private Const XL_CONTINUOUS As Long = 1

' Trả về câu tóm tắt. Không có lần nhập nào thì báo, không tô.
Public Function HighlightLastImport(ByVal wb As Workbook) As String
	Dim cfg As Object, logs As Worksheet, last As Long, stamp As String, r As Long
	Dim byTitle As Object, idx As Object, t As Variant, tt As Object, res As String
	Dim areas As Object, c As Range, n As Long, users As Object, rowNo As Long, key As Variant
	Set cfg = LoadConfig(wb)
	Set logs = LogSheet(wb)
	If logs Is Nothing Then
		HighlightLastImport = "Nothing to show: this file has no Import Log yet."
		Exit Function
	End If
	last = logs.Cells(logs.Rows.Count, 1).End(-4162).Row
	If last < 2 Then
		HighlightLastImport = "Nothing to show: the Import Log is empty."
		Exit Function
	End If
	stamp = CStr(logs.Cells(last, 1).Value)

	Set byTitle = CreateObject("Scripting.Dictionary")
	Set idx = CreateObject("Scripting.Dictionary")
	For Each t In cfg("tables")
		If Not byTitle.Exists(t("title")) Then byTitle.Add t("title"), t
	Next
	Set areas = CreateObject("Scripting.Dictionary") ' tên sheet -> Range
	Set users = CreateObject("Scripting.Dictionary")

	For r = last To 2 Step -1
		If CStr(logs.Cells(r, 1).Value) <> stamp Then Exit For
		res = CStr(logs.Cells(r, 11).Value)
		If (res = "Written" Or res = "New row added") And byTitle.Exists(CStr(logs.Cells(r, 4).Value)) Then
			Set tt = byTitle(CStr(logs.Cells(r, 4).Value))
			If Not idx.Exists(tt("id")) Then idx.Add tt("id"), RowIndex(tt)
			If idx(tt("id")).Exists(CStr(logs.Cells(r, 5).Value)) Then
				rowNo = idx(tt("id"))(CStr(logs.Cells(r, 5).Value))
				Set c = Nothing
				If res = "New row added" Then
					Set c = RowRange(tt, rowNo)
				ElseIf tt("fieldsByName").Exists(CStr(logs.Cells(r, 7).Value)) Then
					Set c = tt("sheet").Cells(rowNo, tt("fieldsByName")(CStr(logs.Cells(r, 7).Value))("col")).MergeArea
				End If
				If Not c Is Nothing Then
					AddArea areas, c
					n = n + 1
					If Not users.Exists(CStr(logs.Cells(r, 3).Value)) Then users.Add CStr(logs.Cells(r, 3).Value), True
				End If
			End If
		End If
	Next

	ClearHighlights wb
	If n = 0 Then
		HighlightLastImport = "The last import (" & stamp & ") wrote no cells that can be shown."
		Exit Function
	End If
	wb.Names.Add Name:=HL_NAME, RefersTo:="=TRUE", Visible:=False
	For Each key In areas.Keys
		AddRule areas(key)
	Next
	HighlightLastImport = "Outlined in orange: " & n & " cell(s) / new row(s) from the import of " & stamp & _
		" (" & Join(users.Keys, ", ") & ")." & vbLf & "Click ""Clear Highlights"" to remove the outline."
End Function

' Xóa quy tắc tô của add-in trên mọi sheet và tên SU_HL. Trả về số quy tắc đã xóa.
Public Function ClearHighlights(ByVal wb As Workbook) As Long
	Dim ws As Worksheet, i As Long, f As String
	For Each ws In wb.Worksheets
		For i = ws.Cells.FormatConditions.Count To 1 Step -1
			f = ""
			On Error Resume Next
			f = ws.Cells.FormatConditions(i).Formula1
			On Error GoTo 0
			If Replace(f, " ", "") = "=" & HL_NAME Then
				ws.Cells.FormatConditions(i).Delete
				ClearHighlights = ClearHighlights + 1
			End If
		Next
	Next
	On Error Resume Next
	wb.Names(HL_NAME).Delete
End Function

Private Function LogSheet(ByVal wb As Workbook) As Worksheet
	On Error Resume Next
	Set LogSheet = wb.Worksheets("Import Log")
	If LogSheet Is Nothing Then Set LogSheet = wb.Worksheets("Nhật ký")
End Function

' Dòng mới: từ cột A tới cột cuối có tiêu đề của bảng.
Private Function RowRange(ByVal t As Object, ByVal r As Long) As Range
	Dim ws As Worksheet, lastCol As Long
	Set ws = t("sheet")
	lastCol = ws.Cells(t("headerRow"), ws.Columns.Count).End(-4159).Column
	Set RowRange = ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
End Function

Private Sub AddArea(ByVal areas As Object, ByVal c As Range)
	Dim key As String
	key = c.Worksheet.Name
	If areas.Exists(key) Then
		Set areas(key) = Application.Union(areas(key), c)
	Else
		areas.Add key, c
	End If
End Sub

Private Sub AddRule(ByVal rng As Range)
	Dim fc As Object, b As Variant
	Set fc = rng.FormatConditions.Add(Type:=XL_EXPRESSION, Formula1:="=" & HL_NAME)
	fc.SetFirstPriority
	fc.StopIfTrue = False
	For Each b In Array(-4131, -4160, -4152, -4107) ' trái, trên, phải, dưới
		fc.Borders(b).LineStyle = XL_CONTINUOUS
		fc.Borders(b).Color = RGB(237, 125, 49)
	Next
	fc.Font.Bold = True
	fc.Font.Color = RGB(197, 90, 17)
End Sub
