Attribute VB_Name = "SU_Main"
' Các nút trên tab "Site Update" của thanh menu Excel. Logic nằm ở SU_Export / SU_Import / SU_Config.
Option Explicit

' ---------- nút trên thanh menu ----------

Public Sub SU_OnExport(control As IRibbonControl)
	RunExport
End Sub

Public Sub SU_OnImport(control As IRibbonControl)
	RunImport
End Sub

Public Sub SU_OnCheck(control As IRibbonControl)
	RunCheck
End Sub

Public Sub SU_OnAbout(control As IRibbonControl)
	Msg "Site Update " & APP_VERSION & vbLf & vbLf & _
		"Exports data for the phone app and imports updates from site." & vbLf & _
		"Only columns marked ""Input"" in the Settings sheet are written; formula cells are never overwritten." & vbLf & vbLf & _
		"Every import is recorded in the ""Import Log"" sheet; cells changed in two places go to the ""Needs Review"" sheet."
End Sub

' ---------- thao tác ----------

Public Sub RunExport()
	Dim wb As Workbook, cfg As Object, path As Variant, name As String, result As String
	Set wb = TargetWorkbook()
	If wb Is Nothing Then Exit Sub
	On Error GoTo Fail
	Set cfg = LoadConfig(wb)
	name = cfg("project")
	If Len(name) = 0 Then name = Left$(wb.Name, InStrRev(wb.Name & ".", ".") - 1)
	name = SafeFileName(name) & "_" & Format$(Now, "yyyymmdd-hhnn") & ".json"
	If Len(wb.Path) > 0 Then name = wb.Path & Application.PathSeparator & name
	path = Application.GetSaveAsFilename(InitialFileName:=name, FileFilter:="JSON (*.json), *.json", _
		Title:="Save file for the phone")
	If VarType(path) = vbBoolean Then Exit Sub
	result = ExportWorkbook(wb, CStr(path))
	Msg result & vbLf & vbLf & "Send this file to the phone (Zalo, email, USB cable...), then in the app tap ""Load data from Excel""."
	Shell "explorer.exe /select,""" & CStr(path) & """", vbNormalFocus
	Exit Sub
Fail:
	Msg Err.Description, MB_ERROR
End Sub

Public Sub RunImport()
	Dim wb As Workbook, picked As Variant, paths As New Collection, p As Variant, other As String, result As String
	Set wb = TargetWorkbook()
	If wb Is Nothing Then Exit Sub
	On Error GoTo Fail
	LoadConfig wb ' báo lỗi Cài đặt trước khi chọn file
	If Len(wb.Path) > 0 Then ChDirSafe wb.Path
	picked = Application.GetOpenFilename(FileFilter:="Update files (*.json;*.txt), *.json;*.txt", Title:="Choose update files from the phone (you can pick several)", MultiSelect:=True)
	If Not IsArray(picked) Then Exit Sub
	For Each p In picked
		paths.Add CStr(p)
	Next
	other = ProjectMismatch(wb, paths)
	If Len(other) > 0 Then
		If Msg("These files name a different project than this Excel file:" & other & vbLf & vbLf & "Import anyway?", MB_YESNO + MB_WARN) <> ID_YES Then Exit Sub
	End If
	result = ImportFiles(wb, paths)
	result = result & vbLf & "The file is NOT saved yet: check it, then Save (close without saving = undo this import)." & vbLf & vbLf & _
		"Export a fresh file for the phone now?"
	If Msg(result, MB_YESNO + MB_INFO) = ID_YES Then RunExport
	Exit Sub
Fail:
	Application.ScreenUpdating = True
	Msg Err.Description, MB_ERROR
End Sub

Public Sub RunCheck()
	Dim wb As Workbook
	Set wb = TargetWorkbook()
	If wb Is Nothing Then Exit Sub
	On Error GoTo Fail
	Msg CheckReport(wb)
	Exit Sub
Fail:
	Msg Err.Description, MB_ERROR
End Sub

' Tóm tắt Cài đặt: mỗi bảng bao nhiêu dòng, cột nào được nhập.
Public Function CheckReport(ByVal wb As Workbook) As String
	Dim cfg As Object, t As Object, f As Object, s As String, nIn As Long, nView As Long, rows As Long, r As Long
	Set cfg = LoadConfig(wb)
	s = "Settings are valid. Project: " & cfg("project") & vbLf
	For Each t In cfg("tables")
		nIn = 0: nView = 0: rows = 0
		For Each f In t("fields")
			If f("access") = "input" Then nIn = nIn + 1 Else nView = nView + 1
		Next
		For r = t("dataRow") To LastDataRow(t)
			If RowHasData(t, r) Then rows = rows + 1
		Next
		s = s & vbLf & "• " & t("title") & " (sheet " & t("sheetName") & "): " & rows & " rows, " & nIn & " input columns, " & nView & " view-only columns"
		If t("kind") = "append" Then s = s & ", new rows allowed"
		If t("idCol") > 0 Then
			s = s & ", ID column: " & ColLetter(t("idCol"))
		Else
			s = s & ", ID column: none yet (created on first export)"
		End If
	Next
	CheckReport = s
End Function

Private Function TargetWorkbook() As Workbook
	If ActiveWorkbook Is Nothing Then
		Msg "Open the project Excel file first.", MB_WARN
	ElseIf ActiveWorkbook.IsAddin Then
		Msg "Switch to the project Excel file window first.", MB_WARN
	Else
		Set TargetWorkbook = ActiveWorkbook
	End If
End Function

Private Sub ChDirSafe(ByVal p As String)
	On Error Resume Next
	If Left$(p, 2) <> "\\" Then ChDrive Left$(p, 1)
	ChDir p
End Sub

' ---------- gọi từ script test (không hiện hộp thoại) ----------

Public Function SU_TestExport(ByVal wbName As String, ByVal outPath As String) As String
	On Error GoTo Fail
	SU_TestExport = ExportWorkbook(Workbooks(wbName), outPath)
	Exit Function
Fail:
	SU_TestExport = "ERROR: " & Err.Description
End Function

Public Function SU_TestImport(ByVal wbName As String, ByVal pathList As String) As String
	Dim paths As New Collection, p As Variant
	On Error GoTo Fail
	For Each p In Split(pathList, "|")
		paths.Add CStr(p)
	Next
	SU_TestImport = ImportFiles(Workbooks(wbName), paths)
	Exit Function
Fail:
	SU_TestImport = "ERROR: " & Err.Description
End Function

Public Function SU_TestCheck(ByVal wbName As String) As String
	On Error GoTo Fail
	SU_TestCheck = CheckReport(Workbooks(wbName))
	Exit Function
Fail:
	SU_TestCheck = "ERROR: " & Err.Description
End Function

Public Function SU_TestFold(ByVal s As String) As String
	SU_TestFold = Fold(s)
End Function
