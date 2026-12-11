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

Public Sub SU_OnHighlight(control As IRibbonControl)
	RunHighlight
End Sub

Public Sub SU_OnClearHighlight(control As IRibbonControl)
	RunClearHighlight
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
	If Len(cfg("syncFolder")) > 0 Then
		result = SyncExport(wb, cfg, path)
		Msg result & vbLf & vbLf & "Saved to the sync folder:" & vbLf & CStr(path) & vbLf & vbLf & _
			"On the phone: tap ""Load data from Excel"", choose Drive, then the newest file in SiteUpdate / to-phone." & vbLf & _
			"(Wait a moment for Google Drive to upload it.)"
		Exit Sub
	End If
	name = ExportBaseName(wb, cfg) & ".json"
	If Len(wb.Path) > 0 Then name = wb.Path & Application.PathSeparator & name
	path = Application.GetSaveAsFilename(InitialFileName:=name, FileFilter:="JSON (*.json), *.json", _
		Title:="Save file for the phone")
	If VarType(path) = vbBoolean Then Exit Sub
	result = ExportWorkbook(wb, CStr(path))
	Msg result & vbLf & vbLf & "Send this file to the phone (Zalo, email, USB cable...), then in the app tap ""Load data from Excel""." & vbLf & vbLf & _
		"Tip: put a Google Drive folder in ""Sync folder"" on the Settings sheet to skip this step."
	Shell "explorer.exe /select,""" & CStr(path) & """", vbNormalFocus
	Exit Sub
Fail:
	Msg Err.Description, MB_ERROR
End Sub

Public Sub RunImport()
	Dim wb As Workbook, cfg As Object, paths As Collection, other As String, result As String
	Dim folder As String, nOld As Long, bad As String, note As String
	Set wb = TargetWorkbook()
	If wb Is Nothing Then Exit Sub
	On Error GoTo Fail
	Set cfg = LoadConfig(wb) ' báo lỗi Cài đặt trước khi chọn file
	If Len(cfg("syncFolder")) > 0 Then
		folder = SyncSubfolder(cfg, "from-phone")
		Set paths = PendingFiles(wb, folder, nOld, bad)
		If Len(bad) > 0 Then note = vbLf & vbLf & "Files that are not update files were ignored:" & bad
		If paths.Count = 0 Then
			If Msg("No new update files in" & vbLf & folder & vbLf & "(" & nOld & " already imported)." & note & vbLf & vbLf & _
				"If a phone just sent one, wait for Google Drive to download it and try again." & vbLf & vbLf & _
				"Choose files yourself instead?", MB_YESNO + MB_INFO) <> ID_YES Then Exit Sub
			Set paths = PickFiles(wb)
		Else
			note = vbLf & "From the sync folder: " & paths.Count & " new file(s)" & IIf(nOld > 0, ", " & nOld & " already imported earlier", "") & "." & note
		End If
	Else
		Set paths = PickFiles(wb)
	End If
	If paths Is Nothing Then Exit Sub
	If paths.Count = 0 Then Exit Sub
	other = ProjectMismatch(wb, paths)
	If Len(other) > 0 Then
		If Msg("These files name a different project than this Excel file:" & other & vbLf & vbLf & "Import anyway?", MB_YESNO + MB_WARN) <> ID_YES Then Exit Sub
	End If
	result = ImportFiles(wb, paths) & note
	On Error Resume Next ' tô ô vừa nhập là phụ, lỗi thì bỏ qua
	result = result & vbLf & HighlightLastImport(wb)
	On Error GoTo Fail
	result = result & vbLf & vbLf & "The file is NOT saved yet: check it, then Save (close without saving = undo this import)." & vbLf & vbLf & _
		"Export a fresh file for the phone now?"
	If Msg(result, MB_YESNO + MB_INFO) = ID_YES Then RunExport
	Exit Sub
Fail:
	Application.ScreenUpdating = True
	Msg Err.Description, MB_ERROR
End Sub

Private Function PickFiles(ByVal wb As Workbook) As Collection
	Dim picked As Variant, p As Variant, c As New Collection
	If Len(wb.Path) > 0 Then ChDirSafe wb.Path
	picked = Application.GetOpenFilename(FileFilter:="Update files (*.json;*.txt), *.json;*.txt", Title:="Choose update files from the phone (you can pick several)", MultiSelect:=True)
	If Not IsArray(picked) Then Exit Function
	For Each p In picked
		c.Add CStr(p)
	Next
	Set PickFiles = c
End Function

' ---------- thư mục đồng bộ (Google Drive for desktop...) ----------

Private Function ExportBaseName(ByVal wb As Workbook, ByVal cfg As Object) As String
	Dim name As String
	name = cfg("project")
	If Len(name) = 0 Then name = Left$(wb.Name, InStrRev(wb.Name & ".", ".") - 1)
	ExportBaseName = SafeFileName(name) & "_" & Format$(Now, "yyyymmdd-hhnn")
End Function

' Thư mục con của thư mục đồng bộ, tạo nếu chưa có. Thư mục gốc phải có sẵn (Drive đang chạy).
Public Function SyncSubfolder(ByVal cfg As Object, ByVal subName As String) As String
	Dim root As String
	root = cfg("syncFolder")
	If Len(Dir$(root, vbDirectory)) = 0 Then
		Err.Raise vbObjectError + 1001, "Sync", "Sync folder not found:" & vbLf & root & vbLf & vbLf & _
			"Check that Google Drive for desktop is running and signed in, and that the path on the Settings sheet is right."
	End If
	SyncSubfolder = root & "\" & subName
	If Len(Dir$(SyncSubfolder, vbDirectory)) = 0 Then MkDir SyncSubfolder
End Function

' Xuất vào to-phone, xóa các bản xuất cũ của cùng dự án để trên điện thoại chỉ còn một file.
Public Function SyncExport(ByVal wb As Workbook, ByVal cfg As Object, ByRef path As Variant) As String
	Dim folder As String, base As String, prefix As String, f As String, old As New Collection, p As Variant
	folder = SyncSubfolder(cfg, "to-phone")
	SyncSubfolder cfg, "from-phone"
	base = ExportBaseName(wb, cfg)
	prefix = Left$(base, Len(base) - Len("yyyymmdd-hhnn"))
	path = folder & "\" & base & ".json"
	SyncExport = ExportWorkbook(wb, CStr(path))
	f = Dir$(folder & "\" & prefix & "*.json")
	Do While Len(f) > 0
		If StrComp(folder & "\" & f, CStr(path), vbTextCompare) <> 0 Then old.Add folder & "\" & f
		f = Dir$()
	Loop
	On Error Resume Next
	For Each p In old
		Kill p
	Next
End Function

Public Sub RunHighlight()
	Dim wb As Workbook
	Set wb = TargetWorkbook()
	If wb Is Nothing Then Exit Sub
	On Error GoTo Fail
	Msg HighlightLastImport(wb)
	Exit Sub
Fail:
	Msg Err.Description, MB_ERROR
End Sub

Public Sub RunClearHighlight()
	Dim wb As Workbook, n As Long
	Set wb = TargetWorkbook()
	If wb Is Nothing Then Exit Sub
	On Error GoTo Fail
	n = ClearHighlights(wb)
	If n = 0 Then Msg "There were no highlights to clear." Else Msg "Highlights cleared. Save the file to keep it clean."
	Exit Sub
Fail:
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

Public Function SU_TestSyncExport(ByVal wbName As String) As String
	Dim path As Variant
	On Error GoTo Fail
	SU_TestSyncExport = SyncExport(Workbooks(wbName), LoadConfig(Workbooks(wbName)), path) & vbLf & "PATH=" & path
	Exit Function
Fail:
	SU_TestSyncExport = "ERROR: " & Err.Description
End Function

Public Function SU_TestSyncImport(ByVal wbName As String) As String
	Dim wb As Workbook, paths As Collection, nOld As Long, bad As String
	On Error GoTo Fail
	Set wb = Workbooks(wbName)
	Set paths = PendingFiles(wb, SyncSubfolder(LoadConfig(wb), "from-phone"), nOld, bad)
	SU_TestSyncImport = "NEW=" & paths.Count & " OLD=" & nOld & " BAD=" & Replace(bad, vbLf, " ") & vbLf
	If paths.Count > 0 Then SU_TestSyncImport = SU_TestSyncImport & ImportFiles(wb, paths)
	Exit Function
Fail:
	SU_TestSyncImport = "ERROR: " & Err.Description
End Function

Public Function SU_TestHighlight(ByVal wbName As String) As String
	On Error GoTo Fail
	SU_TestHighlight = HighlightLastImport(Workbooks(wbName))
	Exit Function
Fail:
	SU_TestHighlight = "ERROR: " & Err.Description
End Function

Public Function SU_TestClearHighlight(ByVal wbName As String) As String
	On Error GoTo Fail
	SU_TestClearHighlight = "CLEARED=" & ClearHighlights(Workbooks(wbName))
	Exit Function
Fail:
	SU_TestClearHighlight = "ERROR: " & Err.Description
End Function
