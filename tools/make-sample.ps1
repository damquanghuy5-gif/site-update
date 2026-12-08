# Tạo file Excel mẫu (dữ liệu giả) có cấu trúc giống file theo dõi lắp đặt / SAT thật, để thử add-in.
# Chạy: powershell -File tools\make-sample.ps1 [đường_dẫn_ra.xlsx]
param([string]$Out = (Join-Path $PSScriptRoot '..\samples\sample_project.xlsx'))
$ErrorActionPreference = 'Stop'
$Out = [IO.Path]::GetFullPath($Out)

# Ghi qua .Formula bằng chuỗi: PowerShell 5.1 gán số vào Range.Value2 từ trong hàm bị lỗi ép kiểu COM.
function Put($ws, [int]$row, [int]$col, $v) {
	if ($null -eq $v) { return }
	$c = $ws.Cells.Item($row, $col)
	if ($v -is [string]) { $c.Value2 = $v } else { $c.Formula = ([double]$v).ToString([Globalization.CultureInfo]::InvariantCulture) }
}
function Set-Row($ws, [int]$row, [int]$col, [object[]]$values) {
	for ($i = 0; $i -lt $values.Count; $i++) { Put $ws $row ($col + $i) $values[$i] }
}
function D([string]$s) { ([datetime]::ParseExact($s, 'yyyy-MM-dd', $null)).ToOADate() }

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
	$wb = $xl.Workbooks.Add()
	while ($wb.Worksheets.Count -lt 3) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
	$ws = $wb.Worksheets.Item(1); $ws.Name = 'Installation'
	$pd = $wb.Worksheets.Item(2); $pd.Name = 'Pending'
	$cfg = $wb.Worksheets.Item(3); $cfg.Name = 'Settings'

	# ---------- Installation ----------
	$ws.Cells.Font.Name = 'Times New Roman'; $ws.Cells.Font.Size = 9
	$ws.Range('D1:Z1').Merge(); $ws.Range('D1').Value2 = 'INSTALLATION AND SAT STATUS'
	$ws.Range('D1').Font.Size = 16; $ws.Range('D1').Font.Bold = $true; $ws.Range('D1').HorizontalAlignment = -4108
	$info = @(@('Project No:', 'DEMO-001'), @('Project Name:', 'Demo Substation'), @('Customer:', 'Demo Customer'), @('Updated date:', $null))
	for ($i = 0; $i -lt 4; $i++) { $ws.Cells(2 + $i, 2).Value2 = $info[$i][0]; $ws.Cells(2 + $i, 3).Value2 = $info[$i][1] }
	$ws.Range('C5').Formula = '=TODAY()'; $ws.Range('C5').NumberFormat = 'd-mmm-yyyy'; $ws.Range('C5').HorizontalAlignment = -4131

	$headers = @('NO.', 'PANEL NAME OLD', 'PANEL NAME NEW', 'GROUP', 'PANEL TYPE', "Inspection`nreport", 'DESCRIPTION', 'LOCATION',
		'FLOOR', 'SHIPMENT NO.', "DELIVERY`nSTATUS", "FACTORY`nPENDING",
		'Put in position', "Leveling and`nfixing", "Connecting`nbusbars", "Tightening &`nMarking", 'Wire connection',
		"Operation`n(Sequence) Test", "Insulation`nresistance", 'PT and CT test', 'Relay test', "Contact`nResistance test",
		'Hi-Pot test', "TR winding`nresistance test", 'Cleaning', 'Inspection', 'Energize', 'REMARK', 'QTY')
	Set-Row $ws 9 1 $headers
	foreach ($g in @(@('M8:Q8', 'INSTALLATION'), @('R8:X8', 'SAT'), @('Y8:AA8', 'ENERGIZING'))) {
		$ws.Range($g[0]).Merge(); $ws.Range($g[0]).Value2 = $g[1]; $ws.Range($g[0]).HorizontalAlignment = -4108
	}
	$hdr = $ws.Range('A8:AC9'); $hdr.Font.Bold = $true; $hdr.WrapText = $true; $hdr.HorizontalAlignment = -4108; $hdr.VerticalAlignment = -4108
	$ws.Rows(9).RowHeight = 36
	# Dòng % tiến độ (công thức) và dòng bộ lọc
	foreach ($c in 13..27) {
		$L = $ws.Cells(10, $c).Address($false, $false) -replace '\d', ''
		$ws.Cells(10, $c).Formula = "=COUNTA(${L}12:${L}300)/COUNTA(`$C`$12:`$C`$300)"
	}
	$ws.Range('M10:AA10').NumberFormat = '0.0%'; $ws.Range('M10:AA10').HorizontalAlignment = -4108
	Set-Row $ws 11 1 @($headers | ForEach-Object { ($_ -split "`n")[0] })
	$ws.Range('A11:AC11').Font.Color = 0x808080

	$rng = [Random]::new(7)
	$types = @('MV', 'MV', 'MV', 'LV')
	$descs = @('INCOMING VCB-A', '', '', 'INCOMING VCB-B', '', '', '', '')
	$n = 40
	$base = [datetime]'2026-10-27'
	for ($i = 0; $i -lt $n; $i++) {
		$r = 12 + $i
		$name = 'MV-{0}{1:00}' -f [char](65 + [int][math]::Floor($i / 10)), ($i % 10 + 1)
		$floor = if ($i -lt 20) { 2 } elseif ($i -lt 32) { 1 } else { 3 }
		$vals = @(($i + 1), "OLD-$name", $name, $null, $types[$i % 4], 'O', $descs[$i % 8], 'UT3', $floor, ('SH-{0:00}' -f (1 + [math]::Floor($i / 8))), 'o', $null)
		Set-Row $ws $r 1 $vals
		# tiến độ: tủ đầu đã xong nhiều bước hơn
		$done = [math]::Max(0, 9 - [math]::Floor($i / 4) + $rng.Next(-1, 2))
		for ($s = 0; $s -lt [math]::Min($done, 15); $s++) {
			Put $ws $r (13 + $s) $base.AddDays($s * 3 + $rng.Next(0, 3) + [math]::Floor($i / 6)).ToOADate()
		}
		Put $ws $r 29 1
	}
	$last = 11 + $n
	$ws.Range("M12:AA$last").NumberFormat = 'd-mmm-yyyy'
	# GROUP gộp ô theo nhóm 8 tủ
	for ($g = 0; $g -lt $n / 8; $g++) {
		$a = 12 + $g * 8; $b = $a + 7
		$ws.Range("D${a}:D$b").Merge(); $ws.Range("D$a").Value2 = "Group $($g + 1)"; $ws.Range("D$a").VerticalAlignment = -4108
	}
	$ws.Range("A12:AC$last").HorizontalAlignment = -4108
	$ws.Range("B12:C$last").HorizontalAlignment = -4131
	$ws.Range("C12:C$last").Interior.Color = 0xD8E7EE
	$ws.Range('C14').Interior.Color = 0x00FFFF   # vàng = đổi tên (theo chú thích của file thật)
	$ws.Range("A8:AC$last").Borders.LineStyle = 1
	# Định dạng có điều kiện: ô có giá trị thì tô xanh
	$cf = $ws.Range("F12:F300,K12:K300,M12:AA300").FormatConditions.Add(2, [Type]::Missing, '=NOT(ISBLANK(F12))')
	$cf.Interior.Color = 0xCEEFC6
	# Bảng tổng phía trên
	Set-Row $ws 2 10 @('Items', 'Progress', 'Completed quantity')
	Set-Row $ws 3 10 @('Installation'); Set-Row $ws 4 10 @('SAT'); Set-Row $ws 5 10 @('Energizing')
	$ws.Range('K3').Formula = '=AVERAGE(M10:Q10)'; $ws.Range('K4').Formula = '=AVERAGE(R10:X10)'; $ws.Range('K5').Formula = '=AVERAGE(Y10:AA10)'
	$ws.Range('L3').Formula = '=COUNTA(Q12:Q300)&" / "&COUNTA(C12:C300)&" panels"'
	$ws.Range('L4').Formula = '=COUNTA(X12:X300)&" / "&COUNTA(C12:C300)&" panels"'
	$ws.Range('L5').Formula = '=COUNTA(AA12:AA300)&" / "&COUNTA(C12:C300)&" panels"'
	$ws.Range('K3:K5').NumberFormat = '0.00%'; $ws.Range('J2:L5').Borders.LineStyle = 1; $ws.Range('J2:L2').Font.Bold = $true
	$ws.Range('A11:AC11').AutoFilter() | Out-Null
	$widths = @(5, 16, 16, 9, 8, 10, 22, 8, 6, 10, 9, 9) + @(10) * 15 + @(20, 5)
	for ($c = 0; $c -lt $widths.Count; $c++) { $ws.Columns($c + 1).ColumnWidth = $widths[$c] }

	# ---------- Pending (cấu trúc tạm, chờ ảnh sheet thật) ----------
	$pd.Cells.Font.Name = 'Times New Roman'; $pd.Cells.Font.Size = 10
	$pd.Range('A1').Value2 = 'PENDING LIST'; $pd.Range('A1').Font.Size = 14; $pd.Range('A1').Font.Bold = $true
	$ph = @('NO.', 'PANEL', 'DESCRIPTION', 'CATEGORY', 'RAISED BY', 'RAISED DATE', 'RESPONSIBLE', 'DUE DATE', 'STATUS', 'CLOSED DATE', 'DAYS OPEN', 'REMARK')
	Set-Row $pd 3 1 $ph
	$pd.Range('A3:L3').Font.Bold = $true; $pd.Range('A3:L3').Interior.Color = 0xD3EAD9
	$rows = @(
		@('MV-A02', 'Busbar cover missing', 'Material', 'Site', '2026-11-20', 'Factory', '2026-12-10', 'Open'),
		@('MV-B04', 'Paint scratch on door', 'Quality', 'Customer', '2026-11-22', 'Site', '2026-11-30', 'Closed'),
		@('MV-C01', 'Relay setting file not received', 'Document', 'Site', '2026-11-25', 'Factory', '2026-12-05', 'Open'))
	for ($i = 0; $i -lt $rows.Count; $i++) {
		$r = 4 + $i; $x = $rows[$i]
		$pd.Cells($r, 1).Formula = '=ROW()-3'
		Set-Row $pd $r 2 @($x[0], $x[1], $x[2], $x[3], (D $x[4]), $x[5], (D $x[6]), $x[7])
		if ($x[7] -eq 'Closed') { Put $pd $r 10 (D '2026-11-28') }
		$pd.Cells($r, 11).Formula = "=IF(F$r=`"`",`"`",IF(J$r=`"`",TODAY(),J$r)-F$r)"
	}
	$pd.Range('F4:F200,H4:H200,J4:J200').NumberFormat = 'd-mmm-yyyy'
	$pd.Range('A3:L6').Borders.LineStyle = 1
	$pw = @(5, 12, 34, 11, 11, 12, 12, 12, 9, 12, 9, 24)
	for ($c = 0; $c -lt $pw.Count; $c++) { $pd.Columns($c + 1).ColumnWidth = $pw[$c] }

	# ---------- Settings ----------
	# Bố cục: TABLES ở dòng 5 (5 ô bảng: 7–11), COLUMNS ở dòng 13 (ô cột: 15–80).
	# Màu: vàng = phải khớp file của bạn, trắng = tùy chọn, xám = thường để nguyên.
	# Mỗi ô có ghi chú hiện khi chọn (Data Validation input message), ô Type/Access... là danh sách chọn.
	# Cột Status (K cho TABLES, I cho COLUMNS) tự kiểm tra bằng công thức (mỗi ô tự đủ, không cột phụ).
	# Add-in chỉ đọc A–J (TABLES) và A–H (COLUMNS) nên các cột thêm không ảnh hưởng.
	$T0 = 7; $T1 = 11; $C0 = 15; $C1 = 80
	$YELLOW = 0xCCF2FF; $GREY = 0xEDEDED; $HEAD = 0xD3EAD9
	$cfg.Cells.Font.Name = 'Calibri'; $cfg.Cells.Font.Size = 11
	$cfg.Range('A1').Value2 = 'SITE UPDATE SETTINGS (read by the Site Update add-in)'; $cfg.Range('A1').Font.Bold = $true; $cfg.Range('A1').Font.Size = 13
	Set-Row $cfg 2 1 @('Legend:', 'Must match your file', 'Optional', 'Usually leave as is', 'Status = live check: ✔ OK, ✘ fix this row. Click a cell to see what it means.')
	$cfg.Range('B2').Interior.Color = $YELLOW; $cfg.Range('D2').Interior.Color = $GREY
	$cfg.Range('B2:D2').Borders.LineStyle = 1; $cfg.Range('B2:D2').HorizontalAlignment = -4108
	$cfg.Range('A2:E2').Font.Size = 9; $cfg.Range('A2').Font.Italic = $true; $cfg.Range('E2').Font.Color = 0x606060
	$cfg.Range('A3').Value2 = 'Project name'; $cfg.Range('B3').Formula = "=Installation!C3"; $cfg.Range('B3').Interior.Color = $YELLOW
	$cfg.Range('A4').Value2 = 'Sync folder'
	$cfg.Range('C4').Value2 = '(optional) e.g. G:\My Drive\SiteUpdate\Demo. Empty = choose / send files yourself.'
	$cfg.Range('C4').Font.Size = 9; $cfg.Range('C4').Font.Color = 0x808080
	$cfg.Range('A5').Value2 = 'TABLES'
	Set-Row $cfg 6 1 @('Table ID', 'Title', 'Sheet', 'Header row', 'First data row', 'Table type', 'ID column', 'Name column', 'Filter columns', 'Info columns', 'Status')
	Set-Row $cfg 7 1 @('panels', 'Panels', 'Installation', 9, 12, 'Fixed', 'ID', 'PANEL NAME NEW', 'GROUP, FLOOR, LOCATION', 'PANEL NAME OLD, PANEL TYPE, DESCRIPTION')
	Set-Row $cfg 8 1 @('pending', 'Pending', 'Pending', 3, 4, 'Append', 'ID', 'DESCRIPTION', 'STATUS, CATEGORY', 'PANEL, RESPONSIBLE')
	$cfg.Range('A13').Value2 = 'COLUMNS'
	Set-Row $cfg 14 1 @('Table ID', 'Column name', 'Excel column', 'Group', 'Type', 'Access', 'Options', 'Required', 'Status')
	$cols = @(
		@('panels', 'Inspection report', '', 'Initial', 'Mark', 'Input', 'O'),
		@('panels', 'DELIVERY STATUS', '', 'Initial', 'Mark', 'Input', 'o'),
		@('panels', 'FACTORY PENDING', '', 'Initial', 'Text', 'Input', ''),
		@('panels', 'Put in position', '', 'INSTALLATION', 'Date', 'Input', ''),
		@('panels', 'Leveling and fixing', '', 'INSTALLATION', 'Date', 'Input', ''),
		@('panels', 'Connecting busbars', '', 'INSTALLATION', 'Date', 'Input', ''),
		@('panels', 'Tightening & Marking', '', 'INSTALLATION', 'Date', 'Input', ''),
		@('panels', 'Wire connection', '', 'INSTALLATION', 'Date', 'Input', ''),
		@('panels', 'Operation (Sequence) Test', '', 'SAT', 'Date', 'Input', ''),
		@('panels', 'Insulation resistance', '', 'SAT', 'Date', 'Input', ''),
		@('panels', 'PT and CT test', '', 'SAT', 'Date', 'Input', 'N/A'),
		@('panels', 'Relay test', '', 'SAT', 'Date', 'Input', 'N/A'),
		@('panels', 'Contact Resistance test', '', 'SAT', 'Date', 'Input', ''),
		@('panels', 'Hi-Pot test', '', 'SAT', 'Date', 'Input', 'N/A'),
		@('panels', 'TR winding resistance test', '', 'SAT', 'Date', 'Input', 'N/A'),
		@('panels', 'Cleaning', '', 'ENERGIZING', 'Date', 'Input', ''),
		@('panels', 'Inspection', '', 'ENERGIZING', 'Date', 'Input', ''),
		@('panels', 'Energize', '', 'ENERGIZING', 'Date', 'Input', ''),
		@('panels', 'REMARK', '', 'Other', 'Text', 'Input', ''),
		@('pending', 'PANEL', '', '', 'Row:panels', 'Input', '', 'x'),
		@('pending', 'DESCRIPTION', '', '', 'Text', 'Input', '', 'x'),
		@('pending', 'CATEGORY', '', '', 'Choice', 'Input', 'Material;Quality;Document;Installation;Test;Other'),
		@('pending', 'RAISED BY', '', '', 'Choice', 'Input', 'Site;Customer;Factory'),
		@('pending', 'RAISED DATE', '', '', 'Date', 'Input', ''),
		@('pending', 'RESPONSIBLE', '', '', 'Choice', 'Input', 'Site;Factory;Customer;Subcon'),
		@('pending', 'DUE DATE', '', '', 'Date', 'Input', ''),
		@('pending', 'STATUS', '', '', 'Choice', 'Input', 'Open;Closed', 'x'),
		@('pending', 'CLOSED DATE', '', '', 'Date', 'Input', ''),
		@('pending', 'DAYS OPEN', '', '', 'Number', 'View only', ''),
		@('pending', 'REMARK', '', '', 'Text', 'Input', ''))
	for ($i = 0; $i -lt $cols.Count; $i++) { Set-Row $cfg ($C0 + $i) 1 $cols[$i] }

	# --- màu, viền ---
	$cfg.Range('A5,A13').Font.Bold = $true; $cfg.Range('A5,A13').Font.Color = 0x6E760F
	$cfg.Range('A6:K6,A14:I14').Font.Bold = $true; $cfg.Range('A6:K6,A14:I14').Interior.Color = $HEAD
	$cfg.Range("C${T0}:F$T1,H${T0}:J$T1,B${C0}:B$C1,E${C0}:G$C1").Interior.Color = $YELLOW
	$cfg.Range("A${T0}:A$T1,G${T0}:G$T1,C${C0}:C$C1").Interior.Color = $GREY
	$cfg.Range("A${T0}:K$T1").Borders.LineStyle = 1; $cfg.Range("A${C0}:I$C1").Borders.LineStyle = 1
	$cfg.Range("A6:K$T1,A14:I$C1").Borders.LineStyle = 1
	$cfg.Range("K${T0}:K$T1,I${C0}:I$C1").Font.Size = 10
	$cw = @(10, 28, 12, 12, 13, 11, 18, 18, 40, 40, 40)
	for ($c = 0; $c -lt $cw.Count; $c++) { $cfg.Columns($c + 1).ColumnWidth = $cw[$c] }
	$cfg.Range('B6:K6').WrapText = $true
	$cfg.Range('B12').Value2 = '(keep row 12 empty: TABLES ends at the first empty Table ID)'
	$cfg.Range('B12').Font.Size = 8; $cfg.Range('B12').Font.Color = 0xA0A0A0

	# --- ghi chú khi chọn ô, danh sách chọn ---
	function Set-Hint([string]$addr, [string]$title, [string]$msg, [string]$list = '', [int]$style = 1) {
		$v = $cfg.Range($addr).Validation; $v.Delete()
		if ($list) { $v.Add(3, $style, 1, $list) } else { $v.Add(0) }
		$v.IgnoreBlank = $true; $v.InCellDropdown = $true
		$v.InputTitle = $title; $v.InputMessage = $msg; $v.ShowInput = $true
		$v.ErrorTitle = 'Site Update'; $v.ErrorMessage = 'Pick a value from the list.'
	}
	Set-Hint 'B4' 'Sync folder' 'Optional. A Google Drive folder on this PC (e.g. G:\My Drive\SiteUpdate\Demo). Export saves into its to-phone subfolder; Import reads new files from from-phone. Leave empty to pick files.'
	Set-Hint 'B3' 'Project name' 'Used in the export file name, and to warn when an update file comes from another project. Can be a formula.'
	$tr = { param($c) "$c${T0}:$c$T1" }
	Set-Hint (& $tr 'A') 'Table ID' 'Short code, no spaces (e.g. panels). COLUMNS rows use it. Do not change it once phones have data. No empty rows between tables.'
	Set-Hint (& $tr 'B') 'Title' 'Name shown on the phone.'
	Set-Hint (& $tr 'C') 'Sheet' 'Sheet name in this file, exactly as on the sheet tab.'
	Set-Hint (& $tr 'D') 'Header row' 'Row number holding the column titles (e.g. the row with PANEL NAME NEW, Put in position...).'
	Set-Hint (& $tr 'E') 'First data row' 'Row number of the first panel / item, below the header row.'
	Set-Hint (& $tr 'F') 'Table type' 'Fixed = phone edits existing rows only. Append = phone may also add new rows (e.g. Pending).' 'Fixed,Append'
	Set-Hint (& $tr 'G') 'ID column' 'Leave as ID. The add-in creates this hidden column on the first export. Never edit it by hand.'
	Set-Hint (& $tr 'H') 'Name column' 'Title of the column holding the row name (e.g. the panel name). Shown in bold on the phone.'
	Set-Hint (& $tr 'I') 'Filter columns' 'Optional. Column titles to filter by on the phone, separated by commas.'
	Set-Hint (& $tr 'J') 'Info columns' 'Optional. Column titles shown under the name on the phone, separated by commas.'
	Set-Hint (& $tr 'K') 'Status' 'Live check (formula, do not type here). Press Check Settings on the Site Update tab for the final check, including Filter / Info columns.'
	$cr = { param($c) "$c${C0}:$c$C1" }
	Set-Hint (& $cr 'A') 'Table ID' 'Which table this column belongs to (a Table ID from the TABLES block). No empty rows in the middle of the list.' "=`$A`$${T0}:`$A`$$T1"
	Set-Hint (& $cr 'B') 'Column name' 'Column title exactly as in the header row; a line break inside the cell counts as one space. Tip: copy it from the sheet.'
	Set-Hint (& $cr 'C') 'Excel column' 'Leave empty. Only put a column letter (e.g. AB) when two columns have the same title.'
	Set-Hint (& $cr 'D') 'Group' 'Optional. Groups the steps on the phone (e.g. INSTALLATION, SAT, ENERGIZING).'
	Set-Hint (& $cr 'E') 'Type' 'Date | Mark (done mark, see Options) | Text | Number | Choice (list in Options) | Row:<table id> = pick a row of another table.' 'Date,Mark,Text,Number,Choice,Row:panels,Row:pending' 3
	Set-Hint (& $cr 'F') 'Access' 'Input = phone can edit. View only = shown on the phone, never written back. Use View only for formula columns.' 'Input,View only'
	Set-Hint (& $cr 'G') 'Options' 'Mark: value written when done (default o). Choice: values separated by ; (e.g. Open;Closed). Date: extra buttons besides Today, e.g. N/A.'
	Set-Hint (& $cr 'H') 'Required' 'x = must not be empty when the phone adds a new row.' 'x'
	Set-Hint (& $cr 'I') 'Status' 'Live check (formula, do not type here). Press Check Settings on the Site Update tab for the final check.'

	# --- cột Status: công thức tự kiểm tra, mỗi ô tự đủ (không cột phụ) để chép sang dòng chèn thêm vẫn đúng ---
	# Chuẩn hóa tiêu đề giống add-in (bỏ xuống dòng, gộp khoảng trắng, không phân biệt hoa thường).
	function Sub-All([string]$s, [hashtable]$map) {
		# thay lần lượt theo thứ tự khóa dài trước để không thay nhầm khóa con
		foreach ($k in ($map.Keys | Sort-Object Length -Descending)) { $s = $s.Replace($k, $map[$k]) }
		$s
	}
	function F([string]$tpl, [int]$r) { $tpl.Replace('#', "$r") }
	# TABLES
	$t = @{}
	$t['{HDR}'] = 'INDIRECT("''"&$C#&"''!A"&$D#&":ZZ"&$D#)'
	$t['{NORM}'] = 'TRIM(SUBSTITUTE(SUBSTITUTE({HDR},CHAR(10)," "),CHAR(13)," "))'
	$tCnt = Sub-All (Sub-All 'IFERROR(SUMPRODUCT(--({NORM}=TRIM($H#))),-1)' $t) $t
	$tCol = Sub-All (Sub-All 'SUMPRODUCT(({NORM}=TRIM($H#))*COLUMN({HDR}))' $t) $t
	$tRows = "COUNTA(INDIRECT(ADDRESS(`$E#,$tCol,1,1,`$C#)&`":`"&ADDRESS(5000,$tCol,1,1)))"
	$tk = '=IF($A#="","",IF(COUNTIF($A$' + $T0 + ':$A#,$A#)>1,"✘ Table ID used twice",IF($C#="","✘ Fill in Sheet",' +
		'IF(NOT(ISREF(INDIRECT("''"&$C#&"''!A1"))),"✘ No sheet named """&$C#&"""",' +
		'IF(OR(NOT(ISNUMBER($D#)),NOT(ISNUMBER($E#))),"✘ Header row / First data row must be numbers",IF($E#<=$D#,"✘ First data row must be below Header row",' +
		'IF($H#="","✘ Fill in Name column",IF({CNT}<1,"✘ Name column not found in row "&$D#&" of "&$C#,IF({CNT}>1,"✘ Two columns named """&$H#&"""",' +
		'"✔ "&{ROWS}&" rows, name in column "&SUBSTITUTE(ADDRESS(1,{COL},4),"1",""))))))))))'
	$tk = $tk.Replace('{CNT}', $tCnt).Replace('{ROWS}', $tRows).Replace('{COL}', $tCol)
	for ($r = $T0; $r -le $T1; $r++) { $cfg.Cells($r, 11).Formula = F $tk $r }
	# COLUMNS: dòng của bảng trong khối TABLES = lần xuất hiện đầu tiên của Table ID ở cột A, phải nằm trên chữ COLUMNS
	$c = @{}
	$c['{TR}'] = 'IFERROR(IF(MATCH($A#,$A:$A,0)<MATCH("COLUMNS",$A:$A,0),MATCH($A#,$A:$A,0),0),0)'
	$c['{SH}'] = 'INDEX($C:$C,{TR})'
	$c['{HR}'] = 'INDEX($D:$D,{TR})'
	$c['{HDR}'] = 'INDIRECT("''"&{SH}&"''!A"&{HR}&":ZZ"&{HR})'
	$c['{NORM}'] = 'TRIM(SUBSTITUTE(SUBSTITUTE({HDR},CHAR(10)," "),CHAR(13)," "))'
	$c['{CNT}'] = 'IFERROR(SUMPRODUCT(--({NORM}=TRIM($B#))),-1)'
	$c['{COLX}'] = 'IF($C#<>"",IFERROR(COLUMN(INDIRECT($C#&"1")),0),IFERROR(SUMPRODUCT(({NORM}=TRIM($B#))*COLUMN({HDR})),0))'
	$c['{ISF}'] = 'IFERROR(ISFORMULA(INDIRECT(ADDRESS(INDEX($E:$E,{TR}),{COLX},1,1,{SH}))),FALSE)'
	$c['{LOC}'] = 'IF($C#<>"",IF(OR({COLX}=0,ISNUMBER(-RIGHT($C#,1))),"✘ Excel column: letters only (e.g. AB)",""),' +
		'IF({CNT}<0,"✘ Fix this table''s row in TABLES first",IF({CNT}=0,"✘ Not found in row "&{HR}&" of "&{SH},' +
		'IF({CNT}>1,"✘ Two columns with this title: fill in Excel column",""))))'
	$ck = '=IF(AND($A#="",$B#=""),"",IF({TR}=0,"✘ Table ID not in the TABLES block",IF($B#="","✘ Fill in Column name",' +
		'IF({LOC}<>"",{LOC},' +
		'IF(NOT(OR($E#="Date",$E#="Mark",$E#="Text",$E#="Number",$E#="Choice",LEFT($E#,4)="Row:")),"✘ Type: pick one from the list",' +
		'IF(AND($E#="Choice",$G#=""),"✘ Choice needs Options (a;b;c)",IF(AND(LEFT($E#,4)="Row:",ISNA(MATCH(TRIM(MID($E#,5,99)),$A$' + $T0 + ':$A$' + $T1 + ',0))),"✘ No table """&TRIM(MID($E#,5,99))&"""",' +
		'IF(NOT(OR($F#="Input",$F#="View only")),"✘ Access: Input or View only",IF(AND({ISF},$F#="Input"),"⚠ Column has formulas: set Access to View only",' +
		'"✔ Column "&SUBSTITUTE(ADDRESS(1,{COLX},4),"1",""))))))))))'
	# mở rộng lồng nhau đến khi hết khóa
	for ($k = 0; $k -lt 8; $k++) { $ck = Sub-All $ck $c }
	if ($ck.Contains('{') -or $tk.Contains('{')) { throw 'Status formula still has placeholders' }
	if ($ck.Length -gt 8000) { throw "COLUMNS Status formula too long: $($ck.Length)" }
	for ($r = $C0; $r -le $C1; $r++) { $cfg.Cells($r, 9).Formula = F $ck $r }
	foreach ($area in @(@("K${T0}:K$T1", "`$K$T0"), @("I${C0}:I$C1", "`$I$C0"))) {
		foreach ($rule in @(@('✔', 0x2E7D32), @('✘', 0x1C1CC6), @('⚠', 0x0066CC))) {
			$fc = $cfg.Range($area[0]).FormatConditions.Add(2, [Type]::Missing, "=LEFT($($area[1]),1)=`"$($rule[0])`"")
			$fc.Font.Color = $rule[1]
		}
	}
	$cfg.Range("K${T0}:K$T1,I${C0}:I$C1").Font.Bold = $true

	$ws.Activate()
	if (Test-Path $Out) { Remove-Item $Out }
	$wb.SaveAs($Out, 51)
	$wb.Close($false)
	"Đã tạo $Out"
} finally {
	$xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
