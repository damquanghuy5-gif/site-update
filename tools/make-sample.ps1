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
	$cfg.Cells.Font.Name = 'Calibri'; $cfg.Cells.Font.Size = 11
	$cfg.Range('A1').Value2 = 'SITE UPDATE SETTINGS (read by the Site Update add-in)'; $cfg.Range('A1').Font.Bold = $true; $cfg.Range('A1').Font.Size = 13
	$cfg.Range('A3').Value2 = 'Project name'; $cfg.Range('B3').Formula = "=Installation!C3"
	$cfg.Range('A5').Value2 = 'TABLES'
	Set-Row $cfg 6 1 @('Table ID', 'Title', 'Sheet', 'Header row', 'First data row', 'Table type', 'ID column', 'Name column', 'Filter columns', 'Info columns')
	Set-Row $cfg 7 1 @('panels', 'Panels', 'Installation', 9, 12, 'Fixed', 'ID', 'PANEL NAME NEW', 'GROUP, FLOOR, LOCATION', 'PANEL NAME OLD, PANEL TYPE, DESCRIPTION')
	Set-Row $cfg 8 1 @('pending', 'Pending', 'Pending', 3, 4, 'Append', 'ID', 'DESCRIPTION', 'STATUS, CATEGORY', 'PANEL, RESPONSIBLE')
	$cfg.Range('A11').Value2 = 'COLUMNS'
	Set-Row $cfg 12 1 @('Table ID', 'Column name', 'Excel column', 'Group', 'Type', 'Access', 'Options', 'Required')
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
		@('panels', 'PT and CT test', '', 'SAT', 'Date', 'Input', ''),
		@('panels', 'Relay test', '', 'SAT', 'Date', 'Input', ''),
		@('panels', 'Contact Resistance test', '', 'SAT', 'Date', 'Input', ''),
		@('panels', 'Hi-Pot test', '', 'SAT', 'Date', 'Input', ''),
		@('panels', 'TR winding resistance test', '', 'SAT', 'Date', 'Input', ''),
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
	for ($i = 0; $i -lt $cols.Count; $i++) { Set-Row $cfg (13 + $i) 1 $cols[$i] }
	$cfg.Range('A5,A11').Font.Bold = $true; $cfg.Range('A5,A11').Font.Color = 0x6E760F
	$cfg.Range('A6:J6,A12:H12').Font.Bold = $true; $cfg.Range('A6:J6,A12:H12').Interior.Color = 0xD3EAD9
	$cfg.Range('A6:J8').Borders.LineStyle = 1; $cfg.Range("A12:H$(12 + $cols.Count)").Borders.LineStyle = 1
	$cw = @(10, 28, 12, 14, 16, 12, 10, 18, 26, 40)
	for ($c = 0; $c -lt $cw.Count; $c++) { $cfg.Columns($c + 1).ColumnWidth = $cw[$c] }
	$cfg.Range('B6:J6').WrapText = $true

	$ws.Activate()
	if (Test-Path $Out) { Remove-Item $Out }
	$wb.SaveAs($Out, 51)
	$wb.Close($false)
	"Đã tạo $Out"
} finally {
	$xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
