# Chạy thử add-in trên file mẫu: Kiểm tra Cài đặt -> Xuất -> tạo 3 phiếu cập nhật giả -> Nhập -> soát kết quả.
# Chạy: powershell -File tools\test-addin.ps1 <thư_mục_tạm>
param([Parameter(Mandatory)][string]$Work)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
New-Item -ItemType Directory -Force $Work | Out-Null
$book = Join-Path $Work 'test.xlsx'
powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'make-sample.ps1') $book | Out-Null
$fails = 0
function Check($ok, $what) { if ($ok) { "  PASS $what" } else { "  FAIL $what"; $script:fails++ } }
function Save-Json($obj, $path) { [IO.File]::WriteAllText($path, ($obj | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding $false)) }

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
	$addin = $xl.Workbooks.Open((Join-Path $root 'dist\SiteUpdate.xlam'))
	$wb = $xl.Workbooks.Open($book)
	$ws = $wb.Worksheets.Item('Installation')
	# Ô nhập có công thức (add-in phải bỏ qua)
	$f = $ws.Range('Q20'); $f.Formula = '=P20'
	$wb.Save()
	function Run-Macro($name, $a, $b) {
		if ($null -eq $b) { $xl.Run("SiteUpdate.xlam!$name", $a) } else { $xl.Run("SiteUpdate.xlam!$name", $a, $b) }
	}

	"== Kiểm tra Cài đặt"
	$r = Run-Macro 'SU_TestCheck' 'test.xlsx'
	$r
	Check ($r -notlike 'ERROR*') 'Cài đặt hợp lệ'
	Check ((Run-Macro 'SU_TestFold' "Dòng  Tiêu`nĐề") -eq 'dong tieu de') 'Fold bỏ dấu'

	"== Xuất"
	$exp = Join-Path $Work 'export.json'
	$r = Run-Macro 'SU_TestExport' 'test.xlsx' $exp
	$r
	Check ($r -notlike 'ERROR*') 'Xuất không lỗi'
	$data = [IO.File]::ReadAllText($exp, [Text.Encoding]::UTF8) | ConvertFrom-Json
	$panels = $data.tables | Where-Object id -eq 'panels'
	$pending = $data.tables | Where-Object id -eq 'pending'
	Check ($panels.rows.Count -eq 40) "40 tủ (thấy $($panels.rows.Count))"
	Check ($pending.rows.Count -eq 3) "3 dòng pending (thấy $($pending.rows.Count))"
	Check ($panels.rows[0].id -eq 'P0001') "ID tủ đầu = P0001 (thấy $($panels.rows[0].id))"
	Check ($panels.rows[9].v.GROUP -eq 'Group 2') "GROUP gộp ô đọc đúng ở dòng 10 (thấy $($panels.rows[9].v.GROUP))"
	Check ($panels.rows[0].v.'Put in position' -match '^\d{4}-\d\d-\d\d$') "Ngày dạng yyyy-mm-dd ($($panels.rows[0].v.'Put in position'))"
	Check ($panels.rows[0].v.'DELIVERY STATUS' -eq 'o') 'Dấu o'
	Check ($pending.rows[0].v.'DAYS OPEN' -ne $null) "Cột chỉ xem DAYS OPEN có giá trị ($($pending.rows[0].v.'DAYS OPEN'))"
	$idCol = $ws.Range('A9').EntireRow.Find('ID');
	Check ($wb.Worksheets.Item('Installation').Cells.Item(9, 30).Text -eq 'ID') 'Cột ID tạo ở AD'
	Check ($wb.Worksheets.Item('Installation').Columns.Item(30).Hidden) 'Cột ID bị ẩn'

	# Tủ thứ 30 (P0030) có ít bước; tủ 9 (P0009) là ô công thức Q20
	$p30 = $panels.rows | Where-Object id -eq 'P0030'
	$p9 = $panels.rows | Where-Object id -eq 'P0009'
	$p1 = $panels.rows | Where-Object id -eq 'P0001'
	$old30 = [string]$p30.v.'Leveling and fixing'
	"== Phiếu A (Huy): sửa P0030, P0031, ô công thức, thêm 1 pending"
	$a = [ordered]@{ format = 'site-update-changes/1'; batchId = 'B-test-A'; device = 'dA'; user = 'Huy'; project = 'Demo Substation'
		createdAt = '2026-12-06T10:00:00'; basedOn = $data.exportId
		changes = @(
			[ordered]@{ table = 'panels'; row = 'P0030'; field = 'Leveling and fixing'; old = $old30; new = '2026-12-05'; at = '2026-12-05T09:00:00' },
			[ordered]@{ table = 'panels'; row = 'P0031'; field = 'DELIVERY STATUS'; old = 'o'; new = ''; at = '2026-12-05T09:01:00' },
			[ordered]@{ table = 'panels'; row = 'P0031'; field = 'REMARK'; old = ''; new = 'Cửa tủ bị móp, chờ thay'; at = '2026-12-05T09:02:00' },
			[ordered]@{ table = 'panels'; row = 'P0009'; field = 'Wire connection'; old = [string]$p9.v.'Wire connection'; new = '2026-12-01'; at = '2026-12-05T09:03:00' },
			[ordered]@{ table = 'panels'; row = 'P9999'; field = 'REMARK'; old = ''; new = 'x'; at = '2026-12-05T09:04:00' })
		newRows = @([ordered]@{ table = 'pending'; id = 'N-dA-0001'; at = '2026-12-05T09:05:00'
			v = [ordered]@{ PANEL = 'MV-D03'; DESCRIPTION = 'Thiếu bulông nối busbar'; CATEGORY = 'Material'; 'RAISED BY' = 'Site'; 'RAISED DATE' = '2026-12-05'; STATUS = 'Open' } }) }
	"== Phiếu B (Nam): cùng ô P0030 với giá trị khác -> xung đột; P0001 Cleaning đúng sẵn"
	$b = [ordered]@{ format = 'site-update-changes/1'; batchId = 'B-test-B'; device = 'dB'; user = 'Nam'; project = 'Demo Substation'
		createdAt = '2026-12-06T11:00:00'; basedOn = $data.exportId
		changes = @(
			[ordered]@{ table = 'panels'; row = 'P0030'; field = 'Leveling and fixing'; old = $old30; new = '2026-12-04'; at = '2026-12-05T15:00:00' },
			[ordered]@{ table = 'panels'; row = 'P0031'; field = 'REMARK'; old = ''; new = 'Cửa tủ bị móp, chờ thay'; at = '2026-12-05T15:01:00' })
		newRows = @() }
	$fa = Join-Path $Work 'update_A.json'; $fb = Join-Path $Work 'update_B.json'
	Save-Json $a $fa; Save-Json $b $fb

	"== Nhập B rồi A (add-in phải tự xếp A trước theo createdAt), thêm A lần nữa"
	$r = Run-Macro 'SU_TestImport' 'test.xlsx' "$fb|$fa"
	$r
	Check ($r -notlike 'ERROR*') 'Nhập không lỗi'
	$ws = $wb.Worksheets.Item('Installation')
	$row30 = 11 + 30; $row31 = 11 + 31
	Check ($ws.Cells.Item($row30, 14).Text -ne '' -and [datetime]::FromOADate($ws.Cells.Item($row30, 14).Value2).ToString('yyyy-MM-dd') -eq '2026-12-05') "P0030 Leveling = 2026-12-05 của A ($($ws.Cells.Item($row30, 14).Text))"
	Check ($ws.Cells.Item($row31, 11).Text -eq '') 'P0031 Delivery đã xóa dấu'
	Check ($ws.Cells.Item($row31, 28).Text -eq 'Cửa tủ bị móp, chờ thay') 'P0031 Remark tiếng Việt'
	Check ($ws.Range('Q20').HasFormula) 'Ô công thức Q20 còn nguyên'
	$rv = $wb.Worksheets.Item('Needs Review')
	Check ($rv.Cells.Item(2, 7).Text -eq '2026-12-05' -and $rv.Cells.Item(2, 8).Text -eq '2026-12-04') "Xung đột P0030 vào Cần xem lại ($($rv.Cells.Item(2,7).Text) / $($rv.Cells.Item(2,8).Text))"
	$pd = $wb.Worksheets.Item('Pending')
	Check ($pd.Cells.Item(7, 3).Text -eq 'Thiếu bulông nối busbar') "Pending dòng mới ở dòng 7 ($($pd.Cells.Item(7,3).Text))"
	Check ($pd.Cells.Item(7, 1).HasFormula -and $pd.Cells.Item(7, 1).Text -eq '4') "NO. dòng mới là công thức = 4 ($($pd.Cells.Item(7,1).Text))"
	Check ($pd.Cells.Item(7, 11).HasFormula) 'DAYS OPEN dòng mới giữ công thức'
	Check ($pd.Cells.Item(7, 10).Text -eq '') 'CLOSED DATE dòng mới trống (không chép từ dòng trên)'
	Check ($pd.Cells.Item(7, 6).Text -ne '' -and $pd.Cells.Item(7, 6).Value2 -is [double]) "RAISED DATE là ngày thật ($($pd.Cells.Item(7,6).Text))"

	"== Nhập lại A: phải bỏ qua cả file"
	$r = Run-Macro 'SU_TestImport' 'test.xlsx' $fa
	$r
	Check ($r -like '*update_A.json*') 'File đã nhập bị bỏ qua'
	Check ($pd.Cells.Item(8, 3).Text -eq '') 'Không thêm trùng dòng pending'

	"== Xuất lại: dòng pending mới có trong file, ID giữ nguyên"
	$r = Run-Macro 'SU_TestExport' 'test.xlsx' (Join-Path $Work 'export2.json')
	$data2 = [IO.File]::ReadAllText((Join-Path $Work 'export2.json'), [Text.Encoding]::UTF8) | ConvertFrom-Json
	Check ((($data2.tables | Where-Object id -eq 'pending').rows | Where-Object id -eq 'N-dA-0001') -ne $null) 'Dòng N-dA-0001 có trong lần xuất 2'

	$log = $wb.Worksheets.Item('Import Log')
	"Nhật ký: $($log.UsedRange.Rows.Count - 1) dòng"
	$wb.SaveAs((Join-Path $Work 'test_after.xlsx'))
} finally {
	$xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
if ($fails) { "$fails FAIL"; exit 1 } else { 'TẤT CẢ PASS' }
