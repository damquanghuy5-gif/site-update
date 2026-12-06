# Đóng gói add-in: addin/src/*.bas -> dist/SiteUpdate.xlam (có tab "Công trường" trên thanh menu).
# Cần Excel và tùy chọn "Trust access to the VBA project object model" (File > Options > Trust Center >
# Trust Center Settings > Macro Settings) đang bật trong lúc build.
param([string]$Out = (Join-Path $PSScriptRoot '..\dist\SiteUpdate.xlam'))
$ErrorActionPreference = 'Stop'
$Out = [IO.Path]::GetFullPath($Out)
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null

node (Join-Path $PSScriptRoot 'build.mjs')
if ($LASTEXITCODE -ne 0) { throw 'build.mjs lỗi' }

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
try {
	$wb = $xl.Workbooks.Add()
	try { $comps = $wb.VBProject.VBComponents } catch { $comps = $null }
	if ($null -eq $comps) { throw 'Excel chưa cho phép truy cập VBA project (Trust access to the VBA project object model).' }
	Get-ChildItem (Join-Path $PSScriptRoot 'build\*.bas') | ForEach-Object { [void]$comps.Import($_.FullName) }
	$wb.VBProject.Name = 'SiteUpdate'
	if (Test-Path $Out) { Remove-Item $Out }
	$wb.SaveAs($Out, 55)   # xlOpenXMLAddIn
	$wb.Close($false)
} finally {
	$xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

# Gắn thanh menu (customUI) và tiêu đề hiển thị trong hộp Add-ins.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($Out, 'Update')
try {
	function Read-Entry($name) {
		$e = $zip.GetEntry($name); $r = New-Object IO.StreamReader($e.Open()); $t = $r.ReadToEnd(); $r.Close(); $e.Delete(); $t
	}
	function Write-Entry($name, $text) {
		$e = $zip.CreateEntry($name); $w = New-Object IO.StreamWriter($e.Open(), (New-Object Text.UTF8Encoding $false)); $w.Write($text); $w.Close()
	}
	Write-Entry 'customUI/customUI.xml' ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'customUI.xml'), [Text.Encoding]::UTF8))
	$rels = Read-Entry '_rels/.rels'
	$rels = $rels.Replace('</Relationships>', '<Relationship Id="rIdSiteUpdateUI" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/></Relationships>')
	Write-Entry '_rels/.rels' $rels
	$core = Read-Entry 'docProps/core.xml'
	$title = '<dc:title>Site Update - nhập liệu công trường</dc:title><dc:description>Xuất dữ liệu cho app điện thoại và nhập cập nhật từ công trường.</dc:description>'
	if ($core -match '<dc:title>') { $core = $core -replace '<dc:title>.*?</dc:title>', '' }
	$core = $core.Replace('</cp:coreProperties>', "$title</cp:coreProperties>")
	Write-Entry 'docProps/core.xml' $core
} finally { $zip.Dispose() }
"Đã tạo $Out"
