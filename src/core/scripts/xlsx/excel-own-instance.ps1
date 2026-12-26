# Shared by the scripts that open workbooks in real Excel (dot-sourced, not run alone). They run
# beside an Excel the user has open: `Start-OwnExcel` goes on only when the instance it got is a
# process that was not there before, and `Stop-OwnExcel` ends only that process. Nothing here sets
# an `Application` option that Excel stores for the user.
Add-Type -AssemblyName Microsoft.VisualBasic
Add-Type -Namespace OoxmlAcceptance -Name Win32 -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint processId);
'@

function Start-OwnExcel {
	$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
	$app = New-Object -ComObject Excel.Application
	[uint32]$id = 0
	[void][OoxmlAcceptance.Win32]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$id)
	if (-not $id -or $before -contains [int]$id) {
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
		throw "The Excel instance (process $id) was there before; leaving it alone."
	}
	$app.Visible = $false
	$app.DisplayAlerts = $false
	$app.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
	return [pscustomobject]@{ App = $app; Id = [int]$id; Started = (Get-Process -Id $id).StartTime }
}

function Stop-OwnExcel($own) {
	try { $own.App.Quit() } catch { }
	try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($own.App) } catch { }
	$own.App = $null
	[GC]::Collect(); [GC]::WaitForPendingFinalizers()
	for ($i = 0; $i -lt 40; $i++) {
		$left = Get-Process -Id $own.Id -ErrorAction SilentlyContinue
		if (-not $left -or $left.StartTime -ne $own.Started) { return }
		Start-Sleep -Milliseconds 500
	}
	Stop-Process -Id $own.Id -Force
}

function Get-RepairLogs {
	Get-ChildItem ([IO.Path]::GetTempPath()) -Filter 'error*.xml' -ErrorAction SilentlyContinue |
		ForEach-Object { "$($_.FullName)|$($_.LastWriteTimeUtc.Ticks)" }
}

# Opens a workbook without updating links. An unattended Excel throws instead of repairing, so a
# file that does not open is opened once more with `xlRepairFile`: when that works the file is one
# Excel must repair, and its log says what it removed. Returns Workbook, Status ('ok', 'REPAIRED',
# 'FAILED') and Detail; the workbook of a repaired file is closed again.
function Open-Checked($excel, [string]$path, [bool]$readOnly = $true) {
	$logs = @(Get-RepairLogs)
	$wb = $null
	$firstError = ''
	try { $wb = $excel.Workbooks.Open($path, 0, $readOnly) } catch { $firstError = $_.Exception.Message }
	$repaired = $false
	if (-not $wb) {
		try {
			$none = [Reflection.Missing]::Value
			$arguments = [object[]]@($path, 0, $true, $none, $none, $none, $none, $none, $none, $none, $none, $none, $none, $none, 1)
			$wb = [Microsoft.VisualBasic.Interaction]::CallByName($excel.Workbooks, 'Open', 'Method', $arguments)
			$repaired = $true
		} catch {
			return [pscustomobject]@{ Workbook = $null; Status = 'FAILED'; Detail = "$firstError / $($_.Exception.Message)" }
		}
	}
	$new = @(Get-RepairLogs | Where-Object { $logs -notcontains $_ } | ForEach-Object { $_.Split('|')[0] })
	$caption = ''
	try { $caption = [string]$wb.Windows.Item(1).Caption } catch { }
	if (-not $repaired -and -not $new.Count -and $caption -notmatch 'Repaired') {
		return [pscustomobject]@{ Workbook = $wb; Status = 'ok'; Detail = '' }
	}
	$said = if ($new.Count) { ((Get-Content -Raw $new[0]) -replace '<\?xml[^>]*>', '' -replace '\s+', ' ').Trim() } else { "$firstError $caption" }
	$wb.Close($false) | Out-Null
	return [pscustomobject]@{ Workbook = $null; Status = 'REPAIRED'; Detail = $said }
}
