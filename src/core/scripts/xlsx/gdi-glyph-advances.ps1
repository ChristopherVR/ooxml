# Measures the advance widths Windows lays text out with at whole pixel ems (Windows, manual):
# GetTextExtentPoint32 of each printable ASCII character in a GDI font of `-ppem` height, the
# documented text-extent API whose output Excel's row AutoFit follows on screen (issue #752).
# Hinting makes these whole-pixel widths differ from the rounded design advances for a few
# characters at each pixel em; feed the output to make-hinted-advances.py.
#
#   pwsh src/core/scripts/xlsx/gdi-glyph-advances.ps1 -Out advances.tsv
param(
	[Parameter(Mandatory = $true)][string]$Out,
	[string[]]$Families = @('Calibri'),
	[int]$FirstEm = 8,
	[int]$LastEm = 48
)

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class GdiAdvances {
	[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
	static extern IntPtr CreateFontW(int h, int w, int e, int o, int weight, uint italic, uint underline,
		uint strike, uint charset, uint outPrecision, uint clipPrecision, uint quality, uint pitch, string face);
	[DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr dc);
	[DllImport("gdi32.dll")] static extern bool DeleteDC(IntPtr dc);
	[DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
	[DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr o);
	[StructLayout(LayoutKind.Sequential)] struct Size { public int cx; public int cy; }
	[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
	static extern bool GetTextExtentPoint32W(IntPtr dc, string s, int n, out Size size);
	public static int[] Measure(string face, int ppem, int weight) {
		IntPtr dc = CreateCompatibleDC(IntPtr.Zero);
		IntPtr font = CreateFontW(-ppem, 0, 0, 0, weight, 0, 0, 0, 1, 0, 0, 0, 0, face);
		IntPtr old = SelectObject(dc, font);
		int[] widths = new int[95];
		for (int c = 32; c < 127; c++) {
			Size size;
			GetTextExtentPoint32W(dc, ((char)c).ToString(), 1, out size);
			widths[c - 32] = size.cx;
		}
		SelectObject(dc, old);
		DeleteObject(font);
		DeleteDC(dc);
		return widths;
	}
}
"@

$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("family`tface`tppem`tadvances (code points 32 to 126)")
foreach ($family in $Families) {
	foreach ($face in @(@('regular', 400), @('bold', 700))) {
		foreach ($ppem in $FirstEm..$LastEm) {
			$widths = [GdiAdvances]::Measure($family, $ppem, $face[1])
			$lines.Add("$family`t$($face[0])`t$ppem`t$($widths -join ' ')")
		}
	}
}
$lines | Set-Content -Path $Out -Encoding utf8
